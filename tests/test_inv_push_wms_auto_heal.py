from concurrent.futures import ThreadPoolExecutor
from contextlib import closing, contextmanager
from datetime import datetime, timedelta, timezone
import json
import os
from pathlib import Path
import sqlite3
import tempfile
from threading import Barrier
import unittest
from unittest.mock import patch

import pytest

import db_backend
import inv_migrations
import inv_push
import inv_push_cron


class InventoryWmsAutoHealTests(unittest.TestCase):
    def setUp(self):
        self.db = sqlite3.connect(":memory:")
        self.db.row_factory = sqlite3.Row
        self.db.executescript(
            """
            PRAGMA foreign_keys=ON;
            CREATE TABLE settings (key TEXT PRIMARY KEY,value TEXT);
            CREATE TABLE sites (
              id INTEGER PRIMARY KEY,url TEXT,country TEXT,manager TEXT,
              consumer_key TEXT,consumer_secret TEXT,product_master_id INTEGER
            );
            CREATE TABLE warehouses (
              id INTEGER PRIMARY KEY,name TEXT,code TEXT,country TEXT,is_active INTEGER
            );
            CREATE TABLE oms_warehouse_integrations (
              warehouse_id INTEGER PRIMARY KEY,inventory_authority TEXT,config_json TEXT
            );
            CREATE TABLE inv_skus (id INTEGER PRIMARY KEY,sku_code TEXT,name TEXT);
            CREATE TABLE inv_site_sku_map (
              site_id INTEGER,wc_product_id INTEGER,wc_variation_id INTEGER,
              sku_id INTEGER,qty_per_item INTEGER,is_active INTEGER
            );
            CREATE TABLE oms_sku_warehouses (
              warehouse_id INTEGER,sku_id INTEGER,is_enabled INTEGER
            );
            CREATE TABLE inv_stock (
              warehouse_id INTEGER,sku_id INTEGER,on_hand INTEGER,reserved INTEGER
            );
            CREATE TABLE oms_external_stock (
              warehouse_id INTEGER,sku_id INTEGER,available_quantity INTEGER,
              source_updated_at TEXT,synced_at TEXT
            );
            """
        )
        self.db.executemany(
            "INSERT INTO sites VALUES (?,?,?,?,?,?,NULL)",
            [
                (2, "https://strefajednorazowek.com", "PL", "M", "ck2", "cs2"),
                (16, "https://vapegopl.com", "PL", "M", "ck16", "cs16"),
                (34, "https://merrymipolska.pl", "PL", "M", "ck34", "cs34"),
                (59, "https://jednorazowkisklep.pl", "PL", "M", "ck59", "cs59"),
                (75, "https://wgapolska.com", "PL", "M", "ck75", "cs75"),
            ],
        )
        self.db.execute("INSERT INTO warehouses VALUES (11,'CZ02','CZ02','CZ',1)")
        self.db.execute(
            "INSERT INTO oms_warehouse_integrations VALUES (11,'external_wms','{}')"
        )
        self.db.execute("INSERT INTO inv_skus VALUES (11,'SKU-CZ02','CZ02 Product')")
        self.db.execute("INSERT INTO oms_sku_warehouses VALUES (11,11,1)")
        for sid in (2, 16, 34, 59, 75):
            self.db.execute(
                "INSERT INTO inv_site_sku_map VALUES (?,?,0,11,1,1)",
                (sid, sid * 100 + 1),
            )
        inv_migrations.up_004(self.db)
        inv_migrations.up_021(self.db)
        self.db.execute(
            "UPDATE settings SET value='1' WHERE key='inv_auto_push_global_enabled'"
        )
        self.db.commit()

    def tearDown(self):
        self.db.close()

    def _set_wms_age_minutes(self, minutes_ago):
        ts = self.db.execute(
            "SELECT datetime('now', ?) AS ts", (f"-{int(minutes_ago)} minutes",)
        ).fetchone()["ts"]
        self.db.execute("DELETE FROM oms_external_stock")
        self.db.execute(
            "INSERT INTO oms_external_stock VALUES (11, 11, 25, ?, ?)", (ts, ts)
        )
        self.db.commit()

    @patch("inv_push._site_api_credentials")
    @patch("inv_push._put_stock_status")
    @patch("inv_push._get_stock_state")
    @patch("inv_push.inv_allocator.candidate_warehouses")
    def test_wms_gt180m_protective_pause_and_lt60m_auto_unfreeze_cycle(
        self, candidates, get_state, put_status, creds
    ):
        candidates.return_value = [{"warehouse_id": 11}]
        creds.side_effect = lambda conn, site: (site["url"], site["consumer_key"], site["consumer_secret"])
        get_state.return_value = (
            {"manage_stock": False, "stock_quantity": 0, "stock_status": "instock"},
            None,
        )
        put_status.return_value = (True, None)

        # Site 75 is live; Site 59 is frozen off (NASK)
        inv_push.update_site_sync_config(
            self.db,
            75,
            {"mode": "live", "allocation_strategy": "status_only", "safety_stock": 2, "failure_threshold": 3},
            (1, "admin"),
        )
        inv_push.update_site_sync_config(
            self.db,
            59,
            {"mode": "off", "allocation_strategy": "status_only", "safety_stock": 2},
            (1, "admin"),
        )

        # 1) Upstream WMS becomes >180m stale (210 minutes old) -> 3 consecutive failures trigger protective pause
        self._set_wms_age_minutes(210)
        for _ in range(3):
            self.db.execute("UPDATE inv_site_sync_config SET next_run_at=NULL WHERE site_id=75")
            self.db.commit()
            res = inv_push.execute_site_sync(self.db, 75)
            self.assertEqual("error", res["status"])

        cfg_paused = inv_push.get_site_sync_config(self.db, 75)
        self.assertEqual("paused", cfg_paused["mode"])
        self.assertTrue(
            str(cfg_paused["paused_reason"]).startswith(inv_push.PAUSE_TAG_WMS_STALE_LIVE),
            cfg_paused["paused_reason"],
        )
        self.assertTrue(inv_push.is_wms_stale_protective_pause(cfg_paused))

        # 2) Upstream WMS is 120m old (<180m, but NOT <60m fresh) -> must stay paused!
        self._set_wms_age_minutes(120)
        healed_mid = inv_push_cron.heal_wms_stale_paused_sites(self.db)
        self.assertEqual([], healed_mid)
        self.assertEqual("paused", inv_push.get_site_sync_config(self.db, 75)["mode"])

        # Boundary: exactly 60m old is NOT strictly <60m fresh -> must stay paused!
        self._set_wms_age_minutes(60)
        self.assertEqual([], inv_push_cron.heal_wms_stale_paused_sites(self.db))

        # 3) Upstream WMS recovers to 25m old (<60m fresh) -> cron main auto-unfreezes to live AND runs sync 0/SUCCESS!
        self._set_wms_age_minutes(25)

        class _NoCloseConn:
            def __init__(self, conn):
                self._conn = conn

            def close(self):
                pass

            def __getattr__(self, name):
                return getattr(self._conn, name)

        with patch("inv_push_cron.get_conn", return_value=_NoCloseConn(self.db)):
            rc = inv_push_cron.main([])
        self.assertEqual(0, rc)

        cfg_live = inv_push.get_site_sync_config(self.db, 75)
        self.assertEqual("live", cfg_live["mode"])
        self.assertEqual(0, cfg_live["consecutive_failures"])
        self.assertIsNone(cfg_live["paused_reason"])
        self.assertIsNone(cfg_live["last_error"])

        # NASK frozen off site 59 must remain strictly off
        self.assertEqual("off", inv_push.get_site_sync_config(self.db, 59)["mode"])

        # Audit trail includes auto_unfreeze_wms_fresh
        actions = [
            r["action"]
            for r in self.db.execute(
                "SELECT action FROM inv_site_sync_audit WHERE site_id=75 ORDER BY id"
            ).fetchall()
        ]
        self.assertIn("auto_unfreeze_wms_fresh", actions)

    @patch("inv_push.inv_allocator.candidate_warehouses")
    def test_auth_write_manual_and_mixed_pauses_never_auto_unfreeze(self, candidates):
        candidates.return_value = [{"warehouse_id": 11}]
        self._set_wms_age_minutes(10)  # WMS is 10m fresh (<60m)

        # Site 2: Auth failure auto-pause
        inv_push.update_site_sync_config(
            self.db,
            2,
            {"mode": "live", "allocation_strategy": "status_only", "failure_threshold": 2},
            (1, "admin"),
        )
        with patch("inv_push.push_site", return_value={
            "site_id": 2, "total": 1, "ok": 0, "unchanged": 0, "error": 1,
            "fatal": "HTTP 401 Unauthorized: consumer_key invalid",
        }):
            for _ in range(2):
                self.db.execute("UPDATE inv_site_sync_config SET next_run_at=NULL WHERE site_id=2")
                inv_push.execute_site_sync(self.db, 2)
        cfg2 = inv_push.get_site_sync_config(self.db, 2)
        self.assertEqual("paused", cfg2["mode"])
        self.assertTrue(str(cfg2["paused_reason"]).startswith(inv_push.PAUSE_TAG_AUTH_ERROR))

        # Site 16: Write error auto-pause
        inv_push.update_site_sync_config(
            self.db,
            16,
            {"mode": "live", "allocation_strategy": "status_only", "failure_threshold": 2},
            (1, "admin"),
        )
        with patch("inv_push.push_site", return_value={
            "site_id": 16, "total": 5, "ok": 0, "unchanged": 0, "error": 5,
            "fatal": None,
        }):
            for _ in range(2):
                self.db.execute("UPDATE inv_site_sync_config SET next_run_at=NULL WHERE site_id=16")
                inv_push.execute_site_sync(self.db, 16)
        cfg16 = inv_push.get_site_sync_config(self.db, 16)
        self.assertEqual("paused", cfg16["mode"])
        self.assertTrue(str(cfg16["paused_reason"]).startswith(inv_push.PAUSE_TAG_WRITE_ERROR))

        # Site 34: Manual human pause
        inv_push.update_site_sync_config(
            self.db,
            34,
            {"mode": "live", "allocation_strategy": "status_only"},
            (1, "admin"),
        )
        inv_push.update_site_sync_config(
            self.db,
            34,
            {"mode": "paused"},
            (1, "admin"),
        )
        cfg34 = inv_push.get_site_sync_config(self.db, 34)
        self.assertEqual("paused", cfg34["mode"])
        self.assertTrue(str(cfg34["paused_reason"]).startswith(inv_push.PAUSE_TAG_MANUAL))

        # Site 75: Mixed streak (1st failure = write/auth error, 2nd failure = WMS stale) -> must NOT get wms_stale tag!
        inv_push.update_site_sync_config(
            self.db,
            75,
            {"mode": "live", "allocation_strategy": "status_only", "failure_threshold": 2},
            (1, "admin"),
        )
        with patch("inv_push.push_site", side_effect=[
            {"site_id": 75, "total": 1, "ok": 0, "unchanged": 0, "error": 1, "fatal": "502 Bad Gateway"},
            {"site_id": 75, "total": 1, "ok": 0, "unchanged": 0, "error": 1, "fatal": "80 条外部 WMS 库存超过 180 分钟未更新"},
        ]):
            for _ in range(2):
                self.db.execute("UPDATE inv_site_sync_config SET next_run_at=NULL WHERE site_id=75")
                inv_push.execute_site_sync(self.db, 75)
        cfg75 = inv_push.get_site_sync_config(self.db, 75)
        self.assertEqual("paused", cfg75["mode"])
        self.assertFalse(inv_push.is_wms_stale_protective_pause(cfg75))

        # Run auto-heal with <60m fresh WMS -> NONE of 2, 16, 34, 59, 75 may unfreeze!
        healed = inv_push_cron.heal_wms_stale_paused_sites(self.db)
        self.assertEqual([], healed)
        for sid in (2, 16, 34, 75):
            self.assertEqual("paused", inv_push.get_site_sync_config(self.db, sid)["mode"])
        self.assertEqual("off", inv_push.get_site_sync_config(self.db, 59)["mode"])


    def _seed_wms_pause(self, age):
        inv_push.update_site_sync_config(
            self.db, 75, {"mode": "paused", "allocation_strategy": "status_only",
                          "paused_reason": inv_push.PAUSE_TAG_WMS_STALE_LIVE + " 保护暂停"}, (1, "test")
        )
        self.db.execute(
            "UPDATE inv_site_sync_config SET last_error=?,consecutive_failures=3 WHERE site_id=75",
            ("1 条外部 WMS 库存超过 180 分钟未更新",),
        )
        self._set_wms_age_minutes(age)
        self.assertTrue(inv_push.is_wms_stale_protective_pause(inv_push.get_site_sync_config(self.db, 75)))

    def _heals(self, conn):
        return [tuple(row) for row in conn.execute(
            "SELECT site_id,action FROM inv_site_sync_audit WHERE operator_name=? ORDER BY id",
            ("system:wms_fresh_auto_heal",),
        )]

    @patch("inv_push.inv_allocator.candidate_warehouses", return_value=[{"warehouse_id": 11}])
    def test_invalid_source_time_blocks_readiness_and_recovery(self, _):
        self._seed_wms_pause(240)
        for value in ("not-a-time", ""):
            self.db.execute("UPDATE oms_external_stock SET source_updated_at=?", (value,))
            self.db.commit()
            self.assertFalse(inv_push.site_sync_readiness(self.db, 75, for_live=True)["ready"])
            self.assertFalse(inv_push_cron.is_site_wms_fresh_for_unfreeze(self.db, 75))
            self.assertEqual([], inv_push_cron.heal_wms_stale_paused_sites(self.db))
            self.assertEqual("paused", inv_push.get_site_sync_config(self.db, 75)["mode"])
            self.assertEqual([], self._heals(self.db))
        self.db.execute("UPDATE oms_external_stock SET source_updated_at=NULL,synced_at=NULL")
        self.db.commit()
        self.assertFalse(inv_push.site_sync_readiness(self.db, 75, for_live=True)["ready"])
        self.assertFalse(inv_push_cron.is_site_wms_fresh_for_unfreeze(self.db, 75))
        self.assertEqual([], inv_push_cron.heal_wms_stale_paused_sites(self.db))
        self.assertEqual([], self._heals(self.db))
        self._set_wms_age_minutes(60)
        self.assertEqual([], inv_push_cron.heal_wms_stale_paused_sites(self.db))
        self._set_wms_age_minutes(59)
        self.db.execute("UPDATE oms_external_stock SET source_updated_at=NULL")
        self.db.commit()
        self.assertEqual([75], inv_push_cron.heal_wms_stale_paused_sites(self.db))
        self.assertEqual([], inv_push_cron.heal_wms_stale_paused_sites(self.db))
        self.assertEqual([(75, "update_site_config"), (75, "auto_unfreeze_wms_fresh")], self._heals(self.db))

    def _check_change_after_selection(self, connect, action):
        readiness = inv_push.site_sync_readiness
        committed = []

        def change(conn, *args, **kwargs):
            ready = readiness(conn, *args, **kwargs)
            if not committed:
                self.assertTrue(ready["ready"])
                with closing(connect()) as other:
                    self.assertIsNot(other, conn)
                    if action in ("off", "paused", "manual"):
                        changes = {"mode": "paused" if action == "manual" else action}
                        if action == "manual":
                            changes["paused_reason"] = inv_push.PAUSE_TAG_MANUAL + " 独立操作"
                        inv_push.update_site_sync_config(other, 75, changes, (1, "manual"))
                    elif action == "stale":
                        other.execute("UPDATE oms_external_stock SET source_updated_at=datetime('now','-240 minutes')")
                    elif action == "disabled":
                        other.execute("UPDATE settings SET value='0' WHERE key='inv_auto_push_global_enabled'")
                    elif action == "unmapped":
                        other.execute("UPDATE inv_site_sku_map SET is_active=FALSE WHERE site_id=75")
                    else:
                        raise AssertionError(action)
                    other.commit()
                    committed.append(inv_push.get_site_sync_config(other, 75))
            return ready

        with closing(connect()) as conn, patch("inv_push.site_sync_readiness", side_effect=change):
            self.assertEqual([], inv_push_cron.heal_wms_stale_paused_sites(conn))
            self.assertEqual(1, len(committed))
            self.assertEqual(committed[0], inv_push.get_site_sync_config(conn, 75))
            self.assertEqual("off" if action == "off" else "paused", committed[0]["mode"])
            if action in ("manual", "paused"):
                self.assertTrue(committed[0]["paused_reason"].startswith(inv_push.PAUSE_TAG_MANUAL))
            self.assertEqual([], self._heals(conn))

    @patch("inv_push.inv_allocator.candidate_warehouses", return_value=[{"warehouse_id": 11}])
    def test_independent_changes_after_selection_take_priority(self, _):
        for action in ("manual", "paused", "off", "stale", "disabled", "unmapped"):
            with self.subTest(action=action), tempfile.TemporaryDirectory() as folder:
                self._seed_wms_pause(5 if action == "off" else 15)

                def connect():
                    conn = sqlite3.connect(Path(folder) / "wms.sqlite")
                    conn.row_factory = sqlite3.Row
                    return conn

                with closing(connect()) as conn:
                    self.db.backup(conn)
                self._check_change_after_selection(connect, action)

    @patch("inv_push.inv_allocator.candidate_warehouses", return_value=[{"warehouse_id": 11}])
    def test_failed_audit_rolls_back_recovery(self, _):
        self._seed_wms_pause(15)
        before = inv_push.get_site_sync_config(self.db, 75)
        audit = inv_push._audit_config

        def fail(conn, site_id, action, *args):
            audit(conn, site_id, action, *args)
            if action == "auto_unfreeze_wms_fresh":
                raise RuntimeError("模拟恢复审计写入失败")

        with patch("inv_push._audit_config", side_effect=fail), self.assertRaisesRegex(RuntimeError, "审计"):
            inv_push_cron.heal_wms_stale_paused_sites(self.db)
        self.assertEqual(before, inv_push.get_site_sync_config(self.db, 75))
        self.assertEqual([], self._heals(self.db))


_WMS_SITE = 9150001
_WMS_WH = 9150011
_WMS_SKU = 9150021
_WMS_REASON = inv_push.PAUSE_TAG_WMS_STALE_LIVE + " 保护暂停"
_WMS_ERROR = "1 条外部 WMS 库存超过 180 分钟未更新"
_WMS_OPERATOR = "system:wms_fresh_auto_heal"
_WMS_ACTIONS = ["update_site_config", "auto_unfreeze_wms_fresh"]


def _age(minutes):
    return (datetime.now(timezone.utc) - timedelta(minutes=minutes)).replace(microsecond=0)


def _stamp(minutes):
    return _age(minutes).strftime("%Y-%m-%d %H:%M:%S")


def _stock(c, sku, barcode, source, synced):
    c.execute(
        """INSERT INTO oms_external_stock
           (warehouse_id,sku_id,sku_barcode,available_quantity,source_updated_at,synced_at)
           VALUES (?,?,?,25,?,?)""",
        (_WMS_WH, sku, barcode, source, synced),
    )


def _map_sku(c, sku):
    c.execute(
        """INSERT INTO inv_site_sku_map
           (site_id,wc_product_id,wc_variation_id,sku_id,qty_per_item,is_active)
           VALUES (?,?,0,?,1,TRUE)""",
        (_WMS_SITE, sku, sku),
    )


def _reset_pause(c, source, synced, reason=_WMS_REASON, error=_WMS_ERROR):
    c.execute("DELETE FROM inv_site_sync_audit WHERE site_id=?", (_WMS_SITE,))
    c.execute("DELETE FROM inv_site_sync_config WHERE site_id=?", (_WMS_SITE,))
    c.execute(
        """INSERT INTO inv_site_sync_config
           (site_id,mode,allocation_strategy,paused_reason,last_error,consecutive_failures)
           VALUES (?,'paused','status_only',?,?,3)""", (_WMS_SITE, reason, error),
    )
    c.execute("DELETE FROM oms_external_stock WHERE warehouse_id=?", (_WMS_WH,))
    _stock(c, _WMS_SKU, "A", source, synced)
    c.commit()


def _persisted(c):
    cfg = inv_push.get_site_sync_config(c, _WMS_SITE)
    actions = [r[0] for r in c.execute(
        """SELECT action FROM inv_site_sync_audit
           WHERE site_id=? AND operator_name=? ORDER BY id""", (_WMS_SITE, _WMS_OPERATOR),
    )]
    c.commit()
    return (cfg["mode"], cfg["paused_reason"], cfg["consecutive_failures"], cfg["last_error"], actions)


def _short_timeout(c):
    if hasattr(c, "_raw"):
        c.execute("SET LOCAL lock_timeout='250ms'")
    else:
        c.execute("PRAGMA busy_timeout=0")


def _blocked(exc):
    return getattr(exc, "sqlstate", None) == "55P03" or (
        isinstance(exc, sqlite3.OperationalError) and exc.sqlite_errorcode == sqlite3.SQLITE_BUSY
    )


def _change(c, kind):
    if kind in ("paused", "off"):
        inv_push.update_site_sync_config(c, _WMS_SITE, {"mode": kind}, (None, "manual"))
    elif kind == "barcode":
        _stock(c, _WMS_SKU, "B", _stamp(245), _stamp(5))
    elif kind == "unrelated":
        _stock(c, _WMS_SKU + 1, "C", _stamp(245), _stamp(5))
    elif kind == "new_mapping":
        _map_sku(c, _WMS_SKU + 1)
    else:
        sql, args = {
            "disabled": ("UPDATE settings SET value='0' WHERE key='inv_auto_push_global_enabled'", ()),
            "archive": ("UPDATE sites SET api_status='archived' WHERE id=?", (_WMS_SITE,)),
            "unmapped": ("UPDATE inv_site_sku_map SET is_active=FALSE WHERE site_id=?", (_WMS_SITE,)),
            "aged": ("UPDATE oms_external_stock SET source_updated_at=? WHERE warehouse_id=?",
                     (_stamp(245), _WMS_WH)),
            "warehouse": ("UPDATE warehouses SET is_active=FALSE WHERE id=?", (_WMS_WH,)),
            "market": ("UPDATE inv_market_warehouses SET is_active=FALSE WHERE warehouse_id=?", (_WMS_WH,)),
            "authority": ("UPDATE oms_warehouse_integrations SET inventory_authority='manual_partner' "
                          "WHERE warehouse_id=?", (_WMS_WH,)),
            "fulfillment": ("UPDATE inv_warehouse_ext SET is_fulfillment=FALSE WHERE warehouse_id=?", (_WMS_WH,)),
            "mixed": ("UPDATE inv_site_sync_config SET last_error='混合失败' WHERE site_id=?", (_WMS_SITE,)),
        }[kind]
        assert c.execute(sql, args).rowcount == 1
    c.commit()


@contextmanager
def _wms_connections(backend, path):
    """三个连接分别用于恢复、竞争写入和回读，所有夹具仅在合成库内有效。"""
    if backend == "sqlite":
        template = InventoryWmsAutoHealTests()
        template.setUp()
        try:
            with closing(sqlite3.connect(path)) as dest:
                template.db.backup(dest)
                dest.executescript("""
                    ALTER TABLE sites ADD COLUMN api_status TEXT;
                    ALTER TABLE oms_external_stock ADD COLUMN sku_barcode TEXT;
                    CREATE TABLE inv_market_warehouses (
                        id INTEGER PRIMARY KEY,market_code TEXT,warehouse_id INTEGER,
                        priority INTEGER DEFAULT 1,is_active INTEGER);
                    CREATE TABLE inv_warehouse_ext (
                        warehouse_id INTEGER PRIMARY KEY,ownership_type TEXT,
                        partner_name TEXT,is_fulfillment INTEGER);
                """)
        finally:
            template.tearDown()

        def connect():
            db = sqlite3.connect(path, timeout=5)
            db.row_factory = sqlite3.Row
            return db
    else:
        if not (db_backend.is_postgres_backend() and os.getenv("WOO_DB_HOST") == "127.0.0.1"
                and os.getenv("WOO_DB_NAME_OVERRIDE") == "woo_return_loss_test_sync_lab"):
            pytest.skip("仅限独立回环 PostgreSQL 合成同步库")
        connect = db_backend.connect

    with closing(connect()) as a, closing(connect()) as b, closing(connect()) as reader:
        if backend == "pg17":
            assert a.execute("SELECT current_database()").fetchone()[0] == "woo_return_loss_test_sync_lab"
            assert a.execute("SHOW server_version_num").fetchone()[0].startswith("17")
            assert len({c.execute("SELECT pg_backend_pid()").fetchone()[0] for c in (a, b, reader)}) == 3
            for c in (a, b, reader):
                c.commit()
        assert not a.execute("SELECT 1 FROM inv_site_sync_config WHERE mode='paused'").fetchone()
        previous = a.execute("SELECT value FROM settings WHERE key='inv_auto_push_global_enabled'").fetchone()
        a.execute("""INSERT INTO settings(key,value) VALUES ('inv_auto_push_global_enabled','1')
                     ON CONFLICT(key) DO UPDATE SET value='1'""")
        a.execute("""INSERT INTO sites(id,url,country,api_status,consumer_key,consumer_secret)
                     VALUES (?,'https://inventory.invalid','XY','ok','synthetic','synthetic')""", (_WMS_SITE,))
        a.execute("""INSERT INTO warehouses(id,name,code,country,is_active)
                     VALUES (?,'测试仓','WMS-TEST','ZZ',TRUE)""", (_WMS_WH,))
        a.execute("""INSERT INTO inv_market_warehouses(market_code,warehouse_id,is_active)
                     VALUES ('XY',?,TRUE)""", (_WMS_WH,))
        a.execute("INSERT INTO inv_warehouse_ext(warehouse_id,is_fulfillment) VALUES (?,TRUE)", (_WMS_WH,))
        a.execute("""INSERT INTO oms_warehouse_integrations(warehouse_id,inventory_authority,config_json)
                     VALUES (?,'external_wms','{}')""", (_WMS_WH,))
        for sku in (_WMS_SKU, _WMS_SKU + 1):
            a.execute("INSERT INTO inv_skus(id,sku_code,name) VALUES (?,?,'测试商品')", (sku, f"TEST-{sku}"))
            a.execute("INSERT INTO oms_sku_warehouses(warehouse_id,sku_id,is_enabled) VALUES (?,?,TRUE)",
                      (_WMS_WH, sku))
        _map_sku(a, _WMS_SKU)
        _reset_pause(a, _stamp(5), _stamp(240))
        try:
            yield a, b, reader
        finally:
            for c in (a, b, reader):
                c.rollback()
            for table in ("inv_site_sync_audit", "inv_site_sync_config", "inv_site_sku_map"):
                a.execute(f"DELETE FROM {table} WHERE site_id=?", (_WMS_SITE,))
            for table in ("oms_external_stock", "oms_sku_warehouses", "inv_market_warehouses",
                          "inv_warehouse_ext", "oms_warehouse_integrations"):
                a.execute(f"DELETE FROM {table} WHERE warehouse_id=?", (_WMS_WH,))
            a.execute("DELETE FROM inv_skus WHERE id IN (?,?)", (_WMS_SKU, _WMS_SKU + 1))
            a.execute("DELETE FROM warehouses WHERE id=?", (_WMS_WH,))
            a.execute("DELETE FROM sites WHERE id=?", (_WMS_SITE,))
            if previous is None:
                a.execute("DELETE FROM settings WHERE key='inv_auto_push_global_enabled'")
            else:
                a.execute("UPDATE settings SET value=? WHERE key='inv_auto_push_global_enabled'", (previous[0],))
            a.commit()


@pytest.fixture(params=("sqlite", "pg17"))
def wms_lab(request, tmp_path, monkeypatch):
    monkeypatch.setenv("WOO_DB_POOL_MAX", "6")
    with _wms_connections(request.param, tmp_path / "wms.sqlite") as connections:
        yield connections


def _assert_state(reader, healed):
    if healed:
        assert _persisted(reader) == ("live", None, 0, None, _WMS_ACTIONS)
        records = reader.execute(
            """SELECT before_json,after_json FROM inv_site_sync_audit
               WHERE site_id=? AND operator_name=? ORDER BY id""", (_WMS_SITE, _WMS_OPERATOR),
        ).fetchall()
        for old, new in records:
            before, after = json.loads(old), json.loads(new)
            assert before["mode"] == "paused" and before["consecutive_failures"] == 3
            assert before["paused_reason"] == _WMS_REASON and before["last_error"] == _WMS_ERROR
            assert after["mode"] == "live" and after["consecutive_failures"] == 0
            assert after["paused_reason"] is None and after["last_error"] is None
        reader.commit()
    else:
        assert _persisted(reader) == ("paused", _WMS_REASON, 3, _WMS_ERROR, [])


@pytest.mark.parametrize("source,synced,ready,heal", [
    (5, 240, True, True), (59, 240, True, True), (60, 240, True, False),
    (180, 240, True, False), (181, 240, False, False),
    (None, None, False, False), ("", "", False, False), ("", 5, False, False),
    (None, 5, True, True), (None, "now", False, False), ("now", 240, False, False),
    ("not-a-time", 5, False, False), ("bad_tail", 240, False, False),
    ("invalid_date", 5, False, False), ("invalid_offset", 5, False, False),
    ("offset_245", 240, False, False), ("future", 5, False, False),
    ("Z", 240, True, True), ("positive", 240, True, True), ("negative", 240, True, True),
    ("compact", 240, True, True), (None, "negative", True, True),
])
def test_wms_fixed_time_and_real_utc_age(wms_lab, source, synced, ready, heal):
    a, _, reader = wms_lab
    now = _age(0)
    instant = now - timedelta(minutes=5)
    fixed = instant.strftime("%Y-%m-%dT%H:%M:%S")
    values = {
        "Z": fixed + "Z", "offset_245": fixed + "+04:00", "bad_tail": fixed + "INVALID",
        "invalid_date": "2026-02-29T00:00:00Z", "invalid_offset": fixed + "+00:61",
        "future": _stamp(-100),
        "positive": instant.astimezone(timezone(timedelta(hours=4))).isoformat(timespec="milliseconds"),
        "negative": instant.astimezone(timezone(timedelta(hours=-4))).isoformat(),
        "compact": instant.strftime("%Y-%m-%d %H:%M:%S+0000"),
    }

    def stamp(value):
        if isinstance(value, int):
            return (now - timedelta(minutes=value)).strftime("%Y-%m-%d %H:%M:%S")
        return values.get(value, value)

    _reset_pause(a, stamp(source), stamp(synced))
    # 固定比较基准，避免 180 分钟整的判断受跨秒调度影响。
    with patch.object(inv_push, "datetime", wraps=datetime) as clock:
        clock.now.return_value = now
        assert inv_push.site_sync_readiness(a, _WMS_SITE, for_live=True)["ready"] is ready
        assert inv_push_cron.is_site_wms_fresh_for_unfreeze(a, _WMS_SITE) is heal
        assert inv_push_cron.heal_wms_stale_paused_sites(a) == ([_WMS_SITE] if heal else [])
        assert inv_push_cron.heal_wms_stale_paused_sites(a) == []
    _assert_state(reader, heal)


@pytest.mark.parametrize("second,age,ready,heal", [
    (True, None, False, False), (True, 245, False, False), (True, 5, True, True),
    (False, 60, True, False), (False, 245, False, False), (False, 5, True, True),
])
def test_all_skus_and_barcodes_must_be_fresh(wms_lab, second, age, ready, heal):
    a, _, reader = wms_lab
    sku = _WMS_SKU + int(second)
    if second:
        _map_sku(a, sku)
    if age is not None:
        _stock(a, sku, "B", _stamp(age), _stamp(5))
    a.commit()
    assert inv_push.site_sync_readiness(a, _WMS_SITE, for_live=True)["ready"] is ready
    assert inv_push_cron.is_site_wms_fresh_for_unfreeze(a, _WMS_SITE) is heal
    assert inv_push_cron.heal_wms_stale_paused_sites(a) == ([_WMS_SITE] if heal else [])
    _assert_state(reader, heal)


@pytest.mark.parametrize("kind", [
    "paused", "off", "disabled", "archive", "unmapped", "aged", "warehouse", "market",
    "authority", "fulfillment", "barcode", "new_mapping", "mixed",
])
def test_committed_change_before_locks_prevents_healing(wms_lab, kind):
    a, b, reader = wms_lab
    original = inv_push_cron._lock_heal_inputs
    observed = []

    def change_first(*args):
        assert not observed
        _change(b, kind)
        observed.append(_persisted(reader))
        return original(*args)

    with patch.object(inv_push_cron, "_lock_heal_inputs", side_effect=change_first):
        assert inv_push_cron.heal_wms_stale_paused_sites(a) == []
    assert observed == [_persisted(reader)]
    mode, reason, failures, error, actions = observed[0]
    assert not actions
    if kind == "off":
        assert (mode, reason, failures, error) == ("off", None, 0, None)
    elif kind == "paused":
        assert mode == "paused" and reason.startswith(inv_push.PAUSE_TAG_MANUAL)
        assert (failures, error) == (3, _WMS_ERROR)
    elif kind == "mixed":
        assert (mode, reason, failures, error) == ("paused", _WMS_REASON, 3, "混合失败")
    else:
        _assert_state(reader, False)


@pytest.mark.parametrize("kind", [
    "paused", "off", "disabled", "archive", "unmapped", "aged", "warehouse", "market",
    "authority", "fulfillment", "barcode", "new_mapping", "unrelated",
])
def test_write_gap_with_independent_competitor(wms_lab, kind):
    a, b, reader = wms_lab
    original = inv_push.update_site_sync_config
    outcome = []

    def compete(conn, *args, **kwargs):
        if conn is a:
            # 最终复核已结束，尚未调用真正的配置写入。只把数据库明确返回的锁冲突算作阻塞。
            _short_timeout(b)
            try:
                _change(b, kind)
            except Exception as exc:
                if not _blocked(exc):
                    raise
                b.rollback()
                outcome.append("blocked")
            else:
                outcome.append("committed")
            _assert_state(reader, False)
        return original(conn, *args, **kwargs)

    with patch.object(inv_push, "update_site_sync_config", side_effect=compete):
        result = inv_push_cron.heal_wms_stale_paused_sites(a)

    if hasattr(a, "_raw") and kind in ("barcode", "new_mapping", "unrelated"):
        assert outcome == ["committed"]
        if kind == "new_mapping":
            assert reader.execute("SELECT COUNT(*) FROM inv_site_sku_map WHERE site_id=?",
                                  (_WMS_SITE,)).fetchone()[0] == 2
        else:
            assert reader.execute("SELECT COUNT(*) FROM oms_external_stock WHERE warehouse_id=?",
                                  (_WMS_WH,)).fetchone()[0] == 2
        healed = kind == "unrelated"
    else:
        assert outcome == ["blocked"]
        healed = True
    assert result == ([_WMS_SITE] if healed else [])
    _assert_state(reader, healed)
    if outcome == ["blocked"]:
        # A 提交后原写入可立即成功，不能遗留锁或误报阻塞。
        _change(b, kind)
        if kind in ("barcode", "aged", "new_mapping", "authority", "warehouse", "market", "fulfillment"):
            assert not inv_push_cron.is_site_wms_fresh_for_unfreeze(reader, _WMS_SITE)


def test_lock_timeout_preserves_pause_and_can_retry(wms_lab):
    a, b, reader = wms_lab
    b.execute("UPDATE warehouses SET is_active=FALSE WHERE id=?", (_WMS_WH,))
    _short_timeout(a)
    with pytest.raises(Exception) as caught:
        inv_push_cron.heal_wms_stale_paused_sites(a)
    assert _blocked(caught.value)
    assert not a.in_transaction
    _assert_state(reader, False)
    b.rollback()
    assert inv_push_cron.heal_wms_stale_paused_sites(a) == [_WMS_SITE]
    _assert_state(reader, True)


@pytest.mark.parametrize("failure", _WMS_ACTIONS)
def test_both_audits_roll_back_with_config(wms_lab, failure):
    a, _, reader = wms_lab
    original = inv_push._audit_config

    def fail(conn, site_id, action, *args):
        original(conn, site_id, action, *args)
        if action == failure:
            raise RuntimeError("合成审计失败")

    with patch.object(inv_push, "_audit_config", side_effect=fail), pytest.raises(RuntimeError, match="合成审计失败"):
        inv_push_cron.heal_wms_stale_paused_sites(a)
    assert not a.in_transaction
    _assert_state(reader, False)


def test_two_simultaneous_healers_commit_only_once(wms_lab, tmp_path):
    a, _, reader = wms_lab
    barrier = Barrier(2, timeout=15)
    original = inv_push_cron._lock_heal_inputs
    first = set()

    def rendezvous(conn, candidates):
        if conn not in first:
            first.add(conn)
            barrier.wait()
        return original(conn, candidates)

    def heal():
        if hasattr(a, "_raw"):
            conn = db_backend.connect()
        else:
            conn = sqlite3.connect(tmp_path / "wms.sqlite", timeout=10)
            conn.row_factory = sqlite3.Row
        with closing(conn):
            return inv_push_cron.heal_wms_stale_paused_sites(conn)

    with patch.object(inv_push_cron, "_lock_heal_inputs", side_effect=rendezvous), ThreadPoolExecutor(2) as pool:
        futures = [pool.submit(heal) for _ in range(2)]
        assert sorted(future.result(timeout=30) for future in futures) == [[], [_WMS_SITE]]
    assert len(first) == 2
    _assert_state(reader, True)


if __name__ == "__main__":
    unittest.main()
