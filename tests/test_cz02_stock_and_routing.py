# -*- coding: utf-8 -*-
"""单元测试：捷克 02 仓 (907-2 / CZ02) 实时库存同步、PL/HU/CZ 发货路由、切仓时间锚点与后台库存台账展示。"""
from __future__ import annotations

import json
from pathlib import Path
from types import SimpleNamespace
import unittest
from unittest.mock import patch

from flask import Flask
from flask_login import LoginManager, UserMixin

from fulfillment_service import plan_order
import inv_common
import inv_inventory
from inv_mapping_service import warehouse_skus
from inv_migrations import up_002, up_003, up_004, up_005, up_017
import inventory_replan
import sync_utils
import test_fulfillment as domain_tests


class _AdminUser(UserMixin):
    def __init__(self):
        self.id = 1
        self.username = "admin"
        self.role = "admin"
        self.can_manage_inventory = 1
        self.can_view_inventory = 1


class _UnclosableConn:
    """包装内存 SQLite 连接，使 Flask 视图调用 conn.close() 时不会销毁测试内存库。"""
    def __init__(self, raw):
        self._inner = raw

    def close(self):
        pass

    def __getattr__(self, name):
        return getattr(self._inner, name)


class Cz02StockAndRoutingTests(unittest.TestCase):
    def setUp(self):
        self.system = domain_tests.FulfillmentDomainTests()
        self.system.setUp()
        self.conn = self.system.db
        up_002(self.conn)
        up_003(self.conn)
        up_004(self.conn)
        up_005(self.conn)
        up_017(self.conn)
        self.conn.execute(
            """CREATE TABLE IF NOT EXISTS shipping_logs (
                 id INTEGER PRIMARY KEY AUTOINCREMENT,
                 order_id TEXT, woo_order_id INTEGER, source TEXT,
                 tracking_number TEXT, carrier_slug TEXT, shipped_at TEXT,
                 status TEXT, is_partial INTEGER DEFAULT 0
               )"""
        )
        self._configure_cz02_cutover()

    def tearDown(self):
        self.system.tearDown()

    def _configure_cz02_cutover(self):
        c = self.conn
        # 停用旧波兰仓(1)与金毅临时中转仓(10)，启用捷克 907-2 仓(11)
        c.execute("UPDATE warehouses SET is_active=0 WHERE id=1 OR code='PL-JYJG-TRANSIT'")
        c.execute(
            "INSERT OR REPLACE INTO warehouses (id, code, name, country, is_active) VALUES (11, 'CZ02', '捷克907-2仓', 'CZ', 1)"
        )
        c.execute("UPDATE oms_warehouse_integrations SET is_enabled=0 WHERE warehouse_id IN (1, 2) OR warehouse_id IN (SELECT id FROM warehouses WHERE code='PL-JYJG-TRANSIT')")
        c.execute(
            """INSERT OR REPLACE INTO oms_warehouse_integrations
               (warehouse_id, provider, external_code, channel_code, base_url, is_enabled, auto_submit, inventory_authority, config_json)
               VALUES (11, 'cz02_wms', 'CZ02', '欧洲备货-55ZTG', 'https://cod.wy-spd.com/apicall', 1, 0, 'external_wms', '{"routing_policy":"cz02_live_stock"}')"""
        )

        # PL / HU 市场启用指向 11 号捷克仓（CZ 本土按仓规不走捷克 02 仓）
        c.execute("UPDATE inv_market_warehouses SET is_active=0")
        for m in ("PL", "HU"):
            c.execute(
                "INSERT INTO inv_market_warehouses (market_code, warehouse_id, priority, is_active) VALUES (?, 11, 0, 1)",
                (m,),
            )

        for k, v in (
            ("oms_fulfillment_enabled", "1"),
            ("oms_jyjg_transit_routing_enabled", "0"),
            ("oms_managed_product_isolation_enabled", "0"),
            ("oms_auto_plan_enabled", "1"),
            ("oms_auto_plan_since", "2026-12-17"),
        ):
            c.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (k, v))

        # 准备原本绑在旧 10 号仓的 Fumot SKU (40K-BR, 9K-SW) 与新建档的 W50K-PS, U180K-BCSTPW
        for code, name, flavor in (
            ("40K-BR", "Fumot Leopard 40K Puffs - Blueberry Raspberry", "Blueberry Raspberry"),
            ("9K-SW", "Fumot RandM Tornado 9000 Puffs - Strawberry Watermelon", "Strawberry Watermelon"),
            ("W50K-PS", "WGA 50K Puffs - Prime Strawberry", "Prime Strawberry"),
            ("U180K-BCSTPW", "UMIN 180K Puffs - Blueberry Cherry & Strawberry...", "Blueberry Cherry"),
        ):
            c.execute(
                "INSERT OR IGNORE INTO inv_skus (sku_code, name, flavor, barcode, is_active) VALUES (?, ?, ?, ?, 1)",
                (code, name, flavor, code),
            )
            sid = c.execute("SELECT id FROM inv_skus WHERE sku_code=?", (code,)).fetchone()["id"]
            c.execute("UPDATE oms_sku_warehouses SET is_enabled=0 WHERE sku_id=? AND warehouse_id<>11", (sid,))
            c.execute(
                """INSERT INTO oms_sku_warehouses (sku_id, warehouse_id, is_primary, is_enabled, product_type)
                   VALUES (?, 11, 1, 1, 'P')
                   ON CONFLICT(sku_id, warehouse_id) DO UPDATE SET is_primary=1, is_enabled=1""",
                (sid,),
            )
        c.commit()

    def _sku_id(self, code: str) -> int:
        return int(self.conn.execute("SELECT id FROM inv_skus WHERE sku_code=?", (code,)).fetchone()["id"])

    def _insert_order(self, oid: str, source: str, date_created: str, items: list[dict], total=230.0, shipping_total=25.0, status="processing"):
        self.conn.execute(
            """INSERT INTO orders (id, number, status, source, line_items, billing, shipping, total, shipping_total, currency, payment_method, date_created)
               VALUES (?, ?, ?, ?, ?, '{}', '{}', ?, ?, 'PLN', 'cod', ?)""",
            (oid, oid.split("-")[-1], status, source, json.dumps(items), total, shipping_total, date_created),
        )
        self.conn.commit()

    def test_01_catalog_json_integrity(self):
        catalog_path = Path(__file__).resolve().parents[1] / "phase1a" / "cz02_catalog.json"
        catalog = json.loads(catalog_path.read_text("utf-8"))
        self.assertEqual(80, len(catalog))
        codes = {row["sku"] for row in catalog}
        for must_have in ("W50K-PS", "40K-BR", "40K-MB", "9K-SW", "U180K-BCSTPW"):
            self.assertIn(must_have, codes)

    def test_02_stocked_cz02_order_allocates_cleanly_and_restock_replans(self):
        for code, q, lk, av in (
            ("W50K-PS", 68, 7, 61),
            ("40K-BR", 42, 2, 40),
            ("9K-SW", 5, 5, 0),
        ):
            self.conn.execute(
                """INSERT INTO oms_external_stock
                   (warehouse_id, sku_barcode, sku_id, quantity, lock_quantity, available_quantity)
                   VALUES (11, ?, ?, ?, ?, ?)""",
                (code, self._sku_id(code), q, lk, av),
            )
        self.conn.commit()

        # 截图同款订单 #9516 (W50K-PS + 40K-BR) 正常分配至 11 号捷克仓，消除假缺货
        self._insert_order(
            "13-9516", "https://pl.test", "2026-12-19T11:09:52",
            [
                {"id": 3802, "product_id": 9234, "variation_id": 9250, "sku": "W50K-PS", "name": "WGA 50000 Puffs - Prime Strawberry", "quantity": 1, "total": "99.00", "total_tax": "0.00"},
                {"id": 3803, "product_id": 9200, "variation_id": 9203, "sku": "40K-BR", "name": "Fumot Leopard 40000 Puffs - Blueberry Raspberry", "quantity": 1, "total": "106.00", "total_tax": "0.00"},
            ],
            total=230.0, shipping_total=25.0,
        )
        res = plan_order(self.conn, "13-9516")
        self.assertEqual("allocated", res["aggregate_status"])
        self.assertEqual([], res["shortages"])
        self.assertEqual(11, res["assignments"][0]["warehouse_id"])
        submit_jobs = self.conn.execute("SELECT * FROM oms_integration_jobs WHERE job_type LIKE 'SUBMIT_%'").fetchall()
        self.assertEqual(0, len(submit_jobs))

        # 真实 0 库存订单 (9K-SW available=0) 标红 stock_shortage
        self._insert_order(
            "13-9515", "https://pl.test", "2026-12-19T10:56:16",
            [
                {"id": 3800, "product_id": 9218, "variation_id": 9221, "sku": "9K-SW", "name": "Fumot Tornado 9000 - Strawberry Watermelon", "quantity": 1, "total": "69.00", "total_tax": "0.00"},
            ],
            total=94.0, shipping_total=25.0,
        )
        res_short = plan_order(self.conn, "13-9515")
        self.assertEqual("stock_shortage", res_short["aggregate_status"])
        self.assertEqual("out_of_stock", res_short["shortages"][0]["reason"])

        # 捷克仓补货 9K-SW 可用变为 35 -> inventory_replan 自动识别并恢复为 allocated
        self.conn.execute("UPDATE oms_external_stock SET quantity=40, available_quantity=35 WHERE warehouse_id=11 AND sku_barcode='9K-SW'")
        self.conn.commit()
        eligible = inventory_replan.eligible_restock_orders(self.conn, 11)
        self.assertEqual(["13-9515"], [r["id"] for r in eligible])
        replan_res = inventory_replan.handle_restocked_order(
            self.conn, {"id": 99}, {"order_id": "13-9515", "warehouse_id": 11}
        )
        self.conn.commit()
        self.assertEqual("allocated", replan_res["aggregate_status"])

    def test_03_auto_plan_since_protects_pre_cutover_and_shipped_orders(self):
        self._insert_order("1-10001", "https://pl.test", "2026-12-10T12:00:00", [])
        self._insert_order("1-23990", "https://pl.test", "2026-12-19T12:00:00", [])
        self._insert_order("1-23991", "https://pl.test", "2026-12-19T12:05:00", [])
        self.conn.execute(
            "INSERT INTO shipping_logs (order_id, woo_order_id, source, tracking_number, carrier_slug, shipped_at, status, is_partial) VALUES ('1-23990', 23990, 'https://pl.test', '620999664732020434390692', 'inpost', '2026-12-19 13:00:00', 'shipped', 0)"
        )
        self.conn.commit()

        with patch("fulfillment_common.get_conn", return_value=_UnclosableConn(self.conn)):
            sync_utils._enqueue_fulfillment_plans(
                [
                    {"order_id": "1-10001", "source": "https://pl.test", "status": "processing", "date_created": "2026-12-10T12:00:00", "date_modified": "2026-12-19T12:00:00"},
                    {"order_id": "1-23990", "source": "https://pl.test", "status": "processing", "date_created": "2026-12-19T12:00:00", "date_modified": "2026-12-19T13:00:00"},
                    {"order_id": "1-23991", "source": "https://pl.test", "status": "processing", "date_created": "2026-12-19T12:05:00", "date_modified": "2026-12-19T12:05:00"},
                ],
                raise_on_error=True,
            )
        queued = [
            r["aggregate_id"]
            for r in self.conn.execute("SELECT aggregate_id FROM oms_integration_jobs WHERE job_type='PLAN_ORDER'").fetchall()
        ]
        self.assertEqual(["1-23991"], queued)

    def test_04_inventory_ui_exposes_external_wms_stock_and_blocks_manual_adjust(self):
        sid = self._sku_id("U180K-BCSTPW")
        self.conn.execute(
            "INSERT INTO oms_external_stock (warehouse_id, sku_barcode, sku_id, quantity, lock_quantity, available_quantity, synced_at) VALUES (11, 'U180K-BCSTPW', ?, 97, 3, 94, '2026-12-19 18:30:00')",
            (sid,),
        )
        self.conn.commit()
        mapped_rows = warehouse_skus(self.conn, 11)
        by_code = {r["sku_code"]: r for r in mapped_rows}
        self.assertEqual(97, by_code["U180K-BCSTPW"]["on_hand"])
        self.assertEqual(3, by_code["U180K-BCSTPW"]["reserved"])
        self.assertEqual(94, by_code["U180K-BCSTPW"]["available"])

        app = Flask(__name__)
        app.secret_key = "test-cz02"
        lm = LoginManager(app)
        admin = _AdminUser()
        lm.user_loader(lambda uid: admin)
        app.register_blueprint(inv_inventory.inv_inv_bp)

        with patch.object(inv_inventory, "get_conn", return_value=_UnclosableConn(self.conn)), \
             patch.object(inv_common, "get_conn", return_value=_UnclosableConn(self.conn)):
            client = app.test_client()
            with client.session_transaction() as sess:
                sess["_user_id"] = "1"
                sess["_fresh"] = True

            r_list = client.get("/api/inv/stock?warehouse_id=11&nonzero=1")
            self.assertEqual(200, r_list.status_code)
            rows = r_list.get_json()
            self.assertEqual(1, len(rows))
            self.assertEqual("U180K-BCSTPW", rows[0]["sku_code"])
            self.assertEqual(97, rows[0]["on_hand"])
            self.assertEqual(3, rows[0]["reserved"])
            self.assertEqual(94, rows[0]["available"])
            self.assertFalse(rows[0]["is_low_stock"])

            # 关闭“仅非零”时，可一并看到绑定在 11 号仓但当前 0 库存的其余 3 个 SKU（标红 is_out_of_stock=True）
            r_all = client.get("/api/inv/stock?warehouse_id=11&nonzero=0")
            self.assertEqual(200, r_all.status_code)
            rows_all = r_all.get_json()
            self.assertEqual(4, len(rows_all))
            zero_rows = [x for x in rows_all if x["sku_code"] != "U180K-BCSTPW"]
            self.assertTrue(all(x["is_out_of_stock"] and x["is_low_stock"] for x in zero_rows))

            r_lvl = client.get(f"/api/inv/stock-level?warehouse_id=11&sku_id={sid}")
            self.assertEqual(200, r_lvl.status_code)
            self.assertEqual(94, r_lvl.get_json()["available"])

            r_ov = client.get("/api/inv/overview")
            self.assertEqual(200, r_ov.status_code)
            self.assertGreaterEqual(r_ov.get_json()["available"], 94)

            r_adj = client.post("/api/inv/adjust", json={"warehouse_id": 11, "sku_id": sid, "qty_delta": 5, "reason": "test"})
            self.assertEqual(409, r_adj.status_code)


if __name__ == "__main__":
    unittest.main()
