"""Run due per-site Woo inventory sync jobs.

Safe defaults:
  * the global switch must be enabled;
  * each site must be observe or live;
  * observe never writes WooCommerce;
  * --site is a dry-run unless --live is also supplied;
  * sites protectively paused solely due to upstream WMS >180m staleness
    auto-unfreeze back to live once upstream WMS stock recovers <60m fresh.

Suggested cron (the application-level site lock prevents overlap):
  */5 * * * * cd /www/wwwroot/woo-analysis && flock -n /tmp/woo-inv-push.lock \
    venv/bin/python inv_push_cron.py >> inv_push_cron.log 2>&1
"""

import argparse
import sys

from inv_common import get_conn
import inv_push

DEFAULT_AUTO_HEAL_FRESH_MINUTES = 60


def is_site_wms_fresh_for_unfreeze(
    conn, site_id, fresh_minutes=DEFAULT_AUTO_HEAL_FRESH_MINUTES, *, lock_stock=False
):
    """Return True iff all scoped external WMS stock rows for site_id are strictly < fresh_minutes old."""
    fresh_window = max(1, int(fresh_minutes))
    if inv_push.is_site_archived(conn, site_id):
        return False
    site = conn.execute("SELECT * FROM sites WHERE id=?", (site_id,)).fetchone()
    if not site:
        return False
    market = (site["country"] or "").upper()
    warehouses = inv_push._serving_warehouses(conn, market)
    maps = inv_push._scoped_active_mappings(conn, site_id, warehouses)
    if not warehouses or not maps:
        return False
    external_ids = [
        row["warehouse_id"] for row in warehouses if row["authority"] == "external_wms"
    ]
    external_columns = inv_push._table_columns(conn, "oms_external_stock")
    scoped_sku_ids = sorted({int(row["sku_id"]) for row in maps})
    if not (
        external_ids
        and scoped_sku_ids
        and {"source_updated_at", "synced_at"}.issubset(external_columns)
    ):
        return False

    present, stale = inv_push._wms_freshness(
        conn, external_ids, scoped_sku_ids, fresh_window, strict=True, lock_stock=lock_stock
    )
    return present == len(scoped_sku_ids) and stale == 0


def _heal_candidates(conn, fresh_minutes, selected=None):
    if not inv_push.global_sync_enabled(conn):
        return {}
    window = max(
        1,
        int(
            fresh_minutes
            if fresh_minutes is not None
            else inv_push._setting_int(
                conn,
                "inv_auto_push_auto_heal_fresh_minutes",
                DEFAULT_AUTO_HEAL_FRESH_MINUTES,
            )
        ),
    )
    paused_rows = inv_push.filter_active_sites(
        conn,
        conn.execute(
            "SELECT site_id FROM inv_site_sync_config WHERE mode='paused' ORDER BY site_id"
        ).fetchall(),
    )
    candidates = {}
    for row in paused_rows:
        sid = int(row["site_id"])
        if selected is not None and sid not in selected:
            continue
        cfg = inv_push.get_site_sync_config(conn, sid)
        if not inv_push.is_wms_stale_protective_pause(cfg):
            continue
        if not is_site_wms_fresh_for_unfreeze(
            conn, sid, fresh_minutes=window, lock_stock=selected is not None
        ):
            continue
        readiness = inv_push.site_sync_readiness(conn, sid, for_live=True)
        non_shared_errors = [
            err for err in readiness["errors"] if "共享同一库存池" not in str(err)
        ]
        if non_shared_errors:
            continue
        candidates[sid] = (cfg, readiness)

    # Ensure quota-sharing sites only unfreeze if all non-live shared peers are also unfreezing together
    changed = True
    while changed:
        changed = False
        for sid in list(candidates.keys()):
            cfg, readiness = candidates[sid]
            if cfg.get("allocation_strategy") == "quota":
                missing_peers = [
                    peer_id
                    for peer_id in (readiness.get("shared_not_live_site_ids") or [])
                    if int(peer_id) not in candidates
                ]
                if missing_peers:
                    del candidates[sid]
                    changed = True

    return candidates


def _lock_heal_inputs(conn, candidates):
    """SQLite 串行写入。PG 按固定顺序锁定现有行，并记录本批依赖集合的大小。"""
    if not hasattr(conn, "_raw"):
        if conn.in_transaction:
            conn.execute("UPDATE inv_site_sync_config SET mode=mode WHERE 0")
        else:
            conn.execute("BEGIN IMMEDIATE")
        return None

    # 只有逐语句获取新快照，写入后的复核才能看见竞争事务刚提交的新增记录。
    if conn.execute("SHOW transaction_isolation").fetchone()[0] != "read committed":
        raise RuntimeError("库存自动恢复需要 PostgreSQL READ COMMITTED 隔离级别")
    ids = sorted(candidates)
    marks = ",".join("?" * len(ids))
    scope = f"""
        WITH target AS (SELECT id FROM sites WHERE id IN ({marks})),
        skus AS (SELECT m.sku_id,c.allocation_strategy
                 FROM inv_site_sku_map m JOIN inv_site_sync_config c ON c.site_id=m.site_id
                 WHERE m.site_id IN (SELECT id FROM target) AND m.is_active=1),
        shared AS (SELECT sku_id FROM skus WHERE allocation_strategy IN ('quota','mirror')),
        peers AS (SELECT id FROM target UNION
                  SELECT site_id FROM inv_site_sku_map WHERE sku_id IN (SELECT sku_id FROM shared) AND is_active=1),
        markets AS (SELECT upper(COALESCE(country,'')) AS code FROM sites WHERE id IN (SELECT id FROM peers)),
        depots AS (SELECT warehouse_id FROM inv_market_warehouses WHERE market_code IN (SELECT code FROM markets)
                   UNION SELECT id FROM warehouses WHERE country IN (SELECT code FROM markets))
    """
    # 包含候选市场的同国兜底仓、共享配额站点和 SKU 在其他仓的归属。
    # 配置行直接取写锁，避免两个恢复事务都先取共享锁后相互等待升级。
    mappings = "(site_id IN (SELECT id FROM target) OR sku_id IN (SELECT sku_id FROM shared)) AND is_active=1"
    by_site = "site_id IN (SELECT id FROM peers)"
    by_sku = "sku_id IN (SELECT sku_id FROM skus)"
    by_wh = "warehouse_id IN (SELECT warehouse_id FROM depots)"
    inputs = (
        ("settings", "key IN ('inv_auto_push_global_enabled','inv_auto_push_auto_heal_fresh_minutes',"
                     "'inv_auto_push_external_freshness_minutes')", "key"),
        ("sites", "id IN (SELECT id FROM peers)", "id"),
        ("inv_site_sync_config", by_site, "site_id"),
        ("inv_site_sku_map", mappings, "site_id,sku_id,wc_product_id"),
        ("inv_skus", "id IN (SELECT sku_id FROM skus)", "id"),
        ("inv_market_warehouses", "market_code IN (SELECT code FROM markets)", "market_code,warehouse_id"),
        ("warehouses", "id IN (SELECT warehouse_id FROM depots)", "id"),
        ("inv_warehouse_ext", by_wh, "warehouse_id"),
        ("oms_warehouse_integrations", by_wh, "warehouse_id"),
        ("oms_external_stock", f"{by_wh} AND {by_sku}", "warehouse_id,sku_id,sku_barcode"),
        ("oms_sku_warehouses", by_sku, "warehouse_id,sku_id"),
        ("inv_stock", f"{by_wh} AND {by_sku}", "warehouse_id,sku_id"),
    )
    counts = []
    for table, predicate, order in inputs:
        lock = "UPDATE" if table == "inv_site_sync_config" else "SHARE"
        counts.append(
            f"(SELECT count(*) FROM (SELECT 1 FROM {table} WHERE {predicate} "
            f"ORDER BY {order} FOR {lock}) locked) AS {table}"
        )
    return tuple(conn.execute(scope + " SELECT " + ", ".join(counts), ids).fetchone())


def heal_wms_stale_paused_sites(conn, fresh_minutes=None):
    """初筛不决定恢复资格。锁内重查总开关、人工设置、站点、共享配额和库存。"""
    if not inv_push._table_exists(conn, "inv_site_sync_config"):
        return []
    candidates = _heal_candidates(conn, fresh_minutes)
    if not candidates:
        return []

    operator = (None, "system:wms_fresh_auto_heal")
    try:
        locked = _lock_heal_inputs(conn, candidates)
        confirmed = _heal_candidates(conn, fresh_minutes, selected=candidates)
        for sid in sorted(confirmed):
            before, _ = confirmed[sid]
            after = inv_push.update_site_sync_config(
                conn, sid, {"mode": "live"}, operator=operator, commit=False
            )
            inv_push._audit_config(
                conn, sid, "auto_unfreeze_wms_fresh", before, after, operator
            )
        # 既有行的锁持有至事务结束，期间不能被删除、移出集合或改写。
        # 以配置及审计写入后的同一语句快照检查新增匹配行，变化时整批撤销。
        if confirmed and locked is not None and _lock_heal_inputs(conn, candidates) != locked:
            conn.rollback()
            return []
        conn.commit()
        return sorted(confirmed)
    except Exception:
        conn.rollback()
        raise


def _args(argv=None):
    parser = argparse.ArgumentParser(description="Woo 库存按站点自动同步")
    parser.add_argument("--site", type=int, help="手动运行一个站点")
    parser.add_argument(
        "--live",
        action="store_true",
        help="与 --site 同用时允许真实写入；缺省只演练",
    )
    return parser.parse_args(argv)


def main(argv=None):
    args = _args(argv)
    if args.site:
        site_ids = [args.site]
        trigger = "manual_cli"
    else:
        conn = get_conn()
        try:
            unfrozen_ids = heal_wms_stale_paused_sites(conn)
            for sid in unfrozen_ids:
                print(f"站点 {sid}: 上游 WMS 库存已恢复 <60m 新鲜，自动解冻切回 live。")
            site_ids = inv_push.scheduler_site_ids(conn)
            trigger = "scheduler"
        finally:
            conn.close()

    if not site_ids:
        print("没有到期且已启用的站点，跳过。")
        return 0

    failed = 0
    for site_id in site_ids:
        force_dry = (not args.live) if args.site else None
        site_conn = get_conn()
        try:
            result = inv_push.execute_site_sync(
                site_conn,
                site_id,
                trigger_type=trigger,
                force_dry_run=force_dry,
                operator=(None, "system:auto_inventory_push"),
            )
        except Exception as exc:
            failed += 1
            print(f"站点 {site_id}: 未处理异常: {exc}")
            continue
        finally:
            try:
                site_conn.close()
            except Exception:
                pass
        if result.get("status") == "skipped":
            print(f"站点 {site_id}: 跳过 - {result.get('reason', '')}")
            continue
        failed += 1 if result.get("status") in ("error", "partial") else 0
        tag = "演练" if result.get("dry_run") else "正式"
        print(
            f"站点 {site_id} [{tag}] {result.get('status')}: "
            f"商品 {result.get('total', 0)}，写入 {result.get('ok', 0)}，"
            f"未变化 {result.get('unchanged', 0)}，失败 {result.get('error', 0)}"
            + (f"，致命: {result['fatal']}" if result.get("fatal") else "")
        )
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
