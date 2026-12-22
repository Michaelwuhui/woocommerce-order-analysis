-- 用迁移管理员(postgres)执行：将已开启自动回填站点上、一期已核实出库但本地仍处 processing 的历史单幂等送入回填核验队列。
-- 执行器必先 GET 独立站订单：源站已有同运单号则标 already_synced（绝不重写或重发邮件，仅推进本地订单状态），漏填则自动补回填。
\set ON_ERROR_STOP on
BEGIN;
SET LOCAL lock_timeout='10s';
SELECT pg_advisory_xact_lock(9072,602), pg_advisory_xact_lock(9072,603);
WITH added AS (
  INSERT INTO phase1b.woo_backfill_jobs(order_id, site_id, woo_id, tracking_number, shipped_at, message)
  SELECT r.order_id, c.site_id, r.woo_id, r.tracking, r.shipped_at, '扩面补录：先读源站幂等核验'
  FROM phase1b.receipts r
  JOIN phase1b.sites c ON c.url = r.source
  JOIN public.orders o ON o.id = r.order_id AND o.source = c.url AND o.woo_id = r.woo_id
  WHERE c.auto_woo_backfill_enabled
    AND o.status = 'processing'
    AND o.warehouse_id = 11
    AND NOT EXISTS (SELECT 1 FROM phase1b.holds h WHERE h.order_id = r.order_id)
    AND NOT EXISTS (SELECT 1 FROM phase1b.woo_backfill_jobs j WHERE j.order_id = r.order_id)
  ON CONFLICT (order_id) DO NOTHING
  RETURNING order_id, site_id, tracking_number
), logged AS (
  INSERT INTO phase1b.audit(operator_id, order_id, action, details)
  SELECT 1, order_id, '扩面补录历史已出库核验回填', jsonb_build_object('site_id', site_id, 'tracking', tracking_number)
  FROM added
)
SELECT site_id, count(*) AS seeded_backfill_jobs FROM added GROUP BY site_id ORDER BY site_id;
COMMIT;
