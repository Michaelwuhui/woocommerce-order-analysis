-- 先停执行器与网页写入。保留所有单号、开关、队列、去重记录和审计，原样恢复一期边界。
\set ON_ERROR_STOP on
BEGIN;
SET LOCAL lock_timeout='2s';
SET LOCAL search_path=pg_catalog,pg_temp;
-- 等待手动库存请求结束，再停用整套函数。保留一期库存和二期审计原值。
SELECT pg_advisory_xact_lock(9072,605);
SELECT pg_advisory_xact_lock(9072,601), pg_advisory_xact_lock(9072,602), pg_advisory_xact_lock(9072,603);
DO $$
BEGIN
 IF to_regnamespace('phase1b') IS NULL THEN RETURN; END IF;
 IF to_regclass('phase1b.site_flags') IS NULL OR to_regnamespace('phase1b_disabled') IS NOT NULL
    OR NOT EXISTS(SELECT FROM pg_namespace WHERE nspname='phase1b' AND nspowner=current_user::regrole)
 THEN RAISE EXCEPTION '模式归属不符，停止回滚'; END IF;
 DROP TRIGGER IF EXISTS phase1b_after_receipt ON phase1a.receipts;
 DROP VIEW IF EXISTS phase1a.cz02_in_transit;
 REVOKE EXECUTE ON ALL FUNCTIONS IN SCHEMA phase1b FROM woo_analysis_app;
 REVOKE ALL ON SCHEMA phase1b FROM woo_analysis_app;
 ALTER SCHEMA phase1b RENAME TO phase1b_disabled;
END $$;
COMMIT;
