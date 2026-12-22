-- 用迁移管理员执行，范围为单一站点编号或 all，两个开关独立填写 on、off 或 keep。
\set ON_ERROR_STOP on
BEGIN;
SET LOCAL lock_timeout='60s';
SELECT pg_advisory_xact_lock(9072,602),pg_advisory_xact_lock(9072,603);
CREATE TEMP TABLE cz02_change(target text, push text, backfill text) ON COMMIT DROP;
INSERT INTO cz02_change VALUES(:'site',:'push',:'backfill');
DO $$
DECLARE c record; n integer;
BEGIN
 SELECT * INTO STRICT c FROM cz02_change;
 IF c.push NOT IN ('on','off','keep') OR c.backfill NOT IN ('on','off','keep')
    OR c.target IS NULL OR c.push IS NULL OR c.backfill IS NULL
 THEN RAISE EXCEPTION '请明确填写开关参数'; END IF;
 UPDATE phase1b.site_flags f
 SET web_push_enabled=CASE WHEN c.push='keep' THEN web_push_enabled ELSE c.push='on' END,
     auto_woo_backfill_enabled=CASE WHEN c.backfill='keep' THEN auto_woo_backfill_enabled ELSE c.backfill='on' END,
     changed_at=now(),changed_by=session_user
 WHERE (c.target='all' OR f.site_id::text=c.target)
 AND EXISTS(SELECT FROM phase1b.sites s WHERE s.site_id=f.site_id);
 GET DIAGNOSTICS n=ROW_COUNT;
 IF n=0 OR n<> (CASE WHEN c.target='all' THEN (SELECT count(*) FROM phase1b.sites) ELSE 1 END) THEN RAISE EXCEPTION '站点范围不符，开关未修改'; END IF;
 INSERT INTO phase1b.audit(action,details) VALUES ('调整站点开关',to_jsonb(c)||jsonb_build_object('operator',session_user));
END $$;
SELECT site_id,prefix,web_push_enabled,auto_woo_backfill_enabled FROM phase1b.sites ORDER BY site_id;
COMMIT;
