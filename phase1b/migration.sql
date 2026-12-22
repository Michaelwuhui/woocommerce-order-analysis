-- 仅由迁移管理员执行。沿用一期已验真的回执，不给采集账号增加授权。
\set ON_ERROR_STOP on
BEGIN;
SET LOCAL search_path=pg_catalog,pg_temp;
SET LOCAL lock_timeout='2s';
SET LOCAL statement_timeout='20s';
SELECT pg_advisory_xact_lock(9072,601), pg_advisory_xact_lock(9072,602), pg_advisory_xact_lock(9072,603);
DO $$
DECLARE r text;
BEGIN
 IF current_setting('server_version_num')::int / 10000 <> 17
    OR current_user IN ('woo_analysis_app','woo_cz02_sync','phase1a_ingest','phase1a_reader')
    OR NOT EXISTS (SELECT FROM phase1a.settings s JOIN public.warehouses w ON w.id=s.warehouse_id
                    WHERE s.tenant='907-2' AND w.id=11 AND w.code='CZ02' AND w.is_active)
 THEN RAISE EXCEPTION '请检查数据库版本、迁移身份及一期仓库配置'; END IF;
 FOREACH r IN ARRAY ARRAY['woo_analysis_app','woo_cz02_sync','phase1a_ingest','phase1a_reader'] LOOP
   IF NOT EXISTS(SELECT FROM pg_roles WHERE rolname=r AND NOT rolsuper AND NOT rolbypassrls AND NOT rolcreaterole)
      OR NOT has_schema_privilege(r,'public','USAGE') OR has_schema_privilege(r,'public','CREATE')
      OR pg_has_role(r,'woo_analysis_owner','MEMBER')
   THEN RAISE EXCEPTION '请检查角色及公共模式最小权限 %',r; END IF;
   IF r<>'woo_analysis_app' AND (has_table_privilege(r,'public.sites','SELECT')
      OR has_column_privilege(r,'public.sites','consumer_key','SELECT')
      OR has_column_privilege(r,'public.sites','consumer_secret','SELECT')
      OR pg_has_role(r,'woo_analysis_app','MEMBER'))
   THEN RAISE EXCEPTION '受限账号有越权读取风险 %',r; END IF;
 END LOOP;
 IF NOT pg_has_role('woo_cz02_sync','phase1a_ingest','USAGE')
    OR NOT has_column_privilege('woo_analysis_app','public.sites','consumer_secret','SELECT')
    OR NOT has_column_privilege('woo_analysis_app','public.orders','status','UPDATE')
    OR (SELECT array_agg(p.site_id ORDER BY p.site_id) FROM phase1a.prefixes p
        JOIN public.sites s ON s.id=p.site_id AND s.url='https://'||p.domain AND s.country='PL')
       IS DISTINCT FROM ARRAY[2,4,13,14,15,16,17,18,20,24,25,27,34,39,44,50,51,53,71,72]::bigint[]
    OR (SELECT count(*) FROM phase1a.prefixes)<>20
    OR (SELECT array_agg(prefix ORDER BY site_id) FROM phase1a.prefixes)
       IS DISTINCT FROM ARRAY['strefa','vapeprim','vapepl','vapeskleps','vapedream','vapegopl','vapeszczy',
         'vapixo','vapestar','mocpuff','hivape','vapeklub','merrymipl','hifancypl','vapewpolsce','vapedym',
         'puffpl','wapowanie','chmurkapl','fumotpl']
 THEN RAISE EXCEPTION '一期角色、订单权限或波兰站签批清单不符'; END IF;
 IF to_regnamespace('phase1b_disabled') IS NOT NULL THEN
   IF to_regnamespace('phase1b') IS NOT NULL OR to_regclass('phase1b_disabled.site_flags') IS NULL
   THEN RAISE EXCEPTION '请核对停用模式归属'; END IF;
   ALTER SCHEMA phase1b_disabled RENAME TO phase1b;
 ELSIF to_regnamespace('phase1b') IS NULL THEN
   CREATE SCHEMA phase1b;
 ELSIF to_regclass('phase1b.site_flags') IS NULL THEN
   RAISE EXCEPTION '发现未管理的同名模式';
 END IF;
 IF NOT EXISTS(SELECT FROM pg_namespace WHERE nspname='phase1b' AND nspowner=current_user::regrole)
 THEN RAISE EXCEPTION '请使用原迁移所有者'; END IF;
END $$;
REVOKE ALL ON SCHEMA phase1b FROM PUBLIC,phase1a_reader,phase1a_ingest,woo_cz02_sync;
CREATE TABLE IF NOT EXISTS phase1b.site_flags(
 site_id bigint PRIMARY KEY REFERENCES public.sites(id),
 web_push_enabled boolean NOT NULL,
 auto_woo_backfill_enabled boolean NOT NULL,
 changed_at timestamptz NOT NULL DEFAULT now(), changed_by text NOT NULL DEFAULT session_user
);
INSERT INTO phase1b.site_flags(site_id,web_push_enabled,auto_woo_backfill_enabled)
 SELECT site_id,site_id IN (2,16,34,39,51,71,72),site_id IN (2,16,34,39,51,71,72)
 FROM phase1a.prefixes ON CONFLICT DO NOTHING;

CREATE TABLE IF NOT EXISTS phase1b.batches(
 id uuid PRIMARY KEY, operator_id bigint NOT NULL, payload_hash text NOT NULL,
 created_at timestamptz NOT NULL DEFAULT now()
);
CREATE TABLE IF NOT EXISTS phase1b.submissions(
 order_id text PRIMARY KEY REFERENCES public.orders(id), site_id bigint NOT NULL REFERENCES phase1b.site_flags,
 woo_id bigint NOT NULL, batch_id uuid REFERENCES phase1b.batches,
 invoice_code text UNIQUE NOT NULL, remote_code text UNIQUE,
 origin text NOT NULL CHECK(origin IN ('web','adopted_remote','imported_local')),
 status text NOT NULL CHECK(status IN ('queued','submitting','submitted','unknown_outcome','blocked','outbound')),
 remote_status text, tracking_number text UNIQUE CHECK(tracking_number ~ '^[0-9]{24}$'),
 order_hash text NOT NULL, demand jsonb NOT NULL DEFAULT '{}',
 original_locker text, replacement_locker text, warnings jsonb NOT NULL DEFAULT '[]',
 created_at timestamptz NOT NULL DEFAULT now(), submitting_at timestamptz,
 updated_at timestamptz NOT NULL DEFAULT now(), message text NOT NULL DEFAULT '',
 UNIQUE(site_id,woo_id), CHECK(origin='imported_local' OR batch_id IS NOT NULL)
);
CREATE INDEX IF NOT EXISTS submissions_batch ON phase1b.submissions(batch_id);
CREATE INDEX IF NOT EXISTS submissions_queue ON phase1b.submissions(created_at) WHERE status='queued';
-- 仅暴露已受理及结果待核的原始仓单号，补足下单较早而仍在途的包裹。
CREATE OR REPLACE VIEW phase1a.cz02_in_transit WITH (security_barrier=true) AS
 SELECT coalesce(s.remote_code,s.invoice_code) AS reference
 FROM phase1b.submissions s JOIN phase1a.prefixes p USING(site_id)
 JOIN public.orders o ON o.id=s.order_id AND o.woo_id=s.woo_id AND o.source='https://'||p.domain
 WHERE s.status IN ('submitted','unknown_outcome')
   AND coalesce(s.remote_code,s.invoice_code) IN (p.prefix||o.woo_id::text,p.prefix||o.number)
   AND NOT EXISTS(SELECT FROM phase1a.receipts r WHERE r.order_id=s.order_id);
REVOKE ALL ON phase1a.cz02_in_transit FROM PUBLIC,phase1a_reader,phase1a_ingest,woo_analysis_app;
GRANT SELECT ON phase1a.cz02_in_transit TO woo_cz02_sync;
CREATE TABLE IF NOT EXISTS phase1b.woo_backfill_jobs(
 order_id text PRIMARY KEY, site_id bigint NOT NULL REFERENCES phase1b.site_flags,
 woo_id bigint NOT NULL, tracking_number text NOT NULL CHECK(tracking_number ~ '^[0-9]{24}$'),
 shipped_at timestamptz NOT NULL,
 status text NOT NULL DEFAULT 'pending' CHECK(status IN
 ('pending','running','synced','already_synced','skipped_terminal_status','backfill_failed')),
 attempts integer NOT NULL DEFAULT 0, next_attempt_at timestamptz NOT NULL DEFAULT now(),
 updated_at timestamptz NOT NULL DEFAULT now(), message text NOT NULL DEFAULT '',
 method text, UNIQUE(site_id,woo_id)
);
CREATE INDEX IF NOT EXISTS backfill_queue ON phase1b.woo_backfill_jobs(next_attempt_at) WHERE status='pending';
ALTER TABLE phase1b.woo_backfill_jobs ADD COLUMN IF NOT EXISTS verify_only boolean NOT NULL DEFAULT false;
CREATE TABLE IF NOT EXISTS phase1b.audit(
 at_time timestamptz NOT NULL DEFAULT clock_timestamp(), operator_id bigint, order_id text,
 action text NOT NULL, details jsonb NOT NULL DEFAULT '{}'
);
-- 只投影必要的身份、冻结和出库证据，不向主应用开放一期写入口。
CREATE OR REPLACE VIEW phase1b.sites WITH (security_barrier=true) AS
 SELECT f.site_id,p.prefix,p.domain,s.url,f.web_push_enabled,f.auto_woo_backfill_enabled,
        cfg.enabled AND cfg.app_verified AND w.is_active AND w.code='CZ02' AND s.api_status='ok' AS ready
 FROM phase1b.site_flags f JOIN phase1a.prefixes p USING(site_id)
 JOIN public.sites s ON s.id=p.site_id AND s.country='PL' AND s.url='https://'||p.domain
 JOIN phase1a.settings cfg ON cfg.tenant='907-2' AND cfg.warehouse_id=11
 JOIN public.warehouses w ON w.id=cfg.warehouse_id;
CREATE OR REPLACE VIEW phase1b.receipts AS
 SELECT r.order_id,r.tracking,r.reference,r.woo_id,r.source,
        l.shipped_at::timestamp AT TIME ZONE 'UTC' AS shipped_at
 FROM phase1a.receipts r JOIN public.shipping_logs l ON l.id=r.log_id
 WHERE l.order_id=r.order_id AND l.tracking_number=r.tracking AND l.status='shipped'
   AND r.log_image=to_jsonb(l);
CREATE OR REPLACE VIEW phase1b.holds AS SELECT order_id FROM phase1a.holds;
-- 履约计划可能已分仓而订单主表尚未填仓。期初计划编号并非跨速达回执。
CREATE OR REPLACE VIEW phase1b.allocations AS
 SELECT f.order_id, min(f.warehouse_id) AS warehouse_id
 FROM public.oms_fulfillments f JOIN public.oms_order_fulfillment_state st
 ON st.order_id=f.order_id AND st.revision=f.revision
 WHERE f.status NOT IN ('superseded','cancelled') AND st.aggregate_status='allocated'
 GROUP BY f.order_id HAVING count(*)=1 AND min(f.warehouse_id)=11;

CREATE OR REPLACE FUNCTION phase1b.on_receipt() RETURNS trigger
LANGUAGE plpgsql SECURITY DEFINER SET search_path=pg_catalog,pg_temp AS $$
DECLARE cfg record;
BEGIN
 SELECT * INTO cfg FROM phase1b.sites WHERE url=NEW.source;
 IF NOT FOUND THEN RETURN NEW; END IF;
 BEGIN
   UPDATE phase1b.submissions SET status='outbound',remote_status='60',
     remote_code=NEW.reference,tracking_number=NEW.tracking,updated_at=now(),message='一期已核实出库'
   WHERE order_id=NEW.order_id AND site_id=cfg.site_id AND woo_id=NEW.woo_id;
 EXCEPTION WHEN unique_violation THEN
   -- 预分配号码冲突不得破坏一期真实回执。回填始终依据真实出库单号。
   UPDATE phase1b.submissions SET status='outbound',remote_status='60',
     updated_at=now(),message='预分配单号冲突，请人工核对真实回执' WHERE order_id=NEW.order_id;
   INSERT INTO phase1b.audit(order_id,action) VALUES(NEW.order_id,'预分配单号冲突，请核对一期回执');
 END;
 IF cfg.auto_woo_backfill_enabled THEN
   INSERT INTO phase1b.woo_backfill_jobs(order_id,site_id,woo_id,tracking_number,shipped_at)
   VALUES(NEW.order_id,cfg.site_id,NEW.woo_id,NEW.tracking,
          (NEW.log_image->>'shipped_at')::timestamp AT TIME ZONE 'UTC')
   ON CONFLICT(order_id) DO NOTHING;
 END IF;
 RETURN NEW;
END $$;
REVOKE ALL ON FUNCTION phase1b.on_receipt() FROM PUBLIC;
CREATE OR REPLACE TRIGGER phase1b_after_receipt AFTER INSERT ON phase1a.receipts
 FOR EACH ROW EXECUTE FUNCTION phase1b.on_receipt();
REVOKE ALL ON ALL TABLES IN SCHEMA phase1b FROM PUBLIC,phase1a_reader,phase1a_ingest,woo_cz02_sync,woo_analysis_app;
GRANT USAGE ON SCHEMA phase1b TO woo_analysis_app;
GRANT SELECT ON phase1b.sites,phase1b.holds,phase1b.receipts,phase1b.allocations TO woo_analysis_app;
GRANT SELECT,INSERT ON phase1b.batches TO woo_analysis_app;
GRANT SELECT,INSERT,UPDATE ON phase1b.submissions TO woo_analysis_app;
GRANT SELECT,UPDATE(status,attempts,next_attempt_at,updated_at,message,method,verify_only) ON phase1b.woo_backfill_jobs TO woo_analysis_app;
GRANT INSERT ON phase1b.audit TO woo_analysis_app;
DO $$
BEGIN
 IF EXISTS (SELECT FROM pg_roles WHERE rolname IN ('woo_cz02_sync','phase1a_reader','phase1a_ingest')
            AND has_schema_privilege(oid,'phase1b','USAGE'))
 THEN RAISE EXCEPTION '受限账号不应能访问推仓模式'; END IF;
END $$;
COMMIT;
