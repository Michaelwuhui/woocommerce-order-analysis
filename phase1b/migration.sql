-- 仅由迁移管理员执行。沿用一期已验真的回执，不给采集账号增加授权。
\set ON_ERROR_STOP on
BEGIN;
SET LOCAL search_path=pg_catalog,pg_temp;
SET LOCAL lock_timeout='2s';
SET LOCAL statement_timeout='20s';
SELECT pg_advisory_xact_lock(9072,605);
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
    OR (SELECT count(*) FROM phase1a.prefixes)<18
    OR EXISTS (
         SELECT 1 FROM phase1a.prefixes p
         LEFT JOIN public.sites s ON s.id=p.site_id AND s.country='PL'
           AND coalesce(s.api_status,'')<>'archived' AND s.url='https://'||p.domain
         WHERE s.id IS NULL OR p.prefix !~ '^([a-z][a-z0-9]{0,39}|[0-9]+[a-z][a-z0-9]{0,35})$'
       )
    OR EXISTS (
         SELECT 1 FROM phase1a.prefixes a JOIN phase1a.prefixes b ON a.site_id<>b.site_id
         WHERE a.prefix=b.prefix OR a.prefix ~ ('^'||b.prefix||'[0-9]+$')
       )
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
DO $$
BEGIN
 IF NOT EXISTS (
   SELECT 1 FROM information_schema.columns
   WHERE table_schema='phase1b' AND table_name='site_flags' AND column_name='auto_push_enabled'
 ) THEN
   ALTER TABLE phase1b.site_flags ADD COLUMN auto_push_enabled boolean NOT NULL DEFAULT false;
   UPDATE phase1b.site_flags SET auto_push_enabled = (site_id IN (2,16,34,39,51,71,72));
 END IF;
END $$;

CREATE TABLE IF NOT EXISTS phase1b.customer_holds(
 hold_key text PRIMARY KEY,
 hold_until date NOT NULL,
 reason text NOT NULL DEFAULT '',
 released boolean NOT NULL DEFAULT false,
 created_at timestamptz NOT NULL DEFAULT now(),
 updated_at timestamptz NOT NULL DEFAULT now()
);
INSERT INTO phase1b.customer_holds(hold_key,hold_until,reason,released)
 VALUES('strefa23729','2099-12-31','历史旧仓保护单永久禁推捷克02仓',false)
 ON CONFLICT(hold_key) DO NOTHING;

CREATE TABLE IF NOT EXISTS phase1b.alert_dedup(
 dedup_key text PRIMARY KEY,
 state_hash text NOT NULL,
 sent_at timestamptz NOT NULL DEFAULT now()
);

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
        cfg.enabled AND cfg.app_verified AND w.is_active AND w.code='CZ02'
        AND coalesce(s.api_status,'')<>'archived'
        AND coalesce(s.consumer_key,'')<>'' AND coalesce(s.consumer_secret,'')<>'' AS ready,
        f.auto_push_enabled
 FROM phase1b.site_flags f JOIN phase1a.prefixes p USING(site_id)
 JOIN public.sites s ON s.id=p.site_id AND s.country='PL' AND s.url='https://'||p.domain
 JOIN phase1a.settings cfg ON cfg.tenant='907-2' AND cfg.warehouse_id=11
 JOIN public.warehouses w ON w.id=cfg.warehouse_id;
CREATE OR REPLACE VIEW phase1b.all_prefixes WITH (security_barrier=true) AS
 SELECT p.site_id,p.prefix,p.domain,
        coalesce(f.web_push_enabled,false) AS web_push_enabled,
        coalesce(f.auto_woo_backfill_enabled,false) AS auto_woo_backfill_enabled,
        coalesce(f.auto_push_enabled,false) AS auto_push_enabled
 FROM phase1a.prefixes p LEFT JOIN phase1b.site_flags f USING(site_id);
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

DROP FUNCTION IF EXISTS phase1b.configure_site(bigint,bigint,text,boolean,boolean);
CREATE OR REPLACE FUNCTION phase1b.configure_site(
 p_operator_id bigint, p_site_id bigint, p_prefix text, p_web_push boolean, p_auto_backfill boolean,
 p_auto_push boolean DEFAULT NULL
) RETURNS jsonb
LANGUAGE plpgsql SECURITY DEFINER SET search_path=pg_catalog,pg_temp AS $$
DECLARE
 v_site record;
 v_existing record;
 v_prev_flag record;
 v_conflict record;
 v_prefix text := lower(btrim(coalesce(p_prefix,'')));
 v_domain text;
 v_push boolean := coalesce(p_web_push,false);
 v_backfill boolean := coalesce(p_auto_backfill,false);
 v_auto_push boolean;
BEGIN
 PERFORM pg_advisory_xact_lock(9072,601), pg_advisory_xact_lock(9072,602), pg_advisory_xact_lock(9072,603);
 IF p_operator_id IS NULL OR p_operator_id IN (10,11,18)
    OR NOT EXISTS (SELECT 1 FROM public.users u WHERE u.id=p_operator_id AND u.role='admin')
 THEN RAISE EXCEPTION '无权配置捷克 02 仓站点映射'; END IF;

 SELECT id,url,country,api_status,consumer_key,consumer_secret INTO v_site
 FROM public.sites WHERE id=p_site_id FOR SHARE;
 IF NOT FOUND OR coalesce(v_site.api_status,'')='archived' THEN
   RAISE EXCEPTION '站点不存在或已移除归档';
 END IF;

 SELECT auto_push_enabled INTO v_prev_flag FROM phase1b.site_flags WHERE site_id=p_site_id;
 v_auto_push := coalesce(p_auto_push, v_prev_flag.auto_push_enabled, false);
 IF v_auto_push THEN
   v_push := true;
 END IF;

 SELECT site_id,prefix,domain INTO v_existing FROM phase1a.prefixes WHERE site_id=p_site_id;
 IF NOT FOUND AND v_prefix='' AND NOT v_push AND NOT v_backfill AND NOT v_auto_push THEN
   RETURN jsonb_build_object('configured',false);
 END IF;

 IF coalesce(v_site.country,'')<>'PL' THEN
   RAISE EXCEPTION '仅波兰 (PL) 站点支持绑定捷克 02 仓';
 END IF;
 IF coalesce(v_site.url,'') !~ '^https://[^/[:space:]]+$' THEN
   RAISE EXCEPTION '站点 URL 必须为标准 https:// 主域名（不含末尾斜杠或子路径）';
 END IF;
 IF (v_push OR v_backfill OR v_auto_push) AND (coalesce(btrim(v_site.consumer_key),'')='' OR coalesce(btrim(v_site.consumer_secret),'')='') THEN
   RAISE EXCEPTION '开启捷克 02 仓前请先填写站点的 Consumer Key 与 Consumer Secret';
 END IF;
 v_domain := regexp_replace(v_site.url,'^https://','');

 IF FOUND THEN
   IF v_prefix<>'' AND v_prefix<>v_existing.prefix THEN
     RAISE EXCEPTION '该站已绑定跨速达单号前缀 %，为防止历史及在途仓单断链禁止修改前缀；如需停用请关闭下方开关',v_existing.prefix;
   END IF;
   v_prefix := v_existing.prefix;
   IF v_existing.domain<>v_domain THEN
     UPDATE phase1a.prefixes SET domain=v_domain WHERE site_id=p_site_id;
   END IF;
 ELSE
   IF v_prefix !~ '^([a-z][a-z0-9]{1,35}|[0-9]+[a-z][a-z0-9]{0,31})$' THEN
     RAISE EXCEPTION '单号前缀格式无效：请填写 2~36 位小写字母或数字（不能为纯数字）';
   END IF;
   SELECT site_id,prefix,domain INTO v_conflict
   FROM phase1a.prefixes e
   WHERE e.prefix=v_prefix
      OR v_prefix ~ ('^'||e.prefix||'[0-9]+$')
      OR e.prefix ~ ('^'||v_prefix||'[0-9]+$')
   LIMIT 1;
   IF FOUND THEN
     RAISE EXCEPTION '单号前缀 % 与现有站点 %（前缀 %）冲突或存在数字后缀歧义，请改用纯字母结尾的不重名前缀（如 %pl）',
       v_prefix,v_conflict.domain,v_conflict.prefix,v_prefix;
   END IF;
   INSERT INTO phase1a.prefixes(prefix,site_id,domain) VALUES(v_prefix,p_site_id,v_domain);
 END IF;

 INSERT INTO phase1b.site_flags(site_id,web_push_enabled,auto_woo_backfill_enabled,auto_push_enabled,changed_at,changed_by)
 VALUES(p_site_id,v_push,v_backfill,v_auto_push,now(),'uid:'||p_operator_id::text)
 ON CONFLICT(site_id) DO UPDATE SET
   web_push_enabled=excluded.web_push_enabled,
   auto_woo_backfill_enabled=excluded.auto_woo_backfill_enabled,
   auto_push_enabled=excluded.auto_push_enabled,
   changed_at=now(),
   changed_by=excluded.changed_by;

 INSERT INTO phase1b.audit(operator_id,action,details)
 VALUES(p_operator_id,'网页自助配置站点前缀与开关',jsonb_build_object(
   'site_id',p_site_id,'domain',v_domain,'prefix',v_prefix,
   'web_push_enabled',v_push,'auto_woo_backfill_enabled',v_backfill,'auto_push_enabled',v_auto_push));

 RETURN jsonb_build_object(
   'configured',true,'site_id',p_site_id,'domain',v_domain,'prefix',v_prefix,
   'web_push_enabled',v_push,'auto_woo_backfill_enabled',v_backfill,'auto_push_enabled',v_auto_push);
END $$;
REVOKE ALL ON FUNCTION phase1b.configure_site(bigint,bigint,text,boolean,boolean,boolean) FROM PUBLIC,phase1a_reader,phase1a_ingest,woo_cz02_sync;

-- 页面、请求入口及入账前共用同一份实时授权。内部库存查看和管理权限覆盖全部仓库。
CREATE OR REPLACE FUNCTION phase1b.can_sync_stock(p_operator_id bigint)
RETURNS boolean LANGUAGE sql STABLE SET search_path=pg_catalog,pg_temp AS $$
 SELECT EXISTS (
   SELECT FROM public.users u
   WHERE u.id=p_operator_id AND u.id>0 AND u.id NOT IN (10,11,18)
     AND u.role IN ('admin','user','viewer') AND btrim(u.username)<>''
     AND NOT EXISTS (SELECT FROM public.partner_users WHERE user_id=u.id)
     AND (
       u.username='admin' OR u.can_view_inventory OR u.can_manage_inventory
       OR ((u.role='admin' OR u.can_ship OR u.can_view_shipping) AND (
         EXISTS (SELECT FROM public.oms_warehouse_user_permissions
                 WHERE user_id=u.id AND warehouse_id=11 AND can_view)
         OR EXISTS (
           SELECT FROM public.sites s WHERE s.country='PL' AND coalesce(s.api_status,'')<>'archived'
             AND (u.username='michael' OR (u.role='admin' AND u.can_manage_users) OR (
               NOT EXISTS (SELECT FROM public.user_site_exclusions WHERE user_id=u.id AND site_id=s.id)
               AND ((btrim(u.name)<>'' AND btrim(s.manager)=btrim(u.name))
                 OR EXISTS (SELECT FROM public.user_country_permissions WHERE user_id=u.id AND country='PL')
                 OR EXISTS (SELECT FROM public.user_site_permissions WHERE user_id=u.id AND site_id=s.id))
             ))
         )
       ))
     )
 )
$$;

-- 一期按协调世界时写入秒级文本。即使所有商品均为零，也以全量快照的最新时间计算冷却。
CREATE OR REPLACE FUNCTION phase1b.stock_status()
RETURNS jsonb LANGUAGE sql SECURITY DEFINER SET search_path=pg_catalog,pg_temp AS $$
 WITH stock AS (
   SELECT count(*) AS total_skus, count(*) FILTER (WHERE available_quantity>0) AS in_stock_skus,
          coalesce(sum(available_quantity),0) AS available_units, max(nullif(synced_at,'')::timestamp) AS synced
   FROM public.oms_external_stock WHERE warehouse_id=11
 ), timing AS (
   SELECT *, CASE WHEN synced IS NOT NULL THEN
     greatest(0,floor(extract(epoch FROM (clock_timestamp() - (synced AT TIME ZONE 'UTC'))))::bigint)
   END AS age FROM stock
 )
 SELECT jsonb_build_object(
   'warehouse_id',11,'total_skus',total_skus,'in_stock_skus',in_stock_skus,'available_units',available_units,
   'last_synced_at',to_char(synced,'YYYY-MM-DD"T"HH24:MI:SS"Z"'),
   'seconds_since_sync',age,'cooldown_remaining',greatest(0,60-age)
 ) FROM timing
$$;

CREATE OR REPLACE FUNCTION phase1b.manual_refresh_stock(
 p_operator_id bigint, p_items jsonb, p_cooldown_seconds integer DEFAULT 60
) RETURNS jsonb LANGUAGE plpgsql SECURITY DEFINER SET search_path=pg_catalog,pg_temp AS $$
DECLARE
 summary jsonb;
 remaining bigint;
 result jsonb;
BEGIN
 IF p_operator_id IS NULL OR p_operator_id IN (10,11,18) OR NOT phase1b.can_sync_stock(p_operator_id)
 THEN RAISE EXCEPTION '无权同步捷克仓库存' USING ERRCODE='42501'; END IF;
 PERFORM pg_advisory_xact_lock(9072,602);
 -- 拉取期间一期可能已写入更新的快照。调用方只能延长冷却，不能缩短或关闭它。
 summary := phase1b.stock_status();
 remaining := greatest(0,greatest(60,p_cooldown_seconds)-(summary->>'seconds_since_sync')::bigint);
 IF remaining>0 THEN
   RETURN summary || jsonb_build_object('throttled',true,'cooldown_remaining',remaining);
 END IF;
 PERFORM FROM phase1a.settings WHERE tenant='907-2' AND warehouse_id=11 FOR SHARE;
 IF NOT FOUND THEN RAISE EXCEPTION '捷克仓配置不符，已停止同步'; END IF;
 result := phase1a.refresh_stock(p_items);
 result := result || phase1b.stock_status() || jsonb_build_object('throttled',false);
 INSERT INTO phase1b.audit(operator_id,action,details)
 VALUES(p_operator_id,'手动同步捷克仓库存',result);
 RETURN result;
END $$;
REVOKE ALL ON FUNCTION phase1b.can_sync_stock(bigint),phase1b.stock_status(),
 phase1b.manual_refresh_stock(bigint,jsonb,integer) FROM PUBLIC,phase1a_reader,phase1a_ingest,woo_cz02_sync;

REVOKE ALL ON ALL TABLES IN SCHEMA phase1b FROM PUBLIC,phase1a_reader,phase1a_ingest,woo_cz02_sync,woo_analysis_app;
GRANT USAGE ON SCHEMA phase1b TO woo_analysis_app;
GRANT SELECT ON phase1b.sites,phase1b.all_prefixes,phase1b.holds,phase1b.receipts,phase1b.allocations TO woo_analysis_app;
GRANT EXECUTE ON FUNCTION phase1b.configure_site(bigint,bigint,text,boolean,boolean,boolean) TO woo_analysis_app;
GRANT EXECUTE ON FUNCTION phase1b.can_sync_stock(bigint),phase1b.stock_status(),
 phase1b.manual_refresh_stock(bigint,jsonb,integer) TO woo_analysis_app;
GRANT SELECT,INSERT ON phase1b.batches TO woo_analysis_app;
GRANT SELECT,INSERT,UPDATE ON phase1b.submissions TO woo_analysis_app;
GRANT SELECT,UPDATE(status,attempts,next_attempt_at,updated_at,message,method,verify_only) ON phase1b.woo_backfill_jobs TO woo_analysis_app;
GRANT SELECT,INSERT,UPDATE,DELETE ON phase1b.customer_holds,phase1b.alert_dedup TO woo_analysis_app;
GRANT INSERT ON phase1b.audit TO woo_analysis_app;
DO $$
BEGIN
 IF EXISTS (SELECT FROM pg_roles WHERE rolname IN ('woo_cz02_sync','phase1a_reader','phase1a_ingest')
            AND has_schema_privilege(oid,'phase1b','USAGE'))
 THEN RAISE EXCEPTION '受限账号不应能访问推仓模式'; END IF;
END $$;
COMMIT;
