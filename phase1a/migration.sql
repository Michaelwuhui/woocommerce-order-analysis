-- PostgreSQL 17, 334d37a + 2026-12-19 HK working files (production.json).
\set ON_ERROR_STOP on
BEGIN;
SET LOCAL lock_timeout='1500ms';
SET LOCAL statement_timeout='15s';
SET LOCAL search_path=public;
SELECT pg_advisory_xact_lock(9072,601);
DO $$
BEGIN
  IF NOT EXISTS (SELECT FROM pg_roles WHERE rolname='woo_analysis_app' AND NOT rolsuper AND NOT rolbypassrls)
     OR pg_has_role('woo_analysis_app','woo_analysis_owner','MEMBER') THEN
    RAISE EXCEPTION 'application role drift';
  END IF;
  IF to_regnamespace('phase1a') IS NULL THEN
    CREATE ROLE phase1a_ingest NOLOGIN NOINHERIT;
    CREATE ROLE phase1a_reader NOLOGIN NOINHERIT;
    CREATE SCHEMA phase1a;
    CREATE SCHEMA phase1a_history;
  ELSIF to_regclass('phase1a.settings') IS NULL THEN
    RAISE EXCEPTION 'unmanaged schema';
  END IF;
END $$;
REVOKE ALL ON SCHEMA phase1a, phase1a_history FROM PUBLIC;
GRANT phase1a_reader TO woo_analysis_app WITH INHERIT FALSE, SET TRUE;
GRANT USAGE ON SCHEMA phase1a_history TO phase1a_reader;
GRANT USAGE ON SCHEMA phase1a TO phase1a_ingest;
GRANT USAGE ON SCHEMA public TO phase1a_ingest, phase1a_reader;

CREATE TABLE IF NOT EXISTS phase1a.settings(
 tenant text PRIMARY KEY CHECK(tenant='907-2'), warehouse_id bigint UNIQUE NOT NULL REFERENCES public.warehouses(id),
 old_code text, old_name text, old_view text NOT NULL, installed_view text,
 enabled boolean NOT NULL DEFAULT false, app_verified boolean NOT NULL DEFAULT false,
 allow_status_name boolean NOT NULL DEFAULT true,
 source_zone text NOT NULL DEFAULT 'Asia/Shanghai',
 CHECK(NOT enabled OR app_verified)
);
DO $$
BEGIN
 IF EXISTS (SELECT FROM phase1a.settings WHERE source_zone IS NOT NULL AND source_zone<>'Asia/Shanghai')
 THEN RAISE EXCEPTION 'unexpected provider clock configuration'; END IF;
 IF NOT EXISTS (SELECT FROM pg_constraint WHERE conrelid='phase1a.settings'::regclass
                AND conname='confirmed_provider_clock') THEN
   ALTER TABLE phase1a.settings ADD CONSTRAINT confirmed_provider_clock CHECK(source_zone='Asia/Shanghai');
 END IF;
END $$;
ALTER TABLE phase1a.settings ALTER COLUMN source_zone SET DEFAULT 'Asia/Shanghai';
UPDATE phase1a.settings SET source_zone='Asia/Shanghai' WHERE source_zone IS NULL;
ALTER TABLE phase1a.settings ALTER COLUMN source_zone SET NOT NULL;
ALTER TABLE phase1a.settings ALTER COLUMN allow_status_name SET DEFAULT true;
DO $$
BEGIN
 IF EXISTS(SELECT FROM phase1a.settings WHERE enabled AND NOT allow_status_name) THEN
   RAISE EXCEPTION 'stop and disable before changing the status rule';
 END IF;
 UPDATE phase1a.settings SET allow_status_name=true WHERE tenant='907-2' AND NOT allow_status_name;
END $$;
CREATE TABLE IF NOT EXISTS phase1a.prefixes(
 prefix text PRIMARY KEY CHECK(prefix ~ '^[a-z0-9]{1,40}$' AND prefix ~ '[a-z]'),
 site_id bigint NOT NULL REFERENCES public.sites(id), domain text NOT NULL
);
CREATE TABLE IF NOT EXISTS phase1a.receipts(
 order_id text PRIMARY KEY REFERENCES public.orders(id),
 reference text UNIQUE NOT NULL, tracking text UNIQUE NOT NULL CHECK(tracking ~ '^[0-9]{24}$'),
 log_id bigint UNIQUE NOT NULL REFERENCES public.shipping_logs(id), old_warehouse bigint,
 log_image jsonb NOT NULL, woo_id bigint NOT NULL, source text NOT NULL, applied_at timestamptz DEFAULT now()
);
-- Explicit holds can only be entered by the migration owner after review.
CREATE TABLE IF NOT EXISTS phase1a.holds(order_id text PRIMARY KEY REFERENCES public.orders(id));
-- Only the migration owner can journal an exact repair. No grant to the timer.
CREATE TABLE IF NOT EXISTS phase1a.retired(
 order_id text PRIMARY KEY REFERENCES public.orders(id),
 review text NOT NULL, before_image jsonb NOT NULL, releases jsonb NOT NULL,
 operator_name text NOT NULL DEFAULT session_user, closed_at timestamptz NOT NULL DEFAULT now()
);
CREATE OR REPLACE FUNCTION phase1a.unresolved_oms(oid text)
RETURNS boolean LANGUAGE sql STABLE SECURITY DEFINER SET search_path=pg_catalog,pg_temp AS $$
 SELECT CASE
   WHEN NOT EXISTS (SELECT FROM public.oms_fulfillments WHERE order_id=oid) THEN false
   WHEN EXISTS (SELECT FROM phase1a.retired WHERE order_id=oid) THEN NOT EXISTS (
     SELECT FROM phase1a.retired a JOIN public.oms_order_fulfillment_state s USING(order_id)
     WHERE a.order_id=oid AND s.aggregate_status='cancelled' AND s.completion_sync_status='not_ready'
       AND s.revision=(a.before_image->>'revision')::bigint
       AND jsonb_array_length(a.before_image->'tasks')>0
       AND (SELECT count(*) FROM public.oms_fulfillments WHERE order_id=oid)
           = jsonb_array_length(a.before_image->'tasks')
       AND NOT EXISTS (
         SELECT FROM jsonb_array_elements(a.before_image->'tasks') x
         LEFT JOIN public.oms_fulfillments f ON f.id=x->>'id' AND f.order_id=oid
         WHERE f.id IS NULL OR f.warehouse_id<>(x->>'wh')::bigint OR f.revision<>s.revision
            OR f.status<>'cancelled' OR f.row_version<>(x->>'version')::bigint+1 OR f.cancelled_at IS NULL
            OR f.shipped_at IS NOT NULL OR coalesce(f.external_pick_code,'')<>''
            OR EXISTS(SELECT FROM public.oms_shipments sh WHERE sh.fulfillment_id=f.id)
            OR EXISTS(SELECT FROM public.oms_shipment_fulfillments sf WHERE sf.fulfillment_id=f.id)
            OR EXISTS(SELECT FROM public.oms_fulfillment_items i WHERE i.fulfillment_id=f.id
                      AND (i.fulfilled_qty<>0 OR i.cancelled_qty<>i.allocated_qty))
            OR EXISTS(SELECT FROM public.oms_fulfillment_financials fin WHERE fin.fulfillment_id=f.id
                      AND (fin.reconciliation_status<>'unbilled' OR fin.statement_month IS NOT NULL))
       )
   )
   ELSE EXISTS (
     SELECT FROM public.oms_fulfillments f
     LEFT JOIN phase1a.settings cfg ON cfg.tenant='907-2'
     WHERE f.order_id=oid
       AND (
         cfg.warehouse_id IS NULL
         OR f.warehouse_id <> cfg.warehouse_id
         OR (
           f.status NOT IN ('cancelled','superseded')
           AND (
             f.status NOT IN ('planned','ready_to_pick','ready_to_submit','stock_shortage','manual_hold','accepted','picking','packed','shipped')
             OR EXISTS(SELECT FROM public.oms_shipments sh WHERE sh.fulfillment_id=f.id)
             OR EXISTS(SELECT FROM public.oms_shipment_fulfillments sf WHERE sf.fulfillment_id=f.id)
             OR EXISTS(SELECT FROM public.oms_fulfillment_financials fin WHERE fin.fulfillment_id=f.id
                       AND (fin.reconciliation_status<>'unbilled' OR fin.statement_month IS NOT NULL))
           )
         )
       )
   )
 END
$$;
REVOKE ALL ON FUNCTION phase1a.unresolved_oms(text) FROM PUBLIC;
GRANT EXECUTE ON FUNCTION phase1a.unresolved_oms(text) TO phase1a_ingest;
DO $$
DECLARE
 w public.warehouses%ROWTYPE;
 v text := pg_get_viewdef('public.legacy_partner_visible_orders'::regclass,true);
 prev_code text; prev_name text;
BEGIN
 IF EXISTS(SELECT FROM phase1a.settings) THEN
   IF NOT EXISTS(SELECT FROM phase1a.settings s JOIN public.warehouses w1 ON w1.id=s.warehouse_id
     WHERE w1.code='CZ02' AND w1.country='CZ' AND w1.is_active AND s.installed_view=v) THEN
     RAISE EXCEPTION 'view or warehouse drift';
   END IF;
   RETURN;
 END IF;
 IF md5(v)<>'4e4adfa9bf5e2c09686840affa6e9386' THEN RAISE EXCEPTION 'legacy view changed'; END IF;
 SELECT * INTO w FROM public.warehouses WHERE code='CZ02' OR code='CZ' OR name LIKE '%907-2%' FOR UPDATE;
 IF (SELECT count(*) FROM public.warehouses WHERE code IN ('CZ02','CZ') OR name LIKE '%907-2%')>1 THEN
    RAISE EXCEPTION 'duplicate warehouse candidates';
 ELSIF w.id IS NULL THEN
    INSERT INTO public.warehouses(name,code,country,default_currency) VALUES ('捷克02仓','CZ02','CZ','PLN') RETURNING * INTO w;
 ELSE
    IF NOT (w.id=11 AND w.code='CZ' AND w.name='捷克907-2仓' AND w.country='CZ' AND w.default_currency='PLN'
       AND w.is_active IS TRUE) OR EXISTS (SELECT FROM public.oms_warehouse_user_permissions WHERE warehouse_id=w.id)
       OR EXISTS (SELECT FROM public.orders WHERE warehouse_id=w.id)
       OR EXISTS (SELECT FROM public.oms_fulfillments WHERE warehouse_id=w.id)
       OR EXISTS (SELECT FROM public.inv_stock WHERE warehouse_id=w.id)
       OR EXISTS (SELECT FROM public.oms_sku_warehouses WHERE warehouse_id=w.id) THEN
       RAISE EXCEPTION 'review warehouse identity and use';
    END IF;
    prev_code:=w.code; prev_name:=w.name;
    -- Cross-market cost routing uses warehouse id, country, name and market links.
    UPDATE public.warehouses SET code='CZ02' WHERE id=w.id;
 END IF;
 INSERT INTO phase1a.settings(tenant,warehouse_id,old_code,old_name,old_view)
    VALUES('907-2',w.id,prev_code,prev_name,v);
 EXECUTE format('CREATE OR REPLACE VIEW public.legacy_partner_visible_orders AS
    SELECT b.* FROM (%s) b WHERE b.warehouse_id IS DISTINCT FROM %L::bigint
    AND NOT EXISTS (SELECT FROM phase1a.receipts r WHERE r.order_id=b.id)
    AND NOT EXISTS (SELECT FROM phase1a.holds h WHERE h.order_id=b.id)
    AND NOT EXISTS (SELECT FROM public.oms_fulfillments f WHERE f.order_id=b.id AND f.warehouse_id=%L::bigint)',
    regexp_replace(v,';[[:space:]]*$',''), w.id, w.id);
 UPDATE phase1a.settings SET installed_view=pg_get_viewdef('public.legacy_partner_visible_orders'::regclass,true);
END $$;

-- Never expose the underlying business tables to the history role.
CREATE OR REPLACE VIEW phase1a_history.orders WITH (security_barrier=true) AS
SELECT o.* FROM public.legacy_partner_visible_orders o JOIN public.sites s ON s.url=o.source
JOIN public.users u ON u.id=nullif(current_setting('phase1a.uid',true),'')::bigint
WHERE u.id IN (10,11,18) AND
 CASE WHEN EXISTS(SELECT FROM public.user_country_permissions c WHERE c.user_id=u.id AND c.country=s.country)
 THEN NOT EXISTS(SELECT FROM public.user_site_exclusions e WHERE e.user_id=u.id AND e.site_id=s.id)
 ELSE EXISTS(SELECT FROM public.user_site_permissions p WHERE p.user_id=u.id AND p.site_id=s.id) END;
CREATE OR REPLACE VIEW phase1a_history.legacy_partner_visible_orders AS SELECT * FROM phase1a_history.orders;
CREATE OR REPLACE VIEW phase1a_history.sites WITH (security_barrier=true) AS
 SELECT (jsonb_populate_record(NULL::public.sites,to_jsonb(s)-'consumer_key'-'consumer_secret')).*
 FROM public.sites s;
CREATE OR REPLACE VIEW phase1a_history.warehouses AS SELECT * FROM public.warehouses WHERE code<>'CZ02';
CREATE OR REPLACE VIEW phase1a_history.inv_market_warehouses AS
 SELECT m.id,m.market_code,m.warehouse_id,m.priority,m.is_active
 FROM public.inv_market_warehouses m JOIN phase1a_history.warehouses w ON w.id=m.warehouse_id;
CREATE OR REPLACE VIEW phase1a_history.settings AS SELECT key,value FROM public.settings
 WHERE key IN ('big_order_qty_threshold','big_order_amount_threshold');
DO $$
DECLARE t text;
BEGIN
 FOREACH t IN ARRAY ARRAY['shipping_logs','order_notes','external_operations','order_note_sync_state','oms_order_fulfillment_state',
                            'oms_fulfillments','oms_order_items'] LOOP
   EXECUTE format('CREATE OR REPLACE VIEW phase1a_history.%I WITH (security_barrier=true) AS
    SELECT t.* FROM public.%I t JOIN phase1a_history.orders o ON o.id=t.order_id',t,t);
 END LOOP;
END $$;
CREATE OR REPLACE VIEW phase1a_history.oms_fulfillment_items AS SELECT t.* FROM public.oms_fulfillment_items t
 JOIN phase1a_history.oms_fulfillments f ON t.fulfillment_id=f.id;
CREATE OR REPLACE VIEW phase1a_history.oms_shipments AS SELECT t.* FROM public.oms_shipments t
 JOIN phase1a_history.oms_fulfillments f ON t.fulfillment_id=f.id;
CREATE OR REPLACE VIEW phase1a_history.oms_tracking_events AS SELECT t.* FROM public.oms_tracking_events t
 JOIN phase1a_history.oms_shipments s ON t.shipment_id=s.id;
CREATE OR REPLACE VIEW phase1a_history.oms_domain_events WITH (security_barrier=true) AS
 SELECT e.* FROM public.oms_domain_events e JOIN phase1a_history.orders o ON o.id=e.aggregate_id
 WHERE e.aggregate_type='order';
-- Archived #1 orders may substantiate a historical statement; do not expose archive rows.
CREATE OR REPLACE VIEW phase1a_history.statement_keys WITH (security_barrier=true) AS
 SELECT id FROM phase1a_history.orders
 UNION ALL
 SELECT a.id FROM public.orders_archive a JOIN public.sites s ON s.url=a.source
 JOIN public.users u ON u.id=nullif(current_setting('phase1a.uid',true),'')::bigint
 WHERE u.id IN (10,11) AND a.warehouse_id=1 AND a.date_created<'2026-12-01'
 AND NOT EXISTS (SELECT FROM public.orders x WHERE x.id=a.id)
 AND CASE WHEN EXISTS(SELECT FROM public.user_country_permissions c WHERE c.user_id=u.id AND c.country=s.country)
 THEN NOT EXISTS(SELECT FROM public.user_site_exclusions e WHERE e.user_id=u.id AND e.site_id=s.id)
 ELSE EXISTS(SELECT FROM public.user_site_permissions p WHERE p.user_id=u.id AND p.site_id=s.id) END;
CREATE OR REPLACE VIEW phase1a_history.reconciliation_statements WITH (security_barrier=true) AS
 SELECT st.* FROM public.reconciliation_statements st
 JOIN public.partner_users pu ON pu.partner_id=st.partner_id
 JOIN public.users u ON u.id=pu.user_id AND u.id=nullif(current_setting('phase1a.uid',true),'')::bigint
 WHERE st.partner_id=1 AND u.id IN (10,11) AND u.can_view_reconciliation
 AND (st.period_year,st.period_month)<(2026,12)
 AND NOT EXISTS(SELECT FROM public.reconciliation_statement_orders so
 LEFT JOIN public.legacy_partner_visible_orders o ON o.id=so.order_id
 LEFT JOIN public.orders_archive a ON a.id=so.order_id AND a.warehouse_id=1 AND a.date_created<'2026-12-01'
    AND NOT EXISTS(SELECT FROM public.orders x WHERE x.id=so.order_id)
 WHERE so.statement_id=st.id AND o.id IS NULL AND a.id IS NULL);
CREATE OR REPLACE VIEW phase1a_history.reconciliation_statement_orders AS
 SELECT t.* FROM public.reconciliation_statement_orders t JOIN phase1a_history.reconciliation_statements s ON s.id=t.statement_id
 JOIN phase1a_history.statement_keys o ON o.id=t.order_id;
CREATE OR REPLACE VIEW phase1a_history.reconciliation_statement_versions AS
 SELECT t.* FROM public.reconciliation_statement_versions t JOIN phase1a_history.reconciliation_statements s ON s.id=t.statement_id
 WHERE NOT EXISTS(SELECT FROM public.reconciliation_statement_orders so
 LEFT JOIN phase1a_history.statement_keys k ON k.id=so.order_id WHERE so.statement_id=s.id AND k.id IS NULL);
CREATE OR REPLACE VIEW phase1a_history.partner_receipts AS
 SELECT t.* FROM public.partner_receipts t JOIN phase1a_history.reconciliation_statements s ON s.id=t.statement_id;
CREATE OR REPLACE VIEW phase1a_history.partner_users AS SELECT * FROM public.partner_users
 WHERE user_id=nullif(current_setting('phase1a.uid',true),'')::bigint AND user_id IN (10,11) AND partner_id=1;
CREATE OR REPLACE VIEW phase1a_history.oms_warehouse_user_permissions AS SELECT * FROM public.oms_warehouse_user_permissions
 WHERE user_id=nullif(current_setting('phase1a.uid',true),'')::bigint AND warehouse_id IN (1,10);
GRANT SELECT ON ALL TABLES IN SCHEMA phase1a_history TO phase1a_reader;
GRANT SELECT ON public.users,public.user_preferences,public.user_country_permissions,public.user_site_permissions,
 public.user_site_exclusions,public.sqlite_master,public.shipping_carriers,public.exchange_rates,public.brands,
 public.product_mappings,public.series,public.partners,public.effective_partner_sites,public.no_commission_brands,
 public.product_costs,public.customer_settings TO phase1a_reader;
DO $$
BEGIN
 IF EXISTS(SELECT FROM pg_class c WHERE c.relnamespace='public'::regnamespace AND c.relname IN
 ('orders','orders_archive','legacy_partner_visible_orders','shipping_logs','oms_fulfillments','reconciliation_statements',
 'reconciliation_statement_orders','reconciliation_statement_versions','report_cache','rec_entries','rec_orders','rec_sources')
 AND has_table_privilege('phase1a_reader',c.oid,'SELECT')) THEN RAISE EXCEPTION 'history grants unsafe'; END IF;
END $$;

-- Preserve historical partner calculations even when a finance administrator computes them.
CREATE OR REPLACE VIEW public.phase1a_partner_orders WITH (security_barrier=true) AS
 SELECT o.* FROM public.orders o WHERE NOT EXISTS (SELECT FROM phase1a.settings s WHERE s.warehouse_id=o.warehouse_id)
 AND NOT EXISTS (SELECT FROM phase1a.receipts r WHERE r.order_id=o.id)
 AND NOT EXISTS (SELECT FROM phase1a.holds h WHERE h.order_id=o.id)
 AND NOT EXISTS (SELECT FROM public.oms_fulfillments f JOIN phase1a.settings s ON s.warehouse_id=f.warehouse_id WHERE f.order_id=o.id);
CREATE OR REPLACE VIEW phase1a_history.phase1a_partner_orders AS SELECT * FROM phase1a_history.orders;
REVOKE ALL ON public.phase1a_partner_orders FROM PUBLIC,phase1a_reader;
GRANT SELECT ON public.phase1a_partner_orders TO woo_analysis_app;
GRANT SELECT ON phase1a_history.phase1a_partner_orders TO phase1a_reader;

GRANT SELECT (id,url,country,api_status) ON public.sites TO phase1a_ingest;
GRANT SELECT (id,source,number,woo_id,warehouse_id,status,date_created) ON public.orders TO phase1a_ingest;
GRANT SELECT (order_id) ON public.oms_fulfillments,public.rec_orders,public.rec_sources,
 public.rec_entries,public.reconciliation_statement_orders TO phase1a_ingest;
GRANT SELECT (id,code) ON public.warehouses TO phase1a_ingest;
GRANT SELECT (id,order_id,tracking_number,carrier_slug,status,shipped_at) ON public.shipping_logs TO phase1a_ingest;
GRANT SELECT (tracking_number) ON public.oms_shipments TO phase1a_ingest;
GRANT SELECT (order_id,operation_type,status) ON public.external_operations TO phase1a_ingest;
GRANT SELECT ON phase1a.settings,phase1a.prefixes,phase1a.receipts,phase1a.holds TO phase1a_ingest;
\ir record.sql
COMMIT;
