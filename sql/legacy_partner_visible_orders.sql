-- PostgreSQL 17. Apply only in an isolated database as the view owner.
-- Evidence is supplied by a reviewed freeze manifest. Re-running this DDL
-- never enrolls an account, infers ownership or refreshes any grants.
BEGIN;

CREATE TABLE IF NOT EXISTS legacy_partner_site_grants (
    user_id bigint NOT NULL CHECK (user_id IN (10, 11, 18)),
    site_id bigint NOT NULL,
    source text NOT NULL CHECK (trim(source) <> ''),
    partner_id bigint NOT NULL,
    evidence_ref text NOT NULL CHECK (trim(evidence_ref) <> ''),
    PRIMARY KEY (user_id, site_id, partner_id)
);

-- One affirmative, whole-order ownership finding. Do not insert partial,
-- mixed, unresolved or keyword-derived matches. Bind the review to the
-- original lines and timestamps so a reused ID cannot inherit a prior grant.
CREATE TABLE IF NOT EXISTS legacy_partner_order_evidence (
    order_id text PRIMARY KEY,
    site_id bigint NOT NULL,
    source text NOT NULL,
    partner_id bigint NOT NULL,
    warehouse_id bigint NOT NULL,
    date_created text NOT NULL,
    date_created_gmt text NOT NULL,
    created_at text NOT NULL,
    line_items_sha256 text NOT NULL CHECK (length(line_items_sha256) = 64),
    ownership text NOT NULL CHECK (ownership = 'partner_stock'),
    evidence_ref text NOT NULL CHECK (trim(evidence_ref) <> '')
);

-- Preserve the old column order, the Warsaw wall-clock cutoff and ALL
-- existing changeover-day exclusions. They can only remove candidates.
CREATE OR REPLACE VIEW legacy_partner_visible_orders WITH (security_barrier = true) AS
SELECT o.id, o.parent_id, o.number, o.order_key, o.created_via,
       o.version, o.status, o.currency, o.date_created, o.date_created_gmt,
       o.date_modified, o.date_modified_gmt, o.discount_total, o.discount_tax, o.shipping_total,
       o.shipping_tax, o.cart_tax, o.total, o.total_tax, o.prices_include_tax,
       o.customer_id, o.customer_ip_address, o.customer_user_agent, o.customer_note, o.billing,
       o.shipping, o.payment_method, o.payment_method_title, o.transaction_id, o.date_paid,
       o.date_paid_gmt, o.date_completed, o.date_completed_gmt, o.cart_hash, o.meta_data,
       o.line_items, o.tax_lines, o.shipping_lines, o.fee_lines, o.coupon_lines,
       o.refunds, o.set_paid, o.source, o.created_at, o.updated_at,
       o.is_undelivered, o.shipping_loss_amount, o.undelivered_at, o.undelivered_by, o.undelivered_note,
       o.warehouse_id, o.is_problem_return, o.problem_return_type, o.product_loss_amount, o.problem_return_at,
       o.problem_return_by, o.problem_return_note, o.problem_return_evidence, o.delivery_confirmed, o.delivery_confirmed_at,
       o.delivery_confirmed_by, o.carrier_status, o.carrier_status_at, o.woo_id
FROM orders o
JOIN legacy_partner_order_evidence e ON e.order_id = o.id
    AND e.source = o.source
    -- An older row may have no warehouse. It still needs the approved
    -- whole-order evidence above. A contradictory warehouse always vetoes it.
    AND (o.warehouse_id IS NULL OR e.warehouse_id = o.warehouse_id)
    AND e.date_created = o.date_created AND e.date_created_gmt = o.date_created_gmt
    AND e.created_at = o.created_at AND e.ownership = 'partner_stock'
    AND e.line_items_sha256 = encode(sha256(convert_to(o.line_items, 'UTF8')), 'hex')
JOIN partners owner ON owner.id = e.partner_id AND owner.code = 'poland_jin'
JOIN warehouses w ON w.id = e.warehouse_id AND w.country = 'PL'
    AND w.code IN ('PL', '波兰仓库')
JOIN oms_warehouse_integrations wi ON wi.warehouse_id = w.id
    AND wi.inventory_authority = 'manual_partner' AND wi.provider = 'internal'
WHERE replace(coalesce(o.date_created, ''), 'T', ' ') < '2026-12-16 12:00:00'
  AND NOT (
    replace(coalesce(o.date_created, ''), 'T', ' ') >= '2026-12-16 00:00:00'
    AND (
        coalesce(o.line_items, '') ILIKE '%UMIN%'
        OR coalesce(o.line_items, '') ILIKE '%WGA 50%'
        OR coalesce(o.line_items, '') ILIKE '%WGA-50%'
        OR coalesce(o.line_items, '') ILIKE '%WGA50%'
        OR coalesce(o.line_items, '') ILIKE '%"W50K-%'
        OR coalesce(o.line_items, '') ILIKE '%"U60K-%'
        OR coalesce(o.line_items, '') ILIKE '%"U80K-%'
        OR coalesce(o.line_items, '') ILIKE '%"U180K-%'
        OR coalesce(o.line_items, '') ILIKE '%Leopard 40%'
        OR coalesce(o.line_items, '') ILIKE '%Tornado 9000%'
        OR coalesce(o.line_items, '') ILIKE '%"40K-%'
        OR coalesce(o.line_items, '') ILIKE '%"9K-%'
    )
  )
  AND o.date_created ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}[ T]([01][0-9]|2[0-3]):[0-5][0-9]:[0-5][0-9]([.][0-9]{1,6})?$'
  AND pg_input_is_valid(o.date_created, 'timestamp')
  AND o.date_created_gmt ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}[ T]([01][0-9]|2[0-3]):[0-5][0-9]:[0-5][0-9]([.][0-9]{1,6})?Z?$'
  AND pg_input_is_valid(o.date_created_gmt, 'timestamp')
  AND replace(o.date_created_gmt, 'T', ' ') < '2026-12-16 11:00:00'
  AND o.created_at ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}[ T]([01][0-9]|2[0-3]):[0-5][0-9]:[0-5][0-9]([.][0-9]{1,6})?Z?$'
  AND pg_input_is_valid(o.created_at, 'timestamp')
  AND replace(o.created_at, 'T', ' ') < '2026-12-16 11:00:00'
  AND CASE WHEN pg_input_is_valid(o.line_items, 'jsonb') THEN
        jsonb_typeof(CAST(o.line_items AS jsonb)) = 'array'
        AND CAST(o.line_items AS jsonb) <> CAST('[]' AS jsonb)
      ELSE false END
  AND NOT EXISTS (SELECT 1 FROM inv_warehouse_ext x WHERE x.warehouse_id = w.id
                  AND (x.ownership_type <> 'partner'
                       OR (x.partner_id IS NOT NULL AND x.partner_id <> e.partner_id)
                       OR (x.partner_id IS NULL AND coalesce(x.partner_name,'') NOT IN ('金毅金谷','金谷金毅'))))
  AND NOT EXISTS (SELECT 1 FROM rec_orders r WHERE r.order_id = o.id)
  AND NOT EXISTS (SELECT 1 FROM rec_sources r WHERE r.order_id = o.id)
  AND NOT EXISTS (SELECT 1 FROM rec_entries r WHERE r.order_id = o.id)
  AND NOT EXISTS (
      SELECT 1 FROM oms_fulfillments f WHERE f.order_id = o.id
        AND (f.warehouse_id IS NULL OR f.warehouse_id <> e.warehouse_id)
  );

-- Both the original grant and the current effective site permission are
-- required. A change of job, role or market never enrolls a new site.
CREATE OR REPLACE VIEW legacy_partner_order_access WITH (security_barrier = true) AS
SELECT g.user_id, g.partner_id, g.site_id, g.source, o.id AS order_id, o.date_created
FROM legacy_partner_visible_orders o
JOIN legacy_partner_order_evidence e ON e.order_id = o.id
JOIN legacy_partner_site_grants g ON g.site_id = e.site_id
    AND g.source = e.source AND g.partner_id = e.partner_id
JOIN sites s ON s.id = g.site_id AND s.url = g.source
WHERE g.user_id IN (10, 11, 18)
  -- Market is not warehouse ownership. A CZ or HU storefront can have a
  -- documented prior PL partner order. Above, only reviewed partner stock
  -- qualifies, never CZ02, self-owned HU or a conflicting fulfillment.
  AND s.country IN ('PL','CZ','HU')
  AND (g.user_id = 18 OR EXISTS (SELECT 1 FROM partner_users pu
                               WHERE pu.user_id = g.user_id AND pu.partner_id = g.partner_id))
  AND NOT EXISTS (SELECT 1 FROM user_site_exclusions x
                  WHERE x.user_id = g.user_id AND x.site_id = s.id)
  AND (EXISTS (SELECT 1 FROM user_site_permissions sp
               WHERE sp.user_id = g.user_id AND sp.site_id = s.id)
       OR EXISTS (SELECT 1 FROM user_country_permissions cp
                  WHERE cp.user_id = g.user_id AND cp.country = s.country));

-- A legacy header counts successful orders. Its snapshot contains all
-- statuses and some early periods have no saved rows at all. A separately
-- reviewed summary grant can preserve the original receivable without
-- granting access to any order or synthesizing missing rows.
CREATE TABLE IF NOT EXISTS legacy_partner_statement_evidence (
    user_id bigint NOT NULL CHECK (user_id IN (10,11,18)),
    statement_id bigint NOT NULL,
    partner_id bigint NOT NULL,
    header_sha256 text NOT NULL CHECK (length(header_sha256)=64),
    rows_sha256 text NOT NULL CHECK (length(rows_sha256)=64),
    snapshot_rows bigint NOT NULL CHECK (snapshot_rows>=0),
    allow_details boolean NOT NULL DEFAULT false,
    evidence_ref text NOT NULL CHECK (trim(evidence_ref)<>''),
    PRIMARY KEY(user_id,statement_id)
);

CREATE OR REPLACE VIEW legacy_partner_statement_manifest WITH (security_barrier = true) AS
SELECT st.id AS statement_id, st.partner_id,
       encode(sha256(convert_to(to_jsonb(st)::text,'UTF8')), 'hex') AS header_sha256,
       d.snapshot_rows, d.rows_sha256
FROM reconciliation_statements st
CROSS JOIN LATERAL (
    SELECT count(*) AS snapshot_rows,
           encode(sha256(convert_to(coalesce(string_agg(
             encode(sha256(convert_to(to_jsonb(so)::text,'UTF8')), 'hex'), '' ORDER BY so.order_id COLLATE "C"
           ),''),'UTF8')),'hex') AS rows_sha256
    FROM reconciliation_statement_orders so WHERE so.statement_id=st.id
) d;

CREATE OR REPLACE VIEW legacy_partner_statement_access WITH (security_barrier = true) AS
SELECT pu.user_id, st.id, st.partner_id, st.period_year, st.period_month,
       st.status, st.total_orders, st.total_gross_pln, st.total_net_pln,
       st.partner_profit_pln, st.our_receivable_pln, p.currency,
       CASE WHEN rights.complete AND coalesce(ev.allow_details, true)
          THEN m.snapshot_rows END AS snapshot_count
FROM reconciliation_statements st
JOIN partners p ON p.id = st.partner_id AND p.code = 'poland_jin'
JOIN partner_users pu ON pu.partner_id = st.partner_id
JOIN users u ON u.id = pu.user_id
JOIN legacy_partner_statement_manifest m ON m.statement_id = st.id
LEFT JOIN legacy_partner_statement_evidence ev ON ev.statement_id = st.id AND ev.user_id = pu.user_id
CROSS JOIN LATERAL (
    SELECT m.snapshot_rows > 0 AND NOT EXISTS (
        SELECT 1 FROM reconciliation_statement_orders so
        WHERE so.statement_id = st.id AND NOT EXISTS (
            SELECT 1 FROM legacy_partner_order_access a
            WHERE a.order_id = so.order_id AND a.date_created = so.date_created
              AND a.user_id = pu.user_id AND a.partner_id = st.partner_id
        )
    ) AS complete
) rights
WHERE pu.user_id IN (10, 11, 18)
  AND CAST(u.can_view_reconciliation AS text) IN ('true', '1')
  AND CAST(st.is_manual AS text) IN ('false', '0')
  AND st.period_month BETWEEN 1 AND 12 AND st.period_year BETWEEN 2000 AND 2026
  AND st.created_at ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}[ T][0-9]{2}:[0-9]{2}:[0-9]{2}([.][0-9]{1,6})?Z?$'
  AND st.updated_at ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}[ T][0-9]{2}:[0-9]{2}:[0-9]{2}([.][0-9]{1,6})?Z?$'
  AND pg_input_is_valid(st.created_at, 'timestamp') AND pg_input_is_valid(st.updated_at, 'timestamp')
  AND replace(st.created_at, 'T', ' ') < '2026-12-16 11:00:00'
  AND replace(st.updated_at, 'T', ' ') < '2026-12-16 11:00:00'
  -- The historical order reader (18) cannot gain financial scope from
  -- a newly assigned partner link or a complete month of visible orders.
  AND ((ev.statement_id IS NULL AND pu.user_id IN (10,11) AND rights.complete AND st.total_orders=m.snapshot_rows)
       OR (ev.partner_id=st.partner_id AND ev.header_sha256=m.header_sha256
           AND ev.rows_sha256=m.rows_sha256 AND ev.snapshot_rows=m.snapshot_rows
           AND (NOT ev.allow_details OR rights.complete)));

COMMIT;
