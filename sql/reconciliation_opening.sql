-- Read-only opening review. Each site supplies local date_created.
-- Historical balances are a business cutover, never a fabricated receipt.
WITH log_proof AS MATERIALIZED (
    SELECT l.order_id,
           count(*) AS logs,
           count(*) FILTER (WHERE l.shipped_by IN (10,11) AND l.status IN ('shipped','completed')
                             AND nullif(trim(l.tracking_number),'') IS NOT NULL
                             AND NOT coalesce(l.is_reship,false)) AS original_dispatch,
           bool_or(l.shipped_by IN (10,11)) AS relevant,
           bool_or(l.status='pending_sync') AS syncing,
           bool_or(l.shipped_by IS NULL OR l.shipped_by NOT IN (10,11)) AS other_actor,
           bool_or(l.is_reship OR l.is_partial) AS special,
           bool_or(l.source IS DISTINCT FROM o.source) AS old_url,
           bool_or(l.woo_order_id::text IS DISTINCT FROM o.woo_id::text
                   AND l.woo_order_id::text IS DISTINCT FROM o.number::text) AS wrong_order,
           bool_or(l.status IN ('shipped','completed') AND l.shipped_by IN (10,11)
               AND pg_input_is_valid(l.shipped_at,'timestamp') AND
               CASE WHEN pg_input_is_valid(l.shipped_at,'timestamp')
                    THEN (l.shipped_at::timestamp AT TIME ZONE 'UTC' AT TIME ZONE 'Europe/Warsaw') >= TIMESTAMP '2026-10-01'
                    ELSE false END) AS shipped_after
    FROM shipping_logs l JOIN orders o ON o.id=l.order_id GROUP BY l.order_id
), warehouse_proof AS MATERIALIZED (
    SELECT f.order_id, count(*) AS activities,
           bool_or(w.country='PL' AND w.code IN ('PL','波兰仓库') AND f.status IN ('shipped','delivered')) AS own,
           bool_or(w.code='PL-JYJG-TRANSIT') AS transit,
           bool_or(w.id IS NULL OR w.country<>'PL'
                   OR w.code NOT IN ('PL','波兰仓库','PL-JYJG-TRANSIT')) AS foreign_stock
    FROM oms_fulfillments f LEFT JOIN warehouses w ON w.id=f.warehouse_id GROUP BY f.order_id
), base AS MATERIALIZED (
    SELECT o.id, o.status, o.currency, o.is_undelivered, o.delivery_confirmed, o.carrier_status,
           o.is_problem_return, o.source, coalesce(s.country,'?') AS country,
           s.id IS NULL OR s.url IS DISTINCT FROM o.source AS changed_site,
           CASE WHEN o.date_created ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}[ T][0-9]{2}:[0-9]{2}:[0-9]{2}'
                  AND pg_input_is_valid(o.date_created,'timestamp') THEN left(o.date_created,10) END AS day,
           (coalesce(trim(o.date_paid),'')<>'' OR coalesce(trim(o.date_paid_gmt),'')<>''
             OR coalesce(trim(o.transaction_id),'')<>'' OR coalesce(o.set_paid,0)<>0) AS payment,
           (coalesce(trim(o.refunds),'') NOT IN ('','[]','null') OR o.status='refunded') AS refund,
           (coalesce(o.is_undelivered,false) OR coalesce(o.is_problem_return,false)
              OR coalesce(o.carrier_status,'') IN ('returned','undelivered','exception')
              OR coalesce(o.shipping_loss_amount,0)>0 OR coalesce(o.product_loss_amount,0)>0) AS loss,
           coalesce(o.shipping_loss_amount,0)::numeric AS loss_amount,
           (o.total::numeric-o.shipping_total::numeric) AS goods,
           (w.country='PL' AND w.code IN ('PL','波兰仓库')) AS stock_tag,
           (o.warehouse_id IS NOT NULL AND (w.id IS NULL OR w.country<>'PL'
             OR w.code NOT IN ('PL','波兰仓库','PL-JYJG-TRANSIT'))) AS other_stock,
           coalesce(f.foreign_stock,false) OR coalesce(w.code IN ('CZ02','CZ-02'),false) AS other_oms,
           coalesce(f.transit,false) OR coalesce(w.code='PL-JYJG-TRANSIT',false) AS transit,
           f.own, f.activities, l.logs,l.original_dispatch,l.relevant,l.syncing,l.other_actor,
           l.special,l.old_url,l.wrong_order,l.shipped_after,
           CASE WHEN o.status IN ('processing','pending','on-hold','failed','offline') THEN
             (coalesce(o.meta_data,'') ~* 'tracking|waybill|consignment|shipment_number'
              OR EXISTS (SELECT 1 FROM external_operations ex WHERE ex.order_id=o.id)
              OR EXISTS (SELECT 1 FROM order_notes n WHERE n.order_id=o.id
                      AND n.note ~* '发货|运单|快递|物流|track|shipment|wysł|dostarcz'))
           ELSE false END AS other_clue,
           coalesce(o.line_items,'') ~* 'hifancy' AS hifancy,
           o.date_created LIKE '2026-12-16%' AND coalesce(o.line_items,'') ~*
               'umin|wga[ -]?50|"(w50k|u60k|u80k|u180k|40k|9k)-|leopard 40|tornado 9000' AS excluded,
           replace(o.date_created,'T',' ') >= '2026-12-16 12:00:00' AS after_freeze,
           coalesce(o.line_items,'') IN ('','[]','null') AS empty_cart
    FROM orders o
    LEFT JOIN sites s ON s.id::text=split_part(o.id,'-',1)
    LEFT JOIN warehouses w ON w.id=o.warehouse_id
    LEFT JOIN log_proof l ON l.order_id=o.id
    LEFT JOIN warehouse_proof f ON f.order_id=o.id
), classified AS (
    SELECT b.*,
      CASE
        WHEN day IS NULL THEN 'invalid_date'
        WHEN day<'2026-10-01' THEN CASE
          WHEN status='cancelled' THEN 'already_cancelled'
          WHEN status IN ('completed','delivered','shipped','partial-shipped') THEN 'historical_shipped'
          WHEN status IN ('checkout-draft','trash','cheat') THEN 'not_order'
          WHEN refund THEN 'refund'
          WHEN logs>0 OR loss OR delivery_confirmed OR nullif(trim(carrier_status),'') IS NOT NULL THEN 'logistics'
          WHEN activities>0 OR other_clue THEN 'conflict'
          WHEN payment THEN 'paid_review'
          WHEN changed_site OR status IS NULL OR status NOT IN ('processing','pending','on-hold','failed','offline') THEN 'unknown'
          ELSE 'cancel_preview' END
        WHEN country<>'PL' THEN 'other_market'
        WHEN currency IS DISTINCT FROM 'PLN' OR other_stock OR other_oms THEN 'other_owner'
        WHEN transit THEN 'transit_review'
        WHEN syncing THEN 'sync_review'
        WHEN after_freeze OR excluded THEN 'new_source'
        WHEN NOT coalesce(relevant,false) THEN 'no_jin_dispatch'
        WHEN wrong_order OR other_actor OR special OR original_dispatch IS DISTINCT FROM 1 OR logs<>1 THEN 'mixed_proof'
        WHEN status IN ('cancelled','failed','trash','checkout-draft','cheat') THEN 'void_dispatched'
        WHEN loss OR refund THEN 'loss_review'
        WHEN changed_site OR old_url THEN 'renamed_site'
        WHEN goods IS NULL OR goods<0 OR empty_cart THEN 'amount_review'
        WHEN status NOT IN ('completed','delivered') OR status IS NULL
          OR NOT (coalesce(delivery_confirmed,false) OR carrier_status='delivered') IS TRUE THEN 'delivery_review'
        WHEN EXISTS (SELECT 1 FROM rec_entries re WHERE re.order_id=b.id)
          OR EXISTS (SELECT 1 FROM rec_orders ro WHERE ro.order_id=b.id) THEN 'other_ledger'
        ELSE 'goods_review' END AS bucket
    FROM base b
)
SELECT CASE WHEN day IS NULL THEN '?' WHEN day<'2026-10-01' THEN 'prior' ELSE left(day,7) END AS period,
       country, bucket, count(*) AS orders,
       count(*) FILTER (WHERE relevant AND original_dispatch>0) AS jin_dispatched,
       count(*) FILTER (WHERE day<'2026-10-01' AND shipped_after) AS crossed,
       count(*) FILTER (WHERE bucket='goods_review' AND hifancy) AS hifancy_orders,
       count(*) FILTER (WHERE bucket='goods_review' AND NOT coalesce(own,false) AND NOT coalesce(stock_tag,false)) AS missing_stock,
       coalesce(sum(goods) FILTER (WHERE bucket='goods_review'),0) AS goods_pln,
       count(*) FILTER (WHERE day>='2026-10-01' AND (loss OR refund)) AS incidents,
       coalesce(sum(loss_amount) FILTER (WHERE country='PL' AND currency='PLN' AND day>='2026-10-01'),0) AS loss_pln,
       json_agg(json_build_object('id',id,'status',status,'local_date',day) ORDER BY id)
           FILTER (WHERE bucket IN ('cancel_preview','paid_review','conflict','unknown')) AS review_orders
FROM classified
GROUP BY 1,2,3 ORDER BY 1,2,3
