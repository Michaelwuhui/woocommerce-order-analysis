-- This SELECT runs identically in the pre-install read-only audit and in the locked repair.
WITH target AS (
 SELECT o.* FROM public.orders o WHERE id=ANY(%s::text[])
), f AS (
 SELECT t.* FROM public.oms_fulfillments t JOIN target o ON o.id=t.order_id
), items AS (
 SELECT i.*, f.order_id, f.warehouse_id FROM public.oms_fulfillment_items i
 JOIN f ON f.id=i.fulfillment_id
)
SELECT o.id AS oid,o.status,o.warehouse_id AS wh,s.revision,s.aggregate_status AS aggregate,
 s.has_shortage,s.manual_review,s.completion_sync_status AS completion,
 md5(coalesce(s.manual_reason,'')) AS reason_hash, s.updated_at AS state_time,
 (o.is_problem_return IS TRUE OR o.is_undelivered IS TRUE
  OR coalesce(nullif(o.refunds,''),'[]')::jsonb NOT IN ('[]'::jsonb,'null'::jsonb)
  OR EXISTS(SELECT FROM public.external_operations x WHERE x.order_id=o.id)
  OR EXISTS(SELECT FROM public.shipping_logs h WHERE h.order_id=o.id)
  OR EXISTS(SELECT FROM public.inv_fulfillments v WHERE v.order_id=o.id)
  OR EXISTS(SELECT FROM public.inv_order_state v WHERE v.order_id=o.id)
  OR EXISTS(SELECT FROM public.rec_sources r WHERE r.order_id=o.id)
  OR EXISTS(SELECT FROM public.rec_orders r WHERE r.order_id=o.id)
  OR EXISTS(SELECT FROM public.rec_entries r WHERE r.order_id=o.id)
  OR EXISTS(SELECT FROM public.reconciliation_statement_orders r WHERE r.order_id=o.id)
  OR EXISTS(SELECT FROM public.legacy_partner_visible_orders l WHERE l.id=o.id)
  OR EXISTS(SELECT FROM public.oms_integration_jobs j WHERE
    (j.aggregate_id=o.id OR j.aggregate_id IN (SELECT id FROM f WHERE order_id=o.id))
    AND NOT(j.job_type='PLAN_ORDER' AND j.aggregate_type='order' AND j.aggregate_id=o.id AND j.status='succeeded'))
  OR EXISTS(SELECT FROM public.oms_reconciliation_issues r WHERE
    r.aggregate_id=o.id OR r.aggregate_id IN (SELECT id FROM f WHERE order_id=o.id))
  OR EXISTS(SELECT FROM public.oms_order_items oi WHERE oi.order_id=o.id AND
   (oi.cancelled_qty<>0 OR oi.ordered_qty<>oi.allocated_qty+oi.shortage_qty OR oi.shortage_qty<0
    OR oi.allocated_qty<>(SELECT coalesce(sum(i.allocated_qty),0) FROM items i
                       WHERE i.order_item_id=oi.id AND i.order_id=o.id)))
 ) AS blocked,
 (SELECT coalesce(sum(oi.shortage_qty),0)::bigint FROM public.oms_order_items oi WHERE oi.order_id=o.id) shortage,
 (SELECT jsonb_agg(jsonb_build_object('key',m->>'key','value',m->'value') ORDER BY m->>'key')
    FROM jsonb_array_elements(coalesce(nullif(o.meta_data,''),'[]')::jsonb) m
    WHERE m->>'key' ~* 'track|waybill|shipment|przesyl|przesył|list.przewoz'
      AND m->>'key'<>'_googlesitekit_ga_purchase_event_tracked'
      AND coalesce(m->>'value','') NOT IN ('','[]','{}','null')) tracking,
 (SELECT jsonb_agg(jsonb_build_object('id',t.id,'wh',t.warehouse_id,'revision',t.revision,
    'version',t.row_version,'status',t.status,'ts',t.updated_at,
    'empty', t.mode='internal' AND t.provider='internal' AND NOT w.is_active AND w.country='PL'
      AND t.retry_count=0 AND t.operator_id IS NULL AND t.operator_name IS NULL
      AND t.submitted_at IS NULL AND t.accepted_at IS NULL AND t.shipped_at IS NULL
      AND t.delivered_at IS NULL AND t.cancelled_at IS NULL AND t.next_retry_at IS NULL
      AND concat(t.external_warehouse_code,t.external_invoice_code,t.channel_code,t.payload_hash,
                 t.external_pick_code,t.external_label_url,t.last_error_code,t.last_error_message)=''
      AND fin.reconciliation_status='unbilled' AND fin.statement_month IS NULL
      AND fin.settlement_mode='internal' AND fin.warehouse_shipping_fee IS NULL AND fin.warehouse_storage_fee IS NULL
      AND NOT EXISTS(SELECT FROM public.oms_shipments h WHERE h.fulfillment_id=t.id)
      AND NOT EXISTS(SELECT FROM public.oms_shipment_fulfillments h WHERE h.fulfillment_id=t.id)
      AND NOT EXISTS(SELECT FROM public.oms_warehouse_integrations a
                     WHERE a.warehouse_id=t.warehouse_id AND (a.auto_submit<>0 OR a.provider<>'internal'))
    ) ORDER BY t.id)
  FROM f t LEFT JOIN public.warehouses w ON t.warehouse_id=w.id
  LEFT JOIN public.oms_fulfillment_financials fin ON fin.fulfillment_id=t.id WHERE t.order_id=o.id) tasks,
 (SELECT jsonb_agg(jsonb_build_object('id',i.id,'task',i.fulfillment_id,'sku',i.sku_id,
    'qty',i.allocated_qty,'wh',i.warehouse_id,'ts',i.updated_at,
    'intact',oi.order_id=i.order_id AND oi.sku_id=i.sku_id AND i.fulfilled_qty=0 AND i.cancelled_qty=0
     AND NOT EXISTS(SELECT FROM public.oms_shipment_items j WHERE j.fulfillment_item_id=i.id)
     AND NOT EXISTS(SELECT FROM public.rec_sources r WHERE r.fulfillment_item_id=i.id)
     AND NOT EXISTS(SELECT FROM public.inv_batches b JOIN public.rec_batches r ON b.id=r.batch_id
                    WHERE b.warehouse_id=i.warehouse_id AND b.sku_id=i.sku_id)
    ) ORDER BY i.id)
  FROM items i LEFT JOIN public.oms_order_items oi ON i.order_item_id=oi.id WHERE i.order_id=o.id) lines,
 (SELECT jsonb_agg(jsonb_build_object('id',m.id,'sku',m.sku_id,'wh',m.warehouse_id,'ref',m.ref_id,
    'qty',m.reserved_delta,'valid',m.movement_type='reserve' AND m.order_id=o.id
     AND m.ref_type='oms_fulfillment_item' AND m.qty_delta=0 AND m.batch_id IS NULL
     AND m.reserved_after-m.reserved_before=m.reserved_delta AND m.qty_before=m.qty_after)
    ORDER BY m.id)
  FROM public.inv_movements m WHERE m.order_id=o.id OR (m.ref_type='oms_fulfillment_item'
    AND split_part(m.ref_id,':',1) IN (SELECT id::text FROM items i WHERE i.order_id=o.id))) moves,
 (SELECT jsonb_agg(jsonb_build_object('sku',v.sku_id,'on_hand',v.on_hand,'reserved',v.reserved,
    'history',(SELECT sum(m.reserved_delta) FROM public.inv_movements m
               WHERE m.warehouse_id=10 AND m.sku_id=v.sku_id)) ORDER BY v.sku_id)
  FROM public.inv_stock v WHERE v.warehouse_id=10 AND v.sku_id IN
   (SELECT i.sku_id FROM items i WHERE i.order_id=o.id AND i.warehouse_id=10)) stock
FROM target o LEFT JOIN public.oms_order_fulfillment_state s ON s.order_id=o.id ORDER BY o.id
