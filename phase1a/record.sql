-- This procedure is the only order-dispatch write permission of the service role.
CREATE OR REPLACE FUNCTION phase1a.record(
 sid bigint, oid text, ref text, way text, at_utc timestamptz, state_code text, state_name text,
 raw_time text, confirmed text, pk bigint) RETURNS text
LANGUAGE plpgsql SECURITY DEFINER
SET search_path=pg_catalog,pg_temp SET lock_timeout='1s'
AS $$
DECLARE
 cfg phase1a.settings%ROWTYPE; o public.orders%ROWTYPE; log public.shipping_logs%ROWTYPE;
 src text; n text; parsed timestamptz; now_txt text; ship_txt text;
BEGIN
 SELECT * INTO STRICT cfg FROM phase1a.settings WHERE tenant='907-2' FOR SHARE;
 IF NOT cfg.enabled OR NOT cfg.app_verified OR NOT EXISTS(
   SELECT FROM public.warehouses WHERE id=cfg.warehouse_id AND code='CZ02' AND is_active)
   OR EXISTS(SELECT FROM public.oms_warehouse_user_permissions WHERE warehouse_id=cfg.warehouse_id
             AND user_id IN(10,11,18)) THEN RETURN 'not_approved'; END IF;
 IF (state_code IS DISTINCT FROM '60' AND NOT (cfg.allow_status_name AND state_code IS NOT DISTINCT FROM ''
     AND state_name IS NOT DISTINCT FROM '已发货' AND cfg.source_zone='Asia/Shanghai'
     AND raw_time ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2} [0-9]{2}:[0-9]{2}:[0-9]{2}$'))
     OR coalesce(state_name,'已发货')<>'已发货'
     OR way IS NULL OR way !~ '^[0-9]{24}$' OR way IS DISTINCT FROM confirmed OR raw_time IS NULL
     OR at_utc IS NULL OR at_utc > clock_timestamp() OR at_utc < '2026-12-17 00:00:00+08'::timestamptz
     THEN RETURN 'unverified'; END IF;
 IF raw_time ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}[ T][0-9]{2}:[0-9]{2}:[0-9]{2}(\.[0-9]{1,6})?(Z|[+-][0-9]{2}:[0-9]{2})$' THEN
    parsed := raw_time::timestamptz;
 ELSIF cfg.source_zone='Asia/Shanghai' AND raw_time ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}[ T][0-9]{2}:[0-9]{2}:[0-9]{2}(\.[0-9]{1,6})?$' THEN
    parsed := raw_time::timestamp AT TIME ZONE cfg.source_zone;
 END IF;
 IF parsed IS DISTINCT FROM at_utc THEN RETURN 'time_unverified'; END IF;
 SELECT s.url,substr(ref,length(p.prefix)+1) INTO STRICT src,n
 FROM phase1a.prefixes p JOIN public.sites s ON p.site_id=s.id
 WHERE s.id=sid AND s.country='PL' AND s.api_status='ok' AND regexp_replace(s.url,'^https?://','')=p.domain
   AND ref ~ ('^'||p.prefix||'[0-9]{1,20}$') FOR SHARE OF p,s;
 IF (SELECT count(*) FROM phase1a.prefixes p WHERE ref ~ ('^'||p.prefix||'[0-9]{1,20}$'))<>1
 THEN RETURN 'ambiguous_prefix'; END IF;
 PERFORM pg_advisory_xact_lock(hashtextextended('cz02:'||way,0));
 -- Serialize with 334d37a's existing ship_order / reconciliation lock.
 PERFORM pg_advisory_xact_lock(1936222576,hashtext(oid));
 SELECT * INTO o FROM public.orders WHERE id=oid AND source=src AND woo_id=pk
       AND (woo_id::text=n OR number=n) FOR UPDATE;
 IF NOT FOUND OR o.status IS NULL OR o.status NOT IN ('on-hold','processing','shipped','completed')
   OR (o.warehouse_id IS NOT NULL AND o.warehouse_id<>cfg.warehouse_id)
   OR (SELECT count(*) FROM public.orders WHERE source=src AND (woo_id::text=n OR number=n))<>1
   OR phase1a.unresolved_oms(oid)
   OR EXISTS(SELECT FROM public.external_operations WHERE order_id=oid AND operation_type='ship_order'
      AND status IN ('pending','external_success','reconciliation_required'))
   OR EXISTS(SELECT FROM public.rec_orders WHERE order_id=oid)
   OR EXISTS(SELECT FROM public.rec_sources WHERE order_id=oid)
   OR EXISTS(SELECT FROM public.rec_entries WHERE order_id=oid)
   OR EXISTS(SELECT FROM public.reconciliation_statement_orders WHERE order_id=oid)
   OR EXISTS(SELECT FROM phase1a.holds WHERE order_id=oid) THEN RETURN 'order_hold'; END IF;
 ship_txt := to_char(at_utc AT TIME ZONE 'UTC','YYYY-MM-DD HH24:MI:SS');
 IF EXISTS(SELECT FROM phase1a.receipts r JOIN public.shipping_logs l ON r.log_id=l.id
    WHERE r.order_id=oid AND r.reference=ref AND r.tracking=way AND r.log_image=to_jsonb(l)
    AND l.shipped_at=ship_txt
    AND o.warehouse_id=cfg.warehouse_id
    AND NOT EXISTS(SELECT FROM public.oms_shipments WHERE tracking_number=way)
    AND NOT EXISTS(SELECT FROM public.shipping_logs x WHERE x.tracking_number=way AND x.id<>l.id))
    THEN RETURN 'unchanged'; END IF;
 IF EXISTS(SELECT FROM phase1a.receipts WHERE reference=ref OR order_id=oid OR tracking=way)
   OR EXISTS(SELECT FROM public.shipping_logs WHERE order_id=oid OR tracking_number=way)
   OR EXISTS(SELECT FROM public.oms_shipments WHERE tracking_number=way)
 THEN RETURN 'conflict'; END IF;
 INSERT INTO public.shipping_logs(order_id,woo_order_id,source,tracking_number,carrier_slug,shipped_at,status)
 VALUES(oid,pk,src,way,'inpost',ship_txt,'shipped') RETURNING * INTO log;
 INSERT INTO phase1a.receipts(order_id,reference,tracking,log_id,old_warehouse,log_image,woo_id,source)
 VALUES(oid,ref,way,log.id,o.warehouse_id,to_jsonb(log),pk,src);
 UPDATE public.orders SET warehouse_id=cfg.warehouse_id WHERE id=oid;

 -- Advance CZ02's own OMS fulfillment plan (if present) to shipped atomically.
 now_txt := to_char(clock_timestamp() AT TIME ZONE 'UTC','YYYY-MM-DD HH24:MI:SS');
 UPDATE public.oms_fulfillment_items fi
    SET fulfilled_qty = fi.allocated_qty,
        updated_at = now_txt
   FROM public.oms_fulfillments f
  WHERE fi.fulfillment_id = f.id
    AND f.order_id = oid
    AND f.warehouse_id = cfg.warehouse_id
    AND f.status NOT IN ('cancelled','superseded','shipped','delivered');

 UPDATE public.oms_fulfillments f
    SET status = 'shipped',
        shipped_at = coalesce(f.shipped_at, ship_txt),
        external_warehouse_code = 'CZ02',
        external_invoice_code = coalesce(f.external_invoice_code, ref),
        external_pick_code = way,
        row_version = f.row_version + 1,
        updated_at = now_txt
  WHERE f.order_id = oid
    AND f.warehouse_id = cfg.warehouse_id
    AND f.status NOT IN ('cancelled','superseded','shipped','delivered');

 UPDATE public.oms_order_fulfillment_state
    SET aggregate_status = 'shipped',
        has_shortage = false,
        manual_review = 0,
        manual_reason = NULL,
        updated_at = now_txt
  WHERE order_id = oid
    AND aggregate_status <> 'cancelled'
    AND NOT EXISTS (
      SELECT FROM public.oms_fulfillments f
      WHERE f.order_id = oid AND f.warehouse_id <> cfg.warehouse_id
    );
 RETURN 'inserted';
END $$;
REVOKE ALL ON FUNCTION phase1a.record(bigint,text,text,text,timestamptz,text,text,text,text,bigint) FROM PUBLIC;
GRANT EXECUTE ON FUNCTION phase1a.record(bigint,text,text,text,timestamptz,text,text,text,text,bigint) TO phase1a_ingest;
