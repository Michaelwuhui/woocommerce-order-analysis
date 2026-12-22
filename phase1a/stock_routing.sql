-- Idempotent CZ02 live-stock integration, market routing & Phase 1A OMS coordination.
\set ON_ERROR_STOP on
BEGIN;
SET LOCAL lock_timeout='2s';
SET LOCAL statement_timeout='20s';
SET LOCAL search_path=public;
SELECT pg_advisory_xact_lock(9072,601);

DO $$
DECLARE
  wid bigint;
  now_txt text := to_char(clock_timestamp() AT TIME ZONE 'UTC','YYYY-MM-DD HH24:MI:SS');
  m text;
BEGIN
  SELECT s.warehouse_id INTO STRICT wid
    FROM phase1a.settings s
    JOIN public.warehouses w ON w.id = s.warehouse_id
   WHERE s.tenant = '907-2' AND w.code = 'CZ02' AND w.is_active IS TRUE;

  -- 1. Register CZ02 as an external_wms inventory authority (read-only stock, auto_submit=0).
  INSERT INTO public.oms_warehouse_integrations(
    warehouse_id, provider, external_code, channel_code, base_url,
    is_enabled, auto_submit, inventory_authority, tracking_mode, config_json,
    created_at, updated_at
  ) VALUES (
    wid, 'cz02_wms', 'CZ02', '欧洲备货-55ZTG', 'https://cod.wy-spd.com/apicall',
    true, 0, 'external_wms', 'official_and_third_party',
    '{"routing_policy":"cz02_live_stock","channels":{"locker":"欧洲备货-55ZTG","courier":"欧洲备货-55HU"},"read_only_phase":"1a_stock","stock_sync_available_includes_oms_reservations":true}',
    now_txt, now_txt
  )
  ON CONFLICT (warehouse_id) DO UPDATE SET
    provider = EXCLUDED.provider,
    external_code = EXCLUDED.external_code,
    channel_code = EXCLUDED.channel_code,
    base_url = EXCLUDED.base_url,
    is_enabled = true,
    auto_submit = 0,
    inventory_authority = 'external_wms',
    tracking_mode = EXCLUDED.tracking_mode,
    config_json = EXCLUDED.config_json,
    updated_at = now_txt;

  -- Disable legacy Poland warehouse integration rows whose warehouses are already inactive.
  UPDATE public.oms_warehouse_integrations wi
     SET is_enabled = false, updated_at = now_txt
    FROM public.warehouses w
   WHERE w.id = wi.warehouse_id
     AND w.id <> wid
     AND w.country = 'PL'
     AND w.is_active IS FALSE
     AND wi.is_enabled IS TRUE;

  -- 2. Ensure PL / HU market routes point actively to CZ02 (CZ local orders are excluded per warehouse policy).
  DELETE FROM public.inv_market_warehouses WHERE market_code = 'CZ' AND warehouse_id = wid;
  FOREACH m IN ARRAY ARRAY['PL','HU'] LOOP
    IF EXISTS (SELECT 1 FROM public.inv_market_warehouses WHERE market_code = m AND warehouse_id = wid) THEN
      UPDATE public.inv_market_warehouses
         SET is_active = true, priority = 0, updated_at = now_txt
       WHERE market_code = m AND warehouse_id = wid;
    ELSE
      INSERT INTO public.inv_market_warehouses(market_code, warehouse_id, priority, is_active, notes, created_at, updated_at)
      VALUES (m, wid, 0, true, '捷克907-2仓主力发货路由', now_txt, now_txt);
    END IF;
  END LOOP;

  -- 3. Align OMS routing settings: retire legacy 10-transit & 4-family lock, enable cutover-bounded auto-plan.
  INSERT INTO public.settings(key, value) VALUES
    ('oms_jyjg_transit_routing_enabled', '0'),
    ('oms_managed_product_isolation_enabled', '0'),
    ('oms_auto_plan_enabled', '1'),
    ('oms_auto_plan_since', '2026-12-17')
  ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value;
END $$;

-- 4. Allow CZ02's own clean OMS fulfillments in Phase 1A while keeping legacy warehouses strictly blocked.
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

-- 5. Guarded stock upsert procedure for woo_cz02_sync (no direct table write grant required).
CREATE OR REPLACE FUNCTION phase1a.refresh_stock(items jsonb)
RETURNS jsonb LANGUAGE plpgsql SECURITY DEFINER
SET search_path=pg_catalog,pg_temp SET lock_timeout='2s'
AS $$
DECLARE
  cfg phase1a.settings%ROWTYPE;
  elem jsonb;
  bcode text;
  qty bigint;
  lck bigint;
  avail bigint;
  src_ts text;
  sid bigint;
  now_txt text := to_char(clock_timestamp() AT TIME ZONE 'UTC','YYYY-MM-DD HH24:MI:SS');
  seen text[] := ARRAY[]::text[];
  upserted integer := 0;
  zeroed integer := 0;
  total_avail bigint := 0;
  replan_queued boolean := false;
  idem text;
  payload text;
  phash text;
BEGIN
  SELECT * INTO STRICT cfg FROM phase1a.settings WHERE tenant='907-2' FOR SHARE;
  IF NOT cfg.enabled OR NOT cfg.app_verified OR NOT EXISTS(
    SELECT FROM public.warehouses WHERE id=cfg.warehouse_id AND code='CZ02' AND is_active
  ) THEN
    RAISE EXCEPTION 'CZ02 settings not active';
  END IF;
  IF items IS NULL OR jsonb_typeof(items) <> 'array' OR jsonb_array_length(items) = 0 THEN
    RAISE EXCEPTION 'empty stock payload';
  END IF;

  PERFORM pg_advisory_xact_lock(9072, 602);

  FOR elem IN SELECT value FROM jsonb_array_elements(items) LOOP
    IF jsonb_typeof(elem) <> 'object' THEN
      RAISE EXCEPTION 'invalid stock element';
    END IF;
    IF coalesce(elem->>'storehouseCode', 'CZ02') <> 'CZ02'
       OR coalesce(elem->>'tenantCode', '907-2') <> '907-2' THEN
      RAISE EXCEPTION 'stock scope mismatch';
    END IF;
    bcode := upper(btrim(coalesce(elem->>'product_sku_barcode', elem->>'productSkuBarcode', '')));
    IF bcode !~ '^[A-Z0-9][A-Z0-9_-]{1,63}$' THEN
      RAISE EXCEPTION 'invalid sku barcode: %', bcode;
    END IF;
    qty := greatest(0, coalesce((elem->>'quantity')::bigint, 0));
    lck := greatest(0, coalesce((elem->>'lock_quantity')::bigint, 0));
    avail := greatest(0, coalesce((elem->>'available_quantity')::bigint, 0));
    src_ts := nullif(btrim(coalesce(elem->>'updated_at', elem->>'updateTime', '')), '');

    SELECT s.id INTO sid
      FROM public.inv_skus s
     WHERE s.is_active IS TRUE
       AND (upper(s.sku_code) = bcode OR upper(coalesce(s.barcode, '')) = bcode)
     ORDER BY (upper(s.sku_code) = bcode) DESC, s.id
     LIMIT 1;

    INSERT INTO public.oms_external_stock(
      warehouse_id, sku_barcode, sku_id, quantity, lock_quantity,
      available_quantity, source_updated_at, synced_at, raw_json
    ) VALUES (
      cfg.warehouse_id, bcode, sid, qty, lck, avail, src_ts, now_txt, elem::text
    )
    ON CONFLICT (warehouse_id, sku_barcode) DO UPDATE SET
      sku_id = EXCLUDED.sku_id,
      quantity = EXCLUDED.quantity,
      lock_quantity = EXCLUDED.lock_quantity,
      available_quantity = EXCLUDED.available_quantity,
      source_updated_at = EXCLUDED.source_updated_at,
      synced_at = EXCLUDED.synced_at,
      raw_json = EXCLUDED.raw_json;

    IF sid IS NOT NULL THEN
      INSERT INTO public.oms_sku_warehouses(
        sku_id, warehouse_id, is_primary, is_enabled, product_type, notes, created_at, updated_at
      ) VALUES (
        sid, cfg.warehouse_id, true, true, 'P', '由捷克02仓 V2 库存同步自动关联', now_txt, now_txt
      )
      ON CONFLICT (sku_id, warehouse_id) DO UPDATE SET
        is_enabled = true,
        updated_at = now_txt;
    END IF;

    seen := array_append(seen, bcode);
    upserted := upserted + 1;
    total_avail := total_avail + avail;
  END LOOP;

  -- Zero out previously synced rows missing from a full snapshot to prevent stale phantom stock.
  UPDATE public.oms_external_stock
     SET quantity = 0,
         lock_quantity = 0,
         available_quantity = 0,
         synced_at = now_txt
   WHERE warehouse_id = cfg.warehouse_id
     AND NOT (sku_barcode = ANY(seen))
     AND (quantity <> 0 OR lock_quantity <> 0 OR available_quantity <> 0);
  GET DIAGNOSTICS zeroed = ROW_COUNT;

  -- 刷新全量快照中持续未出现且已归零商品的同步确认时间，防止下游库存推送将持续 0 库存误判为同步断更超时。
  UPDATE public.oms_external_stock
     SET synced_at = now_txt
   WHERE warehouse_id = cfg.warehouse_id
     AND NOT (sku_barcode = ANY(seen))
     AND quantity = 0
     AND lock_quantity = 0
     AND available_quantity = 0
     AND coalesce(synced_at, '') <> now_txt;

  -- Queue an automatic shortage replan if any open shortage order now has positive CZ02 stock.
  IF EXISTS (
    SELECT 1
      FROM public.oms_order_items oi
      JOIN public.orders o ON o.id = oi.order_id
      JOIN public.oms_order_fulfillment_state st ON st.order_id = o.id
      JOIN public.oms_external_stock es ON es.sku_id = oi.sku_id AND es.warehouse_id = cfg.warehouse_id
     WHERE o.status IN ('processing','offline','partial-shipped')
       AND st.has_shortage IS TRUE
       AND st.aggregate_status = 'stock_shortage'
       AND oi.shortage_qty > 0
       AND es.available_quantity > 0
     LIMIT 1
  ) THEN
    idem := 'restock:' || cfg.warehouse_id::text || ':cz02:' || to_char(clock_timestamp() AT TIME ZONE 'UTC','YYYYMMDDHH24MI');
    payload := json_build_object('warehouse_id', cfg.warehouse_id, 'source', 'phase1a_refresh_stock')::text;
    phash := md5(payload);
    INSERT INTO public.oms_integration_jobs(
      job_type, aggregate_type, aggregate_id, idempotency_key,
      payload_json, payload_hash, status, max_attempts, available_at, created_at, updated_at
    ) VALUES (
      'REPLAN_RESTOCKED_WAREHOUSE', 'warehouse', cfg.warehouse_id::text, idem,
      payload, phash, 'pending', 10, now_txt, now_txt, now_txt
    )
    ON CONFLICT (idempotency_key) DO NOTHING;
    replan_queued := true;
  END IF;

  RETURN jsonb_build_object(
    'synced', upserted,
    'zeroed', zeroed,
    'available_units', total_avail,
    'replan_queued', replan_queued
  );
END $$;
REVOKE ALL ON FUNCTION phase1a.refresh_stock(jsonb) FROM PUBLIC;
GRANT EXECUTE ON FUNCTION phase1a.refresh_stock(jsonb) TO phase1a_ingest;

\ir record.sql
COMMIT;
