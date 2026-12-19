-- Revert only rows inserted by Phase 1A. Keep the isolation views and history roles.
\set ON_ERROR_STOP on
BEGIN;
SET LOCAL lock_timeout='1500ms';
SELECT pg_advisory_xact_lock(9072,601);
UPDATE phase1a.settings SET enabled=false;
COMMIT;
-- A mismatch stops the whole data reversal. Intake remains disabled.
BEGIN;
SET LOCAL lock_timeout='1500ms';
SET LOCAL statement_timeout='15s';
SELECT pg_advisory_xact_lock(9072,601);
DO $$
DECLARE cfg phase1a.settings%ROWTYPE;
BEGIN
 SELECT * INTO STRICT cfg FROM phase1a.settings FOR UPDATE;
 IF cfg.enabled THEN RAISE EXCEPTION 'ingest still enabled'; END IF;
 PERFORM 1 FROM phase1a.receipts r JOIN public.orders o ON o.id=r.order_id
   JOIN public.shipping_logs l ON l.id=r.log_id ORDER BY r.order_id FOR UPDATE OF r,o,l;
 IF EXISTS(
    SELECT FROM phase1a.receipts r LEFT JOIN public.orders o ON o.id=r.order_id
     LEFT JOIN public.shipping_logs l ON l.id=r.log_id
    WHERE o.warehouse_id IS DISTINCT FROM cfg.warehouse_id OR o.woo_id IS DISTINCT FROM r.woo_id
     OR o.source IS DISTINCT FROM r.source OR to_jsonb(l) IS DISTINCT FROM r.log_image
     OR EXISTS (SELECT FROM public.shipping_logs l2 WHERE l2.order_id=r.order_id AND l2.id<>r.log_id)
     OR phase1a.unresolved_oms(r.order_id)
     OR EXISTS (SELECT FROM public.rec_entries e WHERE e.order_id=r.order_id)
     OR EXISTS (SELECT FROM public.rec_sources e WHERE e.order_id=r.order_id)
     OR EXISTS (SELECT FROM public.oms_shipments sh WHERE sh.tracking_number=r.tracking)
     OR EXISTS (SELECT FROM public.rec_orders a WHERE a.order_id=r.order_id)
     OR EXISTS (SELECT FROM public.reconciliation_statement_orders s WHERE s.order_id=r.order_id)
 ) THEN RAISE EXCEPTION 'subsequent edits or settlement detected, manual review required'; END IF;
 -- Preserve exclusion even when the pre-import warehouse was null.
 INSERT INTO phase1a.holds SELECT order_id FROM phase1a.receipts ON CONFLICT DO NOTHING;
 UPDATE public.orders o SET warehouse_id=r.old_warehouse FROM phase1a.receipts r WHERE o.id=r.order_id;
 WITH owned AS (DELETE FROM phase1a.receipts RETURNING log_id)
 DELETE FROM public.shipping_logs l USING owned r WHERE l.id=r.log_id;
END $$;
COMMIT;
