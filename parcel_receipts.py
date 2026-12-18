"""In-process receipt contract for CZ02 and normalized internal carrier evidence.

There is deliberately no warehouse URL, credentials, submission or retry transport.
"""

import json
import re

from flask.testing import FlaskClient
from psycopg.errors import UniqueViolation

import reconciliation_inventory as stock
from parcel_promise import Hold, digest, minor, positive, require
from parcel_store import lab, packages, source, stock_guard, update_progress
from parcel_waybill import claim_receipt
from reconciliation_core import ReconciliationError, dump, rows
from shipping_review import moment, upload_day

PRE = {'accepted': 0, 'picking': 1, 'packed': 2, 'label_ready': 3}
# The CZ02 service assigns a waybill before the warehouse starts picking.
CZ02_PRE = {'accepted': 0, 'label_ready': 1, 'picking': 2, 'packed': 3}
AFTER = {
    'shipped': {'in_transit', 'delivered', 'refused', 'returning', 'returned'},
    'in_transit': {'delivered', 'refused', 'returning', 'returned'},
    'delivered': {'returning', 'returned'},
    'refused': {'returning', 'returned'},
    'returning': {'returned'},
    'returned': set(),
}


def text_key(s):
    return isinstance(s, str) and re.fullmatch('[A-Za-z0-9_.-]{1,96}', s)


def validate(event, oid, p, rule, now):
    require(isinstance(event, dict), 'protocol')
    cz = rule.get('cz02') or {}
    is_cz = cz.get('warehouse') == p['warehouse']
    if is_cz:
        require(p['pool'] == cz.get('pool') and p['service'] in ('inpost_home', 'inpost_locker'), 'owner')
        account = cz['account']
        warehouse = 'CZ02'
    else:
        require(p['service'] == 'dpd_home', 'service')
        account, warehouse = 'local-dpd', str(p['warehouse'])
    require(
        event.get('account') == account
        and event.get('warehouse') == warehouse
        and event.get('pool') == p['pool']
        and event.get('order_id') == oid
        and event.get('reference') == p['ref']
        and event.get('service') == p['service']
        and text_key(event.get('receipt'))
        and text_key(event.get('evidence')),
        'identity',
    )
    require(event.get('currency') == 'PLN' and minor(event.get('cod')) == p['cod'], 'amount')
    require(positive(event.get('revision')), 'revision')
    accepted = moment(event.get('accepted_at'), require_zone=True)
    require(accepted and accepted <= now, 'time')
    uploaded = moment(event.get('uploaded_at'), require_zone=True)
    if event.get('uploaded_at') is not None:
        require(uploaded and uploaded <= accepted, 'time')
    status = event.get('status')
    require(isinstance(status, str) and (status in PRE or status in AFTER or status == 'rejected'), 'status')
    if 'carrier_phase' in event:
        require(
            is_cz
            and (
                (status == 'shipped' and event['carrier_phase'] == 'awaiting_scan')
                or (status in ('shipped', 'in_transit') and event['carrier_phase'] == 'in_transit')
            ),
            'conflict',
        )
    # Manual portal codes can contradict a cached label or a historical dispatch time.
    if is_cz:
        require(not event.get('failMessage'), 'conflict')
        if event.get('statusName'):
            names = {
                '已发货': {'shipped'},
                '配送中': {'in_transit'},
                '已签收': {'delivered'},
                '待发货': PRE,
                '已下单': PRE,
                '拒收': {'refused'},
                '退回': {'returning', 'returned'},
            }
            require(status in names.get(str(event['statusName']), ()), 'conflict')
        require(not event.get('deliverTime') or status in AFTER, 'conflict')
        if event.get('portal_status') is not None:
            allowed = {
                '5': PRE,
                '10': PRE,
                '60': {'shipped'},
                '70': {'in_transit'},
                '80': {'delivered'},
                '90': {'refused', 'returning', 'returned'},
            }
            require(status in allowed.get(str(event['portal_status']), ()), 'conflict')
    tracking = event.get('tracking')
    require(tracking is None or (text_key(tracking) and tracking == tracking.upper()), 'tracking')
    if status in AFTER:
        dispatched = moment(event.get('dispatched_at'), require_zone=True)
        require(
            tracking
            and dispatched
            and accepted <= dispatched <= now
            and text_key(event.get('dispatch_proof')),
            'proof',
        )
    else:
        require(not event.get('dispatch_proof') and not event.get('dispatched_at'), 'proof')
    require(status != 'label_ready' or tracking, 'tracking')
    # Do not persist free-form provider data or treat a COD, status or label as cash.
    evidence = {
        k: event[k]
        for k in (
            'account',
            'warehouse',
            'pool',
            'order_id',
            'reference',
            'service',
            'receipt',
            'evidence',
            'currency',
            'cod',
            'revision',
            'accepted_at',
            'uploaded_at',
            'portal_status',
            'carrier_phase',
            'status',
            'tracking',
            'dispatched_at',
            'dispatch_proof',
        )
        if k in event
    }
    planned = upload_day(uploaded) if is_cz and uploaded else None
    return evidence, planned


def consume(conn, oid, p):
    items = rows(
        conn,
        """SELECT i.id,i.sku_id,i.allocated_qty,i.fulfilled_qty,i.cancelled_qty,o.woo_line_item_id
           FROM oms_fulfillment_items i JOIN oms_order_items o ON i.order_item_id=o.id
           WHERE i.fulfillment_id=? AND o.order_id=? ORDER BY i.sku_id,i.id FOR UPDATE OF i""",
        (p['fulfillment_id'], oid),
    )
    processed = set()
    wid = p['warehouse']
    for item in items:
        key = item['woo_line_item_id']
        qty = p['items'].get(key)
        if not qty:
            continue
        require(
            key not in processed
            and item['allocated_qty'] - item['fulfilled_qty'] - item['cancelled_qty'] >= qty,
            'quantity',
        )
        current = stock_guard(conn, wid, item['sku_id'])
        require(current['reserved'] >= qty, 'stock')
        lots = rows(
            conn,
            """SELECT s.reserved,r.reserved AS batch_reserved,b.qty_remaining,s.snapshot
              FROM rec_sources s JOIN rec_batches r ON r.batch_id=s.batch_id JOIN inv_batches b ON b.id=r.batch_id
              WHERE s.fulfillment_item_id=? AND s.order_id=? AND b.warehouse_id=? AND b.sku_id=?
              ORDER BY b.id FOR UPDATE""",
            (item['id'], oid, wid, item['sku_id']),
        )
        require(
            sum(l['reserved'] for l in lots) >= qty
            and all(
                0 <= l['reserved'] <= l['batch_reserved'] <= l['qty_remaining']
                and json.loads(l['snapshot'])['pool']['id'] == p['pool']
                for l in lots
            ),
            'stock',
        )
        require(stock.ship(conn, dict(order_id=oid, warehouse_id=wid), item, p['ref'], qty), 'stock')
        conn.execute(
            'UPDATE oms_fulfillment_items SET fulfilled_qty=fulfilled_qty+? WHERE id=?', (qty, item['id'])
        )
        processed.add(key)
    require(processed == set(p['items']), 'quantity')


def apply(conn, oid, p, e, day):
    ref = p['ref']
    head = conn.execute('SELECT * FROM parcel_receipt_heads WHERE ref=?', (ref,)).fetchone()
    old = None
    if head:
        require((head['account_key'], head['receipt_key']) == (e['account'], e['receipt']), 'rebound')
        latest = conn.execute(
            'SELECT * FROM parcel_observations WHERE ref=? ORDER BY revision DESC LIMIT 1', (ref,)
        ).fetchone()
        old = json.loads(latest['evidence'])
        if latest['revision'] > e['revision']:
            return 'stale'
        if latest['revision'] == e['revision']:
            require(latest['body_hash'] == digest(e), 'conflict')
            return 'repeat'
        require(old['accepted_at'] == e['accepted_at'] and old['status'] == p['status'], 'conflict')
        require(old.get('uploaded_at') == e.get('uploaded_at'), 'conflict')
        if old.get('carrier_phase') == 'in_transit' and e['status'] == 'shipped':
            require(e.get('carrier_phase') == 'in_transit', 'regression')
        if old['status'] in AFTER:
            require(
                old['dispatched_at'] == e.get('dispatched_at')
                and old['dispatch_proof'] == e.get('dispatch_proof'),
                'proof',
            )
    else:
        require(p['status'] == 'label_pending', 'status')
        conn.execute(
            """INSERT INTO parcel_receipt_heads(ref,account_key,receipt_key,accepted_at,planned_day)
                VALUES (?,?,?,?,?)""",
            (ref, e['account'], e['receipt'], e['accepted_at'], day),
        )
    status, prev = e['status'], p['status']
    stages = CZ02_PRE if e['warehouse'] == 'CZ02' else PRE
    require(not p['tracking_number'] or e.get('tracking') == p['tracking_number'], 'tracking')
    if e['warehouse'] == 'CZ02' and e.get('tracking'):
        claim_receipt(conn, ref, e['tracking'])
    require(
        prev == 'label_pending'
        or prev == status
        or (prev in stages and (status not in stages or stages[status] >= stages[prev]))
        or status in AFTER.get(prev, set()),
        'regression',
    )
    conn.execute(
        """INSERT INTO parcel_observations(ref,revision,evidence,body_hash) VALUES (?,?,?,?)""",
        (ref, e['revision'], dump(e), digest(e)),
    )
    conn.execute(
        """UPDATE oms_shipments SET status=?, tracking_number=?,
              shipped_at=COALESCE(shipped_at,?),tracking_source='lab' WHERE id=?""",
        (status, e.get('tracking'), e.get('dispatched_at'), ref),
    )
    if status in AFTER and prev not in AFTER:
        consume(conn, oid, p)
    return update_progress(conn, oid)


def observe(conn, oid, ref, rule, event, *, now, unavailable=None):
    """Recheck and lock the source against the frozen promise after the test lookup."""
    _, order = source(conn, oid, rule)
    group = packages(conn, oid, order, rule, reconciling=True)
    p = next((p for p in group if p['ref'] == ref), None)
    require(p and p['status'] != 'cancelled', 'identity')
    check = conn.execute('SELECT reason FROM parcel_checks WHERE ref=?', (ref,)).fetchone()
    if check and check[0] != 'unavailable':
        return dict(status='hold', reason=check[0])
    try:
        with conn._raw.transaction():
            require(not unavailable, 'unavailable')
            e, day = validate(event, oid, p, rule, now)
            created = moment(order['date_created_gmt'])
            require(
                created and moment(e.get('uploaded_at') or e['accepted_at'], require_zone=True) >= created,
                'time',
            )
            result = apply(conn, oid, p, e, day)
            if result != 'stale':
                conn.execute('DELETE FROM parcel_checks WHERE ref=?', (ref,))
            return dict(status=result, planned_day=day.isoformat() if day else None)
    except (Hold, UniqueViolation, ReconciliationError) as exc:
        reason = (
            str(exc)
            if isinstance(exc, Hold)
            else ('duplicate' if isinstance(exc, UniqueViolation) else 'stock')
        )
        conn.execute(
            """INSERT INTO parcel_checks(ref,reason) VALUES (?,?)
                  ON CONFLICT(ref) DO UPDATE SET reason=excluded.reason,recorded_at=now()""",
            (ref, reason),
        )
        return dict(status='hold', reason=reason)


def poll_cz02(conn, client, oid, ref, rule, *, now):
    """Only an in-process Flask test double may supply the synthetic HTTP response."""
    lab(conn)
    require(isinstance(client, FlaskClient) and client.application.testing and text_key(ref), 'transport')
    mapped = conn.execute(
        'SELECT warehouse_id FROM parcel_choices WHERE ref=? AND order_id=?', (ref, oid)
    ).fetchone()
    require(mapped and mapped[0] == (rule.get('cz02') or {}).get('warehouse'), 'warehouse')
    try:
        result = client.get('/mock/cz02/receipts/' + ref, follow_redirects=False)
        body = result.get_json(silent=True) if result.status_code == 200 else None
    except (TimeoutError, ConnectionError):
        body = None
    ok = isinstance(body, dict) and body.get('ok') is True
    return observe(conn, oid, ref, rule, body.get('data') if ok else None, now=now, unavailable=not ok)
