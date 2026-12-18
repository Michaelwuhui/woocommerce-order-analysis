"""PostgreSQL parcel pilot. The caller owns the transaction. No post-commit actions."""

from collections import Counter, defaultdict
import json
import re

import reconciliation_inventory as stock
from fulfillment_service import sync_order_items
from parcel_promise import Hold, clean, digest, positive, progress, promises, require
from reconciliation_core import ReconciliationError, dump, order_config, rows
from shipping_review import parse
from site_connection_service import lock_active_sites
from sync_order_versions import revision


def lab(conn):
    if not hasattr(conn, '_raw'):
        raise PermissionError('PostgreSQL test database required')
    db, addr = conn.execute('SELECT current_database(),host(inet_server_addr())').fetchone()
    if addr != '127.0.0.1' or db not in ('woo_parcels_test_lab', 'woo_preview_test_synthetic'):
        raise PermissionError('Synthetic parcel pilot only')


def identity(conn, oid, rule):
    lab(conn)
    require(re.fullmatch('[1-9][0-9]{0,15}-[1-9][0-9]{0,17}', oid), 'identity')
    site, woo = map(int, oid.split('-'))
    require(re.fullmatch(r'https://[a-z0-9-]+\.invalid', rule.get('url', '')), 'scope')
    lock_active_sites(conn, [site])
    sites = rows(conn, 'SELECT id,country FROM sites WHERE url=? FOR SHARE', (rule['url'],))
    require(sites == [dict(id=site, country='PL')], 'identity')
    return site, woo


# Keep the same fields for frozen-plan verification in the read-only stock view.
ORDER_SELECT = """
        SELECT id,woo_id,source,date_created_gmt,date_modified_gmt,date_modified,status,currency,total::text AS total,
               payment_method,date_paid,date_paid_gmt,transaction_id,set_paid,warehouse_id,shipping,billing,
               meta_data,shipping_lines,line_items,refunds,is_undelivered,is_problem_return,
               delivery_confirmed,carrier_status,order_key,customer_note
        FROM orders WHERE id=? AND source=? AND woo_id=?
    """


def source(conn, oid, rule):
    site, woo = identity(conn, oid, rule)
    result = conn.execute(ORDER_SELECT + ' FOR UPDATE', (oid, rule['url'], woo)).fetchone()
    require(result, 'identity')
    return site, dict(result)


def policy(conn, oid, rule):
    cfg = order_config(conn, oid)
    require(cfg and cfg.get('currency') == 'PLN', 'ownership')
    return digest([rule, cfg])


def note(conn, oid, reason, order):
    stamp = revision(order)
    conn.execute(
        """INSERT INTO parcel_review(order_id,reason,observed_version) VALUES (?,?,?)
        ON CONFLICT(order_id) DO UPDATE SET reason=excluded.reason,observed_version=excluded.observed_version,
        recorded_at=now()""",
        (oid, reason, stamp.isoformat() if stamp else None),
    )
    return dict(status='hold', reason=reason)


def prior_activity(conn, oid):
    # A manual upload may be discovered after a reservation or before a history import.
    if conn.execute("SELECT to_regclass('public.cz02_review_receipts')").fetchone()[0]:
        require(
            not conn.execute("SELECT 1 FROM cz02_review_receipts WHERE site_order_key=?", (oid,)).fetchone(),
            'manual_upload',
        )
    return conn.execute(
        """SELECT 1 FROM shipping_logs WHERE order_id=?
          UNION ALL SELECT 1 FROM external_operations WHERE order_id=? AND operation_type='ship_order'
          UNION ALL SELECT 1 FROM inv_order_state WHERE order_id=? AND inv_state<>'none'
          UNION ALL SELECT 1 FROM inv_movements WHERE order_id=? AND ref_type IS DISTINCT FROM 'rec_source'
          LIMIT 1""",
        (oid,) * 4,
    ).fetchone()


def check_new(conn, oid):
    require(not conn.execute('SELECT 1 FROM parcel_history WHERE order_id=?', (oid,)).fetchone(), 'history')
    require(not prior_activity(conn, oid), 'prior_activity')
    require(
        not conn.execute(
            """SELECT 1 FROM oms_order_fulfillment_state WHERE order_id=?
        UNION ALL SELECT 1 FROM oms_fulfillments WHERE order_id=?
        UNION ALL SELECT 1 FROM rec_sources WHERE order_id=?
        UNION ALL SELECT 1 FROM oms_order_items WHERE order_id=?
        UNION ALL SELECT 1 FROM rec_entries WHERE order_id=? LIMIT 1""",
            (oid,) * 5,
        ).fetchone(),
        'prior_activity',
    )


def mapped_items(conn, site, order):
    expected = {}
    for line in parse(order['line_items'], list):
        product, variant = line.get('product_id'), line.get('variation_id', 0)
        require(
            positive(product)
            and type(variant) is int
            and 0 <= variant < 2**63
            and isinstance(line.get('sku'), str)
            and line['sku'].strip(),
            'mapping',
        )
        mapped = rows(
            conn,
            """SELECT m.sku_id,m.wc_sku,m.qty_per_item FROM inv_site_sku_map m
            JOIN inv_skus s ON s.id=m.sku_id WHERE m.site_id=? AND m.wc_product_id=? AND m.wc_variation_id=?
            AND m.is_active AND s.is_active FOR SHARE""",
            (site, product, variant),
        )
        require(
            len(mapped) == 1 and mapped[0]['wc_sku'] == line['sku'] and mapped[0]['qty_per_item'] == 1,
            'mapping',
        )
        expected[str(line['id'])] = mapped[0]['sku_id']
    items = {r['woo_line_item_id']: r for r in sync_order_items(conn, order['id'])}
    require({key: r['sku_id'] for key, r in items.items()} == expected, 'mapping')
    return items


def stock_guard(conn, wid, sku):
    available = stock.lock_stock(conn, wid, sku)
    require(0 <= available['reserved'] <= available['on_hand'], 'stock')
    return available


def allocate(conn, oid, parcels, items):
    # One native fulfillment per warehouse per revision. One or more parcels may share it.
    counts = Counter()
    pools = {}
    for p in parcels:
        wid = p['warehouse']
        for key, qty in p['items'].items():
            counts[wid, key] += qty
            require(pools.setdefault((wid, key), p['pool']) == p['pool'], 'ownership')
    totals = Counter()
    for (wid, key), qty in counts.items():
        totals[wid, items[key]['sku_id']] += qty
    for (wid, sku), qty in sorted(totals.items()):
        require(
            conn.execute(
                """SELECT 1 FROM warehouses w JOIN oms_sku_warehouses m ON m.warehouse_id=w.id
                WHERE w.id=? AND w.is_active AND m.sku_id=? AND m.is_enabled FOR SHARE""",
                (wid, sku),
            ).fetchone(),
            'mapping',
        )
        current = stock_guard(conn, wid, sku)
        require(current['on_hand'] - current['reserved'] >= qty, 'stock')
    conn.execute(
        "INSERT INTO oms_order_fulfillment_state(order_id,revision,aggregate_status) VALUES (?,1,'reserved')",
        (oid,),
    )
    fulfillment = {}
    for (wid, key), qty in sorted(counts.items()):
        if wid not in fulfillment:
            fid = f'lab-{oid}-w{wid}'
            fulfillment[wid] = fid
            conn.execute(
                """INSERT INTO oms_fulfillments(id,order_id,warehouse_id,revision,status,idempotency_key)
                VALUES (?,?,?,1,'reserved',?)""",
                (fid, oid, wid, fid),
            )
        item = items[key]
        row = conn.execute(
            """INSERT INTO oms_fulfillment_items(fulfillment_id,order_item_id,sku_id,allocated_qty,sku_code_snapshot)
                VALUES (?,?,?,?,?) RETURNING id""",
            (fulfillment[wid], item['id'], item['sku_id'], qty, item['wc_sku']),
        ).fetchone()
        require(
            stock.reserve(conn, oid, row[0], wid, item['sku_id'], qty, pool_id=pools[wid, key]), 'ownership'
        )
        # Check the frozen pool on every source, even when the same SKU is held by several owners.
        origins = rows(
            conn, 'SELECT snapshot, reserved FROM rec_sources WHERE fulfillment_item_id=?', (row[0],)
        )
        require(
            sum(r['reserved'] for r in origins) == qty
            and all(json.loads(r['snapshot'])['pool']['id'] == pools[wid, key] for r in origins),
            'ownership',
        )
        conn.execute('UPDATE oms_order_items SET allocated_qty=allocated_qty+? WHERE id=?', (qty, item['id']))
    for p in parcels:
        conn.execute(
            """INSERT INTO oms_shipments(id,fulfillment_id,carrier_slug,status,woo_sync_status,notification_status)
            VALUES (?,?,?,'label_pending','disabled','disabled')""",
            (p['ref'], fulfillment[p['warehouse']], p['service'].split('_')[0]),
        )
        conn.execute(
            """INSERT INTO parcel_choices(ref,order_id,shipping_line,warehouse_id,service,cod_minor,promise)
              VALUES (?,?,?,?,?,?,?)""",
            (p['ref'], oid, p['line'], p['warehouse'], p['service'], p['cod'], dump(p)),
        )


def split_key(conn, order, rule, parcels):
    if order['payment_method'] != 'cod' or len({p['warehouse'] for p in parcels}) < 2:
        return None
    routes = sorted({f"{p['warehouse']}/{p['service']}" for p in parcels})
    capability = rule['packages'].get('cross_cod')
    require(
        isinstance(capability, dict)
        and capability.get('routes') == routes
        and capability.get('confirmed') is True
        and clean(capability.get('evidence')),
        'cross_capability',
    )
    return digest([order, policy(conn, order['id'], rule), sorted(parcels, key=lambda p: p['ref'])])


def reviewer_access(conn, site, rule, reviewer, parcels):
    from shipping_review_store import scope
    from parcel_preview import can_export

    require(reviewer.is_authenticated and reviewer.id in rule['packages'].get('reviewers', []), 'reviewer')
    access, _ = scope(conn, reviewer, {site: rule})
    require(
        site in access
        and all(
            p['warehouse'] in access[site]['allowed'] and can_export(conn, reviewer, p['warehouse'])
            for p in parcels
        ),
        'reviewer',
    )


def approve_split(conn, oid, rule, assignments, *, reviewer, freight_party, decision_ref):
    """Internal test operator, separate from Woo input. No stock or order mutation."""
    site, order = source(conn, oid, rule)
    check_new(conn, oid)
    parcels = promises(order, rule, assignments)
    key = split_key(conn, order, rule, parcels)
    require(key and clean(decision_ref), 'review_evidence')
    reviewer_access(conn, site, rule, reviewer, parcels)
    require(
        conn.execute("SELECT 1 FROM rec_objects WHERE id=? AND kind='party'", (freight_party,)).fetchone(),
        'freight_party',
    )
    conn.execute(
        """INSERT INTO parcel_split_reviews(order_id,plan_hash,reviewer_id,freight_party,decision_ref)
                   VALUES (?,?,?,?,?)""",
        (oid, key, reviewer.id, freight_party, decision_ref),
    )


def check_split(conn, site, order, rule, parcels):
    from types import SimpleNamespace

    key = split_key(conn, order, rule, parcels)
    if not key:
        return
    record = conn.execute(
        """SELECT r.plan_hash,u.id,u.username,u.name,u.role
        FROM parcel_split_reviews r JOIN users u ON u.id=r.reviewer_id
        WHERE r.order_id=? ORDER BY r.id DESC LIMIT 1""",
        (order['id'],),
    ).fetchone()
    require(record and record['plan_hash'] == key, 'split_review')
    reviewer_access(conn, site, rule, SimpleNamespace(**dict(record), is_authenticated=True), parcels)


def reserve(conn, oid, rule, assignments):
    """Lock the parent first. Savepoints roll back ALL reservations and leave a private reason."""
    site, order = source(conn, oid, rule)
    if conn.execute(
        "SELECT 1 FROM parcel_review WHERE order_id=? AND reason='desk_deferred'", (oid,)
    ).fetchone():
        return dict(status='hold', reason='desk_deferred')
    try:
        with conn._raw.transaction():
            existing = conn.execute('SELECT * FROM parcel_plans WHERE order_id=?', (oid,)).fetchone()
            key = policy(conn, oid, rule)
            if existing:
                require(
                    existing['source_hash'] == digest(order) and existing['policy_hash'] == key, 'changed'
                )
                require(existing['assignment_hash'] == digest(assignments), 'frozen')
                return dict(status='repeat')
            check_new(conn, oid)
            parcels = promises(order, rule, assignments)
            check_split(conn, site, order, rule, parcels)
            conn.execute(
                """INSERT INTO parcel_plans(order_id,site_id,source_hash,policy_hash,assignment_hash,source_version,choice_hash)
                            VALUES (?,?,?,?,?,?,?)""",
                (
                    oid,
                    site,
                    digest(order),
                    key,
                    digest(assignments),
                    revision(order).isoformat(),
                    digest(sorted(parcels, key=lambda p: p['ref'])),
                ),
            )
            allocate(conn, oid, parcels, mapped_items(conn, site, order))
            conn.execute('DELETE FROM parcel_review WHERE order_id=?', (oid,))
            return dict(status='reserved', refs=[p['ref'] for p in parcels])
    except Hold as error:
        return note(conn, oid, str(error), order)
    except ReconciliationError:
        return note(conn, oid, 'batch_or_contract', order)


def packages(conn, oid, order, rule, *, reconciling=False):
    frozen = conn.execute('SELECT * FROM parcel_plans WHERE order_id=?', (oid,)).fetchone()
    require(
        frozen
        and frozen['source_hash'] == digest(order)
        and frozen['policy_hash'] == policy(conn, oid, rule),
        'changed',
    )
    require(not prior_activity(conn, oid), 'prior_activity')
    require(not conn.execute('SELECT 1 FROM parcel_review WHERE order_id=?', (oid,)).fetchone(), 'review')
    if not reconciling:
        require(
            not conn.execute(
                """SELECT 1 FROM parcel_choices p JOIN parcel_checks r ON p.ref=r.ref
                       WHERE p.order_id=?""",
                (oid,),
            ).fetchone(),
            'unknown',
        )
    current = rows(
        conn,
        """SELECT p.promise,p.ref,p.warehouse_id,p.cod_minor,p.service,s.status,s.tracking_number,s.fulfillment_id
          FROM parcel_choices p
          JOIN oms_shipments s ON s.id=p.ref JOIN oms_fulfillments f ON f.id=s.fulfillment_id
          JOIN oms_order_fulfillment_state st ON st.order_id=p.order_id
          WHERE p.order_id=? AND f.order_id=p.order_id AND f.warehouse_id=p.warehouse_id AND f.revision=st.revision
            AND st.manual_review=0 AND NOT st.has_shortage
          ORDER BY p.ref FOR UPDATE OF s,f,st""",
        (oid,),
    )
    require(len(current) == len(parse(order['shipping_lines'], list)), 'mismatch')
    promises_frozen = [json.loads(r['promise']) for r in current]
    require(digest(promises_frozen) == frozen['choice_hash'], 'changed')
    if not reconciling:
        check_split(conn, frozen['site_id'], order, rule, promises_frozen)
    parcels = []
    for p, r in zip(promises_frozen, current):
        require(
            (p['ref'], p['warehouse'], p['cod'], p['service'])
            == (r['ref'], r['warehouse_id'], r['cod_minor'], r['service']),
            'changed',
        )
        require(r['fulfillment_id'] == f"lab-{oid}-w{p['warehouse']}", 'mismatch')
        parcels.append(dict(p, **{k: r[k] for k in ('status', 'tracking_number', 'fulfillment_id')}))
    verify_allocations(conn, oid, parcels)
    return parcels


def verify_allocations(conn, oid, parcels, *, read_only=False):
    """Check legacy OMS and lot counters again before releasing, printing or consuming."""
    expected = defaultdict(Counter)
    owners = {}
    for p in parcels:
        for line, quantity in p['items'].items():
            key = (p['warehouse'], line)
            owners[key] = p['pool']
            expected[key]['quantity'] += quantity
            state = p['status']
            if state == 'cancelled':
                expected[key]['cancelled'] += quantity
            elif state in ('shipped', 'delivered', 'in_transit', 'returned', 'returning', 'refused'):
                expected[key]['shipped'] += quantity
            else:
                require(
                    state in ('label_pending', 'label_ready', 'accepted', 'picking', 'packed', 'rejected'),
                    'status',
                )
                expected[key]['reserved'] += quantity
    found = defaultdict(Counter)
    for r in rows(
        conn,
        """SELECT f.warehouse_id,o.woo_line_item_id,i.allocated_qty,i.fulfilled_qty,i.cancelled_qty,
                s.snapshot,s.quantity,s.reserved,s.shipped,b.qty_remaining,r.reserved AS lot_reserved,r.pool_id
            FROM oms_fulfillments f JOIN oms_fulfillment_items i ON i.fulfillment_id=f.id
            JOIN oms_order_items o ON o.id=i.order_item_id AND o.order_id=f.order_id
            JOIN rec_sources s ON s.fulfillment_item_id=i.id AND s.order_id=f.order_id
            JOIN inv_batches b ON b.id=s.batch_id AND b.warehouse_id=f.warehouse_id AND b.sku_id=i.sku_id
            JOIN rec_batches r ON r.batch_id=b.id WHERE f.order_id=?
            ORDER BY f.warehouse_id,i.sku_id,i.id,b.id"""
        + ('' if read_only else ' FOR SHARE OF i,s'),
        (oid,),
    ):
        key = r['warehouse_id'], r['woo_line_item_id']
        require(
            key in expected and r['pool_id'] == owners[key] == json.loads(r['snapshot'])['pool']['id'],
            'ownership',
        )
        require(
            (r['allocated_qty'], r['fulfilled_qty'], r['cancelled_qty'])
            == (expected[key]['quantity'], expected[key]['shipped'], expected[key]['cancelled']),
            'quantity',
        )
        require(0 <= r['reserved'] <= r['lot_reserved'] <= r['qty_remaining'], 'stock')
        for field in ('quantity', 'reserved', 'shipped'):
            found[key][field] += r[field]
    require(
        set(found) == set(expected)
        and all(
            found[key][field] == expected[key][field]
            for key in found
            for field in ('quantity', 'reserved', 'shipped')
        ),
        'quantity',
    )


def update_progress(conn, oid):
    grouped = defaultdict(list)
    for r in rows(
        conn,
        """SELECT f.id,s.status FROM oms_fulfillments f JOIN oms_shipments s ON s.fulfillment_id=f.id
                            WHERE f.order_id=?""",
        (oid,),
    ):
        grouped[r['id']].append(r['status'])
    for fid, states in grouped.items():
        conn.execute('UPDATE oms_fulfillments SET status=? WHERE id=?', (progress(states), fid))
    overall = progress(s for states in grouped.values() for s in states)
    conn.execute('UPDATE oms_order_fulfillment_state SET aggregate_status=? WHERE order_id=?', (overall, oid))
    return overall


def release(conn, oid, rule):
    """Release the full unsubmitted order. An in-flight parcel requires investigation."""
    _, order = source(conn, oid, rule)
    with conn._raw.transaction():
        parcels = packages(conn, oid, order, rule)
        if all(p['status'] == 'cancelled' for p in parcels):
            return 'repeat'
        require(
            all(p['status'] == 'label_pending' and not p['tracking_number'] for p in parcels), 'in_flight'
        )
        for wid, fid in sorted({(p['warehouse'], p['fulfillment_id']) for p in parcels}):
            f = dict(id=fid, warehouse_id=wid, order_id=oid)
            for r in rows(
                conn,
                'SELECT sku_id,SUM(allocated_qty) AS qty FROM oms_fulfillment_items WHERE fulfillment_id=? GROUP BY sku_id ORDER BY sku_id',
                (fid,),
            ):
                require(stock_guard(conn, wid, r['sku_id'])['reserved'] >= r['qty'], 'stock')
            require(stock.release(conn, f), 'ownership')
            conn.execute(
                'UPDATE oms_fulfillment_items SET cancelled_qty=allocated_qty WHERE fulfillment_id=?', (fid,)
            )
            conn.execute("UPDATE oms_shipments SET status='cancelled' WHERE fulfillment_id=?", (fid,))
        conn.execute('UPDATE oms_order_items SET allocated_qty=0 WHERE order_id=?', (oid,))
        return update_progress(conn, oid)
