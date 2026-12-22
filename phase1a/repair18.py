"""One separately reviewed historical batch. No wall-clock scheduler and no remote mutations."""

import argparse
from collections import Counter
import csv
import datetime as dt
import hashlib
import hmac
import json
import os
from pathlib import Path
import sys

import psycopg
from psycopg.rows import dict_row
from psycopg.types.json import Jsonb

import core as c
import sync

HERE = Path(__file__).resolve().parent
WINDOW = (c.START, dt.date(2026, 12, 19))
CHECK = (HERE / 'inspect_legacy.sql').read_text('utf8')
EXPECTED = dict(orders=18, tasks=20, lines=34, releases=23, units=26, shortages=10)


def require(condition, reason):
    if not condition:
        raise ValueError(reason)


def digest(value):
    return hashlib.sha256(
        json.dumps(
            value, sort_keys=True, ensure_ascii=False, separators=(',', ':'), allow_nan=False
        ).encode()
    ).hexdigest()


def pin(d, row):
    # Freeze identity, original fulfillment revisions, inventory references and remote evidence.
    keys = ('oid', 'revision', 'state_time', 'reason_hash', 'aggregate', 'tasks', 'lines', 'moves')
    return digest(
        [
            d['ref'],
            d['order']['id'],
            d['site'],
            d['order']['woo_id'],
            d['way'],
            d['inv']['outboundTime'],
            {k: row[k] for k in keys},
        ]
    )


def verify_tracking(row, way):
    numbers, providers = [], []
    for entry in row['tracking'] or ():
        key, value = entry['key'], entry['value']
        if key == '_wc_shipment_tracking_items':
            require(isinstance(value, list) and len(value) == 1, 'mixed remote package')
            numbers.append(value[0]['tracking_number'])
            providers.append(value[0]['tracking_provider'])
        elif key in ('tracking_number', '_tracking_number'):
            numbers.append(value)
        elif key == '_tracking_provider':
            providers.append(value)
        else:
            raise ValueError('unknown tracking evidence')
    require(
        all(n == way for n in numbers)
        and all(p in ('inpost', 'inpost-paczkomaty') for p in providers)
        and (numbers or (not providers and row['status'] not in ('shipped', 'completed'))),
        'other or missing remote waybill',
    )


def review(decisions, rows, pins):
    selected = {d['order']['id']: d for d in decisions if digest(d['ref']) in pins and d['order']}
    require(
        len(selected) == len(rows) == len(pins) > 0 and {r['oid'] for r in rows} == set(selected),
        'batch drift',
    )
    stock, needed = {}, Counter()
    totals = dict.fromkeys(EXPECTED, 0)
    for row in rows:
        d = selected[row['oid']]
        require(
            d['reasons'] == ['owned_elsewhere']
            and d['order']['financial_hold']
            and not d['order']['has_log']
            and row['wh'] is None
            and d['order']['warehouse_id'] is None
            and row['status'] == d['order']['status']
            and row['blocked'] is False,
            'shipment or settlement hold',
        )
        require(pin(d, row) == pins[digest(d['ref'])], 'identity or version drift')
        verify_tracking(row, d['way'])
        require(
            row['completion'] == 'not_ready'
            and row['aggregate'] in ('allocated', 'stock_shortage')
            and row['has_shortage'] == (row['aggregate'] == 'stock_shortage') == (row['shortage'] > 0)
            and row['manual_review'] == int(row['has_shortage']),
            'plan state',
        )
        totals['orders'] += 1
        totals['shortages'] += row['shortage']
        tasks = {t['id']: t for t in row['tasks']}
        require(tasks and {i['task'] for i in row['lines']} == set(tasks), 'item coverage')
        for t in tasks.values():
            require(
                t['empty'] is True
                and t['wh'] in (1, 10)
                and t['revision'] == row['revision']
                and t['status'] == ('stock_shortage' if row['has_shortage'] else 'ready_to_pick'),
                'not an inactive legacy placeholder',
            )
            totals['tasks'] += 1
        moves = row['moves'] or []
        expected = {}
        for i in row['lines']:
            require(
                i['intact'] is True and i['qty'] > 0 and i['wh'] == tasks[i['task']]['wh'],
                'allocation drift',
            )
            totals['lines'] += 1
            if i['wh'] == 10:
                expected[str(i['id']) + ':reserve'] = (i['sku'], i['qty'])
                needed[i['sku']] += i['qty']
        require(len(expected) == len(moves), 'reservation count')
        for m in moves:
            require(
                m['valid'] is True
                and m['wh'] == 10
                and expected.pop(m['ref'], None) == (m['sku'], m['qty']),
                'reservation origin',
            )
            totals['releases'] += 1
            totals['units'] += m['qty']
        for s in row['stock'] or ():
            require(
                stock.setdefault(s['sku'], s) == s and s['on_hand'] >= s['reserved'] == s['history'],
                'inventory ledger mismatch',
            )
    require(
        set(stock) == set(needed) and all(stock[k]['reserved'] >= q for k, q in needed.items()),
        'insufficient reservation balance',
    )
    # No raw order, waybill or contact data is printed or persisted to the audit.
    snapshots = [{k: v for k, v in r.items() if k != 'tracking'} for r in rows]
    return dict(
        totals=totals,
        review=digest([pins, rows]),
        snapshots=snapshots,
        selected=selected,
        stock=stock,
        needed=needed,
    )


def lock_rows(db, ids):
    # Acquire the same locks as the journal and current shipping paths. No DDL or table locks.
    require(db.execute('select pg_try_advisory_xact_lock(9072,601) ok').fetchone()['ok'], 'ingest active')
    for oid in sorted(ids):
        db.execute('select pg_advisory_xact_lock(1936222576,hashtext(%s))', (oid,))
    for table, field, key in (
        ('orders', 'id', 'id'),
        ('oms_order_fulfillment_state', 'order_id', 'order_id'),
        ('oms_fulfillments', 'order_id', 'id'),
        ('oms_order_items', 'order_id', 'id'),
        ('inv_movements', 'order_id', 'id'),
    ):
        db.execute(
            f'SELECT {key} FROM public.{table} WHERE {field}=ANY(%s) ORDER BY {key} FOR UPDATE', (ids,)
        )
    for table, key in (('oms_fulfillment_items', 'id'), ('oms_fulfillment_financials', 'fulfillment_id')):
        db.execute(
            f"""SELECT {key} FROM public.{table} WHERE fulfillment_id IN
                   (SELECT id FROM public.oms_fulfillments WHERE order_id=ANY(%s)) ORDER BY {key} FOR UPDATE""",
            (ids,),
        )
    db.execute(
        """SELECT sku_id FROM public.inv_stock WHERE warehouse_id=10 AND sku_id IN
        (SELECT i.sku_id FROM public.oms_fulfillments f JOIN public.oms_fulfillment_items i
         ON i.fulfillment_id=f.id WHERE f.order_id=ANY(%s) AND f.warehouse_id=10) ORDER BY sku_id FOR UPDATE""",
        (ids,),
    )


def release(db, oid, item):
    # Same release keys and before/after fields as inv_common.record_movement. No restock job.
    row = db.execute(
        """WITH changed AS (
        UPDATE public.inv_stock SET reserved=reserved-%s,updated_at=to_char(now() AT TIME ZONE 'UTC','YYYY-MM-DD HH24:MI:SS')
        WHERE warehouse_id=10 AND sku_id=%s AND reserved>=%s AND on_hand>=reserved
        RETURNING warehouse_id,sku_id,on_hand,reserved)
      INSERT INTO public.inv_movements(warehouse_id,sku_id,movement_type,qty_delta,reserved_delta,
        qty_before,qty_after,reserved_before,reserved_after,ref_type,ref_id,order_id,operator_name,note)
      SELECT warehouse_id,sku_id,'release',0,-%s,on_hand,on_hand,reserved+%s,reserved,
          'oms_fulfillment_item',%s,%s,session_user,'CZ02 confirmed dispatch: retire legacy reservation'
      FROM changed RETURNING id""",
        (
            item['qty'],
            item['sku'],
            item['qty'],
            item['qty'],
            item['qty'],
            str(item['id']) + ':release',
            oid,
        ),
    ).fetchone()
    require(row, 'release failed')
    return row['id']


def apply_review(db, plan, confirmation):
    require(
        db.info.transaction_status == psycopg.pq.TransactionStatus.INTRANS
        and db.execute("show transaction_isolation").fetchone()['transaction_isolation'] == 'serializable',
        'requires atomic serializable transaction',
    )
    require(hmac.compare_digest(plan['review'], confirmation), 'review changed')
    for row in plan['snapshots']:
        oid = row['oid']
        d = plan['selected'][oid]
        releases = [release(db, oid, i) for i in row['lines'] if i['wh'] == 10]
        db.execute(
            """INSERT INTO phase1a.retired(order_id,review,before_image,releases)
                      VALUES (%s,%s,%s,%s)""",
            (oid, confirmation, Jsonb(row), Jsonb(releases)),
        )
        for t in row['tasks']:
            n = db.execute(
                """UPDATE public.oms_fulfillments SET status='cancelled',row_version=row_version+1,
                cancelled_at=to_char(now() AT TIME ZONE 'UTC','YYYY-MM-DD HH24:MI:SS'),
                updated_at=to_char(now() AT TIME ZONE 'UTC','YYYY-MM-DD HH24:MI:SS')
                WHERE id=%s AND order_id=%s AND row_version=%s AND status=%s AND revision=%s""",
                (t['id'], oid, t['version'], t['status'], t['revision']),
            ).rowcount
            require(n == 1, 'task changed')
            n = db.execute(
                """UPDATE public.oms_fulfillment_items SET cancelled_qty=allocated_qty,
                updated_at=to_char(now() AT TIME ZONE 'UTC','YYYY-MM-DD HH24:MI:SS')
                WHERE fulfillment_id=%s AND fulfilled_qty=0 AND cancelled_qty=0""",
                (t['id'],),
            ).rowcount
            require(n == sum(i['task'] == t['id'] for i in row['lines']), 'partial task')
            db.execute(
                """INSERT INTO public.oms_domain_events(aggregate_type,aggregate_id,event_type,
                     from_status,to_status,actor_type,actor_name,correlation_id,reason)
                VALUES ('fulfillment',%s,'status_changed',%s,'cancelled','system',session_user,%s,
                         'CZ02 confirmed dispatch; legacy placeholder only')""",
                (t['id'], t['status'], confirmation),
            )
        n = db.execute(
            """UPDATE public.oms_order_fulfillment_state SET aggregate_status='cancelled',
            manual_review=0,manual_reason=NULL,has_shortage=false,
            updated_at=to_char(now() AT TIME ZONE 'UTC','YYYY-MM-DD HH24:MI:SS')
            WHERE order_id=%s AND revision=%s AND aggregate_status=%s AND completion_sync_status='not_ready'""",
            (oid, row['revision'], row['aggregate']),
        ).rowcount
        require(n == 1, 'state changed')
        # Cancel only the old OMS plan. Never cancel a Woo order or rewrite the sale/financial lines.
        d = dict(d, reasons=[])
        require(sync.save(db, d) == 'inserted', 'cannot record proven dispatch')
        require(
            db.execute('SELECT status FROM public.orders WHERE id=%s', (oid,)).fetchone()['status']
            == row['status'],
            'customer order changed',
        )
    for sku, qty in plan['needed'].items():
        v = db.execute(
            'SELECT on_hand,reserved FROM public.inv_stock WHERE warehouse_id=10 AND sku_id=%s', (sku,)
        ).fetchone()
        before = plan['stock'][sku]
        require(
            v['on_hand'] == before['on_hand'] and v['reserved'] == before['reserved'] - qty,
            'inventory postcheck',
        )


def preflight(db, keys, pins, invoices, tracks, writing):
    if writing:
        db.execute('SET TRANSACTION ISOLATION LEVEL SERIALIZABLE READ WRITE')
        require(db.execute("select pg_try_advisory_xact_lock(9072,601) ok").fetchone()['ok'], 'worker busy')
    else:
        db.execute('SET TRANSACTION ISOLATION LEVEL REPEATABLE READ READ ONLY')
    cfg = db.execute("SELECT * FROM phase1a.settings WHERE tenant='907-2'").fetchone()
    require(
        cfg
        and cfg['warehouse_id'] == 11
        and cfg['allow_status_name']
        and cfg['source_zone'] == c.SOURCE_ZONE,
        'wrong configuration',
    )
    if writing:
        require(cfg['enabled'] and cfg['app_verified'], 'approval missing')
    require(
        {r['prefix']: r['site_id'] for r in db.execute('select * from phase1a.prefixes')} == keys,
        'database mapping changed',
    )
    refs, orders = sync.scan(db, keys, WINDOW, [])
    selected = {ref for ref in refs if digest(ref) in pins}
    require(len(selected) == len(pins), 'cohort incomplete')
    now = dt.datetime.now(dt.timezone.utc)
    decisions = sync.plan(db, keys, refs, orders, invoices, tracks, now, c.SOURCE_ZONE, True, WINDOW, True)
    ids = sorted(d['order']['id'] for d in decisions if d['ref'] in selected and d['order'])
    require(len(set(ids)) == len(pins), 'unmatched historical order')
    require(
        db.execute(
            """SELECT 1 FROM phase1a.holds WHERE order_id=ANY(%s)
       UNION ALL SELECT 1 FROM phase1a.retired WHERE order_id=ANY(%s)
       UNION ALL SELECT 1 FROM phase1a.receipts WHERE order_id=ANY(%s)""",
            (ids, ids, ids),
        ).fetchone() is None,
        'already processed or protected',
    )
    if writing:
        lock_rows(db, ids)
    return review(decisions, db.execute(CHECK, (ids,)).fetchall(), pins)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--salt-file', type=Path, required=True)
    parser.add_argument('--mapping', type=Path, required=True)
    parser.add_argument('--approve', help='previously reviewed batch digest. Omit for read-only.')
    opt = parser.parse_args()
    pins = json.loads((HERE / 'repair18.json').read_text('utf8'))
    require(len(pins) == 18 and digest(pins) == PINNED, 'allowlist changed')
    require(os.getenv('PGSERVICE'), 'requires a dedicated local migration owner service')
    salt = opt.salt_file.read_text('utf8').strip()
    require(salt, 'missing salt')
    with opt.mapping.open(encoding='utf-8-sig', newline='') as f:
        mappings = list(csv.DictReader(f))
    with psycopg.connect(
        '',
        autocommit=True,
        row_factory=dict_row,
        connect_timeout=5,
        options='-c default_transaction_read_only=on -c lock_timeout=1200 -c statement_timeout=15000',
    ) as db:
        identity = db.execute(
            """SELECT current_database() db,inet_server_addr()::text addr,
                             current_user=pg_get_userbyid(nspowner) owner
                             FROM pg_namespace WHERE nspname='phase1a'"""
        ).fetchone()
        require(
            identity
            and identity['db'] == 'woo_analysis'
            and identity['owner']
            and identity['addr'] in (None, '127.0.0.1', '::1'),
            'local migration owner only',
        )
        with db.transaction():
            db.execute('SET TRANSACTION ISOLATION LEVEL REPEATABLE READ READ ONLY')
            keys = c.prefixes(mappings, {r['id']: r['domain'] for r in db.execute(sync.SITES)})
            require(len(keys) >= 18, 'prefixes')
            refs, _ = sync.scan(db, keys, WINDOW, [])
        # Query all alternative references to detect ambiguous claims. No open transaction during network I/O.
        invoices, tracks = sync.collect(refs, lambda path, group: c.request(path, group, salt))
        with db.transaction():
            plan = preflight(db, keys, pins, invoices, tracks, opt.approve is not None)
            require(plan['totals'] == EXPECTED, 'unexpected batch size')
            if opt.approve is not None:
                apply_review(db, plan, opt.approve)
        print(
            json.dumps(
                dict(
                    mode='applied' if opt.approve is not None else 'read-only',
                    review=plan['review'],
                    **plan['totals'],
                )
            )
        )


PINNED = 'b42f28de7c8c15c1f323a807ccc1a37e5398ca850a5570ae9ecfb44ceedf6620'
if __name__ == '__main__':
    try:
        main()
    except Exception as e:
        print(
            'repair stopped:',
            type(e).__name__,
            str(e) if type(e) == ValueError else 'verify audit before further action',
            file=sys.stderr,
        )
        sys.exit(1)
