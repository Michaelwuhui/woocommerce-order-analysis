"""Independent worker. No Woo, WMS write client, notifications or application imports."""
import argparse
from collections import Counter
import csv
import datetime as dt
import json
from pathlib import Path
import sys
import time
import psycopg
from psycopg.rows import dict_row

import core as c

SITES = """select id,regexp_replace(url,'^https?://','') domain from public.sites
           where country='PL' and coalesce(api_status,'')<>'archived'"""
SEED = """select s.id site_id,o.woo_id,o.number from public.orders o join public.sites s on s.url=o.source
          where s.country='PL' and coalesce(s.api_status,'')<>'archived' and left(o.date_created,10) between %s and %s"""
MATCH = """select s.id site_id,o.woo_id,o.number,o.id,o.status,o.warehouse_id,
 (select id from public.warehouses where code='CZ02') cz_id,
 exists(select 1 from public.shipping_logs l where l.order_id=o.id) has_log,
 ({oms}
  or exists(select 1 from public.external_operations x where x.order_id=o.id and x.operation_type='ship_order'
            and x.status in ('pending','external_success','reconciliation_required'))
  or exists(select 1 from public.rec_orders r where r.order_id=o.id)
  or exists(select 1 from public.rec_sources r where r.order_id=o.id)
  or exists(select 1 from public.rec_entries r where r.order_id=o.id)
  or exists(select 1 from public.reconciliation_statement_orders r where r.order_id=o.id)) financial_hold
 from public.orders o join public.sites s on s.url=o.source where s.country='PL'
 and (o.woo_id::text=any(%s) or o.number=any(%s))"""
UPSERT = """select phase1a.record(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) as result"""


def period(day, since, now):
    today = now.astimezone(c.BJ).date()
    start = day or since or max(c.START, today - dt.timedelta(days=6))
    if start < c.START or start > today:
        raise ValueError('outside authorized period')
    return start, day or today


def scan(conn, keys, window, extra, installed=True):
    start, end = window
    # A day is the dispatch date. Include earlier purchases, then match across full history.
    lower = (start - dt.timedelta(days=3)).isoformat()
    seed = conn.execute(SEED, (lower, end.isoformat())).fetchall()
    refs = c.references(keys, seed) | set(extra)
    # 在途包裹可能早于下单扫描窗口。仅追加已签批的单号，原有出库校验保持不变。
    if installed and conn.execute("""SELECT has_table_privilege(
            to_regclass('phase1a.cz02_in_transit'),'SELECT') AS allowed""").fetchone()['allowed']:
        refs.update(row['reference'] for row in conn.execute('SELECT reference FROM phase1a.cz02_in_transit'))
    nums = sorted({c.split_ref(keys, r)[1] for r in refs})
    if len(refs) > 6000:
        raise ValueError('split into daily windows')
    sql = MATCH.format(oms=(
        'phase1a.unresolved_oms(o.id) or exists(select from phase1a.holds where order_id=o.id)'
        if installed else 'exists(select 1 from public.oms_fulfillments f where f.order_id=o.id)'
    ))
    orders = conn.execute(sql, (nums, nums)).fetchall()
    return refs, orders


def collect(refs, call):
    invoices, tracks = [], []
    for path, output in ((c.STATUS, invoices), (c.TRACKS, tracks)):
        wanted = sorted(refs) if path == c.STATUS else sorted(
            {x['invoiceCode'] for x in invoices if x.get('outboundTime')})
        field = 'invoiceCode' if path == c.STATUS else 'orderNo'
        for i in range(0, len(wanted), 75):
            subset = wanted[i:i+75]
            batch = call(path, subset)
            c.group(batch, field, subset)
            output.extend(batch)
            time.sleep(0.25)
    return invoices, tracks


def plan(conn, keys, refs, orders, invoices, tracks, now, tz, allow_name, window, installed):
    claims = {}
    if installed:
        claims = {r['order_id']: r for r in conn.execute('select * from phase1a.receipts')}
        for o in orders:
            o['ours'] = o['id'] in claims
    decisions = c.decide(refs, keys, orders, invoices, tracks, now=now, tz=tz, allow_name=allow_name)
    numbers = [x['way'] for x in decisions if isinstance(x['way'],str) and c.WAYBILL.fullmatch(x['way'])]
    logs = conn.execute("""select tracking_number,order_id,id,carrier_slug,status,shipped_at
        from public.shipping_logs where tracking_number=any(%s)""",(numbers,)).fetchall()
    oms_numbers = {row['tracking_number'] for row in conn.execute(
        'select tracking_number from public.oms_shipments where tracking_number=any(%s)',(numbers,))}
    for d in decisions:
        at, o = d['at'], d['order']
        if at and not window[0] <= at.astimezone(c.BJ).date() <= window[1]:
            d['reasons'].append('outside_day')
        ours = claims.get(o.get('id'))
        hits = [l for l in logs if l['tracking_number'] == d['way']]
        if ours:
            if (d['way'] in oms_numbers or len(hits) != 1 or hits[0]['id'] != ours['log_id'] or hits[0]['carrier_slug'] != 'inpost'
                    or hits[0]['order_id'] != o['id'] or hits[0]['status'] != 'shipped'
                    or ours['reference'] != d['ref'] or o['warehouse_id'] != o['cz_id']
                    or not at or hits[0]['shipped_at'] != at.strftime('%Y-%m-%d %H:%M:%S')):
                d['reasons'].append('changed_claim')
            elif not d['reasons']:
                d['reasons'].append('unchanged')
        elif hits or d['way'] in oms_numbers:
            d['reasons'].append('old_claim')
    return decisions


def save(conn, d):
    """Write only through the guarded database function. No writes for mere candidates."""
    if d['reasons']:
        return d['reasons'][0]
    iv = d['inv']
    args = (d['site'], d['order']['id'], d['ref'], d['way'], d['at'], str(iv.get('status', '')),
            iv.get('statusName'), iv.get('outboundTime'), d['track'].get('expressNo'), d['order']['woo_id'])
    with conn.transaction():
        return conn.execute(UPSERT, args).fetchone()['result']


def main():
    p = argparse.ArgumentParser()
    dates = p.add_mutually_exclusive_group()
    dates.add_argument('--day', type=dt.date.fromisoformat)
    dates.add_argument('--since', type=dt.date.fromisoformat)
    p.add_argument('--credentials', type=Path, required=True)
    source_group = p.add_mutually_exclusive_group(required=True)
    source_group.add_argument('--mapping', type=Path)
    source_group.add_argument('--db-prefixes', action='store_true')
    p.add_argument('--manifest', type=Path, help='one exact customer reference per line')
    p.add_argument('--preview-unapproved', action='store_true')
    p.add_argument('--inventory-check', action='store_true')
    p.add_argument('--sync-stock', action='store_true')
    p.add_argument('--apply', action='store_true')
    args = p.parse_args()
    if args.apply and args.preview_unapproved:
        p.error('unapproved mapping is dry-run only')
    if args.db_prefixes and args.preview_unapproved:
        p.error('db-prefixes only contains approved mappings')
    now = dt.datetime.now(dt.timezone.utc)
    window = period(args.day, args.since, now)
    mappings = None
    if args.mapping is not None:
        with args.mapping.open(encoding='utf-8-sig', newline='') as f:
            mappings = list(csv.DictReader(f))
    extra = args.manifest.read_text('utf-8-sig').splitlines() if args.manifest else []
    dsn = (args.credentials / 'database').read_text().strip()
    salt = (args.credentials / 'salt').read_text().strip()
    if not salt or not dsn:
        raise ValueError('credentials missing')
    with psycopg.connect(dsn, autocommit=True, row_factory=dict_row, connect_timeout=5,
                         options='-c statement_timeout=12000 -c lock_timeout=1000 -c default_transaction_read_only=on') as conn:
        if not conn.execute('select pg_try_advisory_lock(9072, 601) as ok').fetchone()['ok']:
            raise RuntimeError('another run active')
        with conn.transaction():
            conn.execute('set transaction isolation level repeatable read read only')
            sites = {r['id']:r['domain'] for r in conn.execute(SITES)}
            installed = conn.execute("select to_regnamespace('phase1a') is not null as ok").fetchone()['ok']
            if args.db_prefixes:
                if not installed:
                    raise ValueError('phase1a not installed')
                mappings = [
                    dict(site_id=str(r['site_id']), domain=r['domain'], prefix=r['prefix'], approved='YES')
                    for r in conn.execute('select site_id,domain,prefix from phase1a.prefixes order by site_id')
                ]
            keys = c.prefixes(mappings, sites, preview=args.preview_unapproved)
            if not keys:
                raise ValueError('no confirmed mappings')
            conf = conn.execute("select * from phase1a.settings").fetchone() if installed else {}
            if installed and conf.get('source_zone') != c.SOURCE_ZONE:
                raise ValueError('unexpected provider timezone')
            if args.apply:
                if not conf.get('enabled') or not conf.get('app_verified'):
                    raise ValueError('acceptance pending')
                approved = {r['prefix']:r['site_id'] for r in conn.execute('select * from phase1a.prefixes')}
                if keys != approved:
                    raise ValueError('configuration drift')
            refs, orders = scan(conn, keys, window, extra, installed)
        call = lambda path, refs: c.request(path, refs, salt)
        stocks = None
        if args.inventory_check or args.sync_stock:
            stocks = call(c.STOCK, [])
            if any(c.invalid(r) for r in stocks):
                raise ValueError('inventory scope')
            if args.inventory_check:
                print(json.dumps({'inventory_rows':len(stocks)}))
        invoices, tracks = collect(refs, call)
        with conn.transaction():
            conn.execute('set transaction isolation level repeatable read read only')
            # Refresh ownership, finance flags and any new conflicting keys after the network reads.
            _, orders = scan(conn, keys, window, refs, installed)
            decisions = plan(conn, keys, refs, orders, invoices, tracks, dt.datetime.now(dt.timezone.utc),
                             conf.get('source_zone'), conf.get('allow_status_name', True), window, installed)
        stock_summary = None
        if args.apply:
            conn.execute('set default_transaction_read_only=off')
            if args.sync_stock and stocks is not None:
                with conn.transaction():
                    stock_summary = conn.execute(
                        'select phase1a.refresh_stock(%s::jsonb) as res',
                        (json.dumps(stocks, ensure_ascii=False),),
                    ).fetchone()['res']
        elif args.sync_stock and stocks is not None:
            stock_summary = {
                'rows': len(stocks),
                'available_units': sum(max(0, int(r.get('available_quantity') or 0)) for r in stocks),
            }
        results = Counter()
        reasons = Counter()
        for d in decisions:
            reasons.update(d['reasons'])
            result = save(conn,d) if args.apply else (d['reasons'] or ['eligible'])[0]
            results[result] += 1
        payload = dict(mode='apply' if args.apply else 'preview', references=len(refs),
                       invoices=len(invoices), tracks=len(tracks), outcomes=results, reasons=reasons)
        if stock_summary is not None:
            payload['stock'] = stock_summary
        print(json.dumps(payload))
        if args.apply and any(k not in {'inserted','unchanged','not_outbound','no_invoice','outside_day','owned_elsewhere'} for k in results):
            return 2
    return 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except Exception as e:
        print('CZ02 stopped: ' + type(e).__name__, file=sys.stderr)
        sys.exit(1)
