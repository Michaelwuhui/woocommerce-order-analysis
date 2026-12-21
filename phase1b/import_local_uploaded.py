"""切换时仅查询跨速达状态并接管近十四天在途订单，默认只预览。"""

import argparse
from collections import Counter
from datetime import datetime, timedelta
import json
from pathlib import Path
import sys

if __package__ in (None, ''):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from phase1a.core import BJ, NUMBER
from phase1b import store
from phase1b.rules import Blocked, codes, digest, identify_remote
from phase1b.transport import Provider, Unavailable

DEFAULT = Path.home() / '.agents/skills/cz02-order-uploader/state/uploaded_orders.json'


def import_uploaded(db, ledger, provider, *, now, apply=False):
    if not isinstance(ledger, dict):
        raise Blocked('账本格式无效')
    counts = Counter()
    sites = {}
    for s in db.execute('SELECT * FROM phase1b.sites'):
        sites[s['domain']] = s
        sites.setdefault(s['domain'].removeprefix('www.'), s)
    candidates = {}
    conflicts = set()
    for key, item in ledger.items():
        try:
            if not isinstance(item, dict):
                raise ValueError()
            stamp = datetime.fromisoformat(item['uploaded_at'])
            if stamp.tzinfo is None:
                stamp = stamp.replace(tzinfo=BJ)
            if (
                stamp < now - timedelta(days=14)
                or item.get('wc_tracking_synced')
                or str(item.get('status')) == '60'
            ):
                counts['超过窗口或已出库回填'] += 1
                continue
            raw_dom = str(item['domain']).strip().lower().removeprefix('https://').removeprefix('http://').rstrip('/')
            cfg = sites[raw_dom]
            woo = int(item['wc_order_id'])
            if (
                stamp > now
                or woo <= 0
                or key != item['cust_order_no']
                or not key.startswith(cfg['prefix'])
                or not NUMBER.fullmatch(key[len(cfg['prefix']) :])
            ):
                raise ValueError()
            oid = f"{cfg['site_id']}-{woo}"
            if oid in candidates or oid in conflicts:
                counts['需核对'] += 1 + int(oid in candidates)
                conflicts.add(oid)
                candidates.pop(oid, None)
                continue
            candidates[oid] = (cfg, key, woo, stamp)
        except (TypeError, KeyError, ValueError):
            counts['需核对'] += 1
    if not candidates:
        return counts
    if apply:
        db.execute('SELECT pg_advisory_xact_lock(9072,603)')
        store.lock_orders(db, list(candidates))
    orders = db.execute(
        """SELECT o.id,o.number,o.woo_id,o.source,o.status,o.warehouse_id,
        EXISTS(SELECT FROM phase1b.receipts WHERE order_id=o.id) AS shipped,
        EXISTS(SELECT FROM phase1b.submissions WHERE order_id=o.id) AS locked,
        (EXISTS(SELECT FROM phase1b.holds WHERE order_id=o.id) OR
         EXISTS(SELECT FROM public.shipping_logs WHERE order_id=o.id) OR
         EXISTS(SELECT FROM public.oms_fulfillments WHERE order_id=o.id AND warehouse_id<>11)) AS held
        FROM public.orders o WHERE o.id=ANY(%s)""",
        (list(candidates),),
    ).fetchall()
    counts['需核对'] += len(candidates) - len(orders)
    pending = {}
    for order in orders:
        oid = order['id']
        cfg, key, woo, stamp = candidates[oid]
        if order['shipped'] or order['locked']:
            counts['已在系统登记'] += 1
            continue
        if (
            order['held']
            or order['status'] != 'processing'
            or order['warehouse_id'] not in (None, 11)
            or order['source'] != cfg['url']
            or order['woo_id'] != woo
        ):
            counts['需核对'] += 1
            continue
        try:
            refs = codes(dict(order, prefix=cfg['prefix']))
        except Blocked:
            counts['需核对'] += 1
            continue
        if key not in refs:
            counts['需核对'] += 1
            continue
        pending[oid] = refs
    found = provider.lookup({ref for refs in pending.values() for ref in refs}) if pending else {}
    for oid, refs in pending.items():
        cfg, key, woo, stamp = candidates[oid]
        try:
            remote = identify_remote(refs, found)
        except Blocked:
            remote = None
        previous = str(ledger[key].get('tracking_number') or '').strip()
        if not remote or remote['remote_code'] != key or (previous and previous != remote['tracking_number']):
            counts['需核对'] += 1
            continue
        row = found[key]
        if (
            str(row.get('status')) in ('60', '70', '80', '90')
            or row.get('outboundTime')
            or row.get('statusName') in ('已发货', '配送中', '已签收')
        ):
            counts['远端已出库需一期核对'] += 1
            continue
        if not apply:
            counts['可导入'] += 1
            continue
        inserted = db.execute(
            """INSERT INTO phase1b.submissions(order_id,site_id,woo_id,invoice_code,remote_code,
                origin,status,tracking_number,remote_status,order_hash,created_at)
                VALUES(%s,%s,%s,%s,%s,'imported_local','submitted',%s,%s,%s,%s)
                ON CONFLICT DO NOTHING RETURNING order_id""",
            (
                oid,
                cfg['site_id'],
                woo,
                refs[0],
                key,
                remote['tracking_number'],
                remote['remote_status'],
                digest([key, stamp]),
                stamp,
            ),
        ).fetchone()
        if not inserted:
            counts['需核对'] += 1
            continue
        db.execute('UPDATE public.orders SET warehouse_id=11 WHERE id=%s AND warehouse_id IS NULL', (oid,))
        store.audit(db, None, oid, '导入本机在途单', reference=key)
        counts['已导入'] += 1
    return counts


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--ledger', type=Path, default=DEFAULT, help='本地上传账本路径')
    parser.add_argument('--apply', action='store_true', help='核对预览后正式写入在途记录')
    args = parser.parse_args()
    try:
        ledger = json.loads(args.ledger.read_text('utf-8-sig'))
        with store.connect() as db:
            counts = import_uploaded(db, ledger, Provider(), now=datetime.now(BJ), apply=args.apply)
        print(json.dumps(counts, ensure_ascii=False))
        return 2 if counts['需核对'] or counts['远端已出库需一期核对'] else 0
    except (OSError, ValueError, Unavailable, store.Denied, store.psycopg.Error):
        print('账本、数据库或仓单查询未通过，导入事务未提交，请核对后重试', file=sys.stderr)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
