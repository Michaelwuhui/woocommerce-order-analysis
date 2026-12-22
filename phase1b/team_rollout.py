"""团队站点扩面交接工具：从跨速达远端自动发现并认领已上传在途包裹，防止切换期重复推仓。"""

import argparse
from collections import Counter
import json
from pathlib import Path
import sys
from uuid import uuid4

if __package__ in (None, ''):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from phase1b import store
from phase1b.rules import Blocked, codes, digest, identify_remote
from phase1b.transport import Provider


def adopt_remote_in_transit(db, provider, *, apply=False):
    counts = Counter()
    rows = db.execute(
        """
        SELECT o.id, o.woo_id, o.number, o.source, o.warehouse_id, c.site_id, c.prefix, c.url
        FROM public.orders o
        JOIN phase1b.sites c ON o.source = c.url
        WHERE c.web_push_enabled
          AND o.status = 'processing'
          AND (o.warehouse_id IS NULL OR o.warehouse_id = 11)
          AND NOT EXISTS (SELECT 1 FROM phase1b.submissions s WHERE s.order_id = o.id)
          AND NOT EXISTS (SELECT 1 FROM phase1b.receipts r WHERE r.order_id = o.id)
          AND NOT EXISTS (SELECT 1 FROM public.shipping_logs l WHERE l.order_id = o.id)
          AND NOT EXISTS (SELECT 1 FROM phase1b.holds h WHERE h.order_id = o.id)
          AND NOT EXISTS (SELECT 1 FROM public.oms_fulfillments f WHERE f.order_id = o.id AND f.warehouse_id <> 11)
        ORDER BY c.site_id, o.woo_id
        """
    ).fetchall()
    if not rows:
        return counts

    numbers = list({str(o[k]) for o in rows for k in ('woo_id', 'number')})
    owners = {}
    for r in db.execute(
        """SELECT source, id, woo_id, number FROM public.orders
           WHERE source = ANY(%s) AND (woo_id::text = ANY(%s) OR number = ANY(%s))""",
        (list({o['source'] for o in rows}), numbers, numbers),
    ):
        for key in ('woo_id', 'number'):
            if r[key] is not None:
                owners.setdefault((r['source'], str(r[key])), set()).add(r['id'])

    candidates = {}
    all_refs = set()
    for o in rows:
        if len(owners.get((o['source'], str(o['woo_id'])), ())) > 1:
            counts['主键重叠需人工核对'] += 1
            continue
        try:
            refs = codes(o)
        except Blocked:
            counts['单号格式跳过'] += 1
            continue
        display_shared = len(owners.get((o['source'], str(o['number'])), ())) > 1
        candidates[o['id']] = (o, refs, display_shared)
        all_refs.update(refs)

    found = provider.lookup(all_refs) if all_refs else {}
    to_adopt = []
    for oid, (o, refs, display_shared) in candidates.items():
        if not any(ref in found for ref in refs):
            counts['远端未建单'] += 1
            continue
        try:
            remote = identify_remote(refs, found)
        except Blocked:
            counts['远端状态异常需核对'] += 1
            continue
        if not remote:
            continue
        if display_shared and remote['remote_code'] != refs[0]:
            counts['展示号历史重叠需核对'] += 1
            continue
        raw = found[remote['remote_code']]
        if (
            str(raw.get('status')) in ('60', '70', '80', '90')
            or raw.get('outboundTime')
            or raw.get('statusName') in ('已发货', '配送中', '已签收')
        ):
            counts['远端已出库待一期同步'] += 1
            continue
        to_adopt.append((o, refs[0], remote))

    if not apply:
        counts['可自动认领在途单'] = len(to_adopt)
        return counts

    if to_adopt:
        db.execute('SELECT pg_advisory_xact_lock(9072, 603)')
        store.lock_orders(db, [o['id'] for o, _, _ in to_adopt])
        batch_id = uuid4()
        db.execute(
            'INSERT INTO phase1b.batches(id, operator_id, payload_hash) VALUES (%s, %s, %s)',
            (batch_id, 1, digest(['team_rollout_adopt', [o['id'] for o, _, _ in to_adopt]])),
        )
        for o, inv_code, remote in to_adopt:
            oid = o['id']
            ins = db.execute(
                """
                INSERT INTO phase1b.submissions(
                    order_id, site_id, woo_id, batch_id, invoice_code, remote_code,
                    origin, status, tracking_number, remote_status, order_hash, message
                )
                VALUES (%s, %s, %s, %s, %s, %s, 'adopted_remote', 'submitted', %s, %s, %s, '扩面切换远端自动认领在途单')
                ON CONFLICT DO NOTHING RETURNING order_id
                """,
                (
                    oid,
                    o['site_id'],
                    o['woo_id'],
                    batch_id,
                    inv_code,
                    remote['remote_code'],
                    remote['tracking_number'],
                    remote['remote_status'],
                    digest([inv_code, remote['remote_code'], remote['tracking_number']]),
                ),
            ).fetchone()
            if ins:
                db.execute('UPDATE public.orders SET warehouse_id = 11 WHERE id = %s AND warehouse_id IS NULL', (oid,))
                store.audit(
                    db,
                    1,
                    oid,
                    '扩面切换远端自动认领在途单',
                    batch=str(batch_id),
                    remote_code=remote['remote_code'],
                    tracking_number=remote['tracking_number'],
                )
                counts['已自动认领在途单'] += 1
    return counts


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--apply', action='store_true', help='正式写入远端在途认领记录')
    args = parser.parse_args()
    provider = Provider()
    with store.connect() as db:
        counts = adopt_remote_in_transit(db, provider, apply=args.apply)
        if args.apply:
            db.commit()
    print(json.dumps(counts, ensure_ascii=False))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
