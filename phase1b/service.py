"""预览、确认与入队。预览指纹只绑定服务端重建的数据，客户端不能覆盖报文。"""

from collections import Counter
from datetime import datetime, timezone
import hashlib
import hmac
import json
from time import monotonic
from uuid import uuid4

from . import store
from .rules import Blocked, LockerFix, build, codes, digest, identify_remote, locker_info, note_lockers, require
from .transport import Unavailable


def check_locker(db, uid, oid, code):
    """仅校验当前可补柜号的订单，不查跨速达、不改订单。"""
    (order,) = store.fetch_orders(db, [oid], store.scope(db, uid))
    require(not order['ambiguous'] and order['submission'] in (None, 'blocked'), '订单已锁定或编号冲突，请重新预检')
    try:
        build(order, now=datetime.now(timezone.utc))
    except LockerFix:
        point = locker_info(code)
        if point:
            return dict(valid=True, **point)
        return dict(valid=False, code=code, message='柜号不在白名单，请核对字母和数字后重新输入')
    raise Blocked('仅当自提订单缺少柜号或原柜号不在白名单时才可手动输入')


def prepare(db, uid, ids, fixes, provider, secret, *, submit=False, deadline=None, worker=False, manual_ids=()):
    if submit:
        # 事务内统一核算各批次占用，按固定次序与手工发货、一期出库串行。
        db.execute('SELECT pg_advisory_xact_lock(9072,603)')
        store.lock_orders(db, ids)
    sites = store.scope(db, uid)
    orders = store.fetch_orders(db, ids, sites)
    duplicate = store.duplicates(db, orders, sites)
    now = datetime.now(timezone.utc)
    rows, private, refs = [], {}, set()
    for o in orders:
        oid = o['id']
        row = dict(order_id=oid, number=o['number'], group='blocked', warnings=[])
        rows.append(row)
        try:
            require(not o['ambiguous'], '主键与展示单号冲突，请核对')
            require(o['submission'] in (('queued',) if worker else (None, 'blocked')), '已锁单，请查看原推仓状态')
            # 执行器只重放已确认入队的柜号，仍以当前白名单重建地址并复核订单指纹。
            payload, demand, original, warnings = build(
                o, now=now, duplicate=oid in duplicate, replacement=fixes.get(oid),
                allow_manual=worker or oid in manual_ids,
            )
            if oid in manual_ids:
                warnings.append('手动指定自提柜，请核对买家留言、柜号和地址后勾选确认')
            if oid in fixes:
                row['locker_address'] = locker_info(fixes[oid])['address']
                row['locker_note'] = o.get('customer_note') or ''
            version = digest(
                [
                    payload,
                    {
                        k: v
                        for k, v in o.items()
                        if k not in ('submission', 'auto_woo_backfill_enabled', 'auto_push_enabled')
                    },
                ]
            )
            private[oid] = dict(
                payload=payload,
                demand=demand,
                original=original,
                order_hash=version,
                site_id=o['site_id'],
                woo_id=o['woo_id'],
                refs=codes(o),
                display_shared=bool(o.get('display_shared')),
            )
            row.update(
                group='warning' if warnings else 'ready',
                warnings=warnings,
                invoice_code=payload['invoiceCode'],
                locker=payload.get('polandParcelLocker'),
                channel=payload['channelCode'],
                amount=payload['invoicePrice'],
                units=sum(demand.values()),
            )
            refs.update(codes(o))
        except LockerFix as error:
            row.update(
                group='needs_locker_fix', message=str(error), suggestions=error.candidates, original=error.code,
                note_lockers=note_lockers(o.get('customer_note')), locker_note=o.get('customer_note') or '',
            )
        except Blocked as error:
            row['message'] = str(error)
    found = provider.lookup(refs, deadline=deadline) if refs else {}
    total = Counter()
    for row in rows:
        data = private.get(row['order_id'])
        if not data:
            continue
        try:
            remote = identify_remote(data['refs'], found)
            if remote:
                require(
                    not (data['display_shared'] and remote['remote_code'] != data['refs'][0]),
                    '展示单号与历史订单主键重叠且远端存在同名仓单，请人工核对',
                )
                row.update(
                    group='adopted_remote', message='跨速达已存在该单，将直接同步认领单号而不重复发货', **remote
                )
                if row['order_id'] in fixes:
                    row['message'] += '，本次选柜不会修改已有仓单'
                data['remote'] = remote
            else:
                total.update(data['demand'])
        except Blocked as error:
            row.update(group='blocked', message=str(error))
    available = store.available(db, ids[0] if worker else None)
    for row in rows:
        if row['group'] in ('ready', 'warning'):
            shortage = sorted(sku for sku in private[row['order_id']]['demand'] if total[sku] > available[sku])
            if shortage:
                row.update(group='blocked', message='本批可用库存不足，请减少勾选后重查 ' + '、'.join(shortage))
    fingerprint = digest([int(uid), fixes, rows, [item['order_hash'] for item in private.values()]])
    signature = hmac.new(secret, fingerprint.encode(), hashlib.sha256).hexdigest()
    if deadline and monotonic() > deadline:
        raise Unavailable('预检超时，未推仓，请重试')
    return dict(rows=rows, payload_hash=signature), private


def enqueue(db, uid, ids, fixes, provider, secret, request, *, manual_ids=()):
    preview, private = prepare(
        db, uid, ids, fixes, provider, secret, manual_ids=manual_ids, submit=True, deadline=monotonic() + 5
    )
    supplied = request.get('payload_hash')
    require(
        isinstance(supplied, str)
        and supplied.isascii()
        and hmac.compare_digest(preview['payload_hash'], supplied),
        '订单、库存、柜号或查重结果已变化，请重新预检',
    )
    selected = request.get('selected')
    acknowledged = request.get('confirmed_warnings', [])
    require(
        isinstance(selected, list)
        and selected
        and all(isinstance(i, str) for i in selected)
        and len(set(selected)) == len(selected)
        and set(selected) <= set(ids),
        '请勾选可推送的订单',
    )
    require(isinstance(acknowledged, list) and all(isinstance(i, str) for i in acknowledged), '请逐笔核对黄牌订单')
    require(request.get('reviewed') is True, '请核对买家撤单、改柜及延期邮件')
    batch = uuid4()
    db.execute(
        'INSERT INTO phase1b.batches(id,operator_id,payload_hash) VALUES(%s,%s,%s)',
        (batch, uid, preview['payload_hash']),
    )
    for row in preview['rows']:
        oid = row['order_id']
        if oid not in selected:
            continue
        require(row['group'] in ('ready', 'warning', 'adopted_remote'), '含未解决的拦截项，请重新预检')
        require(not row['warnings'] or oid in acknowledged, '黄牌订单须逐笔勾选确认')
        item = private[oid]
        remote = item.get('remote') or {}
        origin = 'adopted_remote' if remote else 'web'
        added = db.execute(
            """
            INSERT INTO phase1b.submissions AS old(order_id,site_id,woo_id,batch_id,invoice_code,
              remote_code,tracking_number,remote_status,origin,status,order_hash,demand,original_locker,replacement_locker,warnings)
            VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            ON CONFLICT(order_id) DO UPDATE SET
              batch_id=excluded.batch_id,invoice_code=excluded.invoice_code,remote_code=excluded.remote_code,
              tracking_number=excluded.tracking_number,remote_status=excluded.remote_status,origin=excluded.origin,
              status=excluded.status,order_hash=excluded.order_hash,demand=excluded.demand,
              original_locker=excluded.original_locker,replacement_locker=excluded.replacement_locker,
              warnings=excluded.warnings,updated_at=now(),message=''
            WHERE old.status='blocked' AND old.submitting_at IS NULL AND old.site_id=excluded.site_id AND old.woo_id=excluded.woo_id
            RETURNING order_id""",
            (
                oid,
                item['site_id'],
                item['woo_id'],
                batch,
                row['invoice_code'],
                remote.get('remote_code'),
                remote.get('tracking_number'),
                remote.get('remote_status'),
                origin,
                'submitted' if remote else 'queued',
                item['order_hash'],
                json.dumps(item['demand']),
                item['original'],
                fixes.get(oid),
                json.dumps(row['warnings']),
            ),
        )
        require(added.fetchone(), '订单已被锁定，请刷新')
        store.audit(
            db,
            uid,
            oid,
            '认领已存在仓单' if remote else '确认推仓',
            batch=str(batch),
            warnings=row['warnings'],
            original=item['original'],
            replacement=fixes.get(oid),
            manual_locker=oid in manual_ids,
        )
    return dict(batch_id=str(batch), total=len(selected))


def progress(db, uid, batch):
    sites = store.scope(db, uid)
    rows = db.execute(
        """SELECT s.order_id,s.status,s.tracking_number,s.message,s.site_id
                         FROM phase1b.submissions s JOIN phase1b.batches b ON b.id=s.batch_id
                         WHERE b.id=%s AND b.operator_id=%s ORDER BY s.order_id""",
        (batch, uid),
    ).fetchall()
    if not rows or any(row.pop('site_id') not in sites for row in rows):
        raise store.Denied()
    done = sum(row['status'] not in ('queued', 'submitting') for row in rows)
    return dict(rows=rows, done=done, total=len(rows))


def reread(db, uid, oid, provider):
    sites = store.scope(db, uid)
    store.lock_orders(db, [oid])
    sub = db.execute(
        """SELECT * FROM phase1b.submissions WHERE order_id=%s AND site_id=ANY(%s)
                        AND status='unknown_outcome' FOR UPDATE""",
        (oid, list(sites)),
    ).fetchone()
    if not sub:
        raise store.Denied()
    ref = sub['invoice_code']
    remote = identify_remote([ref], provider.lookup([ref]))
    require(remote, '原单号尚无确定回执，继续保留待核，禁止重推')
    db.execute(
        """UPDATE phase1b.submissions SET status='submitted',remote_code=%s,tracking_number=%s,
                  remote_status=%s,updated_at=now(),message='原单号回读成功' WHERE order_id=%s""",
        (ref, remote['tracking_number'], remote['remote_status'], oid),
    )
    store.audit(db, uid, oid, '原单号回读成功')
    return dict(success=True, **remote)


def retry(db, uid, oid, checked=False):
    sites = store.scope(db, uid)
    row = db.execute(
        """UPDATE phase1b.woo_backfill_jobs SET status='pending',attempts=0,next_attempt_at=now(),verify_only=false,
                        updated_at=now(),message='已申请重试' WHERE order_id=%s AND site_id=ANY(%s)
                        AND status='backfill_failed' AND (NOT verify_only OR %s) RETURNING order_id""",
        (oid, [sid for sid, s in sites.items() if s['auto_woo_backfill_enabled']], checked is True),
    ).fetchone()
    if not row:
        raise store.Denied()
    store.audit(db, uid, oid, '申请重试回填', checked=checked is True)
    return dict(success=True)
