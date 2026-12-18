"""Isolated incident queue and evidence-based release / writeback rehearsals."""

from datetime import datetime, time, timedelta
import json

from parcel_allocation import REASONS, check_snapshot
from parcel_promise import Hold, digest, require
from parcel_receipts import validate
from parcel_recovery import ID, references, recovery
from parcel_store import ORDER_SELECT, packages, release, source
from reconciliation_core import rows
from shipping_review import BEIJING, SERVICES, moment
from sync_order_versions import revision

PHASES = {'cancel': '客户取消', 'edit': '修改商品或地址', 'supply': '缺货改派'}
INTERNAL = {
    'review': '内部审核员',
    'site': '站点负责人',
    'stock': '备货负责人',
    'logistics': '仓库对接人',
    'finance': '财务复核人',
}
LABELS = {
    'label_pending': '未交仓',
    'label_ready': '已出单号',
    'accepted': '已受理',
    'picking': '拣货中',
    'packed': '已打包',
    'shipped': '已出库',
    'in_transit': '运输中',
    'delivered': '已妥投',
    'refused': '拒收',
    'returned': '退回',
    'returning': '退回中',
    'rejected': '受理异常',
    'cancelled': '已撤销',
}


def wall_clock(opts):
    instant = moment(opts.get('as_of'), require_zone=True)
    require(instant, 'time')
    return instant.astimezone(BEIJING)


def schedule(created, now):
    local = now.astimezone(BEIJING)
    born = revision(dict(date_modified_gmt=created))
    require(born and born <= now, 'time')
    noon = local.replace(hour=12, minute=0, second=0, microsecond=0)
    today = born <= noon and local.time() < time(14, 21)
    next_batch = local.date() + timedelta(days=0 if today else 1)
    return dict(
        day=next_batch.isoformat(),
        window=today and local.time() >= time(14),
        age=int((now - born).total_seconds() // 60),
    )


def last_observation(ctx, oid, p, now):
    row = ctx.c.execute(
        """SELECT o.revision,o.evidence,o.body_hash,h.account_key,h.receipt_key
      FROM parcel_receipt_heads h JOIN parcel_observations o ON o.ref=h.ref
      WHERE h.ref=? ORDER BY o.revision DESC LIMIT 1""",
        (p['ref'],),
    ).fetchone()
    if not row:
        require(p['status'] == 'label_pending' and not p['tracking_number'], 'proof')
        return None
    event = json.loads(row['evidence'])
    require(
        row['body_hash'] == digest(event)
        and row['revision'] == event.get('revision')
        and event.get('account') == row['account_key']
        and event.get('receipt') == row['receipt_key']
        and event.get('tracking') == p['tracking_number']
        and event.get('status') == p['status'],
        'proof',
    )
    clean, _ = validate(event, oid, p, ctx.rule, now)
    require(clean == event, 'proof')
    return clean


def check_tracking(ctx, p, event, now):
    ref = p['ref']
    if not event:
        return '尚未交仓'
    if event['status'] not in ('shipped', 'in_transit', 'delivered'):
        return '本包未确认出库或已发生异常'
    if event['warehouse'] == 'CZ02' and str(event.get('portal_status')) not in ('60', '70', '80'):
        return '待确认仓库发货状态'
    uploaded = moment(event.get('uploaded_at') or event['accepted_at'], require_zone=True)
    ready = (uploaded.astimezone(BEIJING) + timedelta(days=1)).replace(
        hour=10, minute=0, second=0, microsecond=0
    )
    if now < ready:
        return '等待次日上午 10 点复核'
    matches = ctx.c.execute(
        'SELECT count(*) FROM oms_shipments WHERE upper(tracking_number)=upper(?)', (p['tracking_number'],)
    ).fetchone()[0]
    require(matches == 1, 'tracking')
    previous = ctx.opts.get('already_written', {}).get(ref)
    if previous is not None:
        require(previous == event['tracking'], 'tracking')
        return '已登记回填，跳过'
    prior = ctx.c.execute(
        "SELECT detail FROM parcel_lab_events WHERE kind='writeback' AND event_key=?",
        (digest(['writeback', ref]),),
    ).fetchone()
    if prior:
        require(json.loads(prior[0])['tracking_hash'] == digest(event['tracking']), 'tracking')
        return '已演练，跳过'
    return ''


def frozen(ctx, oid, order, plan, now):
    ps = packages(ctx.c, oid, order, ctx.rule)
    result = []
    can_release = True
    for p in ps:
        e = last_observation(ctx, oid, p, now)
        reason = check_tracking(ctx, p, e, now)
        can_release = can_release and not e and not p['tracking_number'] and p['status'] == 'label_pending'
        item = dict(
            ref=p['ref'],
            service=SERVICES[p['service']],
            label=LABELS[p['status']],
            reason=reason,
            scan=e and e.get('carrier_phase') == 'awaiting_scan',
        )
        if not reason:
            item.update(
                token=digest([ctx.user.id, order, plan['choice_hash'], e, 'writeback']),
                evidence_hash=digest(e),
                tracking_hash=digest(e['tracking']),
            )
        result.append(item)
    confirmation = ctx.opts.get('unsubmitted', {}).get(oid, {})
    no_submission = not ctx.c.execute('SELECT 1 FROM cz02_submissions WHERE order_id=?', (oid,)).fetchone()
    proof = confirmation.get('proof')
    if (
        can_release
        and no_submission
        and confirmation.get('source') == digest(order)
        and isinstance(proof, str)
        and ID.fullmatch(proof)
    ):
        return result, digest([ctx.user.id, order, plan['choice_hash'], confirmation, 'release'])
    return result, None


def queue(ctx, orders):
    now = wall_clock(ctx.opts)
    manual = references(ctx.desk, ctx.site, ctx.rule, ctx.cfg)
    hist = {}
    if ctx.cfg.get('history'):
        hist = {r['oid']: r for r in recovery(ctx.c, ctx.user, ctx.config, ctx.desk, ctx.site)['rows']}
    results = []
    for r in orders:
        oid = r['id']
        item = dict(oid=oid, owner=INTERNAL['review'], label='待分仓', reason='请复核库存与配送', parts=[])
        results.append(item)
        try:
            item.update(schedule(r['date_created_gmt'], now))
            if ctx.c.execute('SELECT 1 FROM parcel_history WHERE order_id=?', (oid,)).fetchone():
                prior = hist.get(oid, {})
                if prior.get('group') in ('manual', 'conflict', 'local'):
                    item.update(label='历史补录待核', reason=prior['reason'], owner=INTERNAL['site'])
                else:
                    item.update(label='历史补录', reason='保持静默', owner=INTERNAL['site'])
                continue
            if oid in manual or hist.get(oid, {}).get('group') in ('manual', 'conflict', 'local'):
                item.update(
                    label='先查原单',
                    reason=hist.get(oid, {}).get('reason', '查到上传台账或人工处理凭证'),
                    owner=INTERNAL['logistics'],
                )
                continue
            order = dict(ctx.c.execute(ORDER_SELECT, (oid, ctx.rule['url'], r['woo_id'])).fetchone())
            check_snapshot(ctx.c, order, ctx.cfg)
            require(order['status'] == 'processing', 'status')
            hold = ctx.c.execute("SELECT reason FROM parcel_review WHERE order_id=?", (oid,)).fetchone()
            if hold:
                item.update(
                    label='人工复核',
                    reason=REASONS.get(hold[0], '请核实退回原因或异常记录'),
                    owner=INTERNAL['stock' if hold[0] == 'stock' else 'review'],
                )
                continue
            plan = ctx.c.execute('SELECT * FROM parcel_plans WHERE order_id=?', (oid,)).fetchone()
            if not plan:
                continue
            if ctx.c.execute(
                "SELECT 1 FROM parcel_lab_events WHERE kind='release' AND order_id=?", (oid,)
            ).fetchone():
                item.update(label='已解除预留', reason='已保留原冻结记录。改派或源站更新须另行复核')
                continue
            parts, release_key = frozen(ctx, oid, order, plan, now)
            ready = sum('token' in p for p in parts)
            item.update(
                label='回填待核' if ready else '包裹跟踪',
                reason=f'可演练回填 {ready} / {len(parts)} 包',
                owner=INTERNAL['logistics'],
                parts=parts,
                release=release_key,
            )
            if release_key:
                item.update(label='可审核变更', reason='有独立未交仓证明，允许整单释放测试预留')
        except Hold as exc:
            item.update(
                label='暂停处理',
                reason=REASONS.get(str(exc), '运单或回执异常，须核查原单及换号记录'),
                owner=INTERNAL['logistics'],
            )
    local = {r['oid'] for r in results}
    for oid, r in hist.items():
        if oid not in local:
            results.append(
                dict(oid=oid, label=r['label'], owner=INTERNAL['site'], reason=r['reason'], parts=[])
            )
    return dict(rows=results, now=now.strftime('%Y-%m-%d %H:%M'), phases=PHASES)


def change(ctx, view, form, record):
    token = form.get('token')
    evidence = form.get('reference', '')
    action = form.get('action')
    require(token and action in ('release', 'writeback') and ID.fullmatch(evidence), 'selection')
    expected = {'csrf', 'action', 'confirmed', 'token', 'reference'}
    if action == 'release':
        require(set(form) == expected | {'reason'} and form['reason'] in PHASES, 'selection')
        candidates = [r for r in view['rows'] if r.get('release') == token]
        require(len(candidates) == 1, 'changed')
        oid = candidates[0]['oid']
        with ctx.c._raw.transaction():
            require(release(ctx.c, oid, ctx.rule) == 'cancelled', 'changed')
            record(
                ctx,
                action,
                digest([action, oid]),
                dict(
                    reason=form['reason'], proof=evidence, confirmation=ctx.opts['unsubmitted'][oid]['proof']
                ),
                oid,
            )
        return '已释放整单测试预留。原订单未取消，未向仓库提交变更。'
    require(set(form) == expected, 'selection')
    targets = [(r['oid'], p) for r in view['rows'] for p in r['parts'] if p.get('token') == token]
    require(len(targets) == 1, 'changed')
    oid, p = targets[0]
    source(ctx.c, oid, ctx.rule)
    record(
        ctx,
        action,
        digest([action, p['ref']]),
        dict(
            proof=evidence, tracking_hash=p['tracking_hash'], evidence_hash=p['evidence_hash'], ref=p['ref']
        ),
        oid,
    )
    return '已记录该包裹的回填演练。未更新源站或发送邮件。'
