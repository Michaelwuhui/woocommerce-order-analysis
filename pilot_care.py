"""Trace synthetic parcel costs and rehearse evidence-backed exceptions. No ledger writer."""

from collections import Counter
from datetime import date
from decimal import Decimal
import json

from parcel_promise import Hold, digest, minor, positive, require
from parcel_recovery import ID
from parcel_store import policy, source, verify_allocations
from pilot_operations import LABELS, last_observation, wall_clock
from pilot_checkout import money
from reconciliation_core import allocate, convert, ReconciliationError, rows
from reconciliation_inventory import return_source
from shipping_review import SERVICES

ACTIONS = {'good': '良品验收入库', 'damaged': '破损登记', 'refund': '部分退款待核', 'replace': '补发申请待核'}


def finance(ctx):
    return (
        ctx.review
        and ctx.user.id in ctx.opts.get('finance_reviewers', [])
        and bool(
            ctx.c.execute(
                "SELECT 1 FROM users WHERE id=? AND username='admin' AND role='admin'", (ctx.user.id,)
            ).fetchone()
        )
    )


def proof_key(text):
    require(isinstance(text, str) and ID.fullmatch(text), 'proof')
    return text


def apportion(order, parcels, invoice):
    """Only spread independently evidenced fees. Keep the approved parcel COD untouched."""
    if not invoice:
        return {}
    proof_key(invoice['proof'])
    weights = invoice['goods']
    require(
        set(weights) == {p['ref'] for p in parcels} and all(positive(v) for v in weights.values()), 'amount'
    )
    parts = {}
    for field in ('discount', 'tax', 'shipping'):
        cents = invoice[field]
        require(type(cents) is int and cents >= 0, 'amount')
        parts[field] = {k: int(v * 100) for k, v in allocate(Decimal(cents) / 100, weights).items()}
    result = {}
    for p in parcels:
        k = p['ref']
        item = {field: m[k] for field, m in parts.items()}
        amount = weights[k] - item['discount'] + item['tax'] + item['shipping']
        require(
            item['discount'] <= weights[k]
            and amount >= 0
            and (order['payment_method'] != 'cod' or p['cod'] == amount),
            'amount',
        )
        result[k] = dict(item, goods=weights[k], total=amount)
    require(sum(r['total'] for r in result.values()) == minor(order['total']), 'amount')
    return result


def frozen_shipments(ctx, oid):
    _, order = source(ctx.c, oid, ctx.rule)
    head = ctx.c.execute("SELECT * FROM parcel_plans WHERE order_id=?", (oid,)).fetchone()
    require(
        head and head['source_hash'] == digest(order) and head['policy_hash'] == policy(ctx.c, oid, ctx.rule),
        'changed',
    )
    require(
        not ctx.c.execute(
            """SELECT 1 FROM parcel_review WHERE order_id=?
          UNION ALL SELECT 1 FROM parcel_checks k JOIN parcel_choices p ON p.ref=k.ref WHERE p.order_id=?""",
            (oid, oid),
        ).fetchone(),
        'review',
    )
    items = rows(
        ctx.c,
        """SELECT p.*,s.tracking_number,s.status,s.fulfillment_id FROM parcel_choices p
        JOIN oms_shipments s ON s.id=p.ref JOIN oms_fulfillments f ON f.id=s.fulfillment_id
        JOIN oms_order_fulfillment_state st ON st.order_id=f.order_id AND st.revision=f.revision
        WHERE p.order_id=? AND f.order_id=p.order_id AND f.warehouse_id=p.warehouse_id
        AND st.manual_review=0 AND NOT st.has_shortage ORDER BY p.ref""",
        (oid,),
    )
    sealed = [json.loads(row['promise']) for row in items]
    require(items and digest(sealed) == head['choice_hash'], 'identity')
    for p, r in zip(sealed, items):
        require(
            (p['ref'], p['cod'], p['warehouse'], p['service'])
            == (r['ref'], r['cod_minor'], r['warehouse_id'], r['service'])
            and p['warehouse'] in ctx.stores,
            'identity',
        )
        p.update(status=r['status'], tracking_number=r['tracking_number'], fulfillment_id=r['fulfillment_id'])
    verify_allocations(ctx.c, oid, sealed, read_only=True)
    return order, sealed


def shipment_lines(ctx, oid, p):
    result = []
    counts = Counter()
    for row in rows(
        ctx.c,
        """SELECT s.*,a.data AS shipment,m.qty_delta,i.sku_id,o.woo_line_item_id,b.expiry_date
      FROM rec_sources s JOIN rec_actions a ON a.id=s.id||':'||? AND a.kind='source_shipped' AND a.order_id=s.order_id
      JOIN inv_movements m ON m.order_id=s.order_id AND m.ref_type='rec_source' AND m.ref_id=a.id
        AND m.batch_id=s.batch_id AND m.movement_type='sale_out'
      JOIN inv_batches b ON b.id=s.batch_id
      JOIN oms_fulfillment_items i ON i.id=s.fulfillment_item_id
      JOIN oms_order_items o ON o.id=i.order_item_id AND o.order_id=s.order_id
      WHERE s.order_id=? AND i.fulfillment_id=? ORDER BY s.id""",
        (p['ref'], oid, p['fulfillment_id']),
    ):
        snap = json.loads(row['snapshot'])
        sent = json.loads(row['shipment'])
        qty = sent['quantity']
        require(
            sent['source_id'] == row['id']
            and sent['shipment_id'] == p['ref']
            and qty == -row['qty_delta']
            and positive(qty)
            and qty <= row['shipped']
            and snap['pool']['id'] == p['pool']
            and snap['warehouse_id'] == p['warehouse']
            and snap['sku_id'] == row['sku_id'],
            'ownership',
        )
        counts[row['woo_line_item_id']] += qty
        result.append(
            dict(
                source=row['id'],
                batch=row['batch_id'],
                sku=row['sku_id'],
                qty=qty,
                returned=row['returned'],
                shipped=row['shipped'],
                expiry=str(row['expiry_date'] or ''),
                pool=snap['pool']['name'],
                contract=snap['contract']['name'],
                owner_id=snap['pool']['id'],
                currency=snap['currency'],
                unit_cost=snap['unit_cost'],
                frozen=digest(snap),
            )
        )
    require(dict(counts) == p['items'], 'quantity')
    return result


def money_trace(lines, receipt):
    known = {}
    if receipt:
        for k in ('paid', 'shipping', 'service'):
            require(type(receipt.get(k)) is int and receipt[k] >= 0, 'proof')
        proof_key(receipt['proof'])
        require(receipt.get('unit') == 'PLN', 'amount')
        known = dict(
            paid=money(receipt['paid']),
            service=money(receipt['service']),
            freight=money(receipt['shipping']),
            proof=receipt['proof'],
        )
    costs = Decimal(0)
    try:
        for line in lines:
            unit = line['unit_cost']
            require(unit is not None and Decimal(str(unit)).is_finite() and Decimal(str(unit)) >= 0, 'cost')
            if line['currency'] != 'PLN':
                proof_key(receipt.get('fx_proof'))
            costs += convert(Decimal(str(unit)) * line['qty'], line['currency'], 'PLN', receipt.get('fx', {}))
    except (ArithmeticError, Hold, ReconciliationError, ValueError, TypeError):
        return dict(known, cost='待核', net='待核')
    amount = dict(cost=str(costs), net='待核')
    if not receipt:
        return amount
    net = (Decimal(receipt['paid'] - receipt['shipping'] - receipt['service']) / 100) - costs
    return dict(amount, **known, net=f'{net:.2f}')


def prior_cases(ctx, oid):
    return [
        json.loads(r['detail'])
        for r in rows(
            ctx.c,
            "SELECT detail FROM parcel_lab_events WHERE order_id=? AND kind='aftercare' ORDER BY seq",
            (oid,),
        )
    ]


def proposal(ctx, oid, p, claims, lines, prior, evidence, receipt, allocation):
    result = []
    for claim in claims:
        if claim.get('ref') != p['ref']:
            continue
        kind = claim.get('kind')
        require(kind in ACTIONS, 'proof')
        proof = proof_key(claim.get('proof'))
        key = digest(['aftercare', proof.casefold()])
        details = dict(
            kind=kind,
            ref=p['ref'],
            proof=proof,
            dispatch=digest(evidence),
            shipment=evidence['receipt'],
            original=[dict(source=s['source'], batch=s['batch'], basis=s['frozen']) for s in lines],
        )
        entry = dict(label=ACTIONS[kind], proof=proof, key=key)
        result.append(entry)
        if ctx.c.execute("SELECT 1 FROM parcel_lab_events WHERE event_key=?", (key,)).fetchone():
            entry['state'] = '该凭证已登记，禁止重复处理'
            continue
        if claim.get('verified') is not True or claim.get('receipt') != evidence['receipt']:
            entry['state'] = '缺独立凭证或包裹不符'
            continue
        related = [r for r in prior if r['ref'] == p['ref']]
        if kind == 'refund':
            total = claim.get('amount')
            cap = min(receipt.get('paid', 0), allocation.get('total', p['cod']))
            spent = sum(r['amount'] for r in related if r['kind'] == 'refund')
            if not positive(total) or total + spent > cap:
                entry['state'] = '收款依据不足或超过本包已收金额'
                continue
            details.update(
                amount=total,
                party='pending',
                unit='PLN',
                paid=receipt['paid'],
                payment_proof=receipt['proof'],
                limit=cap,
                adjustment='pending',
                settled=0,
            )
            entry['note'] = f'{money(total)} PLN，损失承担待核'
        else:
            matches = [s for s in lines if s['batch'] == claim.get('batch') and s['sku'] == claim.get('sku')]
            require(len(matches) == 1, 'identity')
            original = matches[0]
            qty = claim.get('qty')
            sid = original['source']
            consumed = sum(
                r['qty']
                for r in related
                if r.get('source') == sid and (r['kind'] == 'replace') == (kind == 'replace')
            )
            if not positive(qty) or qty + consumed > original['qty']:
                entry['state'] = '超过本包原批次数量'
                continue
            if kind != 'replace':
                if (
                    claim.get('received') is not True
                    or p['status'] not in ('delivered', 'returned')
                    or qty + original['returned'] > original['shipped']
                ):
                    entry['state'] = '缺实收或数量依据，暂不入库'
                    continue
                if (
                    kind == 'good'
                    and original['expiry']
                    and date.fromisoformat(original['expiry'][:10]) < wall_clock(ctx.opts).date()
                ):
                    entry['state'] = '批次过期，不可恢复可售'
                    continue
            details.update(source=sid, qty=qty, batch=original['batch'], new_revenue=0)
            entry['note'] = f"{original['pool']} · 批次 {original['batch']} · {qty} 件"
        entry['data'] = details
        entry['token'] = digest(
            [ctx.user.id, oid, p['ref'], evidence, claim, lines, receipt, prior, allocation]
        )
    return result


def trace(ctx, oid):
    order, parcels = frozen_shipments(ctx, oid)
    cfg = ctx.opts.get('care', {}).get(oid, {})
    all_claims = [x for case in ctx.opts.get('care', {}).values() for x in case.get('claims', [])]
    all_receipts = [
        x for case in ctx.opts.get('care', {}).values() for x in case.get('receipts', {}).values()
    ]
    references = {p['ref'] for p in parcels}
    require(
        set(cfg.get('receipts', {})) <= references
        and all(r.get('ref') in references for r in cfg.get('claims', [])),
        'proof',
    )
    for entry in cfg.get('claims', []):
        require(
            sum(
                1
                for obj in all_claims
                if str(obj.get('proof')).casefold() == proof_key(entry['proof']).casefold()
            )
            == 1,
            'proof',
        )
    allocations = apportion(order, parcels, cfg.get('invoice'))
    prior = prior_cases(ctx, oid)
    result = []
    now = wall_clock(ctx.opts)
    for p in parcels:
        ref = p['ref']
        item = dict(
            ref=ref,
            method=SERVICES[p['service']],
            label=LABELS[p['status']],
            cod=money(p['cod']),
            sources=[],
            actions=[],
            split={k: money(v) for k, v in allocations.get(ref, {}).items()},
        )
        result.append(item)
        observation = last_observation(ctx, oid, p, now)
        if not observation or not observation.get('dispatch_proof'):
            require(
                ref not in cfg.get('receipts', {})
                and not any(q['ref'] == ref for q in cfg.get('claims', [])),
                'proof',
            )
            continue
        lines = shipment_lines(ctx, oid, p)
        receipt = cfg.get('receipts', {}).get(ref, {})
        if receipt:
            require(
                receipt.get('shipment') == observation['receipt']
                and receipt.get('proof')
                and sum(
                    1
                    for entry in all_receipts
                    if str(entry.get('proof')).casefold() == proof_key(receipt['proof']).casefold()
                )
                == 1,
                'proof',
            )
        all_previous = [r for r in prior if r['ref'] == ref and r['kind'] == 'refund']
        require(
            all(
                receipt
                and r['payment_proof'] == receipt.get('proof')
                and r['paid'] == receipt.get('paid')
                and r['shipment'] == observation['receipt']
                for r in all_previous
            ),
            'proof',
        )
        accounting = money_trace(lines, receipt)
        if accounting['net'] == '待核':
            item['exception'] = '历史成本或汇率待核' if accounting['cost'] == '待核' else '回款和费用凭证待核'
        elif receipt['paid'] != allocations.get(ref, {}).get('total', p['cod']):
            item['exception'] = '实收与计划应付金额有差异，请核对'
        elif all_previous:
            item['exception'] = '退款申请尚未结算'
        item.update(
            sources=lines,
            money=accounting,
            actions=proposal(
                ctx,
                oid,
                p,
                cfg.get('claims', []),
                lines,
                prior,
                observation,
                receipt,
                allocations.get(ref, {}),
            ),
        )
    return dict(oid=oid, parcels=result, prior=len(prior))


def care_page(ctx, orders):
    require(finance(ctx), 'scope')
    output = []
    for row in orders:
        oid = row['id']
        if ctx.c.execute("SELECT 1 FROM parcel_plans WHERE order_id=?", (oid,)).fetchone():
            try:
                output.append(trace(ctx, oid))
            except (Hold, KeyError, ValueError, ReconciliationError, TypeError):
                output.append(dict(oid=oid, error='包裹、凭证、金额或货权未能核对，整单暂停操作。'))
    return dict(rows=output)


def decide(ctx, view, form, record):
    require(finance(ctx), 'scope')
    require(
        set(form) == {'action', 'csrf', 'confirmed', 'token'} and form['action'] == 'care' and form['token'],
        'selection',
    )
    matches = [
        (r['oid'], a)
        for r in view['rows']
        for p in r.get('parcels', [])
        for a in p['actions']
        if a.get('token') == form['token']
    ]
    require(len(matches) == 1, 'changed')
    oid, action = matches[0]
    data = action['data']
    with ctx.c._raw.transaction():
        record(ctx, 'aftercare', action['key'], data, oid)
        if data['kind'] in ('good', 'damaged'):
            return_source(
                ctx.c,
                data['source'],
                data['qty'],
                data['kind'] == 'good',
                ACTIONS[data['kind']],
                action['key'],
                ctx.user.id,
            )
    return '已登记隔离演练。退款和补发只保留申请，不生成财务分录或外部任务。'
