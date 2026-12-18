"""Build explanations from authorized local inventory and commit a reviewed plan atomically."""

from collections import Counter
from itertools import product
from decimal import Decimal

from parcel_inventory import batch_report, inventory_access, mapped_lines
from parcel_promise import Hold, digest, positive, preferred_whole_order, promises, require
from parcel_recovery import ID, differences, operator, record, references, snapshot, time_window
from parcel_store import ORDER_SELECT, approve_split, check_new, note, reserve, source, split_key
from reconciliation_core import order_config, rows
from shipping_review import SERVICES, parse
from sync_order_versions import decide, revision

REASONS = {
    'service': '配送方式、地址或柜号不匹配',
    'address': '收件地址或邮编不完整',
    'locker': '缺少可核实的自提柜编号',
    'point_unverified': '自提柜未核实或暂停使用',
    'point_cod': '该自提柜的代收能力或限额不满足要求',
    'charge': '该渠道未确认支持代收',
    'stock': '整单库存不足',
    'cod_limit': '超出代收上限',
    'ownership': '尚未配置货权合同',
    'owner': '货权或服务与仓库不符',
    'pool': '货盘不在渠道许可范围',
    'consent': '缺少客户的分包确认依据',
    'weight': '重量超限或未核实',
    'size': '箱规超限或未核实',
    'cross_capability': '仓库尚未确认这组跨仓代收渠道',
    'split_cod': '分包代收未获批准',
    'split': '分包未启用',
    'amount': '分包金额与订单不符',
    'payment': '支付或代收条件异常',
    'contact': '收件联系信息不完整',
    'mapping': '商品映射不完整',
    'prior_activity': '已有履约或库存操作，请先核实原记录',
    'manual_upload': '找到人工上传或仓库记录，请核对原单，暂停重复分配',
    'difference': '断开期快照与本地订单不一致，请先核对差异',
    'history': '静默补录的历史订单不能再次分配',
    'packing': '缺少经过核实的重量和箱规',
    'status': '订单状态或币种不适合分配',
    'quantities': '分包数量与订单不一致',
    'changed': '订单、权限、库存或审核条件已变化，请刷新重审',
    'review': '先解决原有待核问题，再重新分配',
    'lines': '仅支持一组配送或已确认的两组配送',
    'limit': '候选方案过多，请缩小已批准的供货范围',
}
OVERRIDES = {
    'stock_plan': '经批准调整备货顺序',
    'capacity': '经批准调整发货能力',
    'manual': '无唯一优先顺序，逐单核准',
}
RETURNS = {'evidence': '需要补充依据', 'contact': '待确认客户要求', 'supply': '待确认货源或库存'}


def options(order, rule, stores, dimensions):
    """Only the original shipping-line IDs and services can form a plan."""
    lines = parse(order['shipping_lines'], list)
    require(
        lines and len(lines) <= 2 and all(isinstance(l, dict) and positive(l.get('id')) for l in lines),
        'lines',
    )
    require(len({l['id'] for l in lines}) == len(lines), 'lines')
    result = []
    rejected = []
    for line in lines:
        key = str(line['id'])
        service = rule['methods'].get(f"{line.get('method_id')}:{line.get('instance_id')}")
        require(service in SERVICES, 'service')
        box = dimensions.get(key)
        require(
            isinstance(box, dict) and box.get('confirmed') is True and box.get('grams') and box.get('mm'),
            'packing',
        )
        choices = []
        for wid, name in stores.items():
            caps = rule['warehouses'][str(wid)]
            limits = rule['packages']['limits'].get(str(wid), {}).get(service, {})
            pools = limits.get('pools')
            reason = None
            if service not in caps or order['warehouse_id'] not in (None, wid):
                reason = 'service'
            elif order['payment_method'] == 'cod' and caps[service] is not True:
                reason = 'charge'
            elif not isinstance(pools, list) or not pools or not all(isinstance(p, str) and p for p in pools):
                reason = 'pool'
            if reason:
                rejected.append(dict(name=name, service=SERVICES[service], reason=REASONS[reason]))
                continue
            for pool in sorted(set(pools)):
                choices.append((key, dict(warehouse=wid, pool=pool, grams=box['grams'], mm=box['mm'])))
        result.append(choices)
    require(len(result[0]) * len(result[-1] if len(result) > 1 else [1]) <= 64, 'limit')
    return [dict(parts) for parts in product(*result)], rejected


def evaluate(conn, order, rule, stores, terms, assignment, mapped, labels, cache):
    oid = order['id']
    card = dict(
        warehouses=' + '.join(stores[a['warehouse']] for a in assignment.values()),
        selectable=False,
        shortages=[],
        packages=[],
        reason=None,
        eligible=False,
        cross=False,
    )
    try:
        parcels = promises(order, rule, assignment)
        needs = Counter()
        ownership = {}
        for p in parcels:
            items = Counter()
            for key, n in p['items'].items():
                require(ownership.setdefault((p['warehouse'], key), p['pool']) == p['pool'], 'ownership')
                needs[p['warehouse'], mapped[key], p['pool']] += n
                items[mapped[key]] += n
            card['packages'].append(
                dict(
                    warehouse=stores[p['warehouse']],
                    service=SERVICES[p['service']],
                    qty=sum(p['items'].values()),
                    amount=f"{Decimal(p['cod'])/100:.2f}",
                    pool=None,
                    items=[dict(sku=labels[s], qty=q) for s, q in sorted(items.items())],
                )
            )
        material = []
        for (wid, sku, pool), qty in sorted(needs.items()):
            key = wid, sku, pool, qty
            if key not in cache:
                require(len(cache) < 128, 'limit')
                cache[key] = batch_report(conn, oid, wid, sku, pool, terms, False, qty, bind_version=True)
            item = cache[key]
            material.append((key, item))
            for p, display in zip(parcels, card['packages']):
                if (p['warehouse'], p['pool']) == (wid, pool):
                    display['pool'] = item['pool']
            if item['reason']:
                card['shortages'].append(f"{labels[sku]} · {item['reason']}")
            elif item['short']:
                card['shortages'].append(
                    f"{stores[wid]} · {labels[sku]} · 需要 {qty} 件，可用 {item['available']} 件"
                )
            else:
                card.setdefault('available', []).append(
                    f"{stores[wid]} · {labels[sku]} · 需要 {qty} 件，可用 {item['available']} 件"
                )
        require(not card['shortages'], 'stock')
        card['cross'] = len({p['warehouse'] for p in parcels}) > 1 and order['payment_method'] == 'cod'
        if card['cross']:
            split_key(conn, order, rule, parcels)
        card.update(eligible=True, assignment=assignment, stock_hash=digest(material))
    except Hold as exc:
        if str(exc) == 'limit':
            raise
        card['reason'] = REASONS.get(str(exc), '配送或货权依据不完整')
    return card


def rank(cards, rule, split, allow_override):
    viable = [c for c in cards if c['eligible']]
    if not viable:
        return '没有符合全部条件的方案，保留待核。'
    for c in viable:
        c['selectable'] = True
    if split:
        return '保留客户确认的分包方案。请逐包核实配送、数量和代收。'
    if len(viable) == 1:
        viable[0]['recommended'] = True
        return '只有一个货盘满足整单要求，待人工复核。'
    try:
        offers = [dict(pool=next(iter(c['assignment'].values()))['pool'], card=c) for c in viable]
        preferred_whole_order(rule, offers)['card']['recommended'] = True
    except Hold as exc:
        if str(exc) != 'priority':
            raise
    for card in viable:
        if not card.get('recommended'):
            card['override'] = True
            card['selectable'] = allow_override
    if any(c.get('recommended') for c in viable):
        return '多个货盘可以整单发出，已按批准的货盘顺序推荐。'
    return '优先顺序缺失、不完整或并列，需授权人员逐单确认。'


def check_snapshot(conn, order, cfg):
    batch = cfg.get('history')
    if not batch:
        return
    start, end = time_window(batch)
    created = revision(dict(date_modified_gmt=order['date_created_gmt']))
    require(created, 'difference')
    group = [
        r
        for r in batch['orders']
        if r.get('id') == order['woo_id'] or (r.get('order_key') and r['order_key'] == order['order_key'])
    ]
    if not group:
        require(batch.get('complete') is not True or not start <= created < end, 'difference')
        return
    require(
        start <= created < end
        and all(
            r.get('source') == order['source']
            and r.get('id') == order['woo_id']
            and r.get('order_key') == order['order_key']
            and r.get('date_created_gmt') == order['date_created_gmt']
            for r in group
        ),
        'difference',
    )
    local = conn.execute('SELECT * FROM orders WHERE id=?', (order['id'],)).fetchone()
    latest, _ = decide(group, None)
    require(latest and not differences(dict(local), latest), 'difference')
    require(
        all(digest(row) == digest(latest) for row in group if revision(row) == revision(latest)),
        'difference',
    )


def allocation(conn, user, config, desk, oid):
    site, woo, rule, stores = inventory_access(conn, user, config, oid)
    cfg = snapshot(desk, site)
    raw = conn.execute(ORDER_SELECT, (oid, rule['url'], woo)).fetchone()
    require(raw, 'identity')
    order = dict(raw)
    report = dict(
        site=site,
        oid=oid,
        cards=[],
        rejected=[],
        can_review=operator(conn, user, rule, stores),
        can_defer=False,
        assigned=False,
        deferred=False,
        parties=[],
        split=False,
    )
    if conn.execute('SELECT 1 FROM parcel_plans WHERE order_id=?', (oid,)).fetchone():
        return dict(report, assigned=True, message='已有冻结的分仓记录，请查看原包裹。重复请求不会再次预留。')
    try:
        require(order['status'] == 'processing' and order['currency'] == 'PLN', 'status')
        check_new(conn, oid)
        require(oid not in references(desk, site, rule, cfg), 'manual_upload')
        check_snapshot(conn, order, cfg)
        hold = conn.execute('SELECT reason FROM parcel_review WHERE order_id=?', (oid,)).fetchone()
        if hold:
            require(
                hold[0]
                in (
                    'stock',
                    'mapping',
                    'split_review',
                    'cross_capability',
                    'priority',
                    'ownership',
                    'batch_or_contract',
                    'desk_deferred',
                    'service',
                    'split_cod',
                    'split',
                    'consent',
                ),
                'review',
            )
        report['deferred'] = bool(hold and hold[0] == 'desk_deferred')
        report['can_defer'] = report['can_review'] and not report['deferred']
        dims = cfg.get('packing', {}).get(oid, {})
        terms = order_config(conn, oid)
        report['ticket'] = digest([user.id, order, rule, terms, dims, report['deferred']])
        require(terms and terms.get('currency') == 'PLN' and terms.get('contracts'), 'ownership')
        mapped, labels, _ = mapped_lines(conn, site, order)
        choices, report['rejected'] = options(order, rule, stores, dims)
        cache = {}
        cards = [evaluate(conn, order, rule, stores, terms, a, mapped, labels, cache) for a in choices]
        split = len(parse(order['shipping_lines'], list)) > 1
        allow_override = user.id in cfg.get('override_reviewers', [])
        msg = rank(cards, rule, split, allow_override)
        if any(card.get('cross') for card in cards):
            allowed = cfg.get('freight_parties', [])
            if allowed:
                report['parties'] = rows(
                    conn,
                    "SELECT id,name FROM rec_objects WHERE kind='party' AND id=ANY(?) ORDER BY id",
                    (allowed,),
                )
        cards.sort(key=lambda c: (not c.get('recommended'), not c['selectable'], not c['eligible']))
        version = digest(
            [
                report['ticket'],
                cards,
                report['parties'],
                report['rejected'],
                mapped,
                labels,
                stores,
                allow_override,
            ]
        )
        for card in cards:
            if card['cross'] and not report['parties']:
                card.update(selectable=False, reason='未配置可选的额外运费承担方')
            if card['selectable'] and report['can_review']:
                card['token'] = digest([version, card['assignment']])
        report.update(cards=cards, split=split, message=msg)
    except Hold as exc:
        report['message'] = REASONS.get(str(exc), '资料不完整，请复核原订单和货盘配置。')
    return report


def decide_allocation(
    conn, user, config, desk, oid, *, token, reference, action, reason='', freight='', consent=False
):
    site, _, rule, stores = inventory_access(conn, user, config, oid)
    require(operator(conn, user, rule, stores), 'scope')
    require(isinstance(reference, str) and ID.fullmatch(reference), 'evidence')
    require(action in ('reserve', 'defer') and isinstance(token, str) and token, 'selection')
    with conn._raw.transaction():
        _, order = source(conn, oid, rule)
        view = allocation(conn, user, config, desk, oid)
        require(view['can_review'] and not view['assigned'], 'changed')
        if action == 'defer':
            require(view['can_defer'] and token == view['ticket'] and reason in RETURNS, 'changed')
            note(conn, oid, 'desk_deferred', order)
        else:
            matches = [c for c in view['cards'] if c.get('token') == token]
            require(len(matches) == 1, 'changed')
            chosen = matches[0]
            if chosen.get('override'):
                require(reason in OVERRIDES, 'override')
            else:
                require(not reason, 'selection')
                reason = 'split' if view['split'] else 'recommended'
            if view['split']:
                require(consent is True, 'consent')
            assignments = chosen['assignment']
            if chosen['cross']:
                require(freight and freight in {p['id'] for p in view['parties']}, 'freight_party')
                approve_split(
                    conn, oid, rule, assignments, reviewer=user, freight_party=freight, decision_ref=reference
                )
            else:
                require(not freight, 'freight_party')
            if view['deferred']:
                conn.execute("DELETE FROM parcel_review WHERE order_id=? AND reason='desk_deferred'", (oid,))
            outcome = reserve(conn, oid, rule, assignments)
            require(outcome['status'] == 'reserved', 'changed')
        record(conn, user, oid, action, token, reason, reference)
    return action
