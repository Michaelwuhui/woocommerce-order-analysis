"""Read and reconcile a bounded, server-held offline snapshot. No live Woo or WMS IO."""

from collections import Counter, defaultdict
from datetime import datetime, timedelta, timezone
import re

from cz02_invoice import manual_reference
from parcel_history import restore
from parcel_inventory import site_access
from parcel_preview import can_export
from parcel_promise import digest, positive, require
from parcel_waybill import claim, package_conflicts, tracking_key
from reconciliation_core import rows
from sync_order_versions import decide, facts, revision

GROUPS = {
    'ready': '可静默补录',
    'manual': '人工上传待核',
    'pending': '尚未处理完',
    'conflict': '差异或冲突',
    'evidence': '缺少凭证',
    'local': '仅本地有',
    'existing': '已存在',
    'restored': '已补录',
}
WHY = {
    'identity': '站点、源单主键或订单标识不一致',
    'window': '创建时间不在本次断开区间或版本时间异常',
    'missing': '缺少可比较的源站版本时间',
    'unresolved': '仍在处理，不能按已完成订单补入',
    'manual_upload': '系统已有人工上传回执，请核对原单，禁止重复发货',
    'prior_activity': '本地已有发货、库存、通知或账务记录',
    'conflict': '同一版本存在不同内容',
    'items': '商品行或数量不完整',
    'currency': '币种不符',
    'amount': '金额异常',
}
STATES = {
    'processing': '处理中',
    'completed': '已完成',
    'cancelled': '已取消',
    'refunded': '已退款',
    'pending': '待付款',
    'on-hold': '暂挂',
    'failed': '失败',
}
ID = re.compile(r'[A-Za-z0-9][A-Za-z0-9_.-]{0,95}')


def operator(conn, user, rule, stores):
    return user.id in rule['packages'].get('reviewers', []) and all(can_export(conn, user, w) for w in stores)


def record(conn, user, oid, action, token, reason, reference):
    conn.execute(
        """INSERT INTO parcel_desk_decisions(order_id,action,reviewer_id,version_hash,reason,decision_ref)
         VALUES(?,?,?,?,?,?)""",
        (oid, action, user.id, token, reason, reference),
    )


def snapshot(desk, site):
    cfg = desk.get('sites', {}).get(str(site), {})
    require(desk.get('scope') == 'synthetic' and isinstance(cfg, dict) and cfg, 'scope')
    return cfg


def time_window(batch):
    def stamp(name):
        value = batch.get(name)
        require(isinstance(value, str) and value.endswith(('Z', '+00:00')), 'window')
        return revision({'date_modified_gmt': value})

    start, end = stamp('start'), stamp('end')
    require(
        start and end and start < end <= datetime.now(timezone.utc) and end - start <= timedelta(days=31),
        'window',
    )
    return start, end


def references(desk, site, rule, context):
    """Keep uploaded ledger, actual response and terminal business evidence independent."""
    index = defaultdict(dict)
    used = defaultdict(set)
    for field in ('uploads', 'receipts', 'proofs'):
        entries = context.get(field, [])
        require(isinstance(entries, list) and len(entries) <= 250, 'page')
        for row in entries:
            require(
                isinstance(row, dict)
                and isinstance(row.get('oid'), str)
                and re.fullmatch(f'{site}-[1-9][0-9]{{0,17}}', row['oid']),
                'identity',
            )
            oid = row['oid']
            if field in index[oid]:
                index[oid]['problem'] = '同一订单存在多条凭证，请核实换号或重复上传'
            index[oid][field] = row
            if field == 'proofs':
                key = row.get('evidence')
                if isinstance(key, str) and ID.fullmatch(key):
                    used['proof', key.upper()].add(oid)
                continue
            for name in ['reference', 'tracking']:
                val = row.get(name)
                if isinstance(val, str) and ID.fullmatch(val):
                    used[name, val.upper()].add(oid)
            cz = rule.get('cz02') or {}
            if (
                not cz.get('account')
                or row.get('account') != cz['account']
                or row.get('warehouse') != 'CZ02'
                or row.get('reference') != manual_reference(desk.get('prefixes'), oid)
            ):
                index[oid]['problem'] = '仓库账号、仓库或原客户参考号不一致'
    # One tracking number or original reference must not authenticate two sites.
    for other, cfg in desk['sites'].items():
        if other == str(site):
            continue
        for row in cfg.get('uploads', []) + cfg.get('receipts', []):
            for name in ('reference', 'tracking'):
                value = row.get(name)
                if isinstance(value, str) and (name, value.upper()) in used:
                    used[name, value.upper()].add(None)
    for owners in used.values():
        if len(owners) > 1:
            for oid in owners - {None}:
                index[oid]['problem'] = '客户参考号、运单或凭证重复使用'
    for info in index.values():
        up, reply = info.get('uploads'), info.get('receipts')
        if up is None and reply is None:
            continue
        info['manual'] = '缺少上传台账或对应仓库回执'
        if up is None or reply is None:
            continue
        a, b = up.get('tracking'), reply.get('tracking')
        if not all(isinstance(x, str) and ID.fullmatch(x) for x in (a, b)):
            info['manual'] = '缺少可核对的原运单号'
        elif a != b:
            info['problem'] = '仓库运单与上传台账不同，请核实换号记录'
        else:
            sent = revision({'date_modified_gmt': reply.get('dispatched_gmt')})
            if (
                reply.get('status') in ('shipped', 'in_transit', 'delivered')
                and sent
                and sent <= datetime.now(timezone.utc)
                and not reply.get('error')
            ):
                info['dispatched'] = sent.isoformat()
                del info['manual']
            else:
                info['manual'] = '原单和运单相符，仍需核实实际出库时间和状态'
    return index


def _dispatch_keys(trace):
    """Only a matched upload and actual dispatch can reserve the original identifiers."""
    if not trace.get('dispatched') or trace.get('problem'):
        return None
    receipt = trace['receipts']
    return digest(['CZ02', 'reference', receipt['reference'].upper()]), tracking_key(receipt['tracking'])


def _check_prior_dispatches(conn, evidence):
    pairs = {oid: keys for oid, trace in evidence.items() if (keys := _dispatch_keys(trace))}
    if not pairs:
        return
    prior = rows(
        conn,
        """SELECT order_id, reference_hash, tracking_hash FROM parcel_history_dispatch
           WHERE order_id=ANY(?) OR reference_hash=ANY(?) OR tracking_hash=ANY(?)""",
        (list(pairs), [a for a, _ in pairs.values()], [b for _, b in pairs.values()]),
    )
    by_order = {r['order_id']: (r['reference_hash'], r['tracking_hash']) for r in prior}
    references_used = {a for a, _ in by_order.values()}
    waybills_used = {b for _, b in by_order.values()}
    existing = package_conflicts(conn, {oid: evidence[oid]['receipts']['tracking'] for oid in pairs})
    for oid, pair in pairs.items():
        if oid in existing:
            evidence[oid]['problem'] = '运单与已登记包裹重复，请核对原始凭证'
        elif oid in by_order:
            if by_order[oid] != pair:
                evidence[oid]['problem'] = '原客户参考号或运单已变化，请核对换号记录'
        elif pair[0] in references_used or pair[1] in waybills_used:
            # No other order number, site, account or waybill in the response.
            evidence[oid]['problem'] = '客户参考号或运单与历史补录重复，请核对原始凭证'


def differences(local, source):
    before, after = facts(local), facts(source)
    labels = {
        'status': '状态',
        'number': '展示单号',
        'order_key': '订单标识',
        'currency': '币种',
        'payment_method': '支付方式',
        'transaction_id': '支付记录',
        'customer_note': '买家备注',
        'line_items': '商品或数量',
        'shipping': '收件资料',
        'shipping_lines': '配送方式或分包',
        'billing': '账单资料',
        'meta_data': '附加字段',
        'refunds': '退款记录',
    }
    found = list(dict.fromkeys(labels.get(k, '金额或费用') for k, v in before.items() if v != after[k]))
    if revision(local) != revision(source):
        found.append('修改时间')
    if local.get('date_created_gmt') != source.get('date_created_gmt'):
        found.append('下单时间')
    if any(
        (local.get(key) or None) != (source.get(key) or None) for key in ('date_paid', 'date_paid_gmt')
    ) or bool(local.get('set_paid')) != bool(source.get('set_paid')):
        found.append('付款标记或时间')
    if any(
        (local.get(key) or None) != (source.get(key) or None)
        for key in ('date_completed', 'date_completed_gmt')
    ):
        found.append('完成时间')
    return found


def _classify(conn, oid, source, plan, evidence):
    if evidence.get('problem'):
        return 'conflict', evidence['problem']
    reason = plan.get('reason')
    if reason in ('identity', 'missing', 'conflict', 'window') or not source:
        return 'conflict', WHY.get(reason, '源站身份或版本冲突')
    if plan['status'] == 'existing':
        local = conn.execute("SELECT * FROM orders WHERE id=?", (oid,)).fetchone()
        require(local, 'identity')
        fields = differences(dict(local), source)
        if fields:
            return (
                'conflict',
                f"本地{STATES.get(local['status'],'状态待核')}，{'、'.join(fields)}与源站不同，保留原记录",
            )
    if evidence.get('manual'):
        return 'manual', evidence['manual']
    if evidence.get('dispatched'):
        created = revision({'date_modified_gmt': source.get('date_created_gmt')})
        if (
            not created
            or datetime.fromisoformat(evidence['dispatched']) < created
            or source.get('status') != 'completed'
        ):
            return 'conflict', '已出库凭证与源站状态或时间不符，需人工核实'
    proof = evidence.get('proofs', {})
    if proof and (proof.get('source_hash') != digest(source) or proof.get('status') != source.get('status')):
        return 'conflict', '处理凭证与当前订单版本不符'
    if plan['status'] == 'existing':
        prior = conn.execute(
            """SELECT h.evidence,d.order_id FROM parcel_history h
               LEFT JOIN parcel_history_dispatch d ON d.order_id=h.order_id WHERE h.order_id=?""",
            (oid,),
        ).fetchone()
        if prior:
            if proof and (proof.get('confirmed') is not True or proof.get('evidence') != prior['evidence']):
                return 'conflict', '处理凭证已变更或撤回，请核对原补录记录'
            if evidence.get('dispatched') and not prior['order_id']:
                return 'conflict', '原补录未保存对应出库依据，请核对新提供的运单'
            return 'restored', '已静默补入，本次跳过'
        return 'existing', '身份和订单内容相符，不覆盖'
    if reason:
        category = {'manual_upload': 'manual', 'unresolved': 'pending'}.get(reason, 'conflict')
        return category, WHY.get(reason, '已有异常记录，请先核实')
    code = proof.get('evidence')
    if not (proof.get('confirmed') is True and isinstance(code, str) and ID.fullmatch(code)):
        return 'evidence', '缺少独立核实的处理凭证'
    if conn.execute(
        'SELECT 1 FROM parcel_history WHERE site_id=? AND lower(evidence)=lower(?)',
        (int(oid.split('-')[0]), code),
    ).fetchone():
        return 'conflict', '此凭证已用于其他补录'
    return 'ready', '处理凭证一致' + ('，人工上传和出库记录已匹配' if evidence.get('dispatched') else '')


def recovery(conn, user, config, desk, site):
    rule, stores = site_access(conn, user, config, site)
    cfg = snapshot(desk, site)
    batch = cfg.get('history')
    require(isinstance(batch, dict), 'scope')
    start, end = time_window(batch)
    orders = batch.get('orders')
    require(isinstance(orders, list) and len(orders) <= 250, 'page')
    require(
        all(isinstance(x, dict) and positive(x.get('id')) and x.get('source') == rule['url'] for x in orders),
        'identity',
    )
    grouped = defaultdict(list)
    for item in orders:
        grouped[f"{site}-{item['id']}"].append(item)
    evidence = references(desk, site, rule, cfg)
    plans = restore(conn, site, rule, orders, start=start, end=end) if orders else {}
    local = set()
    if batch.get('complete') is True:
        candidates = rows(
            conn,
            """SELECT id,date_created_gmt FROM orders WHERE source=? AND
              date_created_gmt>=? AND date_created_gmt<? ORDER BY id LIMIT 501""",
            (rule['url'], str(start.date()), str(end.date() + timedelta(days=1))),
        )
        require(len(candidates) <= 500, 'page')
        for row in candidates:
            stamp = revision({'date_modified_gmt': row['date_created_gmt']})
            if stamp and start <= stamp < end:
                require(re.fullmatch(f'{site}-[1-9][0-9]{{0,17}}', row['id']), 'identity')
                local.add(row['id'])
    ids = sorted(set(grouped) | set(evidence) | local)
    require(len(ids) <= 750, 'page')
    if ids:
        assigned = rows(
            conn,
            """SELECT warehouse_id FROM orders WHERE id=ANY(?) AND warehouse_id IS NOT NULL
           UNION SELECT warehouse_id FROM oms_fulfillments WHERE order_id=ANY(?)
           UNION SELECT warehouse_id FROM parcel_choices WHERE order_id=ANY(?)""",
            (ids, ids, ids),
        )
        require(all(r['warehouse_id'] in stores for r in assigned), 'scope')
    _check_prior_dispatches(conn, evidence)
    result = []
    for oid in ids:
        trace = evidence.get(oid, {})
        source = None
        if oid in grouped:
            source, _ = decide(grouped[oid], None)
            group, reason = _classify(conn, oid, source, plans[oid], trace)
        elif trace:
            group, reason = 'conflict', trace.get('problem', '台账或凭证缺少对应源站订单')
        else:
            group, reason = 'local', '完整快照中未找到源站记录，保留本地订单'
        row = dict(
            oid=oid,
            group=group,
            reason=reason,
            label=GROUPS[group],
            source=STATES.get((source or {}).get('status'), '待核' if source else '—'),
        )
        if group == 'ready':
            row['token'] = digest(
                [user.id, site, oid, rule, batch['start'], batch['end'], plans[oid]['token'], trace]
            )
            row['approval'] = dict(
                token=plans[oid]['token'], confirmed=True, evidence=trace['proofs']['evidence']
            )
        result.append(row)
    count = Counter(r['group'] for r in result)
    result.sort(key=lambda r: (list(GROUPS).index(r['group']), r['oid']))
    return dict(
        site=site,
        rows=result,
        start=start,
        end=end,
        complete=batch.get('complete') is True,
        counts=[(g, label, count[g]) for g, label in GROUPS.items() if count[g]],
        can_review=operator(conn, user, rule, stores),
        ready=count['ready'],
        source_count=len(grouped),
    )


def confirm_recovery(conn, user, config, desk, site, tokens):
    require(
        isinstance(tokens, list) and 0 < len(tokens) <= 250 and len(tokens) == len(set(tokens)), 'selection'
    )
    rule, stores = site_access(conn, user, config, site)
    require(operator(conn, user, rule, stores), 'scope')
    conn.execute('SELECT pg_advisory_xact_lock(47823,hashtext(?))', (str(site),))
    current = recovery(conn, user, config, desk, site)
    selected = [r for r in current['rows'] if r.get('token') in tokens]
    require(current['can_review'] and len(selected) == len(tokens), 'changed')
    approvals = {r['oid']: r['approval'] for r in selected}
    cfg = snapshot(desk, site)
    evidence = references(desk, site, rule, cfg)
    with conn._raw.transaction():
        result = restore(
            conn,
            site,
            rule,
            cfg['history']['orders'],
            start=current['start'],
            end=current['end'],
            approvals=approvals,
        )
        for row in selected:
            require(result[row['oid']]['status'] == 'restored', 'changed')
            keys = _dispatch_keys(evidence[row['oid']])
            if keys:
                # Two different sites may confirm simultaneously. A conflict rolls back
                # this entire selection, including prior rows and their audit entries.
                saved = conn.execute(
                    """INSERT INTO parcel_history_dispatch(order_id,reference_hash,tracking_hash)
                       VALUES (?,?,?) ON CONFLICT DO NOTHING RETURNING order_id""",
                    (row['oid'], *keys),
                ).fetchone()
                require(saved, 'changed')
                claim(conn, keys[1], history_order=row['oid'])
            record(conn, user, row['oid'], 'restore', row['token'], 'verified', row['approval']['evidence'])
    return len(selected)
