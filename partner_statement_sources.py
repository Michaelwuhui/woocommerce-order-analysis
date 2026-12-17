"""Product-source settlement and immutable versions of legacy partner bills.

Product income, supplier capital and warehouse service fees are separate rights.
No stock, WooCommerce, cash or modular-ledger writes are performed here.
"""
from collections import defaultdict
from datetime import datetime, timezone
from decimal import Decimal, ROUND_HALF_UP
import json

from partner_source_policy import (
    CUTOVER_LOCAL, columns, excluded_at_transition, historical, modern_flags, modern_order, units, warehouse_mode,
)
LABELS = {'partner_stock': '合伙人自备货', 'transit_service': '我方备货 · 中转服务', 'pending': '来源待核实'}
CENT = Decimal('.01')


def dec(value):
    number = Decimal(str(value if value not in (None, '') else 0))
    if not number.is_finite():
        raise ValueError('金额无效')
    return number


def money(value):
    return dec(value).quantize(CENT, rounding=ROUND_HALF_UP)


def num(value):
    return float(money(value))


def _has_amount(value):
    return value is not None and bool(str(value).strip())


def allocate(amount, weights):
    """Stable cent allocation, including negative adjustments and zero weights."""
    if not weights:
        return []
    weights = [abs(dec(value)) for value in weights]
    if not sum(weights):
        weights = [Decimal(1)] * len(weights)
    amount = money(amount)
    sign = -1 if amount < 0 else 1
    units = int(abs(amount)/CENT)
    exact = [Decimal(units)*weight/sum(weights) for weight in weights]
    whole = [int(value) for value in exact]
    order = sorted(range(len(weights)),key=lambda index:(-(exact[index]-whole[index]),index))
    for index in order[:units-sum(whole)]:
        whole[index] += 1
    return [Decimal(value)*CENT*sign for value in whole]


def rows(conn, sql, args=()):
    return [dict(row) for row in conn.execute(sql, args).fetchall()]


def exists(conn, table):
    from inv_common import _table_exists
    return _table_exists(conn, table)


def init_sqlite_schema(conn):
    conn.execute('''CREATE TABLE IF NOT EXISTS reconciliation_statement_versions (
        statement_id INTEGER NOT NULL, revision INTEGER NOT NULL,
        summary_json TEXT NOT NULL, lines_json TEXT NOT NULL,
        fees_json TEXT NOT NULL, previous_json TEXT NOT NULL,
        created_at TEXT NOT NULL, actor_id INTEGER,
        settlement_ready INTEGER NOT NULL DEFAULT 1,
        packing_fee_cny TEXT NOT NULL DEFAULT '0.00', pending_orders INTEGER NOT NULL DEFAULT 0,
        PRIMARY KEY(statement_id, revision))''')


def read_version(conn, statement_id, *, details=False, revision=None):
    if not exists(conn, 'reconciliation_statement_versions'):
        return None
    columns = 'revision,summary_json,created_at'
    if details is True or details=='lines':
        columns += ',lines_json'
    if details is True or details=='fees':
        columns += ',fees_json'
    where = 'statement_id=?'
    args = [statement_id]
    if revision is not None:
        where += ' AND revision=?'
        args.append(revision)
    row = conn.execute(f'SELECT {columns} FROM reconciliation_statement_versions WHERE {where} ORDER BY revision DESC LIMIT 1', args).fetchone()
    if not row:
        return None
    result = json.loads(row['summary_json'])
    result.update(revision=row['revision'], snapshot_created_at=row['created_at'])
    if details is True or details=='lines':
        result['source_lines'] = json.loads(row['lines_json'])
    if details is True or details=='fees':
        result['service_lines'] = json.loads(row['fees_json'])
    return result


def save_version(conn, statement_id, snapshot, actor, previous=None):
    if not exists(conn, 'reconciliation_statement_versions'):
        raise ValueError('请先安装商品来源对账快照迁移')
    latest = conn.execute('SELECT MAX(revision) FROM reconciliation_statement_versions WHERE statement_id=?', (statement_id,)).fetchone()[0]
    revision = (latest or 0) + 1
    # Preserve the complete old statement and its order snapshot before refresh.
    previous = previous or {}
    summary = {key: value for key, value in snapshot.items() if key not in ('source_lines', 'service_lines')}
    stamp = datetime.now(timezone.utc).isoformat(timespec='seconds')
    dump = lambda value: json.dumps(value, ensure_ascii=False, separators=(',', ':'), default=str)
    conn.execute('''INSERT INTO reconciliation_statement_versions
        (statement_id,revision,summary_json,lines_json,fees_json,previous_json,created_at,actor_id,
         settlement_ready,packing_fee_cny,pending_orders)
        VALUES (?,?,?,?,?,?,?,?,?,?,?)''', (statement_id, revision, dump(summary),
        dump(snapshot['source_lines']), dump(snapshot['service_lines']), dump(previous), stamp, actor,
        int(snapshot.get('settlement',{}).get('ready',True)),
        str(money(snapshot.get('settlement',{}).get('packing_fee_cny',0))),
        snapshot.get('settlement',{}).get('pending_orders',0)))
    return revision


def _scope(conn, partner, year, month, site_filter=None, manager_filter=None):
    sites = rows(conn, '''SELECT s.id,s.url,s.country,s.manager,s.cod_on_hold_is_shipped
        FROM effective_partner_sites ps JOIN sites s ON s.id=ps.site_id WHERE ps.partner_id=?''', (partner['id'],))
    sites = [site for site in sites if (not site_filter or site['url'] == site_filter)
             and (not manager_filter or site['manager'] == manager_filter)]
    start = f'{year:04d}-{month:02d}-01'
    end = f'{year + (month == 12):04d}-{1 if month == 12 else month + 1:02d}-01'
    if not sites:
        return sites, start, end, '1=0', []
    placeholders = ','.join('?' for _ in sites)
    return sites, start, end, f'o.source IN ({placeholders}) AND o.currency=?', [site['url'] for site in sites] + [partner['currency'] or 'PLN']


def _success(order, site):
    status = order['status'] or ''
    pm = order['payment_method'] or 'cod'
    return (status not in ('failed', 'cancelled', 'checkout-draft', 'trash', 'cheat', 'refunded')
            and not order['is_undelivered']
            and not (status == 'pending' and pm != 'cod')
            and not (status == 'on-hold' and (pm == 'bacs' or not site.get('cod_on_hold_is_shipped'))))


def _confirmation_matches(item, confirmation):
    return (not confirmation.get('conflict')
            and item.get('id') not in (None, '')
            and all(confirmation.get(key) is not None for key in
                    ('order_id','line_item_id','product_id','variation_id','quantity'))
            and str(confirmation['line_item_id']) == str(item['id'])
            and str(confirmation['product_id']) == str(item.get('product_id') or 0)
            and str(confirmation['variation_id']) == str(item.get('variation_id') or 0)
            and units(confirmation['quantity']) == units(item.get('quantity')) and units(item.get('quantity'))
            and confirmation.get('mode') in ('partner_stock','transit_service')
            and isinstance(confirmation.get('evidence'), str) and confirmation['evidence'].strip())


def _confirmations(conn, partner_id):
    result = {}
    if exists(conn, 'rec_objects'):
        for record in rows(conn, "SELECT id,data FROM rec_objects WHERE kind='legacy_product_source' ORDER BY created_at,id"):
            data = json.loads(record['data'])
            key = (str(data.get('order_id')), str(data.get('line_item_id')))
            old = result.get(key)
            conflict = data.get('partner_id', partner_id) != partner_id or bool(old and (
                old['conflict'] or any(old.get(k) != data.get(k) for k in
                ('mode','product_id','variation_id','quantity','warehouse_id'))))
            result[key] = {**data, 'id':record['id'], 'conflict':conflict}
    return result


def _pending_part(quantity, reason):
    return {'mode':'pending', 'quantity':quantity, 'warehouse_id':None,
            'warehouse_code':'', 'warehouse_name':'', 'source_basis':reason}


def _item_matches(part, order_id, item):
    return (part.get('oms_order_id', order_id) == order_id
            and all(part.get(col) is None or str(part[col]) == str(item.get(field) or 0)
                    for col, field in (('wc_product_id','product_id'), ('wc_variation_id','variation_id'))))


def _source_parts(order, item, index, evidence, warehouses, default_warehouse, confirmation=None):
    quantity = units(item.get('quantity'))
    if modern_order(order):
        return [_pending_part(quantity, '模块化货权或权益已接管，旧账隔离')]
    if historical(order) and excluded_at_transition(order):
        return [_pending_part(quantity, '切换日原有排除范围，须复核权益')]
    if confirmation and not _confirmation_matches(item, confirmation):
        return [_pending_part(quantity, '供货来源确认与当前商品身份或数量不一致')]
    parts = []
    for part in evidence:
        if part['status'] == 'superseded' or part['id'] is None:
            continue
        if part['woo_line_item_id'] in (None, ''):
            if part['line_index'] != index or not historical(order):
                continue
        elif str(part['woo_line_item_id']) != str(item.get('id')):
            continue
        allocated, cancelled, fulfilled = (units(part[key]) for key in
                                          ('allocated_qty', 'cancelled_qty', 'fulfilled_qty'))
        if (not _item_matches(part, order['id'], item) or None in (allocated, cancelled, fulfilled)
                or cancelled > allocated or fulfilled > allocated or not part['status']):
            return [_pending_part(quantity, 'OMS 商品身份或数量冲突')]
        qty = fulfilled if part['status'] == 'cancelled' else allocated - cancelled
        if qty < fulfilled:
            return [_pending_part(quantity, 'OMS 分仓与实发数量冲突')]
        if not qty:
            continue
        warehouse = warehouses.get(part['warehouse_id'], {})
        kind = warehouse.get('mode', 'pending')
        if kind == 'pending':
            parts.append(_pending_part(qty, '非本账仓库或货权未证实'))
            continue
        parts.append({'warehouse_id':part['warehouse_id'], 'warehouse_code':warehouse['code'],
                      'warehouse_name':warehouse['name'], 'quantity':qty, 'mode':kind,
                      'fulfillment_id':part['fulfillment_id'], 'fulfillment_item_id':part['id'],
                      'fulfilled_quantity':part['fulfilled_qty'], 'source_basis':'OMS 商品分仓'})
    if not evidence and not order.get('has_oms'):
        if historical(order) and not confirmation and order.get('reviewed_legacy') == 0:
            return [_pending_part(quantity, '未核实历史原单归属，不能按站点认定')]
        # orders.warehouse_id is also backfilled from MIN(warehouse.id) by
        # site country. It cannot prove a new order's financial ownership.
        if not historical(order) and not confirmation:
            return [_pending_part(quantity, '切换后缺少逐行供货或 OMS 分仓凭证')]
        warehouse_id = order['warehouse_id']
        basis = '订单指定仓库'
        if warehouse_id is None and confirmation and confirmation.get('warehouse_id') is not None:
            warehouse_id, basis = confirmation['warehouse_id'], '逐行确认仓库'
        if warehouse_id is None and historical(order):
            warehouse_id, basis = default_warehouse, '历史合伙人供货范围（无 OMS 分仓）'
        warehouse = warehouses.get(warehouse_id, {})
        if warehouse.get('mode', 'pending') == 'pending':
            return [_pending_part(quantity, '未核实本账供货仓库')]
        parts.append({'mode':warehouse['mode'], 'quantity':quantity, 'warehouse_id':warehouse_id,
                      'warehouse_code':warehouse['code'], 'warehouse_name':warehouse['name'],
                      'source_basis':basis, 'fulfilled_quantity':0})
    if sum((part['quantity'] for part in parts), Decimal(0)) != quantity:
        return [_pending_part(quantity, 'OMS 商品分仓数量不完整或超量')]
    if confirmation:
        if (len({part['warehouse_id'] for part in parts}) != 1 or parts[0]['mode'] == 'pending'
                or confirmation.get('warehouse_id', parts[0]['warehouse_id']) != parts[0]['warehouse_id']):
            return [_pending_part(quantity, '整行确认不能覆盖分仓或其他来源')]
        for part in parts:
            part.update(mode=confirmation['mode'], source_override_id=confirmation['id'],
                        source_basis='供货来源已明确确认；'+part['source_basis'],
                        ownership_evidence=confirmation['evidence'])
    return parts


def _oms_identity(conn):
    names = columns(conn, 'oms_order_items')
    extras = [f'oi.{key} AS {alias}' for key, alias in
              (('order_id','oms_order_id'), ('wc_product_id','wc_product_id'), ('wc_variation_id','wc_variation_id'))
              if key in names]
    return ''.join(', ' + value for value in extras)


def _order_items(raw):
    try:
        items = json.loads(raw or '[]')
    except (TypeError, ValueError):
        return []
    return items if isinstance(items, list) and all(isinstance(i, dict) for i in items) else []


def _private_pending(reason, line_id=''):
    # A review marker, not a copy of another supplier's item or the cart.
    return {'mode':'pending', 'mode_label':LABELS['pending'], 'product_name':'来源待核实',
            'line_item_id':line_id, 'warehouse_id':None, 'warehouse_name':'', 'quantity':0,
            'revenue':0., 'nominal_revenue':0., 'shipping_loss':0., 'cost_recovery':None,
            'partner_profit':None, 'our_receivable':None, 'source_basis':reason,
            'pending':[reason], 'row_kind':'product', 'is_revenue':False}


def _parcels(conn, end, scope_sql, scope_args, warehouses, flags, confirmations):
    """Verify physical items once for both historical and per-unit tariffs."""
    shipped = rows(conn, f'''SELECT s.id,s.carrier_slug,s.tracking_number,s.shipped_at,s.status,
        f.order_id,f.warehouse_id AS primary_warehouse_id,o.number,o.source,o.currency,
        o.date_created,o.status AS order_status,o.line_items,{flags},
        si.fulfillment_item_id,si.quantity,fi.fulfilled_qty,fi.allocated_qty,item_f.warehouse_id,
        item_f.order_id AS item_order_id,item_f.status AS item_status,oi.woo_line_item_id
        {_oms_identity(conn)}
        FROM oms_shipments s JOIN oms_fulfillments f ON f.id=s.fulfillment_id
        JOIN orders o ON o.id=f.order_id
        LEFT JOIN oms_shipment_items si ON si.shipment_id=s.id
        LEFT JOIN oms_fulfillment_items fi ON fi.id=si.fulfillment_item_id
        LEFT JOIN oms_fulfillments item_f ON item_f.id=fi.fulfillment_id
        LEFT JOIN oms_order_items oi ON oi.id=fi.order_item_id
        WHERE {scope_sql} AND s.shipped_at<? AND s.shipped_at<>''
        ORDER BY s.shipped_at,s.id,si.fulfillment_item_id''', scope_args+[end])
    dispatched = set()
    needs_proof = sorted({row['id'] for row in shipped if row['status'] in ('label_pending','cancelled')})
    if needs_proof and exists(conn, 'oms_tracking_events'):
        marks = ','.join('?' for _ in needs_proof)
        dispatched = {row['shipment_id'] for row in rows(conn, f'''SELECT DISTINCT shipment_id
            FROM oms_tracking_events WHERE shipment_id IN ({marks}) AND normalized_status IN
            ('shipped','in_transit','out_for_delivery','delivered','returned','undelivered')''',needs_proof)}
    parcels, order_items = {}, {}
    for row in shipped:
        if row['status'] in ('label_pending','cancelled') and row['id'] not in dispatched:
            continue
        tracking = (row['tracking_number'] or '').strip()
        key = ((row['carrier_slug'] or '').strip().casefold(),tracking.casefold()) if tracking else ('missing',row['id'])
        parcel = parcels.setdefault(key, {'first':row,'ids':set(),'orders':set(),'items':{},'pending':[]})
        parcel['ids'].add(row['id']);parcel['orders'].add(row['order_id'])
        if modern_order(row) or (historical(row) and excluded_at_transition(row)):
            parcel['modern'] = True
            continue
        kind = warehouses.get(row['warehouse_id'], {}).get('mode', 'pending')
        if kind == 'pending':
            if warehouses.get(row['primary_warehouse_id'], {}).get('mode') == 'transit_service' and row['item_order_id'] is None:
                parcel['pending'].append('缺少包裹实发商品及数量凭证')
            continue
        if row['order_id'] not in order_items:
            original = _order_items(row['line_items'])
            indexed = {str(i.get('id')):i for i in original}
            order_items[row['order_id']] = indexed if len(indexed) == len(original) else {}
        line_id = str(row['woo_line_item_id'])
        original_item = order_items[row['order_id']].get(line_id)
        if (not original_item or row['woo_line_item_id'] in (None, '') or row['item_order_id'] != row['order_id']
                or row['item_status'] in (None, 'superseded') or not _item_matches(row, row['order_id'], original_item)):
            parcel['pending'].append('包裹商品与订单身份不一致')
            continue
        confirmation = confirmations.get((str(row['order_id']), line_id))
        if confirmation:
            if (not _confirmation_matches(original_item, confirmation)
                    or confirmation.get('warehouse_id', row['warehouse_id']) != row['warehouse_id']
                    or units(row['allocated_qty']) != units(original_item['quantity'])):
                parcel['pending'].append('供货来源确认与当前包裹商品身份或数量不一致')
                continue
            kind = confirmation['mode']
        if kind != 'transit_service':
            continue
        item_id = row['fulfillment_item_id']
        previous = parcel['items'].get(item_id)
        qty = units(row['quantity'])
        if previous and previous['quantity'] != qty:
            parcel['pending'].append('同一运单商品数量冲突')
        if not qty or qty > min(units(n) or 0 for n in
                               (row['fulfilled_qty'], row['allocated_qty'], original_item.get('quantity'))):
            parcel['pending'].append('包裹实发支数缺失或超过商品履约数量')
        parcel['items'][item_id] = {'fulfillment_item_id':item_id, 'line_item_id':line_id,
            'product_name':original_item.get('name',''), 'quantity':int(qty or 0),
            'warehouse_id':row['warehouse_id'], 'warehouse_name':warehouses[row['warehouse_id']]['name']}
    result = []
    for parcel in parcels.values():
        if parcel.get('modern') or not (parcel['items'] or parcel['pending']):
            continue
        first = parcel['first']
        if not (first['tracking_number'] or '').strip():
            parcel['pending'].append('已出库但缺少运单号')
        if len(parcel['orders']) != 1:
            parcel['pending'].append('同一运单关联多个订单，需核实包裹商品')
            parcel['items'].clear()
        result.append({**first, 'shipment_ids':sorted(parcel['ids']), 'items':list(parcel['items'].values()),
                       'pending':list(dict.fromkeys(parcel['pending']))})
    return result


def _unit_service_lines(parcels, start, end, warehouses, rules):
    """Charge physical transit units independently of order outcome or reships."""
    result = []
    for first in parcels:
        stamp = first['shipped_at'][:10]
        rule = next((r for r in reversed(rules) if r['effective_from'] <= stamp < r['effective_to']),None)
        if not rule or not start <= stamp < end:
            continue
        pending = list(first['pending'])
        items = first['items']
        quantity = sum(item['quantity'] for item in items)
        price = dec(rule['unit_fee_cny']) if _has_amount(rule.get('unit_fee_cny')) else None
        if price is None:pending.append('每支打包费缺失')
        elif price < 0:raise ValueError('打包费规则金额不能为负')
        pending = list(dict.fromkeys(pending))
        result.append({'event_key':'transit:'+first['id'],'order_id':first['order_id'],
            'order_number':first['number'],'source':first['source'],'order_date':first['date_created'],
            'order_status':first['order_status'],'market_currency':first['currency'],
            'shipment_id':first['id'],'shipment_ids':first['shipment_ids'],
            'tracking_number':(first['tracking_number'] or '').strip(),'carrier_slug':first['carrier_slug'],
            'shipped_at':first['shipped_at'],'kind':'shipped_units','billing_basis':'shipped_unit',
            'quantity':int(quantity) if items and not pending else None,'items':items,
            'warehouse_id':rule['warehouse_id'],'warehouse_name':warehouses[rule['warehouse_id']]['name'],
            'rule_id':rule['id'],'rule_name':rule['name'],'provider_id':rule.get('provider_id'),
            'unit_fee_cny':num(price) if price is not None else None,
            'amount_cny':num(quantity*price) if not pending else None,
            'reason':'中转实发支数 × 每支打包费；失败、取消、退款、退回和补发均计费',
            'decision':{},'pending':pending,'reship_policy':'charge_all_shipped_units','return_policy':'keep'})
    return result


def _service_lines(conn, partner, start, end, scope_sql, scope_args, warehouses, decisions, flags, confirmations):
    rules = []
    transit_ids = [key for key, value in warehouses.items() if value['mode'] == 'transit_service']
    if len(transit_ids) > 1:
        raise ValueError('中转仓身份冲突，需核实')
    if exists(conn,'rec_objects'):
        for row in rows(conn,"SELECT id,name,data FROM rec_objects WHERE kind='partner_packing_rule' ORDER BY created_at,id"):
            rule = json.loads(row['data'])
            if rule.get('partner_id') == partner['id'] and rule.get('warehouse_id') in transit_ids:
                if rule.get('billing_basis') != 'shipped_unit':raise ValueError('中转打包费计费单位无效')
                if rule['effective_from'] < end and rule['effective_to'] > start:
                    rules.append({**rule,'id':row['id'],'name':row['name']})
    parcels = []
    if exists(conn, 'oms_shipments'):
        parcels = _parcels(conn,end,scope_sql,scope_args,warehouses,flags,confirmations)
    for sid, decision in decisions.items():
        if (not isinstance(decision, dict) or set(decision)-{'reason','evidence'}
                or decision.get('reason') not in ('original','ordinary','warehouse_omission')
                or not isinstance(decision.get('evidence'), str) or not decision['evidence'].strip()):
            raise ValueError('补发分类仅允许有效类型和核对依据')
    # Preserve the original package history for reship classification. Exclude
    # a September order from the new balance even if dispatched in October.
    legacy = _legacy_service_lines(conn,partner,start,end,scope_sql,scope_args,warehouses,decisions,parcels,
                                    transit_ids[0] if transit_ids else None)
    legacy = [line for line in legacy if not any(r['effective_from'] <= line['shipped_at'][:10] < r['effective_to'] for r in rules)]
    per_unit = _unit_service_lines(parcels,start,end,warehouses,rules)
    result = sorted(legacy+per_unit,key=lambda row:(row['shipped_at'],row['shipment_id']))
    if start >= '2026-10-01':
        result = [row for row in result if (row.get('order_date') or '')[:10] >= '2026-10-01']
    if set(decisions) - {row['shipment_id'] for row in result}:
        raise ValueError('补发分类包含本期范围外的运单')
    return result,rules


def _legacy_service_lines(conn, partner, start, end, scope_sql, scope_args, warehouses, decisions, parcels, transit_id):
    if not any(start <= parcel['shipped_at'][:10] < end for parcel in parcels):
        return []
    rules = []
    if exists(conn, 'rec_objects'):
        for row in rows(conn, "SELECT id,name,data,created_at FROM rec_objects WHERE kind='history_rule' ORDER BY created_at,id"):
            rule = json.loads(row['data'])
            if (transit_id is not None and rule.get('warehouse_id') == transit_id
                    and rule.get('partner_id', partner['id']) == partner['id']):
                rules.append({**rule, 'id': row['id'], 'name': row['name']})
    logs = rows(conn, f'''SELECT l.order_id,l.tracking_number,l.is_reship,l.reship_reason
        FROM shipping_logs l JOIN orders o ON o.id=l.order_id WHERE {scope_sql}
        AND l.status<>'pending_sync' ''', scope_args)
    log_index = defaultdict(list)
    for log in logs:
        log_index[(log['order_id'], (log['tracking_number'] or '').strip())].append(log)
    classified = {}
    if exists(conn,'rec_objects'):
        for record in rows(conn,"SELECT id,data FROM rec_objects WHERE kind='legacy_shipment_classification' ORDER BY created_at,id"):
            value = json.loads(record['data'])
            classified[str(value.get('shipment_id'))] = {**value,'classification_id':record['id']}
    first_original = {}
    prior_unknown = set()
    result = []
    for parcel in parcels:
        stamp = parcel['shipped_at'][:10]
        matches = log_index[(parcel['order_id'], (parcel['tracking_number'] or '').strip())]
        flags = {bool(log['is_reship']) for log in matches if log['is_reship'] is not None}
        is_reship = flags.pop() if len(flags) == 1 else None
        stored = classified.get(parcel['id'],{})
        if stored.get('order_id') != parcel['order_id']:
            stored = {}
        decision = decisions[parcel['id']] if parcel['id'] in decisions else stored
        category = decision.get('reason', 'unknown')
        evidence_text = str(decision.get('evidence') or '').strip()
        if is_reship is None and category != 'unknown':
            if category not in ('original','ordinary','warehouse_omission') or not evidence_text:
                raise ValueError('原发/补发分类需要有效类型和核对依据')
            is_reship = category != 'original'
        rule = next((rule for rule in reversed(rules) if rule['effective_from'] <= stamp < rule['effective_to']), None)
        price = dec(rule['management_cny']) if rule and _has_amount(rule.get('management_cny')) else None
        pending, amount, reason = list(parcel['pending']), None, ''
        if pending:
            prior_unknown.add(parcel['order_id'])
        if is_reship is False and category not in ('original', 'unknown'):
            raise ValueError('补发分类与原发凭证冲突')
        kind = 'reship' if is_reship else 'original'
        if is_reship is False:
            if parcel['order_id'] in first_original:
                amount, reason = Decimal(0), '同一原订单拆包不重复收费'
            else:
                first_original[parcel['order_id']] = parcel['id']
                amount, reason = price, '原订单首次中转出库'
                if parcel['order_id'] in prior_unknown:
                    pending.append('更早包裹原发/补发身份待核实，不能重复收原订单费')
        elif is_reship is True:
            category = decision.get('reason', 'unknown')
            evidence = str(decision.get('evidence') or '').strip()
            if category not in ('ordinary', 'warehouse_omission', 'unknown'):
                raise ValueError('补发分类无效')
            if category != 'unknown' and not evidence:
                raise ValueError('补发分类需要填写依据')
            if category == 'ordinary':
                amount, reason = price, '普通补发收费'
            elif category == 'warehouse_omission':
                amount, reason = Decimal(0), '仓库漏发补发免收'
            else:
                pending.append('补发原因待核实')
        else:
            pending.append('运单原发/补发标记缺失或冲突')
            prior_unknown.add(parcel['order_id'])
        if not rule:
            pending.append('缺少出库日生效的中转打包费规则')
        elif price is None:
            pending.append('打包费金额缺失')
        elif price < 0:
            raise ValueError('打包费规则金额不能为负')
        if not start <= stamp < end:
            continue
        result.append({'event_key': 'transit:'+parcel['id'], 'order_id': parcel['order_id'],
            'order_number': parcel['number'], 'source': parcel['source'], 'order_date': parcel['date_created'],
            'market_currency': parcel['currency'], 'shipment_id': parcel['id'],
            'tracking_number': parcel['tracking_number'], 'shipped_at': parcel['shipped_at'], 'kind': kind,
            'warehouse_id': transit_id, 'warehouse_name': warehouses.get(transit_id, {}).get('name',''),
            'rule_id': rule['id'] if rule else None, 'rule_name': rule['name'] if rule else None,
            'provider_id': rule.get('provider_id') if rule else None,
            'unit_fee_cny': num(price) if price is not None else None,
            'amount_cny': num(amount) if amount is not None and not pending else None,
            'reason': reason, 'decision':{key:decision[key] for key in ('reason','evidence') if key in decision},
            'classification_id':stored.get('classification_id'), 'pending': pending,
            'reship_policy': 'charge_except_warehouse_omission', 'return_policy': 'keep'})

    return result


def build_snapshot(conn, partner, year, month, mode, business, cost_lookup, *, decisions=None,
                   site_filter=None, manager_filter=None):
    if not 1 <= month <= 12 or not 2000 <= year <= 2200:
        raise ValueError('对账期间无效')
    if partner.get('code') != 'poland_jin' or mode not in ('contract', 'actual'):
        raise ValueError('商品来源账单的合伙人或计算口径无效')
    sites, start, end, scope_sql, scope_args = _scope(conn, partner, year, month, site_filter, manager_filter)
    site_index = {site['url']: site for site in sites}
    flags = modern_flags(conn, exists)
    # In the V1 schema a pre-cutover order without OMS lines also needs a
    # verified whole-order record. A country-derived warehouse is insufficient.
    reviewed = 'NULL'
    if exists(conn, 'legacy_partner_order_evidence'):
        partner_id = int(partner['id'])
        reviewed = f'''EXISTS (SELECT 1 FROM legacy_partner_visible_orders v
            JOIN legacy_partner_order_evidence e ON e.order_id=v.id
            WHERE v.id=o.id AND e.partner_id={partner_id})'''
    elif hasattr(conn, '_raw'):
        reviewed = 'FALSE'
    has_oms = []
    for table in ('oms_order_items', 'oms_order_fulfillment_state'):
        if exists(conn, table) and 'order_id' in columns(conn, table):
            has_oms.append(f'EXISTS (SELECT 1 FROM {table} a WHERE a.order_id=o.id)')
    orders = rows(conn, f'''SELECT o.id,o.number,o.source,o.status,o.payment_method,o.total,o.shipping_total,
        o.date_created,o.currency,o.warehouse_id,o.line_items,o.is_undelivered,o.is_problem_return,o.shipping_loss_amount,
        {flags}, {reviewed} AS reviewed_legacy, ({" OR ".join(has_oms) or "1=0"}) AS has_oms
        FROM orders o WHERE {scope_sql} AND o.date_created>=? AND o.date_created<? ORDER BY o.date_created,o.id''', scope_args+[start,end])
    owners = {}
    if exists(conn, 'inv_warehouse_ext'):
        owners = {row['warehouse_id']:row for row in rows(conn, 'SELECT * FROM inv_warehouse_ext')}
    warehouses = {row['id']:row for row in rows(conn, 'SELECT id,code,name,country FROM warehouses')}
    for ident, warehouse in warehouses.items():
        warehouse['mode'] = warehouse_mode(warehouse, owners.get(ident), partner['id'])
    stock_ids = [key for key, value in warehouses.items() if value['mode'] == 'partner_stock']
    legacy_sites = {site['id'] for site in sites if site['country'] == 'PL'}
    if exists(conn, 'partner_sites'):
        legacy_sites.intersection_update(row['site_id'] for row in rows(conn,
            'SELECT site_id FROM partner_sites WHERE partner_id=?', (partner['id'],)))
    confirmations = _confirmations(conn, partner['id'])
    evidence = defaultdict(list)
    if exists(conn, 'oms_fulfillments'):
        for row in rows(conn, f'''SELECT fi.id,fi.allocated_qty,fi.fulfilled_qty,fi.cancelled_qty,
            f.id AS fulfillment_id,f.order_id,f.warehouse_id,f.status,oi.woo_line_item_id,oi.line_index
            {_oms_identity(conn)}
            FROM oms_fulfillments f JOIN orders o ON o.id=f.order_id
            LEFT JOIN oms_fulfillment_items fi ON fi.fulfillment_id=f.id LEFT JOIN oms_order_items oi ON oi.id=fi.order_item_id
            WHERE {scope_sql} AND o.date_created>=? AND o.date_created<?
            ORDER BY f.order_id,fi.id''', scope_args+[start,end]):
            evidence[row['order_id']].append(row)
    cr = dec(partner['cost_ratio'] if partner['cost_ratio'] is not None else '.5')
    pp = dec(partner['partner_profit_ratio'] if partner['partner_profit_ratio'] is not None else '.25')
    op = dec(partner['our_profit_ratio'] if partner['our_profit_ratio'] is not None else '.25')
    pp_share = pp/(pp+op) if pp+op else Decimal('.5')
    known_profit = (all(_has_amount(partner.get(k)) for k in ('partner_profit_ratio', 'our_profit_ratio'))
                    and 0 <= pp <= 1 and 0 <= op <= 1 and pp + op > 0)
    known_contract = (known_profit and _has_amount(partner.get('cost_ratio'))
                      and 0 <= cr <= 1 and cr + pp + op == Decimal(1))
    source_lines, source_products = [], {}
    group = {kind: {'mode': kind, 'label': label, 'quantity': 0, 'revenue': 0., 'shipping_loss': 0.,
                   'cost_recovery': 0., 'partner_profit': 0., 'our_receivable': 0., 'pending_count': 0,
                   'known_revenue': 0., 'order_ids': set()} for kind,label in LABELS.items()}
    pending_orders = set()
    open_period = start >= '2026-10-01'
    unresolved_losses = Decimal(0)
    # Limit the whole transition month, including service-only statements.
    restricted = not orders or open_period
    for order in orders:
        site = site_index[order['source']]
        success = _success(order, site)
        items = _order_items(order['line_items'])
        ids = [str(item.get('id', index)) for index, item in enumerate(items)]
        valid = (items and len(set(ids)) == len(items) and all(
            units(item.get('quantity')) and item.get('total') not in (None, '') for item in items))
        default = stock_ids[0] if len(stock_ids) == 1 and site['id'] in legacy_sites else None
        lines = []
        if valid:
            for index, item in enumerate(items):
                confirmation = confirmations.get((str(order['id']), ids[index]))
                parts = _source_parts(order, item, index, evidence[order['id']], warehouses, default, confirmation)
                lines.append((index, item, parts))
        kinds = {part['mode'] for _, _, parts in lines for part in parts}
        # Never redistribute an unexplained parent amount across owners. Retain
        # the old residual convention only for homogeneous historical orders.
        residual = money(dec(order['total'])-dec(order['shipping_total'])-
                         sum((dec(item['total']) for _,item,_ in lines), Decimal(0)))
        pre = historical(order)
        sensitive = (not pre or len(kinds) > 1 or not valid or 'pending' in kinds)
        if sensitive:
            restricted = True
        if sensitive and (residual or order['total'] is None or order['shipping_total'] is None):
            lines = []
        adjustments = allocate(residual, [item['total'] for _,item,_ in lines])
        order_rows = []
        for (index,item,parts), adjustment in zip(lines, adjustments):
            amounts = allocate(dec(item['total'])+adjustment,[part['quantity'] for part in parts])
            for part, amount in zip(parts,amounts):
                kind = part['mode']
                issues = []
                if kind == 'partner_stock' and not pre and not (
                        known_contract if mode == 'contract' else known_profit):
                    issues.append('切换后合伙人分润合同依据不足')
                if kind == 'pending':
                    issues.append(part['source_basis'])
                cost = None
                cost_info = {}
                if success and kind == 'partner_stock' and not issues:
                    cost_info = cost_lookup(item.get('name') or '',order['source'],part['warehouse_id'],order['date_created'][:10]) or {}
                    if (cost_info.get('warehouse_id', part['warehouse_id']) != part['warehouse_id']
                            or str(cost_info.get('effective_date') or '')[:10] > order['date_created'][:10]
                            or (_has_amount(cost_info.get('unit_cost')) and dec(cost_info['unit_cost']) < 0)):
                        cost_info = {}
                        issues.append('成本仓库、日期或金额凭证异常')
                    elif _has_amount(cost_info.get('unit_cost')):
                        cost = money(dec(cost_info['unit_cost'])*part['quantity'])
                    elif mode == 'actual':
                        issues.append('合伙人自备货成本待补全')
                revenue = amount if success else Decimal(0)
                recovery = profit = receivable = None
                if not issues:
                    if kind == 'transit_service':
                        recovery, profit, receivable = Decimal(0),Decimal(0),revenue
                    elif kind == 'partner_stock':
                        recovery = (cost if mode == 'actual' else money(revenue*cr)) if success else Decimal(0)
                        profit = money((revenue-recovery)*pp_share) if mode == 'actual' else money(revenue*pp)
                        receivable = revenue-recovery-profit
                row = {'order_id':order['id'],'order_number':order['number'],'source':order['source'],
                    'manager':site['manager'],'order_date':order['date_created'],'order_status':order['status'],
                    'currency':order['currency'],'line_item_id':str(item.get('id',index)),
                    'product_id':item.get('product_id'),'variation_id':item.get('variation_id'),
                    'product_name':item.get('name') or '', 'sku':item.get('sku') or '',
                    **{key:value for key,value in part.items() if key!='quantity'},
                    'mode_label':LABELS[kind], 'quantity':float(part['quantity']),
                    'nominal_revenue':num(amount),'revenue':num(revenue),'shipping_loss':0.,
                    'actual_partner_cost':num(cost) if cost is not None else None,
                    'cost_recovery':num(recovery) if recovery is not None else None,
                    'partner_profit':num(profit) if profit is not None else None,
                    'our_receivable':num(receivable) if receivable is not None else None,
                    'cost_evidence':cost_info, 'pending':issues,'is_revenue':success,
                    'returned':bool(order['is_undelivered']), 'row_kind':'product'}
                order_rows.append(row)
        loss = dec(order['shipping_loss_amount']) if order['is_undelivered'] else Decimal(0)
        if open_period and (loss or order.get('is_problem_return')):
            # Do not offset either party, even for a split order. Audit amounts
            # stay outside net goods and never become a synthetic receipt.
            unresolved_losses += loss
            pending_orders.add(order['id'])
            for line in order_rows:
                line['incident_review'] = True
            loss = Decimal(0)
        losses = allocate(loss,[row['nominal_revenue'] or row['quantity'] for row in order_rows])
        if not order_rows and (success or loss):
            order_rows = [_private_pending('订单商品、数量或金额分摊依据不足')]
            losses = [Decimal(0)]
        for row, allocated_loss in zip(order_rows,losses):
            kind = row['mode']
            row['shipping_loss'] += num(allocated_loss)
            if kind == 'pending':
                # Earlier internal exports reconcile unassigned lines on a
                # documented single legacy warehouse. Never include outside stock.
                old_gap = (pre and row['source_basis'] == 'OMS 商品分仓数量不完整或超量'
                           and warehouses.get(order['warehouse_id'], {}).get('mode') in
                           ('partner_stock', 'transit_service')
                           and all(warehouses.get(e['warehouse_id'], {}).get('mode') in
                                   ('partner_stock','transit_service') for e in evidence[order['id']]))
                if not old_gap:
                    row = _private_pending(row['source_basis'], row.get('line_item_id','') if pre else '')
                pending_orders.add(order['id'])
            if not row['pending'] and kind == 'partner_stock' and allocated_loss:
                partner_loss = money(allocated_loss*pp_share) if mode=='actual' else money(allocated_loss/2)
                row['partner_profit'] = num(dec(row['partner_profit'])-partner_loss)
                row['our_receivable'] = num(dec(row['our_receivable'])-(allocated_loss-partner_loss))
            bucket = group[kind]
            if success or allocated_loss:
                bucket['order_ids'].add(order['id'])
            bucket['quantity'] += row['quantity'] if success else 0
            bucket['revenue'] += row['revenue']
            bucket['shipping_loss'] += row['shipping_loss']
            if row['pending'] and (success or allocated_loss):
                bucket['pending_count'] += 1
                pending_orders.add(order['id'])
            elif not row['pending']:
                bucket['known_revenue'] += row['revenue']
                for key in ('cost_recovery','partner_profit','our_receivable'):
                    bucket[key] += row[key] or 0
            key = (kind,row.get('warehouse_id'),row['product_name'],row.get('product_id'),row.get('variation_id'))
            product = source_products.setdefault(key, {'mode':kind,'mode_label':LABELS[kind],
                'warehouse_id':row.get('warehouse_id'),'warehouse_name':row.get('warehouse_name',''),
                'product_name':row['product_name'],'product_id':row.get('product_id'),'variation_id':row.get('variation_id'),
                'quantity':0,'revenue':0.,'cost_recovery':0.,'partner_profit':0.,'our_receivable':0.,
                'shipping_loss':0.,'pending_count':0,'order_ids':set()})
            if success or allocated_loss:
                product['order_ids'].add(order['id'])
            product['quantity'] += row['quantity'] if success else 0
            for field in ('revenue','cost_recovery','partner_profit','our_receivable','shipping_loss'):
                product[field] += row.get(field) or 0
            product['pending_count'] += bool(row['pending'] and (success or allocated_loss))
            source_lines.append(row)
    # Balance fractional cents across the period instead of always giving the
    # half-cent to one party on every item. Row sums still equal the bill.
    eligible = [row for row in source_lines if row['mode']=='partner_stock' and not row['pending']]
    exact_profit = lambda row: ((dec(row['revenue'])-dec(row['cost_recovery'])-dec(row['shipping_loss']))*pp_share
        if mode=='actual' else dec(row['revenue'])*pp-dec(row['shipping_loss'])/2)
    target_profit = money(sum((exact_profit(row) for row in eligible),Decimal(0)))
    difference = money(target_profit-sum((dec(row['partner_profit']) for row in eligible),Decimal(0)))
    direction = 1 if difference>0 else -1
    ranked = sorted(eligible,key=lambda row:(-direction*(exact_profit(row)-dec(row['partner_profit'])),
                    row['order_id'],row['line_item_id'],row.get('warehouse_id') or 0))
    for row in ranked[:int(abs(difference)/CENT)]:
        change = CENT*direction
        row['partner_profit'] = num(dec(row['partner_profit'])+change)
        row['our_receivable'] = num(dec(row['our_receivable'])-change)
        group['partner_stock']['partner_profit'] += float(change)
        group['partner_stock']['our_receivable'] -= float(change)
        key = ('partner_stock',row.get('warehouse_id'),row['product_name'],row.get('product_id'),row.get('variation_id'))
        source_products[key]['partner_profit'] += float(change)
        source_products[key]['our_receivable'] -= float(change)
    fees, fee_rules = _service_lines(conn,partner,start,end,scope_sql,scope_args,warehouses,decisions or {},flags,confirmations)
    for bucket in list(group.values())+list(source_products.values()):
        bucket['orders'] = len(bucket.pop('order_ids'))
        for field in ('revenue','known_revenue','cost_recovery','partner_profit','our_receivable','shipping_loss'):
            if field in bucket:
                bucket[field] = num(bucket[field])
    fee_total = num(sum((dec(row['amount_cny']) for row in fees if row['amount_cny'] is not None),Decimal(0)))
    fee_pending = sum(bool(row['pending']) for row in fees)
    cost = num(sum(dec(bucket['cost_recovery']) for bucket in group.values()))
    profit = num(sum(dec(bucket['partner_profit']) for bucket in group.values()))
    receivable = num(sum(dec(bucket['our_receivable']) for bucket in group.values()))
    ready = not pending_orders and not fee_pending
    unit_billing = bool(fee_rules)
    unit_rates = {str(money(rule['unit_fee_cny'])) for rule in fee_rules if _has_amount(rule.get('unit_fee_cny'))}
    restricted = bool(restricted or not ready or fees or len({r['mode'] for r in source_lines}) > 1)
    if restricted:
        # The caller's commercial report can include the entire cart, other
        # parties' costs and unrestricted site totals. Rebuild from this bill only.
        business = {'total_net_pln':num(sum(dec(bucket['revenue']) - dec(bucket['shipping_loss'])
                                           for bucket in group.values()))}
    return {'schema_version':1,'restricted_scope':restricted,'calc_mode':mode,'currency':partner['currency'] or 'PLN',
        'period_year':year,'period_month':month,'partner_id':partner['id'],
        'business_detail':business,'groups':list(group.values()),
        'source_products':sorted(source_products.values(),key=lambda row:(row['mode'],-row['revenue'],row['product_name'])),
        'source_lines':source_lines,'service_lines':fees,
        'settlement':{'cost_recovery':cost,'partner_profit':profit,'our_receivable':receivable,
            'net':num(dec(cost)+dec(profit)+dec(receivable)),
            'transit_goods_receivable':group['transit_service']['our_receivable'],
            'transit_shipping_loss_separate':group['transit_service']['shipping_loss'],
            'packing_fee_cny':fee_total,'packing_charges':sum(dec(row['amount_cny'] or 0)>0 for row in fees),
            'packing_units':sum(row.get('quantity') or 0 for row in fees if row.get('billing_basis')=='shipped_unit' and not row['pending']) if unit_billing else None,
            'packing_basis':'shipped_unit' if unit_billing else 'original_order',
            'packing_unit_fee_cny':num(next(iter(unit_rates))) if len(unit_rates)==1 else None,
            'packing_policy':'按中转实发支数计费；失败、取消、退款、退回及补发均收费' if unit_billing else '每原订单首次出库收费；普通补发收费，仓库漏发免收',
            'packing_pending':fee_pending,'pending_orders':len(pending_orders),'ready':ready,
            'amounts_label':'完整核算' if ready else '已核实行小计 · 待核实行未计入',
            'service_fee_offset':False,'sales_date_basis':'下单月份',
            'service_date_basis':'实际出库月份，剔除起算日前订单' if open_period else '实际出库月份',
            'unresolved_loss_excluded':num(unresolved_losses),'opening_settled':not open_period,
            'reship_policy':'所有实际发出的中转商品逐支收费' if unit_billing else '普通补发收费，仓库漏发免收',
            'note':'中转商品不参与自备货分润。未确认损失单列。打包费以 CNY 单列，不自动抵扣商品货款。代收及实收回款另核凭证。'},
        'ratios':{'cost':str(cr),'partner_profit':str(pp),'our_profit':str(op)},
        'scope_sites':(sorted({r['source'] for r in source_lines + fees if r.get('source') and not r['pending']})
                       if restricted else [site['url'] for site in sites])}
