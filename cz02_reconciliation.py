"""捷克 02 内部履约对账。按出库月重算，只写独立的费率版本表。"""
from collections import Counter, defaultdict
from contextlib import closing
import csv
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation, ROUND_CEILING, ROUND_HALF_UP, localcontext
import io
import json
from math import gcd
import re
import secrets
import sqlite3

from flask import Blueprint, Response, abort, g, jsonify, render_template, request, session
from flask_login import current_user
from legacy_partner_scope import is_frozen_legacy_partner_user
from order_shipments import extract_tracking_candidates
from phase1c.migration import DEFAULT, FEES, KEYS, TABLE, WEIGHTS
from product_recognition import parse_product_name
from shipment_split import order_products

BJ = timezone(timedelta(hours=8))
ZERO = Decimal(0)
CENT = Decimal('0.01')
PARAMS = {
    'operation_eur': '操作费 / 票', 'included_units': '操作费含支数', 'extra_unit_eur': '超量 / 支',
    'packaging_eur': '包材 / 票', 'base_kg': '首重 kg', 'delivery_eur': '首重派送',
    'step_kg': '续重单位 kg', 'delivery_step_eur': '每档续重', 'cod_min_eur': 'COD 最低',
    'cod_percent': 'COD 比例 %', 'return_eur': '退件 / 票', 'unpack_unit_eur': '拆包 / 支',
    'shelving_fee_per_unit_eur': '上架 / 支',
}
COMPONENTS = {
    'operation_eur': '操作', 'packaging_eur': '包材', 'delivery_eur': '派送',
    'cod_eur': 'COD', 'return_eur': '退件', 'unpacking_eur': '拆包', 'shelving_eur': '上架',
}
TOTALS = {
    'revenue_cny': '有效收入 CNY', 'purchase_cny': '消耗采购 CNY', 'loss_cny': '货损 CNY',
    'fulfillment_eur': '履约 EUR', 'fulfillment_cny': '履约 CNY', 'fulfillment_pln': '履约 PLN',
    'profit_cny': '净毛利 CNY', 'profit_pln': '净毛利 PLN',
}
KNOWN_FEES = {'known_' + key: '已知' + label for key, label in TOTALS.items() if key.startswith('fulfillment_')}
STATUS = {'all': '全部已出库', 'normal': '正常履约', 'returned': '拒收退回', 'incomplete': '待补成本或汇率'}


def money(value):
    return value.quantize(CENT, rounding=ROUND_HALF_UP) if value is not None else None


def number(value, *, positive=False):
    try:
        result = Decimal(str(value))
    except (ValueError, InvalidOperation):
        return None
    if (not result.is_finite() or result < 0 or result > Decimal('1e12') or
            (result and result.adjusted() < -12) or (positive and not result)):
        return None
    return result


def parsed(value, kind):
    if not isinstance(value, kind):
        try:
            value = json.loads(value or '', parse_float=Decimal)
        except (ValueError, TypeError):
            return kind()
    return value if isinstance(value, kind) else kind()


def rows(conn, sql, args=()):
    return [dict(r) for r in conn.execute(sql, args).fetchall()]


ACCESS_TABLES = ('partner_users', 'rec_user_parties', 'oms_warehouse_user_permissions', TABLE)
DATA_TABLES = (
    'orders', 'phase1a_partner_orders', 'reconciliation_statement_orders', 'reconciliation_statements',
    'phase1a.receipts', 'phase1b.receipts', 'phase1b.submissions', 'phase1b.allocations',
    'shipping_logs', 'oms_fulfillments', 'oms_shipments', 'oms_shipment_fulfillments', 'oms_domain_events',
    'inv_market_warehouses', 'exchange_rates', 'brands', 'series', 'product_mappings', 'product_costs',
)


def columns(conn, names):
    """按可读列选择证据。PG 上不试读不存在的表，否则整笔事务都会被回滚。"""
    catalog = defaultdict(set)
    marks = ','.join('?' for _ in names)
    if isinstance(conn, sqlite3.Connection):
        for row in conn.execute(f"""SELECT m.name AS rel, p.name AS col FROM sqlite_master m
                JOIN pragma_table_info(m.name) p WHERE m.type IN ('table','view') AND m.name IN ({marks})""", names):
            catalog[row['rel']].add(row['col'])
    else:
        for row in conn.execute(f"""SELECT n.nspname AS ns,c.relname AS rel,a.attname AS col,
                  has_schema_privilege(n.oid,'USAGE') AND has_table_privilege(c.oid,'SELECT') AS readable
                FROM pg_catalog.pg_class c JOIN pg_catalog.pg_namespace n ON n.oid=c.relnamespace
                JOIN pg_catalog.pg_attribute a ON a.attrelid=c.oid
                WHERE n.nspname IN ('public','phase1a','phase1b') AND c.relkind IN ('r','v','p','m')
                AND c.relname IN ({marks}) AND a.attnum>0 AND NOT a.attisdropped""",
                [name.split('.')[-1] for name in names]):
            key = ('' if row['ns'] == 'public' else row['ns'] + '.') + row['rel']
            if key not in names:
                continue
            if row['readable']:
                catalog[key].add(row['col'])
            elif key in ('rec_user_parties', 'phase1a_partner_orders', 'oms_warehouse_user_permissions',
                         'reconciliation_statement_orders', 'reconciliation_statements'):
                abort(403)
    return catalog


def access(conn, schema):
    """合伙关系优先于角色，仓库限制、站点排除优先于授权。"""
    uid = current_user.id
    if current_user.role not in ('admin', 'user', 'viewer') or not current_user.username.strip():
        return None
    for table in ('partner_users', 'rec_user_parties'):
        if table == 'rec_user_parties' and table not in schema:
            continue
        if 'user_id' not in schema[table] or conn.execute(
                f'SELECT 1 FROM {table} WHERE user_id=? LIMIT 1', (uid,)).fetchone():
            return None
    if not current_user.is_admin():
        flags = conn.execute('SELECT can_view_costs,can_view_reconciliation FROM users WHERE id=?', (uid,)).fetchone()
        if not flags or flags['can_view_costs'] != 1 or flags['can_view_reconciliation'] != 1:
            return None
    if 'oms_warehouse_user_permissions' in schema:
        wh = rows(conn, 'SELECT warehouse_id,can_view FROM oms_warehouse_user_permissions WHERE user_id=?', (uid,))
        if wh and not any(w['warehouse_id'] == 11 and w['can_view'] == 1 for w in wh):
            return None
    if not conn.execute("SELECT 1 FROM warehouses WHERE id=11 AND code='CZ02'").fetchone():
        return None
    sites = rows(conn, 'SELECT id,url,country,manager FROM sites ORDER BY id')
    explicit = {r['site_id'] for r in rows(conn, 'SELECT site_id FROM user_site_permissions WHERE user_id=?', (uid,))}
    countries = {r['country'] for r in rows(conn, 'SELECT country FROM user_country_permissions WHERE user_id=?', (uid,))}
    denied = {r['site_id'] for r in rows(conn, 'SELECT site_id FROM user_site_exclusions WHERE user_id=?', (uid,))}
    name = (current_user.name or '').strip()
    managed = {s['id'] for s in sites if name and s['manager'] == name}
    global_admin = current_user.is_admin() and (current_user.username == 'admin' or not (explicit or countries or managed))
    visible = [s for s in sites if s['id'] not in denied and (
        global_admin or s['id'] in managed or s['id'] in explicit or s['country'] in countries)]
    # 订单仅有 source，重复 URL 无法安全地映射到一个授权站点。
    urls = Counter(s['url'] for s in sites)
    return [s for s in visible if s['url'] and urls[s['url']] == 1] or None


def country_code(value):
    if not isinstance(value, str) or not re.fullmatch('[A-Z]{2}', value):
        raise ValueError('目标国家须为两位大写代码')
    return value


def validate_rule(data):
    if not isinstance(data, dict) or set(data) != set(DEFAULT):
        raise ValueError('费率字段不全或含未知字段')
    if type(data['warehouse_id']) is not int or data['warehouse_id'] != 11:
        raise ValueError('仅允许捷克 02 仓')
    country_code(data['destination_country'])
    day = data['effective_date']
    try:
        if not isinstance(day, str) or date.fromisoformat(day).isoformat() != day:
            raise ValueError()
    except ValueError:
        raise ValueError('生效日期须为有效的 YYYY-MM-DD') from None
    if type(data['include_shelving_fee']) is not bool:
        raise ValueError('上架开关须为布尔值')
    if type(data['included_units']) is not int or not 1 <= data['included_units'] <= 100000:
        raise ValueError('含支数须为 1 至 100000 的整数')
    rule = data.copy()
    for key in (*FEES, *WEIGHTS, 'cod_percent'):
        places = 3 if key in WEIGHTS else 2
        raw = str(data[key])
        if not re.fullmatch(r'[0-9]{1,6}(?:\.[0-9]{1,' + str(places) + '})?', raw):
            raise ValueError(f'{PARAMS[key]} 须为非负数，最多 {places} 位小数')
        value = Decimal(raw)
        if (key in WEIGHTS and not value) or (key == 'cod_percent' and value > 100):
            raise ValueError('重量须大于零，COD 比例不能超过 100%')
        rule[key] = f'{value:.{places}f}'
    return rule


def read_rules(conn):
    result = []
    for row in rows(conn, f'SELECT * FROM {TABLE} WHERE warehouse_id=11 ORDER BY effective_date DESC,destination_country'):
        row['include_shelving_fee'] = bool(row['include_shelving_fee'])
        result.append(row)
    return result


def save_rule(conn, data, editing):
    if not isinstance(data, dict):
        raise ValueError('请提交费率对象')
    revision = data.pop('revision', None) if editing else None
    rule = validate_rule(data)
    if isinstance(conn, sqlite3.Connection):
        conn.execute('BEGIN IMMEDIATE')
    else:
        conn.execute(f'LOCK TABLE {TABLE} IN SHARE ROW EXCLUSIVE MODE')
    latest = conn.execute(f"""SELECT effective_date,revision FROM {TABLE}
        WHERE warehouse_id=11 AND destination_country=? ORDER BY effective_date DESC LIMIT 1""",
        (rule['destination_country'],)).fetchone()
    rule['include_shelving_fee'] = int(rule['include_shelving_fee'])
    day = rule['effective_date']
    if editing:
        if (not latest or latest['effective_date'] != day or type(revision) is not int
                or revision != latest['revision'] or all(rule[k] == DEFAULT[k] for k in KEYS)):
            abort(409, '仅可编辑最新的非内置版本，请刷新后重试')
        values = [k for k in rule if k not in KEYS]
        assignments = ','.join(k + '=?' for k in values)
        conn.execute(f"""UPDATE {TABLE} SET {assignments},revision=revision+1
            WHERE warehouse_id=11 AND destination_country=? AND effective_date=? AND revision=?""",
            [rule[k] for k in values] + [rule['destination_country'], day, revision])
    else:
        if latest and day <= latest['effective_date']:
            abort(409, '新版本必须晚于现有最新生效日')
        conn.execute(f"INSERT INTO {TABLE} ({','.join(rule)}) VALUES ({','.join('?' for _ in rule)})",
                     list(rule.values()))
    conn.commit()


def filters(args, sites):
    allowed = {'month', 'destination_country', 'site', 'manager', 'status', 'include_shelving_fee'}
    if any(k not in allowed or len(args.getlist(k)) != 1 for k in args):
        raise ValueError('未知或重复的筛选参数')
    month = args.get('month', datetime.now(BJ).strftime('%Y-%m'))
    if not re.fullmatch(r'[1-9][0-9]{3}-(?:0[1-9]|1[0-2])', month) or month >= '9999-11':
        raise ValueError('出库月须为 YYYY-MM')
    country = country_code(args.get('destination_country', 'PL'))
    site, manager = args.get('site', ''), args.get('manager', '')
    if site and site not in {str(s['id']) for s in sites}:
        abort(403)
    status = args.get('status', 'all')
    flag = args.get('include_shelving_fee', 'rule')
    if flag not in ('true', 'false', 'rule') or status not in STATUS:
        raise ValueError('结算状态或上架开关无效')
    return dict(month=month, destination_country=country, site=site, manager=manager,
                status=status, include_shelving_fee=flag)


# 字段名均为模块常量。只从当前用户可见订单分批提取费用相关列。
WEIGHT_FIELDS = ('actual_weight_kg', 'weight_kg', 'actual_weight', 'weight_g')
FACT_FIELDS = ('tracking_number tracking reference remote_code invoice_code shipped_at outbound_at '
               'outbound_time applied_at updated_at log_image items_json is_reship status source '
               'site_id woo_id warehouse_id carrier_status external_invoice_code external_pick_code '
               + ' '.join(WEIGHT_FIELDS)).split()
ORDER_FIELDS = ('id number woo_id source status payment_method currency total line_items warehouse_id '
                'date_created date_completed date_completed_gmt shipped_at tracking_number meta_data shipping_lines is_undelivered '
                'is_problem_return product_loss_amount shipping billing destination_country carrier_status '
                + ' '.join(WEIGHT_FIELDS)).split()
DISPATCHED = {'shipped', 'completed', 'delivered', 'in_transit', 'returned', 'returning', 'outbound', 'undelivered'}
OMS_AFTER_DISPATCH = {'pickup_ready', 'exception', 'expired'}


def projection(schema, table, fields, prefix=''):
    return ','.join(
        (f'CAST({prefix}{key} AS TEXT) AS {key}' if key in (*WEIGHT_FIELDS, 'total', 'product_loss_amount')
         else prefix + key)
        for key in fields if key in schema[table])


def shipment_joins(schema):
    """主履约和共包关系分别走索引，避免逐行 OR 关联造成全表笛卡尔积。"""
    if 'oms_shipments' not in schema or 'oms_fulfillments' not in schema:
        return
    yield 'JOIN oms_shipments s ON s.fulfillment_id=f.id'
    if 'oms_shipment_fulfillments' in schema:
        yield """JOIN oms_shipment_fulfillments x ON x.fulfillment_id=f.id
                 JOIN oms_shipments s ON s.id=x.shipment_id AND s.fulfillment_id<>f.id
                 JOIN oms_fulfillments main ON main.id=s.fulfillment_id AND main.order_id=f.order_id
                     AND main.status NOT IN ('cancelled','superseded')"""


def candidate_orders(conn, schema, sources, month):
    """先按可能包含出库日的时间窗缩小集合，再按完整证据精确归月。"""
    if not sources:
        return
    args = list(sources)
    tests = ['o.source IN (' + ','.join('?' for _ in sources) + ')',
             '(o.warehouse_id IS NULL OR o.warehouse_id=11)']
    if 'partner_id' in schema['orders']:
        tests.append('(o.partner_id IS NULL OR o.partner_id<>1)')
    if 'phase1a_partner_orders' in schema:
        tests.append('NOT EXISTS (SELECT 1 FROM phase1a_partner_orders p WHERE p.id=o.id)')
    if 'partner_id' in schema.get('reconciliation_statements', ()) and 'reconciliation_statement_orders' in schema:
        tests.append("""NOT EXISTS (SELECT 1 FROM reconciliation_statement_orders so
            JOIN reconciliation_statements st ON st.id=so.statement_id WHERE so.order_id=o.id AND st.partner_id=1)""")
    # 日界两侧留足时差，不能只按下单月取数。回执快照的出库日可能早于入库日。
    start = date.fromisoformat(month + '-01')
    lower = (start - timedelta(days=2)).isoformat()
    upper = (start + timedelta(days=34)).isoformat()
    active = []
    for table, fields in (
        ('orders', ['date_created', 'date_completed', 'date_completed_gmt', 'shipped_at']),
        ('shipping_logs', ['shipped_at']), ('oms_fulfillments', ['shipped_at']),
        ('phase1a.receipts', ['shipped_at', 'outbound_at', 'applied_at']),
        ('phase1b.receipts', ['shipped_at']), ('phase1b.submissions', ['shipped_at', 'outbound_at', 'outbound_time', 'updated_at']),
    ):
        if table not in schema:
            continue
        if 'log_image' in schema[table]:
            active.append(f'o.id IN (SELECT order_id FROM {table})')
            continue
        for field in fields:
            if field not in schema[table]:
                continue
            condition = f'CAST({field} AS TEXT)>=? AND CAST({field} AS TEXT)<?'
            active.append('(' + condition + ')' if table == 'orders'
                          else f'o.id IN (SELECT order_id FROM {table} WHERE {condition})')
            args.extend((lower, upper))
    for join in shipment_joins(schema):
        for field in ('shipped_at', 'updated_at'):
            if field in schema['oms_shipments']:
                active.append(f"""o.id IN (SELECT f.order_id FROM oms_fulfillments f {join}
                    WHERE CAST(s.{field} AS TEXT)>=? AND CAST(s.{field} AS TEXT)<?)""")
                args.extend((lower, upper))
    if active:
        tests.append('(' + ' OR '.join(active) + ')')
    fields = projection(schema, 'orders', ORDER_FIELDS, 'o.')
    cursor = conn.execute(f"SELECT {fields} FROM orders o WHERE " + ' AND '.join(tests) + ' ORDER BY o.id', args)
    while batch := cursor.fetchmany(350):
        yield [dict(row) for row in batch]


def load_evidence(conn, schema, batch):
    ids = [o['id'] for o in batch]
    marks = ','.join('?' for _ in ids)
    facts = defaultdict(list)
    for table in ('phase1b.receipts', 'phase1a.receipts', 'phase1b.submissions', 'shipping_logs',
                  'phase1b.allocations'):
        if table not in schema:
            continue
        fields = projection(schema, table, ['order_id', *FACT_FIELDS])
        for r in rows(conn, f'SELECT {fields} FROM {table} WHERE order_id IN ({marks})', ids):
            facts[str(r['order_id'])].append((table, r))
    # 状态机允许预分配直接转异常，此时自动填入的 shipped_at 并非真实出库时间。
    event_fields = {'id', 'aggregate_type', 'aggregate_id', 'from_status', 'to_status'}
    preallocated = ''
    if event_fields.issubset(schema.get('oms_domain_events', ())):
        preallocated = """, (SELECT e.from_status FROM oms_domain_events e
            WHERE e.aggregate_type='shipment' AND e.aggregate_id=s.id
            AND e.to_status=s.status
            ORDER BY e.id DESC LIMIT 1) AS previous_status,
            EXISTS (SELECT 1 FROM oms_domain_events e
                WHERE e.aggregate_type='shipment' AND e.aggregate_id=s.id
                AND e.from_status IN ('label_pending','label_ready','not_found')
                AND e.to_status IN ('exception','expired')) AS preallocated_time,
            EXISTS (SELECT 1 FROM oms_domain_events e
                WHERE e.aggregate_type='shipment' AND e.aggregate_id=s.id
                AND (e.to_status='shipped' OR e.from_status='shipped'
                     OR (e.from_status='not_found' AND e.to_status='in_transit'))) AS dispatch_origin"""
    ways = defaultdict(set)
    for join in shipment_joins(schema):
        fields = projection(schema, 'oms_shipments', FACT_FIELDS, 's.')
        for r in rows(conn, f"""SELECT f.order_id, f.id AS oms_id, f.status AS oms_status, f.warehouse_id, {fields} {preallocated}
                FROM oms_fulfillments f {join}
                WHERE f.order_id IN ({marks})
                AND f.status <> 'superseded'""", ids):
            if r.get('tracking_number') and (r.get('status') in DISPATCHED | OMS_AFTER_DISPATCH
                    or r.get('status') == 'cancelled' and r.get('previous_status') in DISPATCHED):
                ways[r['oms_id']].add(r['tracking_number'])
            facts[str(r['order_id'])].append(('oms_shipments', r))
    # 履约单的无票号回执只能补充唯一关联包裹，不能让补发退回污染原票。
    if 'oms_fulfillments' in schema:
        fields = projection(schema, 'oms_fulfillments', ['id', 'order_id', *FACT_FIELDS])
        for r in rows(conn, f'SELECT {fields} FROM oms_fulfillments WHERE order_id IN ({marks})', ids):
            linked = ways.get(r.get('id'), set())
            if len(linked) > 1:
                continue
            if linked:
                r['tracking_number'] = next(iter(linked))
            facts[str(r['order_id'])].append(('oms_fulfillments', r))
    return facts


def stamp(value, local=False):
    """仓库写入的发货日志为 UTC，统一按北京时间计费。只有日期时不平移。"""
    if not value:
        return None
    try:
        when = datetime.fromisoformat(str(value))
        if not when.tzinfo:
            when = when.replace(tzinfo=BJ if local or len(str(value)) == 10 else timezone.utc)
        return when.astimezone(BJ).isoformat(timespec='seconds')
    except (ValueError, OverflowError):
        return None


def parcel_weight(records):
    """实重按同票全部有效读数核对，来源优先级仅用于等值时的展示。"""
    readings = {}
    for rank, name, record in records:
        for index, field in enumerate(WEIGHT_FIELDS):
            value = number(record.get(field), positive=True)
            if value is None:
                continue
            kg = value / 1000 if field == 'weight_g' else value
            source = (rank, index, name + '.' + field)
            if kg not in readings or source < readings[kg]:
                readings[kg] = source
    if len(readings) > 1:
        return None, '同票实重冲突，待核实', True
    if readings:
        kg, source = next(iter(readings.items()))
        return kg, source[2], False
    return None, '无实重，按首重', False


def truth(value):
    return value in (True, 1, '1', 'true', 'True')


def tracking_hints(order):
    """只取订单当前运单，排除历史发货日志。"""
    try:
        candidates = extract_tracking_candidates(
            order.get('meta_data'), order.get('line_items'), order.get('shipping_lines'), [])
        hints = {item['tracking_number'].casefold() for item in candidates}
        direct = str(order.get('tracking_number') or '').strip().casefold()
        if direct:
            hints.add(direct)
        return hints
    except (TypeError, ValueError):
        return None


def assign_returns(order, parcels, original_tracks, returned_ways, untracked, hints):
    """先在完整出库历史内定位订单标志，再按月截取。不能用任意一张空运单代指原票。"""
    if not parcels:
        return
    by_way = {}
    for ticket in parcels:
        tracks = original_tracks if not ticket['is_reship'] and ticket['shipped_at'] else {ticket['tracking']}
        for way in tracks:
            if way:
                by_way[way.casefold()] = ticket
        ticket.update(returned=False, is_problem_return=False, return_pending=False)
    for way in returned_ways:
        if way.casefold() in by_way:
            by_way[way.casefold()]['returned'] = True
        else:
            untracked = True
    explicit = [p for p in parcels if p['returned']]
    problem = truth(order.get('is_problem_return'))
    flagged = truth(order.get('is_undelivered')) or problem or untracked or (
        'returned' in (order.get('carrier_status'), order.get('status')))
    if not flagged or (len(explicit) == len(parcels) and not problem):
        return

    target = None
    if len(parcels) == 1 and hints is not None:
        # 唯一实票可吸收无号履约回执，但不能接收明确指向其他号码的退件。
        if not hints or len(hints) == 1 and (not by_way or not hints.isdisjoint(by_way)):
            target = parcels[0]
    elif hints is not None and not untracked:
        if len(hints) == 1:
            target = by_way.get(next(iter(hints)))
        elif not hints and len(explicit) == 1:
            target = explicit[0]
    if target is not None and (not explicit or target['returned']):
        target.update(returned=True, is_problem_return=problem)
        return
    for ticket in parcels:
        ticket.update(return_pending=True, returned=True if ticket['returned'] else None,
                      is_problem_return=None if problem else False)


def rule_on(rules, country, day):
    return next((r for r in rules if r['destination_country'] == country and r['effective_date'] <= day), None)


def billing_rule(rules, country, day):
    rule = rule_on(rules, country, day)
    if rule:
        try:
            return validate_rule({key: rule[key] for key in DEFAULT})
        except (ValueError, KeyError):
            return None


def tickets(order, evidence, site, market_route, pre_switch, billing_period):
    """按票号合并不同系统的同一包裹，再合并原单分批。预分配号码不证明已出库。"""
    routed = order.get('warehouse_id') == 11
    warehouses = set()
    returned_ways = set()
    untracked_return = False
    dispatch, info, reships, references = [], defaultdict(list), set(), {}
    original_ways, identities = set(), set()
    unnamed_reship = False
    priority = {'phase1b.receipts': 0, 'phase1a.receipts': 1, 'phase1b.submissions': 2,
                'oms_shipments': 3, 'shipping_logs': 4, 'oms_fulfillments': 5}
    for table, r in evidence:
        if (r.get('source') and r['source'] != order['source']
                or r.get('site_id') is not None and r['site_id'] != site['id']
                or r.get('woo_id') and order.get('woo_id') and str(r['woo_id']) != str(order['woo_id'])):
            continue
        status = str(r.get('status') or '').lower()
        track = str(r.get('tracking') or r.get('tracking_number') or r.get('external_pick_code') or '').strip()
        # 取消可能发生在打单时，也可能在实发之后。此记录只能提供同号实重，不能单独证明出库。
        if table == 'oms_shipments' and (status in ('cancelled', 'failed') or r.get('oms_status') == 'cancelled'):
            if track and r.get('warehouse_id') == 11:
                info[track].append((priority[table], table, r))
            continue
        if status in ('superseded', 'cancelled', 'failed', 'pending_sync', 'label_pending'):
            continue
        if r.get('warehouse_id') is not None:
            warehouses.add(r['warehouse_id'])
            if r['warehouse_id'] != 11:
                continue
        if table == 'phase1b.allocations':
            continue
        image = parsed(r.get('log_image'), dict)
        ref = r.get('reference') or r.get('remote_code') or r.get('invoice_code') or r.get('external_invoice_code')
        if table.startswith('phase1'):
            if not re.fullmatch('[0-9]{24}', track):
                continue
            if table == 'phase1b.submissions' and status != 'outbound':
                continue
            routed = True
        elif status and status not in DISPATCHED and not (
                table in ('oms_shipments', 'oms_fulfillments') and status in OMS_AFTER_DISPATCH):
            continue
        if truth(r.get('is_reship')) and not track:
            unnamed_reship = True
            untracked_return |= status == 'returned' or r.get('carrier_status') == 'returned'
            continue
        if ref:
            references.setdefault(track, str(ref))
        if truth(r.get('is_reship')) and track:
            reships.add(track)
        elif track and (table.endswith('receipts') or table == 'shipping_logs'):
            original_ways.add(track)
        if status == 'returned' or r.get('carrier_status') == 'returned':
            if track:
                returned_ways.add(track)
            else:
                untracked_return = True
        merged = {**image, **{k: v for k, v in r.items() if v is not None}}
        info[track].append((priority[table], table, merged))
        key = next((k for k in ('shipped_at', 'outbound_at', 'outbound_time') if merged.get(k)), 'shipped_at')
        at = stamp(merged.get(key))
        label, rank = table + '.' + key, priority[table]
        if table == 'oms_shipments' and status != 'shipped' and (
                r.get('preallocated_time') or not r.get('dispatch_origin')):
            # 在途或签收的末段只能证明包裹动过，不能证明旧时间来自实发。实重独立保留。
            previous = r.get('previous_status')
            if status in ('exception', 'expired') and (
                    previous in ('label_pending', 'label_ready', 'not_found') or
                    previous not in DISPATCHED | {'pickup_ready'} and r.get('oms_status') not in DISPATCHED):
                continue
            updated = stamp(r.get('updated_at'))
            if r.get('preallocated_time') and previous and updated and updated == at:
                rank, label = 7, 'oms_shipments.updated_at（同刻已发）'
            elif ('updated_at' not in r and 'previous_status' not in r
                  and r.get('oms_status') in DISPATCHED and status not in ('exception', 'expired')):
                # 旧轻量库只有包裹发货列和已发履约状态，仍让同号日志、唯一履约时间优先。
                rank = 7
            else:
                if updated:
                    at, label = updated, 'oms_shipments.updated_at'
                rank, label = 8, label + '（替代）'
        if not at and table.startswith('phase1'):
            key = 'updated_at' if table.endswith('submissions') else 'applied_at'
            at, label, rank = stamp(r.get(key)), table + '.' + key + '（替代）', 8
        if track:
            identities.add(track)
        if at and (track or table == 'oms_fulfillments'):
            dispatch.append((rank, at, track, label, str(ref or '')))
    if warehouses - {11}:
        # 跨仓混发无逐行归属时，不能把整单收入归给捷克仓。
        return []
    if not (routed or 11 in warehouses or (market_route and order.get('date_created')
            and not pre_switch(order['date_created'], order['line_items']))):
        return []
    # 同一运单若既是原单回执又被重复登记为补发，仍只收原票一次。
    reships.difference_update(original_ways)
    originals = [d for d in dispatch if d[2] not in reships]
    direct = stamp(order.get('shipped_at'))
    way = str(order.get('tracking_number') or '').strip()
    if direct and way not in reships:
        originals.append((6, direct, way, 'orders.shipped_at', ''))
    # 另号补票的日期不能证明或否决原票。同号回执已存在时沿用该票，不重复造票。
    separate_way = way and way not in identities and way not in reships
    if (not originals and order.get('status') in DISPATCHED and not unnamed_reship
            and (separate_way or not identities and not reships)):
        for key in ('date_completed_gmt', 'date_completed', 'date_created'):
            at = stamp(order.get(key), local=key != 'date_completed_gmt')
            if at:
                originals.append((9, at, way, 'orders.' + key + '（替代）', ''))
                break
    # 同一运单只比较最高可信级别。日期已转北京时间，跨月、跨费率或货本版本均须先核实。
    by_way = defaultdict(list)
    for fact in originals:
        by_way[fact[2]].append(fact)
    for fact in dispatch:
        if fact[2] in reships and fact[0] < 8:
            by_way[fact[2]].append(fact)
    conflicts, dated = {}, {}
    for track, matches in by_way.items():
        rank = min(d[0] for d in matches)
        best = [d for d in matches if d[0] == rank]
        days = sorted({d[1][:10] for d in best})
        # 补票即使各候选日的计费条件相同，也不能据此选定某一天出库。
        if len(days) > 1 and (track in reships or days[0][:7] != days[-1][:7]
                              or len({billing_period(order, day) for day in days}) > 1):
            conflicts[track] = days, rank < 8
            continue
        dated[track] = min(best)
    original_tracks = dated.keys() - reships
    selected = [min(dated[t] for t in original_tracks)] if original_tracks else []
    selected.extend(dated[t] for t in sorted(reships & dated.keys()))
    hints = tracking_hints(order)

    def weight_for(track):
        records = info[track]
        if track not in reships and (hints == {track.casefold()} or
                                     hints == set() and not unnamed_reship and identities <= {track}):
            records = [*records, (6, 'orders', order)]
        return parcel_weight(records)

    def receipt_items(track):
        # 同号原票不能借用误标为补发的明细。保留空串、坏 JSON 和部分缺失的日志。
        receipts = [r.get('items_json') for _, table, r in info[track]
                    if track and (table == 'shipping_logs' or 'items_json' in r)
                    and r.get('status') not in ('cancelled', 'failed') and r.get('oms_status') != 'cancelled'
                    and (track in reships or not truth(r.get('is_reship')))]
        # 定日补发完全没有明细的旧记录仍沿用原计费规则。
        return [] if track in reships and all(raw is None for raw in receipts) else receipts

    result = []
    for rank, at, track, label, ref in selected:
        kg, origin, conflict = weight_for(track)
        result.append(dict(shipped_at=at, time_source=label, time_confirmed=rank < 8,
                           tracking=track, is_reship=track in reships,
                           reference=ref or references.get(track, ''), weight_kg=kg,
                           weight_source=origin, weight_conflict=conflict,
                           items=receipt_items(track) if track in reships or rank >= 8 else []))
    # 未定日的运单独立保留候选日和重量，不借其他票的时间，不计入定日票数。
    for track in sorted((identities | conflicts.keys()) - dated.keys()):
        days, reliable = conflicts.get(track, ([], False))
        label = '同级出库时间冲突' if reliable else '替代时间冲突，仅供定位'
        kg, origin, conflict = weight_for(track)
        result.append(dict(tracking=track, is_reship=track in reships, shipped_at=None,
                           reference=references.get(track, ''), candidate_dates=days, reliable_candidates=reliable,
                           weight_kg=kg, weight_source=origin, weight_conflict=conflict, items=receipt_items(track),
                           time_conflict=f'运单 {track} {label}（候选日期 {"、".join(days)}），待核实' if days else None))
    if unnamed_reship:
        result.append(dict(tracking='', is_reship=True, shipped_at=None))
    assign_returns(order, result, original_tracks, returned_ways, untracked_return, hints)
    return result


def complete_sum(values):
    values = list(values)
    return money(sum(values, ZERO)) if values and None not in values else None


def allocate(amount, weights):
    """按累计占比分摊已舍入的金额，末行补齐尾差，合计严格等于逐单值。"""
    if not weights:
        return []
    total = sum(weights, ZERO)
    if amount is None or not total:
        return [amount if amount is None or not amount else None] * len(weights)
    result, used, cumulative = [], ZERO, ZERO
    for value in weights:
        cumulative += value
        subtotal = money(amount * cumulative / total)
        result.append(subtotal - used)
        used = subtotal
    return result


def cost_data(conn, schema, normalize, get_full_product_name):
    mappings, costs = {}, {}
    if 'product_mappings' in schema:
        for item in rows(conn, 'SELECT raw_name,source,brand_id,series_id,puff_count,flavor FROM product_mappings'):
            key = (normalize(item['raw_name']), item['source'])
            mappings[key] = item if key not in mappings else None
    brands_cache = []
    if {'id', 'name', 'aliases'} <= schema.get('brands', set()):
        for row in rows(conn, 'SELECT id,name,aliases FROM brands'):
            aliases = [str(a) for a in parsed(row.get('aliases'), list) if isinstance(a, str) and a.strip()]
            brands_cache.append({
                'id': row['id'], 'name': row['name'], 'aliases': aliases,
                'patterns': [str(row['name']).upper()] + [a.upper() for a in aliases],
            })
    series_cache = (rows(conn, 'SELECT id,brand_id,name FROM series')
                    if {'id', 'brand_id', 'name'} <= schema.get('series', set()) else [])
    parsed_cache = {}
    if 'product_costs' in schema:
        for cost in rows(conn, """SELECT id,brand_id,series_id,puff_count,flavor,cost_currency,
                CAST(cost_price AS TEXT) AS price,effective_date FROM product_costs
                WHERE warehouse_id=11 ORDER BY effective_date DESC,id DESC"""):
            key = (cost['brand_id'], cost['series_id'] or 0, cost['puff_count'] or 0, (cost['flavor'] or '').strip().casefold())
            costs.setdefault(key, []).append(cost)

    def lookup(item, source, day):
        full, _, meta_puffs = get_full_product_name(item)
        # 沿用商品管理的完整规格优先级：优先手工覆盖（含显式歧义阻断），未登记时回退品牌/口数自动识别器。
        names = (normalize(full), normalize(str(item.get('name') or '')))
        hit = next(((True, mappings[key]) for name in names for scope in (source, '', None)
                    if (key := (name, scope)) in mappings), (False, None))
        if hit[0]:
            mapping = hit[1]
        elif brands_cache:
            mapping = None
            for candidate in (full, str(item.get('name') or '')):
                if not candidate:
                    continue
                info = parsed_cache.get(candidate)
                if info is None:
                    info = parse_product_name(candidate, brands_cache, series_cache)
                    parsed_cache[candidate] = info
                if info.get('brand_id'):
                    mapping = {
                        'brand_id': info['brand_id'],
                        'series_id': info.get('series_id'),
                        'puff_count': info.get('puffs'),
                        'flavor': info.get('flavor'),
                    }
                    break
        else:
            mapping = None
        if not mapping or not mapping.get('brand_id'):
            return None, '缺商品映射'
        b, s, p, flavor = (mapping['brand_id'], mapping['series_id'] or 0, mapping['puff_count'] or meta_puffs or 0,
                          (mapping['flavor'] or '').strip().casefold())
        # 只允许明确配置的通用项，不借用其他口味、规格、仓库或未来价格。
        for key in ((b, s, p, flavor), (b, s, p, ''), (b, 0, p, ''), (b, 0, 0, '')):
            for cost in costs.get(key, ()):
                if cost['effective_date'] and cost['effective_date'] <= day:
                    return cost, ''
        return None, '缺有效采购成本'
    return lookup


def calculate_fees(rule, qty, kg, cod, due_cny, eur, returned, include):
    """一票一次阶梯。COD 先按未舍入应收比较低消，再按票舍入欧元分。"""
    if not rule:
        return dict.fromkeys(COMPONENTS)
    d = {k: Decimal(rule[k]) for k in (*FEES, *WEIGHTS, 'cod_percent')}
    extra = max(ZERO, (kg or d['base_kg']) - d['base_kg'])
    steps = (extra / d['step_kg']).to_integral_value(rounding=ROUND_CEILING)
    cod_fee = ZERO if cod is False else None
    if cod and eur and due_cny is not None:
        cod_fee = max(d['cod_min_eur'], due_cny * d['cod_percent'] / (100 * eur))
    return dict(
        operation_eur=money(d['operation_eur'] + max(0, qty - rule['included_units']) * d['extra_unit_eur']) if qty else None,
        packaging_eur=d['packaging_eur'],
        delivery_eur=money(d['delivery_eur'] + steps * d['delivery_step_eur']),
        cod_eur=money(cod_fee),
        return_eur=d['return_eur'] if returned else money(ZERO),
        unpacking_eur=money(d['unpack_unit_eur'] * qty) if returned and qty else (None if returned else money(ZERO)),
        shelving_eur=money(d['shelving_fee_per_unit_eur'] * qty) if include and qty else (None if include else money(ZERO)),
    )


def units(raw):
    text = str(raw)
    return int(text) if re.fullmatch('[1-9][0-9]{0,6}', text) else None


def receipt_object(pairs):
    """在构造回执字典前核对重复键，防止后值覆盖前面的反证。"""
    fields = {}
    for key, value in pairs:
        if key in fields and (type(fields[key]) is not type(value) or fields[key] != value):
            raise ValueError('同一回执字段取值冲突')
        fields[key] = value
    return fields


def invalid_receipt_number(value):
    raise ValueError('回执含非 JSON 数字 ' + value)


def receipt_quantities(raw, lines, product_codes):
    """同一份回执内按订单商品行归并，再按订单行顺序生成可比较的支数。"""
    try:
        if isinstance(raw, list):
            # 已解码的数组也可能含有非有限数值。
            json.dumps(raw, allow_nan=False)
            parts = raw
        else:
            parts = json.loads(raw, parse_float=Decimal, parse_constant=invalid_receipt_number,
                               object_pairs_hook=receipt_object)
    except (ValueError, TypeError, RecursionError):
        return ()
    if not isinstance(parts, list):
        return ()
    selected = defaultdict(int)
    codes = defaultdict(set)
    for part in parts:
        if not isinstance(part, dict) or not (qty := units(part.get('qty', part.get('quantity')))):
            return ()
        key = str(part.get('item_id') or '').strip()
        if not key or ('quantity' in part and units(part['quantity']) != qty):
            return ()
        code = str(part.get('product') or '').strip()
        if 'product' in part and not re.fullmatch('[1-9][0-9]*', code):
            return ()
        codes[key].add(code)
        selected[key] += qty
    ids = Counter(line['item_id'] for line in lines)
    if not selected or any(ids[k] != 1 for k in selected):
        return ()
    quantities = tuple(selected.get(line['item_id'], 0) for line in lines)
    if any(n > (line['quantity'] or 0) for n, line in zip(quantities, lines)):
        return ()
    # 残缺或超量的回执仍否决计量，但其中任何一段都不能改变其他回执已证的商品身份。
    for key, values in codes.items():
        product_codes[key].update(values)
    return quantities


def common_ratio(versions):
    """约分后逐项精确比较，保留零支行的位置，不从各回执拼凑新比例。"""
    ratios = set()
    for counts in versions:
        divisor = gcd(*counts)
        ratios.add(tuple(n // divisor for n in counts))
        if len(ratios) > 1:
            return ()
    return ratios.pop()


def has_variant(item):
    return bool(re.fullmatch('[1-9][0-9]*', str(item.get('variation_id') or '')))


def sku_ratio(versions, products):
    """仅同 SKU、同商品、同一已确认变体可跨行合并。比较通过后才按 SKU 展示。"""
    groups = defaultdict(list)
    for i, item in enumerate(products):
        if not any(v[i] for v in versions):
            continue
        sku = str(item.get('sku') or '')
        if not sku.strip() or not has_variant(item):
            return {}
        groups[sku, str(item.get('product_id') or ''), str(item['variation_id'])].append(i)
    weights = common_ratio(tuple(sum(v[i] for i in indices) for indices in groups.values()) for v in versions)
    result = Counter()
    for (sku, _, _), n in zip(groups, weights):
        result[sku] += n
    return result


def receipt_versions(receipts, items):
    """参与商品、跨期成本和支数分摊共用同一套回执校验。"""
    lines = [dict(item_id=str(item.get('id') or ''), quantity=units(item.get('quantity'))) for item in items]
    product_codes = defaultdict(set)
    versions = {receipt_quantities(raw, lines, product_codes) for raw in receipts}
    # 同单已知有子变体时，父号不能证明具体变体。只核对本票涉及的行，不牵连独立旁票。
    parents = {str(item['product_id']) for item in items if item.get('product_id') and has_variant(item)}
    for line, item in zip(lines, items):
        if (line['item_id'] in product_codes and str(item.get('product_id')) in parents
                and not has_variant(item)):
            return versions, False
    for item in order_products(items):
        if item['product']:
            product_codes[item['item_id']].add(item['product'])
    return versions, all(len(codes) == 1 for codes in product_codes.values())


def parcel_quantities(ticket, lines, products, sku_lines):
    """分别核对本月涉及的商品行、实发支数和分摊权重。"""
    receipts = ticket.pop('items', ())
    if not receipts:
        sku_lines.update(range(len(lines)))
        if not ticket['time_confirmed']:
            return (), None, (), (), {}
        split = tuple(line['quantity'] for line in lines)
        qty = sum(split) if split and None not in split else None
        return split, qty, (), split if qty else (), {}
    versions, consistent = receipt_versions(receipts, products)
    # 坏明细仍否决计量和分摊，但不能抹掉有效回执已指明的商品。身份不明时不排除任何候选行。
    if consistent and any(versions):
        sku_lines.update(i for split in versions for i, n in enumerate(split) if n)
    else:
        sku_lines.update(range(len(lines)))
    if len(versions) == 1 and consistent:
        split = versions.pop()
        return split, sum(split) or None, (), split, {}
    allocation, by_sku = (), {}
    if consistent and () not in versions:
        allocation = common_ratio(versions)
        if not allocation:
            by_sku = sku_ratio(versions, products)
    totals = {sum(split) or None for split in versions}
    # 补票沿用可证合计。原票待核时，连商品行归属也必须完全一致才能展示原始支数。
    qty = next(iter(totals)) if ticket['is_reship'] and len(totals) == 1 else None
    return (), qty, totals, allocation, by_sku


def ratio(profit, revenue):
    return money(profit * 100 / revenue) if revenue and profit is not None else None


def billing_days(ticket):
    """替代时间只用于找到待核记录。争议票仅比较实际候选日，不选定其中一天。"""
    if ticket.get('time_confirmed'):
        return [ticket['shipped_at'][:10]]
    return ticket['candidate_dates'] if ticket.get('reliable_candidates') else []


def settle(order, site, parcels, rules, query, lookup, rate_for, undated=()):
    reasons, rates = [], {}
    missing = set()
    month, country = query['month'], query['destination_country']
    currency = str(order.get('currency') or '').strip().upper()
    for ticket in undated:
        track = ticket['tracking']
        reason = ticket.get('time_conflict') or (
            f'运单 {track} 缺出库时间，待核实' if track else '补发缺运单号，归属待核实')
        # 待核票不进入定日票明细，沿用页面和导出的待补原因保留同号实重及其来源。
        if ticket.get('weight_kg') is not None:
            reason += f"（实重 {ticket['weight_kg']} kg，依据 {ticket['weight_source']}）"
        reasons.append(reason)
        missing.add('dispatch')

    # 同月候选可逐票比较分项。原票只认一次，明确补发按运单分别核算，均不增加定日票数。
    located = parcels
    dated = [p for p in located if p['time_confirmed']]
    unresolved = [p for p in undated if not p['is_reship']]
    single_original = len(unresolved) == 1 and all(p['is_reship'] for p in located)
    parcels = list(located)
    unbilled = []
    for ticket in undated:
        ticket['time_confirmed'] = False
        if (ticket['is_reship'] or single_original) and {day[:7] for day in billing_days(ticket)} == {month}:
            parcels.append(ticket)
        else:
            unbilled.append(ticket)

    def fx(code):
        if not re.fullmatch('[A-Z]{3}', code):
            reasons.append('缺有效币种与汇率')
            missing.add('rate')
            return None
        value, source = rate_for(code)
        rates[code] = dict(rate=value, month=source, source=(
            '缺失' if value is None else '本币' if code == 'CNY' else '当月' if month == source else '历史回退'))
        if value is None:
            reasons.append('缺有效汇率 ' + code)
            missing.add('rate')
        return value

    # 只有定位日期或跨月冲突时，不给待核记录标注查询月份的结算汇率。
    eur = pln = native = None
    if any(billing_days(p) for p in parcels):
        eur, pln, native = fx('EUR'), fx('PLN'), fx(currency)
    due = number(order['total'])
    if due is None:
        reasons.append('应收金额无效')
    due_cny = due * native if due is not None and native else None
    method = str(order.get('payment_method') or '').strip().lower()
    cod = method == 'cod' if method else None
    if not method:
        reasons.append('缺支付方式')
    original = next((p for p in parcels if not p['is_reship']), None)
    # 替代时间仅供定位，即使横跨多月也不能排除原票。真实候选才限定退件归属月份。
    pending_originals = [p for p in unresolved if not original and
                         (not billing_days(p) or any(day[:7] == month for day in billing_days(p)))]
    return_facts = [*parcels, *pending_originals] if parcels else undated
    returned = any(p['returned'] for p in return_facts)
    pending = any(p['return_pending'] for p in return_facts)
    if pending:
        reasons.append('退件或货损运单归属待核实')
        missing.add('return')
    reship_only = not (original or pending_originals)
    # 待核原号仅以自身的全部可靠候选核对采购版本。纯补发保留原抬头日期，逐票取价。
    if pending_originals:
        first = pending_originals[0] if single_original else {}
    else:
        first = original or next(iter(parcels), {})
    days = billing_days(first) if parcels else []
    consumed = bool(days and original and original['returned'] is False)
    unknown_original = (not days or original['returned'] is None) if original else bool(unresolved or not parcels)
    revenue = money(ZERO if not consumed or order['status'] in (
        'cancelled', 'failed', 'refunded', 'trash', 'cheat') else due_cny)
    if unknown_original:
        revenue = None

    def unit_cost(item, sku, cost_days):
        versions = [lookup(item, order['source'], day) for day in cost_days]
        if not versions or any(v != versions[0] for v in versions):
            return None, '', None, None
        cost, reason = versions[0]
        if reason:
            reasons.append(sku + ' ' + reason)
            missing.add('cost')
        price = number(cost['price'], positive=True) if cost else None
        code = str(cost['cost_currency'] or '').upper() if cost else ''
        # 跨月原票尚未归月，不能用补发月汇率折算外币货本。
        rate = fx(code) if cost and (code == 'CNY' or all(day[:7] == month for day in cost_days)) else None
        if cost and price is None:
            reasons.append(sku + ' 采购单价无效')
            missing.add('cost')
        return price, code, cost['effective_date'] if cost else None, price * rate if price and rate else None

    lines, products = [], []
    for item in parsed(order['line_items'], list):
        if not isinstance(item, dict):
            item = {}
        name, qty = str(item.get('name') or ''), units(item.get('quantity'))
        sku = str(item.get('sku') or name or '未知商品')
        products.append(item)
        lines.append(dict(item_id=str(item.get('id') or ''), sku=sku, name=name, quantity=qty,
                          line_total=number(item.get('total'))))
    if not lines:
        reasons.append('缺商品明细与支数')
        missing.add('cost')
    # 未计费票仍能说明涉及哪些商品。已有候选日期且均在别月的票不扩大本月范围。
    sku_lines = set()
    for ticket in unbilled:
        dates = billing_days(ticket)
        scope = sku_lines if not dates or any(day[:7] == month for day in dates) else set()
        ticket['quantity'] = parcel_quantities(ticket, lines, products, scope)[1]
    prices = defaultdict(set)
    for parcel in parcels:
        split, qty, alternatives, allocation, by_sku = parcel_quantities(parcel, lines, products, sku_lines)
        parcel.update(split=split, quantity=qty, alternatives=alternatives, allocation=allocation,
                      sku_allocation=by_sku)
        if alternatives or (not qty and billing_days(parcel)):
            reasons.append(parcel['tracking'] + ' 同票商品或支数冲突，待核实' if alternatives else '包裹支数不明')
            missing.add('cost')
        # 纯补发只核对这张票能确定的商品行。等比例分摊权重不能证明采购支数。
        if reship_only:
            for i, n in enumerate(split):
                if n:
                    prices[i].add(unit_cost(products[i], lines[i]['sku'], billing_days(parcel)))

    for i, (item, line) in enumerate(zip(products, lines)):
        sku, qty = line['sku'], line['quantity']
        if not qty and (not reship_only or i in sku_lines):
            reasons.append(sku + ' 支数无效')
            missing.add('cost')
        if not reship_only:
            prices[i].add(unit_cost(item, sku, days))
        if len(prices[i]) > 1:
            reasons.append(sku + ' 补发采购版本冲突，待核实')
            missing.add('cost')
        price, code, cost_date, unit = next(iter(prices[i])) if len(prices[i]) == 1 else (None, '', None, None)
        line.update(unit_price=price, cost_currency=code, cost_date=cost_date,
                    goods_cny=unit * qty if unit and qty else None)
    amounts = [line['goods_cny'] for line in lines]
    # 只在本单内对已知货本求和舍入一次，再分摊到明细。缺失行不参与分配。
    known_goods = known_sum(lines, 'goods_cny')
    purchase = complete_sum(amounts) if consumed else (None if unknown_original else money(ZERO))
    known_purchase = known_goods if consumed else purchase
    # 有效支数均为正，候选合计里的 None 只来自同号坏回执的空元组。
    mixed_receipts = any(None in p['alternatives'] for p in dated)
    problem = next((p for p in parcels if p['is_problem_return']), None)
    unknown_loss = (not parcels or any(p['is_problem_return'] is None for p in return_facts)
                    or any(p['is_problem_return'] for p in pending_originals))
    loss = None if unknown_loss else money(ZERO)
    loss_source = ''
    loss_weights = [ZERO] * len(lines)
    sku_amounts = defaultdict(dict)
    raw = number(order.get('product_loss_amount') or 0)
    if not problem and raw and any(p['is_problem_return'] for p in undated):
        no_day = any(p['is_problem_return'] and not billing_days(p) for p in pending_originals)
        note = '出库月待核实' if no_day else '待核实，未计入本月'
        loss_source = f'登记金额 {money(raw)} {currency}（{note}）'
    if problem:
        loss_days = billing_days(problem)
        split = problem['split']
        if split and None not in split:
            loss_weights = split
        if raw is None:
            reasons.append('货损金额无效')
            loss = None
        elif not loss_days:
            # 替代时间不能确定结算月。保留登记的原币事实，不按定位月份换汇或取货本。
            loss = None
            if raw:
                loss_source = f'登记金额 {money(raw)} {currency}（出库月待核实）'
        elif raw:
            loss = money(money(raw) * native) if native else None
            loss_weights = problem['allocation'] or loss_weights
            loss_source = f'登记金额 {money(raw)} {currency}（订单原币）'
            by_sku = problem['sku_allocation']
            for sku, amount in zip(by_sku, allocate(loss, by_sku.values()), strict=True):
                sku_amounts[sku]['loss_cny'] = amount
        else:
            # 补发可能只含部分商品，也可能跨过成本版本生效日。
            costs = []
            for n, item, line in zip(loss_weights, products, lines):
                # 同一行可能分属不同补票，退件只用本票的支数与采购版本。
                unit = unit_cost(item, line['sku'], loss_days)[-1] if n else ZERO
                costs.append(unit * n if unit is not None else None)
            loss = complete_sum(costs) if any(loss_weights) else None
            loss_weights = [cost or ZERO for cost in costs]
            loss_source = '采购货本'
        problem['loss_cny'] = loss
    quantity = [line['quantity'] or 0 for line in lines]
    weights = [ZERO] * len(lines)
    known_fee_lines = set()
    shipped = [0] * len(lines)
    allocable = []
    sku_fees = []
    sku_weights = defaultdict(Decimal)
    for parcel in parcels:
        dates = billing_days(parcel)
        if not dates:
            reasons.append(f'出库日仅有替代时间，待核实（本月定日出库 {len(dated)} 票，替代时间不计票数和支数）')
            missing.add('dispatch')
        split, qty = parcel.pop('split'), parcel['quantity']
        allocation = parcel.pop('allocation')
        by_sku = parcel.pop('sku_allocation')
        if qty and parcel['time_confirmed']:
            for i, n in enumerate(split):
                shipped[i] += n
        # 只保留所有候选日期、所有支数回执都能证明的分项。无可靠日期时不套用费率。
        choices = parcel.pop('alternatives') or (qty,)
        if parcel['is_reship'] and not parcel['time_confirmed'] and not qty and not allocation and not by_sku:
            # 未定日且支数、分摊依据同时存疑，不能把候选支数套入计费档位。
            choices = (None,)
        versions = []
        rule = include = None
        for date_key in dates:
            rule = billing_rule(rules, country, date_key)
            if not rule:
                reasons.append(date_key + ' 缺有效履约费率')
                missing.add('rule')
            include = (bool(rule and rule['include_shelving_fee']) if query['include_shelving_fee'] == 'rule'
                       else query['include_shelving_fee'] == 'true')
            versions.extend(calculate_fees(rule, n, parcel['weight_kg'], cod, due_cny, eur, parcel['returned'], include)
                            for n in choices)
        fees = {}
        for key in COMPONENTS:
            values = {v[key] for v in versions}
            fees[key] = values.pop() if len(values) == 1 else None
        if parcel['weight_conflict']:
            reasons.append((parcel['tracking'] + ' ' + parcel['weight_source']).strip())
            missing.add('weight')
            fees['delivery_eur'] = None
        if parcel['returned'] is None:
            fees['return_eur'] = fees['unpacking_eur'] = None
        parcel.update(effective_date=rule['effective_date'] if rule and len(dates) == 1 else None,
                      include_shelving_fee=include if len(dates) == 1 else None,
                      **fees, fulfillment_eur=complete_sum(fees.values()))
        # 费用逐项一致且商品分配明确即可分摊，定日出库支数仍只按上面的实发证据计算。
        if parcel['fulfillment_eur'] is not None and allocation:
            allocable.append(parcel)
            total_weight = sum(allocation)
            for i, n in enumerate(allocation):
                if n:
                    known_fee_lines.add(i)
                    weights[i] += parcel['fulfillment_eur'] * n / total_weight
        elif parcel['fulfillment_eur'] is not None and by_sku:
            sku_fees.append(parcel)
            total_weight = sum(by_sku.values())
            for sku, n in by_sku.items():
                sku_weights[sku] += parcel['fulfillment_eur'] * n / total_weight
    # 分项可分别核实，已知履约只累计费用齐全的票。整单总额和毛利仍要求每一票完整。
    components = {key: known_sum(parcels, key) for key in COMPONENTS}
    known_eur = known_sum(parcels, 'fulfillment_eur')
    known_cny = money(known_eur * eur) if known_eur is not None and eur else None
    known_pln = money(known_cny / pln) if known_cny is not None and pln else None
    fulfillment = None if undated else complete_sum(p['fulfillment_eur'] for p in parcels)
    fulfillment_cny = known_cny if fulfillment is not None else None
    fulfillment_pln = known_pln if fulfillment is not None else None
    if None in (revenue, purchase, loss, fulfillment_cny) and not reasons:
        reasons.append('费用数据不完整')
    profit = None if reasons else revenue - purchase - loss - fulfillment_cny
    profit_pln = money(profit / pln) if profit is not None else None
    line_totals = [line['line_total'] for line in lines]
    basis = line_totals if None not in line_totals and sum(line_totals) else quantity
    # 商品归属有冲突的票只保留订单级已知分项，不能转摊到其他票的 SKU。
    allocated_eur = known_sum(allocable, 'fulfillment_eur')
    allocated_cny = money(allocated_eur * eur) if allocated_eur is not None and eur else None
    if sku_fees:
        # SKU 层连同行归属明确的票一起按单换算、补尾差，不能叠加两次分别舍入的人民币。
        for line, weight in zip(lines, weights):
            if weight:
                sku_weights[line['sku']] += weight
        sku_eur = known_sum([*allocable, *sku_fees], 'fulfillment_eur')
        sku_cny = money(sku_eur * eur) if eur else None
        for key, amount in [('fulfillment_eur', sku_eur), ('fulfillment_cny', sku_cny)]:
            for sku, value in zip(sku_weights, allocate(amount, sku_weights.values()), strict=True):
                sku_amounts[sku][key] = value

    def fee_shares(amount):
        if not reship_only or len(allocable) < 2:
            return allocate(amount, weights)
        # 多张补票的履约尾差按订单行号补齐，明细仍按原顺序展示。
        indices = sorted(range(len(lines)), key=lambda i: lines[i]['item_id'])
        shares = allocate(amount, [weights[i] for i in indices])
        by_line = dict(zip(indices, shares))
        return [by_line[i] for i in range(len(lines))]

    has_split = any(shipped)
    shares = {
        'revenue_cny': allocate(revenue, basis),
        'goods_cny': allocate(known_goods, [n or ZERO for n in amounts]),
        'loss_cny': allocate(loss, loss_weights),
        'fulfillment_cny': fee_shares(allocated_cny),
        'fulfillment_eur': fee_shares(allocated_eur),
    }
    for i, line in enumerate(lines):
        line.update({key: values[i] for key, values in shares.items()})
        if (fulfillment is None or len(allocable) < len(parcels)) and i not in known_fee_lines:
            line['fulfillment_eur'] = line['fulfillment_cny'] = None
        # 同月另有定日票时，争议商品仍是支数未知，不能写成零。
        line['dispatched_units'] = (shipped[i] if line['quantity'] and has_split
                                    and (shipped[i] or i not in sku_lines) else None)
        if amounts[i] is None:
            line['goods_cny'] = None
        line['purchase_cny'] = line['goods_cny'] if consumed else purchase
        line['profit_cny'] = (line['revenue_cny'] - line['purchase_cny'] - line['loss_cny']
                              - line['fulfillment_cny']) if profit is not None else None
    quantity = sum(p['quantity'] for p in dated) if dated and all(p['quantity'] for p in dated) else None
    # 定日票的有效回执支数冲突时沿用整单待核。混入坏回执仍否决计量，但不扩大已证的参与范围。
    filter_lines = reship_only and (quantity is not None or bool(undated) or mixed_receipts)
    return dict(order_id=str(order['id']), number=str(order.get('number') or order['id']),
                site=site['url'], manager=site['manager'] or '', destination_country=country,
                shipped_at=first['shipped_at'] if first.get('time_confirmed') else '', currency=currency, total=money(due),
                payment_method=order['payment_method'], returned=returned, return_pending=pending,
                reship_only=reship_only, _sku_lines=sku_lines if filter_lines else None, quantity=quantity,
                confirmed_parcel_count=len(dated), parcels=located, pending_parcels=undated,
                items=lines, _sku_amounts=sku_amounts, missing=sorted(missing),
                rates=rates, incomplete=bool(reasons), reasons=list(dict.fromkeys(reasons)), **components,
                revenue_cny=revenue, purchase_cny=purchase, known_purchase_cny=known_purchase,
                loss_cny=loss, loss_source=loss_source,
                known_fulfillment_eur=known_eur, known_fulfillment_cny=known_cny, known_fulfillment_pln=known_pln,
                fulfillment_eur=fulfillment, fulfillment_cny=fulfillment_cny, fulfillment_pln=fulfillment_pln,
                profit_cny=profit, profit_pln=profit_pln, margin_pct=ratio(profit, revenue))


def known_sum(records, key):
    values = [r[key] for r in records if r[key] is not None]
    return money(sum(values, ZERO)) if values else None


def summarize(orders):
    verified = [r for r in orders if not r['incomplete']]
    summary = dict(orders=len(orders), verified=len(verified), incomplete=len(orders) - len(verified),
                   parcels=sum(r['confirmed_parcel_count'] for r in orders), returned=sum(r['returned'] for r in orders),
                   missing_cost=sum('cost' in r['missing'] for r in orders),
                   missing_rate=sum('rate' in r['missing'] for r in orders),
                   missing_rule=sum('rule' in r['missing'] for r in orders))
    for key in (*COMPONENTS, *TOTALS):
        summary[key] = known_sum(orders, 'known_' + key if key.startswith('fulfillment_') else key)
    summary['known_purchase_cny'] = known_sum(orders, 'known_purchase_cny')
    summary['verified_revenue_cny'] = known_sum(verified, 'revenue_cny')
    summary['margin_pct'] = ratio(summary['profit_cny'], summary['verified_revenue_cny'])
    groups = defaultdict(list)
    fields = ('purchase_cny', 'loss_cny', 'revenue_cny', 'fulfillment_eur', 'fulfillment_cny', 'profit_cny')
    for row in orders:
        by_sku = defaultdict(list)
        amounts = row.pop('_sku_amounts', {})
        sku_lines = row.pop('_sku_lines')
        for i, line in enumerate(row['items']):
            if sku_lines is not None and i not in sku_lines:
                continue
            by_sku[line['sku']].append(line)
        for sku, lines in by_sku.items():
            values = {key: known_sum(lines, key) for key in fields}
            values.update(amounts.get(sku, {}))
            groups[sku].append(dict(incomplete=row['incomplete'],
                                    quantity=sum(line['dispatched_units'] or 0 for line in lines), **values))
    skus = []
    for sku, group in sorted(groups.items()):
        skus.append(dict(sku=sku, orders=len(group), incomplete=sum(r['incomplete'] for r in group),
                         quantity=sum(r['quantity'] for r in group) or None,
                         **{key: known_sum(group, key) for key in fields}))
    return summary, skus


def report(conn, schema, sites, query, get_cny_rate, normalize, pre_switch, get_full_product_name):
    sources = {s['url']: s for s in sites if (not query['site'] or query['site'] == str(s['id']))
               and (not query['manager'] or s['manager'] == query['manager'])}
    month, country = query['month'], query['destination_country']
    rules = read_rules(conn)
    lookup = cost_data(conn, schema, normalize, get_full_product_name)

    def costs_on(order, day, items=None):
        if items is None:
            items = parsed(order['line_items'], list)
        return (lookup(item, order['source'], day)[0] or {}
                for item in items if isinstance(item, dict))

    def billing_period(order, day):
        rule = rule_on(rules, country, day)
        return rule and rule['effective_date'], tuple(cost.get('id') for cost in costs_on(order, day))

    def stable_reship(order, ticket):
        """无本月定日票时，仅同月、同计费条件且无货本或实重冲突的补票可单独入月。"""
        days = billing_days(ticket)
        if not ticket['is_reship'] or ticket.get('weight_conflict') or {day[:7] for day in days} != {month}:
            return False
        # 回执已排除同父变体缺证和商品号不符。简单商品也可凭明确商品号限定参与行。
        items = [item if isinstance(item, dict) else {} for item in parsed(order['line_items'], list)]
        splits, consistent = receipt_versions(ticket['items'], items)
        if consistent and splits and () not in splits:
            involved = [item for i, item in enumerate(items) if any(split[i] for split in splits)]
            if all(has_variant(item) or (not item.get('variation_id') and item.get('product_id'))
                   for item in involved):
                items = involved
        versions = set()
        for day in days:
            rule = billing_rule(rules, country, day)
            if not rule:
                return False
            terms = tuple(rule[key] for key in DEFAULT if key not in KEYS)
            prices = tuple((cost.get('cost_currency'), number(cost.get('price'))) for cost in costs_on(order, day, items))
            versions.add((terms, prices))
        return len(versions) == 1

    market_route = False
    if 'inv_market_warehouses' in schema:
        routes = rows(conn, """SELECT m.warehouse_id,m.priority FROM inv_market_warehouses m
            JOIN warehouses w ON w.id=m.warehouse_id WHERE m.market_code=? AND m.is_active AND w.is_active
            ORDER BY m.priority,m.warehouse_id""", (country,))
        market_route = bool(routes and routes[0]['warehouse_id'] == 11 and
                            (len(routes) == 1 or routes[0]['priority'] != routes[1]['priority']))
    cached = {}

    def rate_for(code):
        if code not in cached:
            value, actual = (get_cny_rate(code, month, db_conn=conn) if code == 'CNY' or 'exchange_rates' in schema
                             else (None, None))
            # 旧接口最后会查任意月份，未来行情不可用于核实历史账。按命中的月份读取原始十进制值。
            if not actual or actual > month or not re.fullmatch(r'[0-9]{4}-(0[1-9]|1[0-2])', actual):
                value = None
            elif code != 'CNY' and value is not None:
                exact = conn.execute("""SELECT CAST(rate_to_cny AS TEXT) AS rate FROM exchange_rates
                    WHERE currency=? AND year_month=?""", (code, actual)).fetchone()
                value = exact['rate'] if exact else None
            rate = number(value, positive=True)
            cached[code] = (rate, actual if rate else None)
        return cached[code]

    orders = []
    for batch in candidate_orders(conn, schema, sources, month):
        evidence = load_evidence(conn, schema, batch)
        for order in batch:
            site = sources[order['source']]
            destination = (order.get('destination_country') or parsed(order.get('shipping'), dict).get('country')
                           or parsed(order.get('billing'), dict).get('country') or site['country'])
            if str(destination or '').strip().upper() != country:
                continue
            parcels = tickets(order, evidence[str(order['id'])], site, market_route, pre_switch, billing_period)
            current = [p for p in parcels if p['shipped_at'] and p['shipped_at'][:7] == month]
            undated = [p for p in parcels if not p['shipped_at']]
            if not current:
                # 跨月原单仍在原票月揭示争议。补票月只核算可证分项，不重复计入原票。
                if any(p['shipped_at'] and not p['is_reship'] for p in parcels):
                    undated = [p for p in undated if stable_reship(order, p)]
                if not undated:
                    continue
                months = {day[:7] for p in undated for day in billing_days(p)}
                # 同月替代时间可定位一次。跨月定位或明确原号没有日期时只回到创建月，保留原始日期供查证。
                original_way = str(order.get('tracking_number') or '').strip()
                locate_created = False
                for p in undated:
                    if p['is_reship'] or billing_days(p):
                        continue
                    locations = {day[:7] for day in p['candidate_dates']}
                    if len(locations) == 1:
                        months.update(locations)
                    elif locations or p['tracking'] == original_way:
                        locate_created = True
                if locate_created or (not months and len(undated) == len(parcels)):
                    created = stamp(order.get('date_created'), local=True)
                    if created:
                        months.add(created[:7])
                if month not in months:
                    continue
            # 先确定本月确有补票，再带回仅能定位到别月的原号。定位时间本身不能新增结算月。
            if any(p['is_reship'] and any(day[:7] == month for day in billing_days(p)) for p in current + undated):
                undated.extend(dict(p, candidate_dates=[], reliable_candidates=False) for p in parcels
                               if not p['is_reship'] and p['tracking'] and p['shipped_at']
                               and not p['time_confirmed'] and p['shipped_at'][:7] != month)
            item = settle(order, site, current, rules, query, lookup, rate_for, undated)
            status = query['status']
            if (status == 'all' or status == 'returned' and item['returned']
                    or status == 'normal' and current and not item['returned'] and not item['return_pending']
                    or status == 'incomplete' and item['incomplete']):
                orders.append(item)
    orders.sort(key=lambda x: (x['shipped_at'], x['order_id']), reverse=True)
    summary, skus = summarize(orders)
    return dict(filters=query, summary=summary, skus=skus, orders=orders)


def safe_text(value):
    """保留运单首零，拒绝将用户内容解释为公式或控制字符。"""
    text = re.sub(r'[\x00-\x1f\x7f]', ' ', str(value))
    return "'" + text if re.match(r'^[\s\ufeff]*[=+@\-＝＋＠－]', text) else text


def pending_note(ticket):
    """两列逐票依据互不重复，另按运单说明未定日证据和小计范围。"""
    fields = ['运单 ' + (ticket['tracking'] or '—'), '未定日，不计出库票数和支数']
    if ticket['shipped_at']:
        fields.append('仅供定位 ' + ticket['shipped_at'])
    elif ticket.get('candidate_dates'):
        label = '候选日期 ' if ticket['reliable_candidates'] else '替代时间仅供定位 '
        fields.append(label + '、'.join(ticket['candidate_dates']))
    else:
        fields.append('缺出库时间')
    fields.append(f"原始商品 {ticket.get('quantity') or '—'} 支")
    missing = [name + '待核' for key, name in COMPONENTS.items() if ticket.get(key) is None]
    if ticket.get('fulfillment_eur') is not None:
        fields.append('已计入已知履约和分项小计')
    elif len(missing) == len(COMPONENTS):
        fields.append('费用待核，未计入已知履约和分项小计')
    else:
        fields.append('、'.join(missing) + '，仅累计已知分项，未计入已知履约')
    if ticket.get('is_problem_return') and ticket.get('loss_cny') is None:
        fields.append('货损待核')
    return ' · '.join(fields)


def export_data(data, fmt):
    labels = ['订单号', '系统订单', '站点', '负责人', '国家', '出库时间（北京时间）', '结算', '待补原因',
              '原币', '原单应收（非收入）', '支付', '票数', '运单号', '仓单号', '出库支数', '货损依据',
              *[s + ' EUR' for s in COMPONENTS.values()], *TOTALS.values(), '净利率 %', '已知采购 CNY', *KNOWN_FEES.values(),
              '汇率与来源', '逐票费用、重量与依据', '商品与采购依据', '待核逐票费用、重量与依据', '未定日票说明']
    table = [labels]
    for row in data['orders']:
        parcels = row['parcels']
        details = [json.dumps(row[k], ensure_ascii=False, default=str, separators=(',', ':'))
                   for k in ('rates', 'parcels', 'items', 'pending_parcels')]
        evidence = (*parcels, *row['pending_parcels'])
        ways = ' / '.join(p['tracking'] for p in evidence if p['tracking'])
        details.append(' / '.join(pending_note(p) for p in evidence if not p['time_confirmed']))
        outcome = ('退件归属待核' if row['return_pending'] else '拒收退回' if row['returned']
                   else '补发' if row['reship_only'] else '正常履约')
        table.append([row['number'], row['order_id'], row['site'], row['manager'], row['destination_country'],
                      row['shipped_at'], '待补 · ' + outcome if row['incomplete'] else outcome,
                      ' / '.join(row['reasons']), row['currency'], row['total'], row['payment_method'], row['confirmed_parcel_count'],
                      ("'" + ways if fmt == 'csv' and ways.isdigit() else ways),
                      ' / '.join(p['reference'] for p in parcels), row['quantity'], row['loss_source'],
                      *[row[k] for k in (*COMPONENTS, *TOTALS, 'margin_pct', 'known_purchase_cny', *KNOWN_FEES)], *details])
    values = [[safe_text(v) if isinstance(v, str) else v for v in row] for row in table]
    if fmt == 'csv':
        dest = io.StringIO(newline='')
        csv.writer(dest).writerows(values)
        body, mime = dest.getvalue().encode('utf-8-sig'), 'text/csv'
    else:
        from openpyxl import Workbook
        book = Workbook()
        sheet = book.active
        sheet.title = '逐单对账'
        sheet.freeze_panes = 'C2'
        sheet.column_dimensions['M'].width = 36

        def append(sheet, index, row):
            sheet.append(row)
            for i, value in enumerate(row, 1):
                if isinstance(value, Decimal):
                    sheet.cell(index, i).number_format = '0.00'

        for index, row in enumerate(values, 1):
            append(sheet, index, row)
        headers = dict(sku='SKU', quantity='出库支数', orders='订单', verified='已核实', incomplete='待补',
                       parcels='票数', returned='拒收退回', missing_cost='缺商品或成本', missing_rate='缺汇率',
                       missing_rule='缺费率', margin_pct='核实净利率 %', verified_revenue_cny='核实收入 CNY',
                       known_purchase_cny='已知采购 CNY', **TOTALS)
        headers.update({k: v + ' EUR' for k, v in COMPONENTS.items()})
        headers.update(profit_cny='已核实毛利 CNY', profit_pln='已核实毛利 PLN')
        for name, records in (('SKU 汇总', data['skus']), ('指标与已知小计', [data['summary']])):
            sheet = book.create_sheet(name)
            if records:
                sheet.append([headers[k] for k in records[0]])
                for index, r in enumerate(records, 2):
                    append(sheet, index, [safe_text(v) if isinstance(v, str) else v for v in r.values()])
        buf = io.BytesIO()
        book.save(buf)
        body, mime = buf.getvalue(), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    filename = f"cz02-{data['filters']['month']}-{data['filters']['destination_country']}.{fmt}"
    return Response(body, mimetype=mime, headers={'Content-Disposition': f'attachment; filename="{filename}"'})


def create_blueprint(connect, get_cny_rate, normalize, pre_switch, get_full_product_name):
    bp = Blueprint('cz02_reconciliation', __name__)
    api = '/api/cz02-reconciliation'

    def permitted():
        if not current_user.is_authenticated or is_frozen_legacy_partner_user(current_user):
            return False
        if g.get('cz02_request') is not request._get_current_object():
            with closing(connect()) as conn:
                g.cz02_schema = columns(conn, ACCESS_TABLES)
                g.cz02_sites = access(conn, g.cz02_schema)
                g.cz02_request = request._get_current_object()
        return bool(g.cz02_sites)

    @bp.app_context_processor
    def navigation():
        try:
            allowed = permitted() and TABLE in g.cz02_schema
        except Exception:
            allowed = False
        return dict(cz02_reconciliation_allowed=allowed)

    @bp.before_request
    def protect():
        if not permitted():
            abort(403)
        if request.method not in ('GET', 'HEAD', 'OPTIONS'):
            token = session.get('rec_csrf')
            if not current_user.is_admin() or not token or not secrets.compare_digest(
                    token.encode(), request.headers.get('X-Rec-CSRF', '').encode()):
                abort(403)
        if TABLE not in g.cz02_schema:
            return jsonify(error='对账费率表尚未安装，请执行独立迁移'), 503

    @bp.after_request
    def private(response):
        response.headers['Cache-Control'] = 'private, no-store'
        return response

    @bp.errorhandler(ValueError)
    def bad_request(exc):
        return jsonify(error=str(exc)), 400

    @bp.errorhandler(409)
    def conflict(exc):
        return jsonify(error=exc.description), 409

    @bp.get('/cz02-reconciliation')
    def page():
        if current_user.is_admin():
            session.setdefault('rec_csrf', secrets.token_urlsafe(32))
        return render_template('cz02_reconciliation.html', sites=g.cz02_sites,
                               managers=sorted({s['manager'] for s in g.cz02_sites if s['manager']}),
                               query=filters(request.args, g.cz02_sites), status_labels=STATUS,
                               params=PARAMS, components=COMPONENTS, totals=TOTALS,
                               csrf=session.get('rec_csrf') if current_user.is_admin() else None)

    @bp.route(api + '/rules', methods=['GET', 'POST', 'PUT'])
    def rules_api():
        with closing(connect()) as conn:
            if request.method in ('POST', 'PUT'):
                if not request.is_json or not request.content_length or request.content_length > 8192:
                    raise ValueError('请提交完整的费率 JSON')
                data = json.loads(request.get_data(), parse_float=Decimal)
                save_rule(conn, data, request.method == 'PUT')
            return jsonify(rules=read_rules(conn))

    @bp.get(api)
    @bp.get(api + '/export.<fmt>')
    def query_api(fmt=None):
        if fmt not in (None, 'csv', 'xlsx'):
            abort(404)
        query = filters(request.args, g.cz02_sites)
        with closing(connect()) as conn, localcontext() as ctx:
            ctx.prec = 64
            data = report(conn, columns(conn, DATA_TABLES), g.cz02_sites, query, get_cny_rate,
                          normalize, pre_switch, get_full_product_name)
        return export_data(data, fmt) if fmt else jsonify(data)

    return bp
