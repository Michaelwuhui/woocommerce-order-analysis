"""内部发货异常核对。读取各系统已有证据，仅按需刷新波兰 InPost 物流缓存。"""
from collections import Counter, defaultdict
from contextlib import closing, contextmanager
from contextvars import ContextVar
import csv
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from io import StringIO
import json
import re
import secrets
import sqlite3
from time import monotonic, sleep
from unicodedata import normalize
from urllib.parse import urlsplit

from flask import Blueprint, Response, abort, jsonify, redirect, render_template, request, session, url_for
from flask_login import current_user
from werkzeug.exceptions import HTTPException

import carrier_outcome_bridge
import carrier_tracking
from inpost_export import extract_inpost_locker_code
from legacy_partner_scope import is_frozen_legacy_partner_user
from order_shipments import extract_tracking_candidates
from phase1b.rules import LOCKER_KEYS, lockers

API = '/api/shipping/review'
CSRF = 'shipping_review_csrf'
UNPUSHED, STUCK, TRANSIT, CONFLICT = (
    'unpushed_blocked', 'pushed_stuck', 'in_transit_overdue', 'conflict_or_return')
PRIORITY = (CONFLICT, STUCK, UNPUSHED, TRANSIT)
LABELS = {UNPUSHED: '未推仓或待发阻塞', STUCK: '推仓或回填异常', TRANSIT: '在途超期或待取件', CONFLICT: '冲突或退件待核销'}
RESTRICTED = '与系统内另一张受限范围订单存在运单号重复（请联系管理员核查）'
ROLES = {'admin', 'user', 'viewer'}
INPOST = re.compile(r'[0-9]{24}')
OUTCOMES = {'delivered', 'returned', 'attention', 'in_transit'}
FLAGS = ('delivery_confirmed', 'is_undelivered', 'is_problem_return')
JSON_FIELDS = ('meta_data', 'line_items', 'shipping_lines')
TRACK_FIELDS = ('tracking_number', 'tracking')
PREFIXES = ('phase1b.all_prefixes', 'phase1b.sites')
ORDER_FIELDS = ('id', 'number', 'woo_id', 'source', 'status', 'warehouse_id', 'total', 'currency',
                'payment_method', 'date_created', 'date_created_gmt', 'date_modified', 'date_modified_gmt',
                'shipped_at', 'carrier_status', 'carrier_status_at', 'carrier_slug', 'shipping', 'billing',
                'billing_phone', 'shipping_phone',
                *JSON_FIELDS, *TRACK_FIELDS, *FLAGS)
ACCESS = ('users', 'sites', 'partner_users', 'rec_user_parties', 'user_site_exclusions',
          'user_site_permissions', 'user_country_permissions', 'oms_warehouse_user_permissions')
SUB, RECEIPT, JOB = 'phase1b.submissions', 'phase1b.receipts', 'phase1b.woo_backfill_jobs'
HOLD, ALLOC, CUSTOMER = 'phase1b.holds', 'phase1b.allocations', 'phase1b.customer_holds'
LOG, OMS, FUL, LINK = 'shipping_logs', 'oms_shipments', 'oms_fulfillments', 'oms_shipment_fulfillments'
OP = 'external_operations'
PHASE = (SUB, RECEIPT, JOB, HOLD, ALLOC)
FACTS = {
    SUB: ('status', 'remote_status', 'submitting_at', 'created_at', 'updated_at', 'shipped_at', 'message'),
    RECEIPT: ('shipped_at', 'updated_at'), JOB: ('status', 'shipped_at', 'updated_at'),
    HOLD: (), ALLOC: ('warehouse_id',), FUL: ('warehouse_id', 'shipped_at', 'updated_at', 'status'),
    LOG: ('shipped_at', 'updated_at', 'status', 'is_partial', 'is_reship', 'carrier_slug'),
    OMS: ('status', 'shipped_at', 'updated_at', 'carrier_slug'), OP: ('operation_type', 'status', 'updated_at'),
}
BRIDGE = {
    'oms_order_fulfillment_state': {'order_id', 'revision'},
    FUL: {'id', 'order_id', 'status', 'revision', 'row_version', 'delivered_at', 'updated_at'},
    OMS: {'id', 'fulfillment_id', 'tracking_number', 'status', 'shipped_at', 'delivered_at', 'updated_at'},
    'oms_tracking_events': {'shipment_id', 'provider', 'external_event_id', 'event_fingerprint', 'raw_status',
                            'normalized_status', 'event_at', 'location', 'description', 'payload_hash', 'raw_payload'},
    'oms_integration_jobs': {'job_type'},
    'oms_domain_events': {'aggregate_type', 'aggregate_id', 'event_type', 'from_status', 'to_status',
                          'actor_type', 'actor_id', 'actor_name', 'correlation_id', 'reason', 'payload_json'},
}
TABLES = tuple(dict.fromkeys((*ACCESS, 'orders', 'warehouses', *FACTS, LINK, CUSTOMER,
                              *PREFIXES, *BRIDGE)))
SEARCH_LIMIT = 2000
SEARCH_WINDOW = ContextVar('shipping_review_search_window', default=None)


def now_utc():
    return datetime.now(timezone.utc)


def stamp(value):
    try:
        dt = datetime.fromisoformat(str(value).replace('Z', '+00:00'))
        return dt.astimezone(timezone.utc) if dt.tzinfo else dt.replace(tzinfo=timezone.utc)
    except (ValueError, OverflowError):
        return None


def latest(values):
    return max((v for v in values if v is not None), default=None)


def iso(value):
    return value.isoformat() if value else None


def remaining_ms():
    budget = SEARCH_WINDOW.get()
    if budget is not None:
        end, limit = budget
        left = int((end - monotonic()) * 1000)
        if left < 1:  # PG 的 0 表示不限制，剩余不足一毫秒时直接停止。
            abort(400)
        return min(left, limit) if limit is not None else left


@contextmanager
def search_window(conn, enabled):
    """一次关键词请求从鉴权、查重到响应生成共用五秒。保存点也负责恢复原事务设置。"""
    if not enabled:
        yield
        return
    deadline = monotonic() + 5
    sqlite = isinstance(conn, sqlite3.Connection)
    if sqlite:
        # 进度回调只在执行指令时运行，等文件锁时须另行限制本连接。零表示不等待。
        limit = int(conn.execute('PRAGMA busy_timeout').fetchone()[0])
    else:
        # PG 配置视图以毫秒返回该参数。原来已有更短限制时继续遵守。
        limit = int(conn.execute("SELECT setting FROM pg_catalog.pg_settings "
                                 "WHERE name='statement_timeout'").fetchone()[0]) or None
        conn.execute('SAVEPOINT shipping_review_search')
    token = SEARCH_WINDOW.set((deadline, limit))
    try:
        if sqlite:
            # 系统计时粒度可能让 SQLite 内置等待超出指定毫秒数。读取时自行按单调时钟等锁。
            conn.execute('PRAGMA busy_timeout=0')
            conn.set_progress_handler(lambda: int(monotonic() >= deadline), 10000)
        yield
        remaining_ms()
    finally:
        SEARCH_WINDOW.reset(token)
        if sqlite:
            conn.set_progress_handler(None, 0)
            conn.execute(f'PRAGMA busy_timeout={limit}')
        else:
            # 只读请求，无需保留保存点内的变更。取消语句后也能继续使用同一事务。
            conn.execute('ROLLBACK TO SAVEPOINT shipping_review_search')
            conn.execute('RELEASE SAVEPOINT shipping_review_search')


def read_query(conn, sql, args=()):
    left = remaining_ms()
    if left is not None and isinstance(conn, sqlite3.Connection):
        # 只重试尚未读出首行的只读语句。既有零等待仍只尝试一次，短等待不得超过总截止时间。
        stop = min(SEARCH_WINDOW.get()[0], monotonic() + left / 1000)
        while True:
            try:
                return conn.execute(sql, args)
            except sqlite3.OperationalError as error:
                if getattr(error, 'sqlite_errorcode', None) != sqlite3.SQLITE_BUSY:
                    raise
            wait = stop - monotonic()
            if wait <= 0:
                abort(400)
            sleep(min(wait, 0.01))
            if monotonic() >= stop:
                abort(400)
    if left is not None:
        conn.execute("SELECT pg_catalog.set_config('statement_timeout',?,true)", (str(left),))
        remaining_ms()
    return conn.execute(sql, args)


def checked(records):
    if SEARCH_WINDOW.get() is None:
        yield from records
        return
    for record in records:
        remaining_ms()
        yield record


def rows(conn, sql, args=()):
    return [dict(r) for r in checked(read_query(conn, sql, args))]


def marks(seq):
    return ','.join('?' for _ in seq)


def chunks(seq, size=350):
    values = list(seq)
    for i in range(0, len(values), size):
        yield values[i:i + size]


class Schema(dict):
    """区分真实缺表和存在但不可读的列，避免授权降级变成未分仓。"""
    def __init__(self):
        super().__init__()
        self.hidden = defaultdict(set)


def columns(conn, names):
    """只使用目录确认可读的表，避免一次失败的试探查询中止整个 PG 事务。"""
    result = Schema()
    if isinstance(conn, sqlite3.Connection):
        for r in read_query(conn, f"""SELECT m.name AS rel,p.name AS col FROM sqlite_master m
                JOIN pragma_table_info(m.name) p WHERE m.type IN ('table','view')
                AND m.name IN ({marks(names)})""", names):
            result.setdefault(r['rel'], set()).add(r['col'])
    else:
        for r in read_query(conn, f"""SELECT n.nspname AS ns,c.relname AS rel,a.attname AS col,
                has_schema_privilege(n.oid,'USAGE') AND (has_table_privilege(c.oid,'SELECT')
                    OR has_column_privilege(c.oid,a.attnum,'SELECT')) AS readable
                FROM pg_catalog.pg_class c JOIN pg_catalog.pg_namespace n ON n.oid=c.relnamespace
                JOIN pg_catalog.pg_attribute a ON a.attrelid=c.oid
                WHERE n.nspname IN ('public','phase1b') AND c.relkind IN ('r','v','p','m')
                AND c.relname IN ({marks(names)}) AND a.attnum>0 AND NOT a.attisdropped""",
                [name.split('.')[-1] for name in names]):
            key = ('' if r['ns'] == 'public' else 'phase1b.') + r['rel']
            if key in names:
                if r['readable']:
                    result.setdefault(key, set()).add(r['col'])
                else:
                    result.hidden[key].add(r['col'])
        for name in ACCESS:
            if name != 'rec_user_parties' and name in result.hidden and name not in result:
                abort(403)
    return result


def relation(conn, name):
    # SQLite 合成视图允许主库表名中有点号，PG 使用真正的模式。
    return f'"{name}"' if isinstance(conn, sqlite3.Connection) else name


def fields(schema, table, wanted, alias=''):
    return ','.join(alias + k for k in wanted if k in schema.get(table, ()))


def valid_site(value):
    try:
        parts = urlsplit(value)
        return (parts.scheme in ('https', 'http') and parts.hostname and not parts.username
                and not parts.password and not parts.query and not parts.fragment)
    except (ValueError, TypeError):
        return False


@dataclass
class Scope:
    sites: dict
    warehouses: set | None
    can_probe: bool


def access(conn, schema):
    """实时重建用户的站点和仓库范围，缺少必要鉴权证据时拒绝。"""
    uid = int(current_user.id)
    if (uid in (10, 11, 18) or is_frozen_legacy_partner_user(current_user)
            or current_user.role not in ROLES or not (current_user.username or '').strip()):
        abort(403)
    required = {'users': {'id', 'name', 'role', 'username'}, 'sites': {'id', 'url', 'country', 'manager'},
                'partner_users': {'user_id'}, 'user_site_permissions': {'user_id', 'site_id'},
                'user_country_permissions': {'user_id', 'country'}, 'user_site_exclusions': {'user_id', 'site_id'}}
    if any(not cols <= schema.get(name, set()) for name, cols in required.items()):
        abort(403)
    projection = fields(schema, 'users', ('username', 'name', 'role', 'can_ship', 'can_view_shipping'))
    users = rows(conn, f'SELECT {projection} FROM users WHERE id=?', (uid,))
    if len(users) != 1:
        abort(403)
    user = users[0]
    if user['role'] not in ROLES or not (user['username'] or '').strip():
        abort(403)
    admin = user['role'] == 'admin'
    ship = admin or user.get('can_ship') == 1
    if not ship and user.get('can_view_shipping') != 1:
        abort(403)
    for table in ('partner_users', 'rec_user_parties'):
        if table in schema and ('user_id' not in schema[table] or read_query(conn,
                f'SELECT 1 FROM {table} WHERE user_id=? LIMIT 1', (uid,)).fetchone()):
            abort(403)
    sites = rows(conn, 'SELECT id,url,country,manager FROM sites ORDER BY id')
    grants = {r['site_id'] for r in rows(conn, 'SELECT site_id FROM user_site_permissions WHERE user_id=?', (uid,))}
    countries = {r['country'] for r in rows(conn, 'SELECT country FROM user_country_permissions WHERE user_id=?', (uid,))}
    excluded = {r['site_id'] for r in rows(conn, 'SELECT site_id FROM user_site_exclusions WHERE user_id=?', (uid,))}
    name = (user['name'] or '').strip()
    managed = {s['id'] for s in sites if name and s['manager'] == name}
    unrestricted = user['username'] == 'admin' or (admin and not (grants or countries or managed))
    counts = Counter((s['url'] or '').strip() for s in sites)
    allowed = {s['url']: s for s in sites if s['id'] not in excluded and valid_site(s['url'])
               and s['url'].strip() == s['url'] and counts[s['url']] == 1 and
               (unrestricted or s['id'] in managed | grants or s['country'] and s['country'] in countries)}
    if not allowed:
        abort(403)
    wh = None
    table = 'oms_warehouse_user_permissions'
    if not unrestricted and table in schema:
        if not {'warehouse_id', 'user_id', 'can_view'} <= schema[table]:
            abort(403)
        rules = rows(conn, f'SELECT warehouse_id,can_view FROM {table} WHERE user_id=?', (uid,))
        if rules:
            wh = {r['warehouse_id'] for r in rules if r['can_view'] == 1}
            needed = {t: {'order_id'} for t in PHASE}
            needed[FUL] = {'order_id', 'warehouse_id'}
            needed[CUSTOMER] = {'hold_key', 'hold_until', 'released'}
            present = schema.keys() | schema.hidden.keys()
            if CUSTOMER in present:
                needed.update({t: {'site_id', 'prefix'} for t in PREFIXES})
                if not present.intersection(PREFIXES) or not {'woo_id', 'number'} <= schema.get('orders', set()):
                    abort(403)
            if any(not cols <= schema.get(t, set()) for t, cols in needed.items() if t in present):
                abort(403)
            if 'warehouse_id' in schema.hidden.get(ALLOC, ()):
                abort(403)
    return Scope(allowed, wh, ship)


def authorize(conn, names=TABLES):
    if not current_user.is_authenticated:
        abort(403 if session.get('_user_id') else 401)
    try:
        schema = columns(conn, names)
        return schema, access(conn, schema)
    except HTTPException:
        raise
    except Exception as error:
        if SEARCH_WINDOW.get() is not None and query_interrupted(error):
            abort(400)
        abort(403)


def filters(args, scope):
    valid = {'bucket', 'site', 'country', 'manager', 'warehouse_id', 'days', 'page', 'per_page', 'q'}
    if set(args) - valid or any(len(args.getlist(k)) != 1 for k in args):
        abort(400)
    data = dict(args)
    for key, default, low, high in (('days', 14, 1, 90), ('page', 1, 1, 2147483647), ('per_page', 50, 10, 100)):
        raw = data.get(key, str(default))
        if not re.fullmatch('[0-9]{1,10}', raw) or not low <= int(raw) <= high:
            abort(400)
        data[key] = int(raw)
    for key in ('q', 'manager', 'site'):
        if key in data and (not data[key].strip() or len(data[key]) > (512 if key == 'site' else 120)
                            or re.search(r'[\x00-\x1f\x7f]', data[key])):
            abort(400)
    if 'country' in data and not re.fullmatch('[A-Z]{2}', data['country']):
        abort(400)
    if 'warehouse_id' in data and data['warehouse_id'] != 'unassigned':
        if not re.fullmatch('[1-9][0-9]{0,17}', data['warehouse_id']):
            abort(400)
        data['warehouse_id'] = int(data['warehouse_id'])
    if data.setdefault('bucket', 'all') not in ('all', *PRIORITY):
        abort(400)
    if 'site' in data:
        if not valid_site(data['site']):
            abort(400)
        if data['site'] not in scope.sites:
            abort(403)
    if 'q' in data:
        data['q'] = data['q'].strip().removeprefix('#').strip().casefold()
        if not data['q']:
            abort(400)
    return data


def unpack(value, kind=list):
    if isinstance(value, kind):
        return value
    try:
        result = json.loads(value or '')
        return result if isinstance(result, kind) else kind()
    except (ValueError, TypeError, RecursionError):
        return kind()


def objects(value):
    return [r for r in unpack(value) if isinstance(r, dict)]


def woo_numbers(order):
    """保留未清洗的原值，防止通用提取器去掉换行后误把畸形号码送到外部。"""
    meta = objects(order.get('meta_data'))
    items = objects(order.get('line_items'))
    lines = objects(order.get('shipping_lines'))
    for line in items + lines:
        line['meta_data'] = objects(line.get('meta_data'))
    raw = []
    for entry in meta + [m for line in items + lines for m in line['meta_data']]:
        key, value = entry.get('key'), entry.get('value')
        if key in ('tracking_number', '_tracking_number'):
            raw.append((value, None))
        if key in ('_wc_shipment_tracking_items', '_vi_wot_order_item_tracking_data'):
            entry['value'] = objects(value)
            for item in entry['value']:
                raw.append((item.get('tracking_number'), item.get('tracking_provider') or item.get('carrier_slug')))
    extracted = extract_tracking_candidates(meta, items, lines, [])
    return ([(v, provider) for v, provider in raw if str(v or '').strip()]
            + [(r['tracking_number'], r['provider']) for r in extracted])


def parcels(order, facts, country):
    by_source = defaultdict(set)
    numbers, unsafe, reships = {}, set(), set()

    def add(table, raw, carrier=None, reship=False):
        text = str(raw or '').strip()
        if not text:
            return
        key = text.casefold()
        numbers.setdefault(key, text)
        by_source[table].add(key)
        if reship:
            reships.add(key)
        if (country != 'PL' or not isinstance(raw, str) or not INPOST.fullmatch(raw)
                or carrier and carrier_tracking.classify_carrier(str(carrier), text, country) != 'inpost'):
            unsafe.add(key)

    for value, carrier in woo_numbers(order):
        add('woo', value, carrier)
    for table, records in [('orders', [order]), *facts.items()]:
        for row in records:
            for key in TRACK_FIELDS:
                add(table, row.get(key), row.get('carrier_slug'), table == LOG and row.get('is_reship') == 1)
    # 补发票有独立出库依据。其余号码仍须能由一组包裹证据完整解释，不能把第三张陌生票一并豁免。
    originals = numbers.keys() - reships
    mismatch = len(originals) > 1 and not any(originals <= group for group in by_source.values())
    valid = [numbers[k] for k in sorted(numbers.keys() - unsafe)]
    return numbers, valid, mismatch


def shipping_method(order, country):
    if country != 'PL':
        return '快递上门', False
    lines = objects(order.get('shipping_lines'))
    method = ' '.join(str(r.get(k) or '') for r in lines for k in ('method_title', 'method_id')).casefold()
    if re.search(r'(?:^|[^a-z])dpd(?:[^a-z]|$)|packeta|orlen', method):
        return '其他承运商配送', False
    options = [m.get('value') for m in objects(order.get('meta_data'))
               if str(m.get('key')).casefold() in LOCKER_KEYS]
    options += [v for k, v in unpack(order.get('shipping'), dict).items() if k.casefold() in LOCKER_KEYS]
    options += [m.get('value') for line in lines for m in objects(line.get('meta_data'))
                if re.search('paczkomat|locker|machine|point', str(m.get('key')), re.I)]
    if not (any(options) or re.search(r'paczkomat|locker|parcel_machine|自提柜', method)):
        return '快递上门', False
    codes = set(filter(None, (extract_inpost_locker_code(v) for v in options)))
    if len(codes) == 1 and next(iter(codes)) in lockers()[0]:
        return f'InPost 自提柜 [{next(iter(codes))}]', False
    return 'InPost 自提柜（柜号待核）', True


def sources(conn, schema):
    """同一套关联关系用于时间窗、搜索、明细、全库查重和回写前复核。"""
    for name in FACTS:
        if 'order_id' in schema.get(name, ()):
            if name == OP and not {'operation_type', 'status'} <= schema[name]:
                continue
            yield name, relation(conn, name) + ' e', 'e.order_id'
    if not ({'id', 'order_id'} <= schema.get(FUL, set()) and OMS in schema):
        return
    if 'fulfillment_id' in schema[OMS]:
        yield OMS, 'oms_shipments e JOIN oms_fulfillments f ON f.id=e.fulfillment_id', 'f.order_id'
    if 'id' in schema[OMS] and {'shipment_id', 'fulfillment_id'} <= schema.get(LINK, set()):
        yield OMS, ('oms_shipments e JOIN oms_shipment_fulfillments x ON x.shipment_id=e.id '
                    'JOIN oms_fulfillments f ON f.id=x.fulfillment_id'), 'f.order_id'


def load_facts(conn, schema, ids):
    facts = defaultdict(lambda: defaultdict(list))
    for name, source, oid in sources(conn, schema):
        projection = fields(schema, name, (*FACTS[name], *TRACK_FIELDS), 'e.')
        extra = " AND e.operation_type='ship_order'" if name == OP else ''
        sql = f"SELECT {oid} AS oid{',' + projection if projection else ''} FROM {source}"
        for row in rows(conn, f'{sql} WHERE {oid} IN ({marks(ids)}){extra}', ids):
            facts[str(row.pop('oid'))][name].append(row)
    return facts


def active_holds(conn, schema, now):
    prefixes = defaultdict(set)
    keys = set()
    today = now.astimezone(timezone(timedelta(hours=8))).date().isoformat()
    if {'hold_key', 'hold_until', 'released'} <= schema.get(CUSTOMER, set()):
        table = relation(conn, CUSTOMER)
        for r in rows(conn, f'SELECT hold_key,hold_until,released FROM {table}'):
            if (r['released'] == 0 and str(r['hold_until'] or '')[:10] >= today
                    and stamp(str(r['hold_until'])[:10])):
                keys.add(str(r['hold_key']).strip().casefold())
        for name in PREFIXES:
            if {'site_id', 'prefix'} <= schema.get(name, set()):
                for r in rows(conn, f'SELECT site_id,prefix FROM {relation(conn, name)}'):
                    if r['prefix']:
                        prefixes[r['site_id']].add(r['prefix'].strip().casefold())
    return prefixes, keys


# PostgreSQL 默认只修剪 ASCII 空格。与 Python str.strip() 使用同一组 Unicode 空白。
TRIM_CHARS = ''.join(chr(n) for n in range(0x3001) if chr(n).isspace())


def normalized_sql(conn, field):
    if isinstance(conn, sqlite3.Connection):
        return f'review_key({field})'
    return f"LOWER(BTRIM(CAST({field} AS TEXT), '{TRIM_CHARS}'))"


def json_text(conn, field):
    """预筛先还原 JSON 转义（含斜杠和 Unicode）。坏 JSON 不做强制转换，最终仍由 woo_numbers 核实。"""
    if isinstance(conn, sqlite3.Connection):
        return f'review_json({field})'
    raw = f'CAST({field} AS TEXT)'
    return (f"CASE WHEN STRPOS({raw},CHR(92))>0 AND pg_input_is_valid({raw},'jsonb') "
            f"THEN CAST(CAST({raw} AS jsonb) AS TEXT) ELSE {raw} END")


def case_candidates(conn, text, predicate):
    # C 排序规则的 LOWER 与 Python casefold 并不等价。非 ASCII 值保留到最终比对。
    if isinstance(conn, sqlite3.Connection):
        return predicate
    return f'({predicate} OR OCTET_LENGTH({text})<>LENGTH({text}))'


def json_check(conn, text, predicate, *, numeric=False):
    # 某些插件将跟踪数组二次编码。内层还有转义时保留候选，不能只按原始字符串排除。
    escaped = (f"INSTR({text},CHAR(92))" if isinstance(conn, sqlite3.Connection)
               else f"STRPOS({text},CHR(92))")
    # 纯 ASCII 数字没有大小写折叠差异，无关的多字节地名不应放宽预筛。
    match = predicate if numeric else case_candidates(conn, text, predicate)
    return f"((LOWER({text}) LIKE ? AND {match}) OR {escaped}>0)"


def window_condition(conn, schema, since, q):
    terms, params = [], []

    def checks(name, prefix):
        clauses = []
        for key in schema[name]:
            field = f'CAST({prefix}{key} AS TEXT)'
            if q:
                if key in TRACK_FIELDS or name == 'orders' and key in ('id', 'number'):
                    norm = normalized_sql(conn, field)
                    clauses.append(case_candidates(conn, norm, f"{norm} LIKE ? ESCAPE '!'"))
                    params.append(pattern + '%')
                elif name == 'orders' and key in JSON_FIELDS:
                    text = json_text(conn, field)
                    clauses.append(json_check(conn, text, f"LOWER({text}) LIKE ? ESCAPE '!'",
                                              numeric=q.isascii() and q.isdigit()))
                    params.extend(('%tracking%', '%' + pattern + '%'))
            elif key in ('created_at', 'submitting_at', 'updated_at', 'shipped_at', 'date_created',
                         'date_created_gmt', 'date_modified', 'date_modified_gmt', 'carrier_status_at'):
                clauses.append(f'{field}>=?')
                params.append((since - timedelta(days=2)).date().isoformat())
        return ' OR '.join(clauses)

    if q:
        pattern = q.replace('!', '!!').replace('%', '!%').replace('_', '!_')
    if check := checks('orders', 'o.'):
        terms.append(check)
    for name, source, oid in sources(conn, schema):
        if check := checks(name, 'e.'):
            extra = " AND e.operation_type='ship_order'" if name == OP else ''
            terms.append(f'o.id IN (SELECT {oid} FROM {source} WHERE ({check}){extra})')
    return '(' + (' OR '.join(terms) or '1=0') + ')', params


@dataclass
class Evidence:
    order: dict
    site: dict
    facts: dict
    warehouses: set
    customer_hold: bool
    numbers: dict
    eligible: list
    mismatch: bool
    country: str

    @property
    def oid(self):
        return str(self.order['id'])


def order_batches(conn, sql, args, search):
    """分页收窄数据库预筛命中。每次最多搬运一批，不让无效元数据占满真实匹配名额。"""
    size = 350
    if not search:
        cursor = read_query(conn, sql, args)
        while batch := cursor.fetchmany(size):
            yield batch
        return
    last = None
    while True:
        condition = ' AND o.id>?' if last is not None else ''
        params = [*args, last] if last is not None else args
        batch = read_query(conn, f'{sql}{condition} ORDER BY o.id LIMIT {size}', params).fetchall()
        if not batch:
            return
        yield batch
        if len(batch) < size:
            return
        last = batch[-1]['id']


def visible(conn, schema, scope, now, query, ids=None):
    """排除无权的任一关联仓后，才允许订单参与筛选、统计或探测。"""
    if not {'id', 'source', 'status'} <= schema.get('orders', set()):
        abort(403)
    if scope.warehouses is not None and 'warehouse_id' not in schema['orders']:
        abort(403)
    urls = [url for url, s in scope.sites.items() if all(
        key not in query or query[key] == val for key, val in
        [('site', url), ('country', s['country']), ('manager', s['manager'])])]
    if not urls or ids is not None and not ids:
        return
    args = list(urls)
    tests = [f'o.source IN ({marks(urls)})']
    q = query.get('q')
    since = now - timedelta(days=query['days']) if not q and 'days' in query else None
    if ids is not None:
        tests.append(f'o.id IN ({marks(ids)})')
        args.extend(ids)
    elif q or since:
        condition, params = window_condition(conn, schema, since, q)
        tests.append(condition)
        args.extend(params)
    if q and scope.warehouses is not None:
        # 可直接证明无权的订单不占用搜索上限，后续仍完整复核所有来源和客户暂缓。
        permitted = sorted(scope.warehouses)
        allowed = f' OR o.warehouse_id IN ({marks(permitted)})' if permitted else ''
        tests.append(f'(o.warehouse_id IS NULL{allowed})')
        args.extend(permitted)
        if FUL in schema:
            denied = f' AND f.warehouse_id NOT IN ({marks(permitted)})' if permitted else ''
            tests.append('NOT EXISTS (SELECT 1 FROM oms_fulfillments f WHERE f.order_id=o.id '
                         f'AND f.warehouse_id IS NOT NULL{denied})')
            args.extend(permitted)
        if 11 not in scope.warehouses:
            for name in PHASE:
                if name in schema:
                    tests.append(f'NOT EXISTS (SELECT 1 FROM {relation(conn, name)} p WHERE p.order_id=o.id)')
    projection = fields(schema, 'orders', ORDER_FIELDS, 'o.')
    # 仅投影确实可读的电话别名，列名来自目录并按标识符引用。
    for col in sorted(schema['orders'].difference(ORDER_FIELDS)):
        if PHONE_KEY.search(col):
            projection += ',o."' + col.replace('"', '""') + '"'
    restricted = any(k in {'billing', 'shipping', *JSON_FIELDS} or PHONE_KEY.search(k)
                     for k in schema.hidden.get('orders', ()))
    sql = f"SELECT {projection} FROM orders o WHERE " + ' AND '.join(tests)
    prefixes, holds = active_holds(conn, schema, now)
    matched = 0
    for batch in order_batches(conn, sql, args, q):
        facts = load_facts(conn, schema, [o['id'] for o in batch])
        for raw in checked(batch):
            order = dict(raw)
            order['_contact_restricted'] = restricted
            site = scope.sites[order['source']]
            data = facts[str(order['id'])]
            customer_hold = any(prefix + str(order.get(k)).casefold() in holds
                                for prefix in prefixes[site['id']] for k in ('woo_id', 'number') if order.get(k))
            warehouses = {r.get('warehouse_id') for r in [order, *data[FUL], *data[ALLOC]]
                          if r.get('warehouse_id') is not None}
            if customer_hold or any(data[name] for name in PHASE):
                warehouses.add(11)
            if scope.warehouses is not None and not warehouses <= scope.warehouses:
                continue
            if since:
                dates = ('date_created', 'date_created_gmt', 'shipped_at')
                if order['status'] in ('shipped', 'on-hold', 'partial-shipped') or any(
                        sub.get('status') == 'outbound' for sub in data[SUB]):
                    dates += ('date_modified', 'date_modified_gmt')
                recent = latest([stamp(order.get(k)) for k in dates]
                                + [stamp(r.get(k)) for group in data.values() for r in group
                                   for k in ('shipped_at', 'submitting_at', 'created_at', 'updated_at')])
                if not recent or recent < since:
                    continue
            country = site['country']
            destination = (unpack(order.get('shipping'), dict).get('country')
                           or unpack(order.get('billing'), dict).get('country') or country)
            # 原生 JSON 列的行元数据可能由物流提取器整理成列表，展示比对须保留原始键值。
            order['_display_line_meta'] = [line.get('meta_data') for name in ('shipping_lines', 'line_items')
                                           if isinstance(order.get(name), list) for line in objects(order[name])]
            numbers, eligible, mismatch = parcels(order, data, country)
            if str(destination).upper() != 'PL':
                eligible = []
            if q and not any(str(x or '').strip().casefold().startswith(q)
                             for x in (order['id'], order.get('number'), *numbers)):
                continue
            # 只有真实命中且所有仓库均可见（包括按前缀匹配的客户暂缓）才占一个名额。
            matched += 1
            if q and matched > SEARCH_LIMIT:
                abort(400, '匹配过多，请输入更完整的编号')
            yield Evidence(order, site, data, warehouses, customer_hold, numbers, eligible, mismatch, country)


def duplicates(conn, schema, scope, now, candidates):
    """先只查候选号的归属，再单独复核其他单的可见性。绝不把对方详情放入响应。"""
    owners = defaultdict(set)
    known = {e.oid for e in candidates}
    for e in candidates:
        for key in e.numbers:
            owners[key].add(e.oid)
    if not owners:
        return {}
    sqlite = isinstance(conn, sqlite3.Connection)
    for name, source, oid in [('orders', 'orders e', 'e.id'), *sources(conn, schema)]:
        for key in TRACK_FIELDS:
            if key not in schema[name]:
                continue
            expr = normalized_sql(conn, f'e.{key}')
            for group in chunks(owners, 800):
                match = case_candidates(conn, expr, f'{expr} IN ({marks(group)})')
                sql = f'SELECT {oid} AS oid,e.{key} AS way FROM {source} WHERE {match}'
                for r in checked(read_query(conn, sql, group)):
                    way = str(r['way']).strip().casefold()
                    if r['oid'] is not None and way in owners:
                        owners[way].add(str(r['oid']))
    # Woo 插件也会只写 JSON。先在数据库按候选号收窄，再由同一提取器核实，避免备注误报。
    keys = [k for k in JSON_FIELDS if k in schema['orders']]
    if keys:
        text = " || ' ' || ".join(f"COALESCE({json_text(conn, k)},'')" for k in keys)
        if sqlite:
            pattern = re.compile('|'.join(map(re.escape, owners)), re.I)
            conn.create_function('review_match', 1, lambda s: int(bool(pattern.search(s.casefold()))))
        for group in ([None] if sqlite else chunks(owners, 200)):
            test = f'review_match({text})' if sqlite else f'({text}) ~* ?'
            params = () if sqlite else ('|'.join(map(re.escape, group)),)
            sql = f"SELECT id,{','.join(keys)} FROM orders WHERE {json_check(conn, text, test)}"
            for r in checked(read_query(conn, sql, ('%tracking%', *params))):
                if str(r['id']) not in known:
                    for value, _ in woo_numbers(dict(r)):
                        key = str(value or '').strip().casefold()
                        if key in owners:
                            owners[key].add(str(r['id']))
    shared = {key: ids for key, ids in owners.items() if len(ids) > 1}
    other = {oid for ids in shared.values() for oid in ids} - known
    for group in chunks(other):
        known.update(e.oid for e in visible(conn, schema, scope, now, {}, group))
    return {key: ('与系统内另一张可见订单存在运单号重复' if ids <= known else RESTRICTED)
            for key, ids in shared.items()}


def classify(e, conflicts, now, warehouse_names):
    """按订单保留所有原因，排序、卡片和分页只使用最高优先级的主桶。"""
    o, data = e.order, e.facts
    reasons, waits = {}, defaultdict(list)
    status = o.get('status')
    closed = any(o.get(k) == 1 for k in FLAGS)
    void = status in ('cancelled', 'refunded', 'failed', 'trash')
    subs, logs, jobs = data[SUB], data[LOG], data[JOB]
    carrier = o.get('carrier_status') or 'unknown'
    observed = stamp(o.get('carrier_status_at'))
    created = stamp(o.get('date_created_gmt')) or stamp(o.get('date_created'))
    modified = stamp(o.get('date_modified_gmt')) or stamp(o.get('date_modified'))
    pushed_at = latest(stamp(s.get('submitting_at')) or stamp(s.get('created_at')) for s in subs)
    shipped_at = (latest(stamp(r.get('shipped_at')) for r in data[RECEIPT] + logs)
                  or modified or created)
    outbound = any(r.get('status') == 'outbound' for r in subs)
    pushed = any(r.get('status') in ('submitting', 'submitted', 'unknown_outcome', 'outbound')
                 or str(r.get('remote_status')) == '5' for r in subs)
    sent = bool(data[RECEIPT] or outbound or jobs or o.get('shipped_at')
                or status in ('on-hold', 'shipped', 'partial-shipped')
                or any(r.get('status') in ('shipped', 'delivered', 'pending_sync', 'returned', 'in_transit')
                       for r in logs + data[OMS])
                or any(str(r.get('tracking_number') or '').strip() for r in logs if not r.get('status'))
                or any(str(o.get(k) or '').strip() for k in TRACK_FIELDS) or woo_numbers(o))
    shipped = sent and bool(e.numbers)
    method, missing_locker = shipping_method(o, e.country)

    def old(dt, hours):
        return dt is not None and now - dt > timedelta(hours=hours)

    def add(bucket, code, title, evidence, action, start=None):
        waits[bucket].append(max(0, (now - (start or created or now)).total_seconds()))
        reasons.setdefault(code, dict(bucket=bucket, code=code, title=title, evidence=evidence, action=action))

    if any(k in conflicts for k in e.numbers):
        restricted = RESTRICTED in [conflicts.get(k) for k in e.numbers]
        message = RESTRICTED if restricted else '与系统内另一张可见订单存在运单号重复'
        add(CONFLICT, 'duplicate_tracking', '跨单运单重复', message, '请联系管理员核查', shipped_at)
    if e.mismatch or any(re.search('单号.*冲突|运单.*不一致|tracking.*conflict',
                                   str(r.get('message') or ''), re.I) for r in subs):
        add(CONFLICT, 'tracking_conflict', '同单运单冲突', '包裹记录与运单证据不一致',
            '对照实物面单、推仓记录与出库回执，核实后处理', pushed_at)
    for op in data[OP]:
        updated = stamp(op.get('updated_at'))
        if op['status'] == 'reconciliation_required':
            add(CONFLICT, 'reconciliation_required', '发货操作待核对', '发货操作要求人工对账',
                '在发货页核实远端结果，避免重复发货', updated)
        elif not closed and op['status'] in ('pending', 'external_success') and old(updated, 1 / 6):
            add(CONFLICT, 'ship_operation_stale', '发货操作超时', '发货操作超过 10 分钟未完成',
                '对照发货日志核实同步进度', updated)
    if not closed:
        if void and (pushed or shipped):
            add(CONFLICT, 'void_after_dispatch', '作废订单已有推仓或发货证据', '订单已作废，仓库或物流仍需确认',
                '联系仓库拦截，核查退回情况', pushed_at or shipped_at)
        if (not void or pushed or shipped) and (
                carrier == 'returned' or any(r.get('status') == 'returned' for r in data[OMS])):
            add(CONFLICT, 'returned', '退件待核销', '承运商或履约包裹已退回',
                '在发货页核销拒收退件，并联动捷克 02 对账核对退件费和拆包费', observed or shipped_at)
    if not closed and (not void or pushed or shipped):
        for sub in subs:
            started = stamp(sub.get('submitting_at')) or stamp(sub.get('created_at'))
            if sub.get('status') == 'unknown_outcome':
                add(STUCK, 'unknown_outcome', '推仓结果未知', '尚未获得确定的建单结果',
                    '禁止盲目重推，先核查跨速达后台', started)
            if ((sub.get('status') in ('submitted', 'submitting') or str(sub.get('remote_status')) == '5')
                    and not data[RECEIPT] and old(started, 48)):
                add(STUCK, 'no_receipt', '推仓超过 48 小时未出库', '未找到捷克 02 出库回执',
                    '核对跨速达后台的出库进度', started)
        for job in jobs:
            start = stamp(job.get('shipped_at')) or stamp(job.get('updated_at'))
            if job.get('status') == 'backfill_failed':
                add(STUCK, 'backfill_failed', '回填失败', '出库后店铺回填失败', '核对店铺已有运单，再处理回填', start)
            if job.get('status') in ('pending', 'running') and old(start, 2):
                add(STUCK, 'backfill_overdue', '回填超时', '出库超过 2 小时仍未回填', '核对店铺同步进度', start)
        for log in logs:
            start = stamp(log.get('shipped_at'))
            if log.get('status') == 'pending_sync' and old(start, 2):
                add(STUCK, 'pending_sync', '发货日志待同步', '发货超过 2 小时仍未同步', '核实店铺运单，再处理同步', start)
        full = outbound or data[RECEIPT] or jobs or (sent and status != 'partial-shipped' and not any(
            r.get('is_partial') for r in logs))
        if status in ('processing', 'offline', 'partial-shipped') and not full:
            for sub in subs:
                queued_at = stamp(sub.get('created_at'))
                if sub.get('status') == 'blocked':
                    add(UNPUSHED, 'blocked', '推仓阻塞', '捷克 02 建单校验未通过',
                        '在发货页检查地址、库存和配送方式，修正后再推仓', queued_at)
                if sub.get('status') == 'queued' and old(queued_at, 2):
                    add(UNPUSHED, 'queued', '排队超过 2 小时', '推仓任务仍在队列中', '核查推仓队列，避免重复提交', queued_at)
            if data[HOLD]:
                add(UNPUSHED, 'hold', '仓库暂停发货', '存在仓库暂停记录', '确认暂停原因，核实后再发货')
            if e.customer_hold:
                add(UNPUSHED, 'customer_hold', '客户要求暂缓', '客户暂缓记录仍在有效期内', '按约定日期安排发货')
            if missing_locker:
                add(UNPUSHED, 'missing_locker', '自提柜编号缺失或无效', '未识别到唯一有效的 InPost 柜号',
                    '向客户核实柜号并在发货页改选')
            if not pushed and not shipped and old(created, 24):
                add(UNPUSHED, 'unpushed', '下单超过 24 小时未推仓', '无有效推仓或发货运单', '核查库存和发货安排')
        if e.numbers or status in ('on-hold', 'shipped', 'partial-shipped') or outbound:
            limit = {'PL': 120, 'AU': 288}.get(e.country, 192)
            if carrier == 'attention':
                add(TRANSIT, 'attention', '物流需关注', '承运商提醒异常或待取件', '核查物流并提醒客户取件', observed or shipped_at)
            if carrier == 'delivered' and old(observed or shipped_at, 48):
                add(TRANSIT, 'delivered_unconfirmed', '妥投后未确认', '已妥投超过 48 小时仍未确认',
                    '在发货页核实签收并确认', observed or shipped_at)
            if carrier in ('unknown', 'in_transit') and old(shipped_at, limit):
                add(TRANSIT, 'overdue', '在途超期', f'距出库已超过 {limit} 小时', '查询物流，核实最新投递进度', shipped_at)
    if not reasons:
        return None
    primary = next(k for k in PRIORITY if k in waits)
    waiting = max(waits[primary])

    def states(records, choices):
        return sorted({r['status'] for r in records if r.get('status') in choices})

    contacts = display_contacts(o) if any(not INPOST.fullmatch(n) for n in e.numbers.values()) else None
    return dict(order_id=e.oid, number=str(o.get('number') or ''), site=urlsplit(o['source']).hostname,
                country=e.country, manager=e.site.get('manager') or '',
                warehouses=[warehouse_names.get(k, f'仓库 {k}') for k in sorted(e.warehouses)],
                shipping_method=method, payment='COD' if o.get('payment_method') == 'cod' else '在线支付',
                total=str(o.get('total')) if o.get('total') is not None else '',
                currency=o.get('currency') or '', push_status=states(subs, {
                    'queued', 'submitting', 'submitted', 'blocked', 'outbound', 'unknown_outcome'}),
                backfill_status=states(jobs + logs, {'backfill_failed', 'pending', 'running', 'synced',
                                                     'already_synced', 'skipped_terminal_status', 'pending_sync'}),
                tracking_numbers=[safe_number(e.numbers[k], o, contacts) for k in sorted(e.numbers)],
                carrier_status=carrier if carrier in OUTCOMES else 'unknown',
                date_created=iso(created), shipped_at=iso(shipped_at) if sent else None, pushed_at=iso(pushed_at),
                wait_hours=round(waiting / 3600, 2), primary_bucket=primary,
                reasons=sorted(reasons.values(), key=lambda r: PRIORITY.index(r['bucket'])),
                probe_eligible=bool(e.eligible and shipped and not closed),
                _wait=waiting, _evidence=e, _observed=observed)


# 只用于展示，同单判定、检索和探测始终使用原始票号集合。
PHONE_KEY = re.compile(r'phone|tel|mobile|kom[oó]rk|fax|whatsapp', re.I)
ADDRESS_KEY = re.compile(
    r'(?:^|_)(address(?:_line)?|addr|street|street_address|street_name|house_number|house_no|street_number|'
    r'street_and_number|street_no|flat_no|apartment_number|house|building|nr_domu|nr_lokalu|'
    r'building_number|building_no|apartment|unit|ulica|adres|numer_domu)(?:_?([12]))?$')
CONTACT_MASK = '（联系方式已隐藏）'


def contact_values(value):
    """Woo 字段可能是单值、列表或嵌套对象，只取该键下的非空值。"""
    if isinstance(value, dict):
        value = value.values()
    elif not isinstance(value, (list, tuple)):
        if value is not None and str(value).strip():
            yield normalize('NFKC', str(value)).strip()
        return
    for item in value:
        yield from contact_values(item)


def contact_sources(order):
    # 按来源保留重复键，不能让后面为空的记录覆盖前面的备用号码。
    yield ((k, v) for k, v in order.items() if PHONE_KEY.search(k))
    for field in ('billing', 'shipping'):
        records = [unpack(order.get(field), dict)]
        while records:
            record = records.pop()
            yield record.items()
            records.extend(v for v in record.values() if isinstance(v, dict))
    lines = [line.get('meta_data') for name in ('shipping_lines', 'line_items')
             if '_display_line_meta' not in order or not isinstance(order.get(name), list)
             for line in objects(order.get(name))]
    for data in (order.get('meta_data'), *order.get('_display_line_meta', ()), *lines):
        entries = unpack(data, dict)
        if entries and 'key' not in entries:
            yield entries.items()
        else:
            rows = [entries] if entries else objects(data)
            yield ((m.get('key'), m.get('value')) for m in rows)


def phone_digits(value):
    return ''.join(str(int(d)) for d in re.findall(r'\d', value)).lstrip('0')


def local_numbers(digits):
    # 去掉一至三位国际区号及可选国内前导零，至少保留七位才视为可比的本地号码。
    for size in (1, 2, 3):
        local = digits[size:].lstrip('0')
        if len(local) >= 7:
            yield local


def phone_numbers(text):
    # 既保留整栏，也保留分机前的主号、并列号码和分组号码。斜线可同时表示分组和分号。
    yield phone_digits(text)
    for part in re.findall(r'\d[\d\s()./‐‑–—-]*', text):
        digits = phone_digits(part)
        yield digits
        # 国家码后的 (0) 或单独分组的 0 在国际写法中可省略。
        yield phone_digits(re.sub(r'(?<=\d)\s*(?:\(\s*0\s*\)|\s0\s+)', '', part))
        runs = re.findall(r'\d+', part)
        for i, run in enumerate(runs):
            yield phone_digits(run)
            # 两个本地号码可能只用空格分隔。按完整分组拼接，不从单个号码任取短尾。
            if 14 <= len(digits) and i + 1 < len(runs):
                joined = run
                for j in range(i + 1, len(runs)):
                    joined += runs[j]
                    if len(joined) > 18:
                        break
                    if len(joined) >= 7:
                        yield phone_digits(joined)


def compact_address(value):
    return ''.join(c for c in value if c.isalnum())


def display_contacts(order):
    phones, addresses, pairs = set(), set(), []
    for source in contact_sources(order):
        first, second = set(), set()
        for key, value in source:
            key = str(key or '').strip()
            if key.casefold() in LOCKER_KEYS:
                continue
            if PHONE_KEY.search(key):
                for text in contact_values(value):
                    phones.update(n for n in phone_numbers(text) if len(n) >= 7)
                continue
            key = re.sub(r'([a-z])([A-Z])', r'\1_\2', key).casefold()
            key = re.sub(r'[\s.-]+', '_', key)
            match = ADDRESS_KEY.search(key)
            if not match or re.search(r'(?:^|_)(?:e_?mail|ip|url|locker|paczkomat)_', key):
                continue
            values = {text.casefold() for text in contact_values(value)}
            addresses.update(values)
            if match[2] == '2' or match[1].endswith(('_no', '_number')) or match[1] in (
                    'apartment', 'unit', 'house', 'building', 'nr_domu', 'nr_lokalu', 'numer_domu'):
                second.update(values)
            else:
                first.update(values)
        if first and second:
            # 可重复字段不做笛卡尔积，只在展示一张票时判断前后段是否分别命中。
            pairs.append(({compact_address(a) for a in first}, {compact_address(b) for b in second}))
    return phones, addresses, {compact_address(a) for a in addresses}, pairs


def contact_matches(digits, phones):
    # 两侧不能都只比短尾。一个号码去区号得到的核心须能对应另一侧的完整号码。
    if digits in phones or any(local in phones for local in local_numbers(digits)):
        return True
    for phone in phones:
        if digits in local_numbers(phone):
            return True
        # 两边都有区号时，只在相同区号之后比较可选国内前缀。
        for size in (1, 2, 3):
            local = digits[size:].lstrip('0')
            if len(local) >= 7 and digits[:size] == phone[:size] and local == phone[size:].lstrip('0'):
                return True
    return False


def street_with_number(text):
    """失去地址投影时，仅按明确的街道词、门牌和室号结构降级。"""
    if not any(c.isdigit() for c in text) or re.search(r'\d{6}', text):
        return False
    return bool(re.search(
        r'^(?:ul[.\s_-]|ulica|aleja|al[.\s]|street|avenue|road|rue|via|strasse|straße)'
        r'|(?:^|[\s.,_/-])(?:street|road|avenue|lane|drive|boulevard|strasse|rue|via)[\s.,_/-]*\d'
        r'|[^\W\d_]{2,48}(?:street|road|avenue|lane|drive|boulevard|strasse|owa|ska|skiego|kiego|weg)'
        r'(?=[\s.,_/-]*\d|$)|^[^\W\d_]{4,}[\s.,_-]*\d{1,4}[a-z]?/\d{1,4}[a-z]?$'
        r'|^\d{1,4}[\s.,_-]*[a-z]{3,}(?:rd|st|ln|ave|dr)$', text, re.I))


def safe_number(value, order, contacts=None):
    """脱敏只用于响应。保留合法 InPost 原票，包括前导零。"""
    if INPOST.fullmatch(value):
        return value
    phones, addresses, compact, pairs = contacts if contacts is not None else display_contacts(order)
    text = normalize('NFKC', value).strip().casefold()
    restricted = order.get('_contact_restricted') or not order.get('billing') or not order.get('shipping')
    key = compact_address(text)
    if text in addresses or (restricted and street_with_number(text)):
        return CONTACT_MASK
    if len(key) >= 5 and any(c.isalpha() for c in key):
        if key in compact or any(key.startswith(a) and key[len(a):] in second
                                 for first, second in pairs for a in first if a):
            return CONTACT_MASK
    digits = phone_digits(text)
    if len(digits) >= 7:
        if any(contact_matches(n, phones) for n in set(phone_numbers(text)) if len(n) >= 7):
            return CONTACT_MASK
        if (restricted or not phones) and len(digits) <= 15 and re.fullmatch(
                r'(?:(?:tel|phone|mobile)[.-]?)?[+0-9()./\s-]+', text):
            return CONTACT_MASK
    return value if re.fullmatch(r'[A-Za-z0-9_./+-]{1,160}', value) else '（运单格式异常）'


def review(conn, schema, scope, query, ids=None):
    now = now_utc()
    if isinstance(conn, sqlite3.Connection):
        conn.create_function('review_key', 1, lambda s: str(s or '').strip().casefold())
        def decoded(value):
            if not isinstance(value, str):
                return ''
            if '\\' in value:
                value = json.dumps(unpack(value), ensure_ascii=False).encode('utf-8', 'replace').decode()
            return value.casefold()

        conn.create_function('review_json', 1, decoded)
    candidates = list(visible(conn, schema, scope, now, query, ids))
    if ids is not None and set(ids) != {e.oid for e in candidates}:
        abort(403)
    wh_ids = {wh for e in candidates for wh in e.warehouses}
    names = {}
    if {'id', 'name'} <= schema.get('warehouses', set()):
        for group in chunks(wh_ids):
            names.update({r['id']: r['name'] for r in rows(
                conn, f'SELECT id,name FROM warehouses WHERE id IN ({marks(group)})', group) if r['name']})
    options = dict(sites=[{'url': url, 'domain': urlsplit(url).hostname} for url in scope.sites],
                   countries=sorted({s['country'] for s in scope.sites.values() if s['country']}),
                   managers=sorted({s['manager'] for s in scope.sites.values() if s['manager']}),
                   warehouses=[{'id': k, 'name': names.get(k, f'仓库 {k}')} for k in sorted(wh_ids)])
    if 'warehouse_id' in query:
        wh = query['warehouse_id']
        candidates = [e for e in candidates if (not e.warehouses if wh == 'unassigned' else wh in e.warehouses)]
    shared = duplicates(conn, schema, scope, now, candidates)
    result = [r for e in checked(candidates) if (r := classify(e, shared, now, names))]
    remaining_ms()
    counts = Counter(r['primary_bucket'] for r in result)
    summary = {k: counts[k] for k in LABELS}
    if query.get('bucket', 'all') != 'all':
        result = [r for r in result if r['primary_bucket'] == query['bucket']]
    result.sort(key=lambda r: (PRIORITY.index(r['primary_bucket']), -r['_wait'], r['order_id']))
    remaining_ms()
    return result, summary, options


def public_order(row):
    return {key: value for key, value in row.items() if not key.startswith('_')}


def csv_cell(value):
    remaining_ms()
    text = str(value if value is not None else '')
    if (text.startswith(('\t', '\r', '\n')) or text.lstrip().startswith(('=', '+', '-', '@', '|', '%'))
            or INPOST.fullmatch(text.strip())):
        return "'" + text
    return text


def export_csv(result):
    stream = StringIO(newline='')
    writer = csv.writer(stream)
    writer.writerow(['订单号', '内部订单ID', '站点', '国家', '负责人', '仓库', '配送方式', '支付方式', '金额',
                     '币种', '推仓状态', '回填状态', '运单号', '物流状态', '下单时间', '出库时间', '推仓时间',
                     '等待小时', '主分类', '全部原因和处理建议'])
    for r in checked(result):
        tracks = ' / '.join(csv_cell(n) for n in r['tracking_numbers'])
        actions = ' | '.join(f"{v['title']}（{v['code']}） {v['evidence']}。{v['action']}" for v in r['reasons'])
        writer.writerow(map(csv_cell, [
            r['number'], r['order_id'], r['site'], r['country'], r['manager'], ' / '.join(r['warehouses']) or '未分仓',
            r['shipping_method'], r['payment'], r['total'], r['currency'], ' / '.join(r['push_status']),
            ' / '.join(r['backfill_status']), tracks, r['carrier_status'], r['date_created'], r['shipped_at'],
            r['pushed_at'], r['wait_hours'], LABELS[r['primary_bucket']], actions]))
    return Response('\ufeff' + stream.getvalue(), content_type='text/csv; charset=utf-8',
                    headers={'Content-Disposition': 'attachment; filename=shipping-review.csv'})


def parse_probe(scope):
    if not scope.can_probe:
        abort(403)
    if request.args or request.mimetype != 'application/json' or (request.content_length or 0) > 65536:
        abort(400)

    def unique(pairs):
        data = dict(pairs)
        if len(data) != len(pairs):
            abort(400)
        return data

    try:
        data = json.loads(request.get_data(), object_pairs_hook=unique)
    except (ValueError, RecursionError):
        abort(400)
    if not isinstance(data, dict) or set(data) - {'order_ids', 'csrf_token', 'bucket', 'site'}:
        abort(400)
    expected = session.get(CSRF)
    token = request.headers.get('X-CSRF-Token', data.get('csrf_token'))
    if (not isinstance(expected, str) or not expected or not isinstance(token, str)
            or not token.isascii() or not secrets.compare_digest(expected, token)):
        abort(403)
    ids = data.get('order_ids', [])
    if not isinstance(ids, list) or any(not isinstance(i, str) or not i.strip() or len(i) > 200
                                        or re.search(r'[\x00-\x1f\x7f]', i) for i in ids):
        abort(400)
    ids = list(dict.fromkeys(i.strip() for i in ids))
    if len(ids) > 20 or data.get('bucket', 'all') not in ('all', *PRIORITY):
        abort(400)
    if 'site' in data:
        if not isinstance(data['site'], str) or not valid_site(data['site']):
            abort(400)
        if data['site'] not in scope.sites:
            abort(403)
    return ids, {k: data[k] for k in ('site', 'bucket') if k in data}


def select_probes(conn, schema, scope):
    ids, query = parse_probe(scope)
    if ids:
        # 显式批次始终先核验整批，不能借筛选条件把无权单静默丢掉。
        result, _, _ = review(conn, schema, scope, {}, ids)
        mapping = {r['order_id']: r for r in result if (
            query.get('bucket', 'all') in ('all', r['primary_bucket'])
            and query.get('site', r['_evidence'].order['source']) == r['_evidence'].order['source'])}
        return [(oid, mapping.get(oid)) for oid in ids]
    result, _, _ = review(conn, schema, scope, query)
    selected = [r for r in result if r['probe_eligible']]
    selected.sort(key=lambda r: (r['_observed'] is not None, r['_observed'], r['order_id']))
    return [(r['order_id'], r) for r in selected[:20]]


def fetch_outcomes(selected):
    results = []
    for oid, row in selected:
        entry = dict(order_id=oid, persisted=False, parcel_results=[])
        results.append(entry)
        if row is None or not row['probe_eligible']:
            entry['skip_reason'] = 'not_eligible'
            if row and not row['_evidence'].eligible:
                entry['skip_reason'] = 'multi_parcel' if len(row['_evidence'].numbers) > 1 else 'skipped_non_inpost24'
            continue
        e = row['_evidence']
        for number in e.eligible:
            try:
                info = carrier_tracking.inpost_status(number, timeout=8)
                outcome = info.get('outcome') if info.get('ok') is True else None
                if outcome not in OUTCOMES:
                    outcome = None
            except Exception:
                outcome = None
            entry['parcel_results'].append(dict(tracking_number=number, ok=bool(outcome), outcome=outcome))
        if len(e.numbers) != 1:
            entry['skip_reason'] = 'multi_parcel'
        elif not entry['parcel_results'][0]['ok']:
            entry['skip_reason'] = 'probe_failed'
    return results


class BridgeConnection:
    """桥接仅写本地履约、包裹和事件，禁止将人工核对升级为自动完单。"""
    def __init__(self, conn, schema):
        self.conn, self.schema = conn, schema
        self.ignored_job_key = None

    def execute(self, sql, params=()):
        if sql.startswith('SELECT 1 FROM sqlite_master WHERE type='):
            return self.conn.execute('SELECT 1 WHERE ?=1', (int(params[0] in self.schema),))
        statement = ' '.join(sql.lower().split())
        # add_tracking_event 会排队重算，后台重算又可能触发 Woo 完单。仅在本连接上
        # 拦下这对入队与取号操作，返回空任务编号，保留其他流程已有的队列和原桥接行为。
        if statement.startswith('insert into oms_integration_jobs ') and params[0] == 'RECOMPUTE_ORDER_STATUS':
            self.ignored_job_key = params[3]
            return self.conn.execute('SELECT NULL AS id WHERE 1=0')
        if (statement == 'select id from oms_integration_jobs where idempotency_key=?'
                and self.ignored_job_key and params == (self.ignored_job_key,)):
            self.ignored_job_key = None
            return self.conn.execute('SELECT NULL AS id')
        if not statement.startswith(('select ', 'update oms_shipments set ', 'update oms_fulfillments set ',
                                     'insert into oms_tracking_events ', 'insert into oms_domain_events ')):
            raise RuntimeError('桥接操作超出包裹核对范围')
        cursor = self.conn.execute(sql, params)
        if statement.startswith(('insert into oms_domain_events ', 'update oms_shipments set ',
                                 'update oms_fulfillments set ')) and cursor.rowcount != 1:
            raise RuntimeError('未完整更新包裹或履约事件')
        return cursor


def ticket_projection(schema):
    """网络前后票源、关联或列权限变化时，不混用两次快照推断单包。"""
    return {name: schema.get(name) for name in ('orders', *FACTS, LINK)}


def parcel_owners(conn, schema, selected):
    """仅给唯一可归属的单票建立快照。主履约和每一条关联都必须能解析到本单。"""
    single = {}
    for row in selected:
        if not row or not row['probe_eligible'] or len(row['_evidence'].numbers) != 1:
            continue
        if any(reason['code'] == 'duplicate_tracking' for reason in row['reasons']):
            continue
        single[row['_evidence'].eligible[0]] = row['order_id']
    if not single:
        return {}

    # 可选来源确实不存在时允许按现有证据写缓存。存在但无权读票号或归属时不能推断单包。
    required = {OMS: {'id', 'fulfillment_id', 'tracking_number'},
                LINK: {'shipment_id', 'fulfillment_id'}, FUL: {'id', 'order_id'}}
    for name in ('orders', *FACTS, LINK):
        readable = schema.get(name, set())
        if (name in (LOG, RECEIPT, SUB, JOB) and (name in schema or name in schema.hidden)
                and not ('order_id' in readable and readable.intersection(TRACK_FIELDS))):
            return {}
        if name in FACTS and name != OMS and readable.intersection(TRACK_FIELDS) and 'order_id' not in readable:
            return {}
        needed = required.get(name, set()) | {'order_id', 'carrier_slug', *TRACK_FIELDS}
        if name == 'orders':
            needed.update(JSON_FIELDS)
        if needed.intersection(schema.hidden.get(name, ())):
            return {}
    if OMS not in schema:
        return {oid: () for oid in single.values()}
    if any(not cols <= schema.get(name, set()) for name, cols in required.items()
           if name != LINK or name in schema):
        return {}
    extra, joins = '', ''
    if LINK in schema:
        extra = ',x.shipment_id AS linked,x.fulfillment_id AS companion,b.order_id AS companion_order'
        joins = (' LEFT JOIN oms_shipment_fulfillments x ON x.shipment_id=s.id'
                 ' LEFT JOIN oms_fulfillments b ON b.id=x.fulfillment_id')
    direct = ',s.order_id AS direct_order' if 'order_id' in schema[OMS] else ''
    number = normalized_sql(conn, 's.tracking_number')
    sql = f"""SELECT {number} AS way,s.id AS shipment,s.fulfillment_id AS main,a.order_id AS owner
                    {extra}{direct}
                FROM oms_shipments s LEFT JOIN oms_fulfillments a ON a.id=s.fulfillment_id{joins}
                WHERE {number} IN ({marks(single)}) ORDER BY s.id"""
    owners = {oid: set() for oid in single.values()}
    for record in rows(conn, sql, list(single)):
        oid = single[record['way']]
        if (record['shipment'] is None or record['owner'] != oid or record.get('direct_order', oid) != oid
                or record.get('linked') is not None and record.get('companion_order') != oid):
            owners.pop(oid, None)
        elif oid in owners:
            owners[oid].add((record['shipment'], record['main'], record.get('companion')))
    return owners


def bridge_parcels(conn, schema, oid, outcome, number, observed, owners):
    """已有同票包裹时，只有全部同步或已处于目标状态，才可留下可补链的终态缓存。"""
    if not owners or outcome not in ('delivered', 'returned'):
        return
    # 原桥接会读取完整包裹和履约行，不能用部分列权尝试 SELECT *。
    if (any(not cols <= schema.get(table, set()) for table, cols in BRIDGE.items())
            or schema.hidden.get(OMS) or schema.hidden.get(FUL)):
        raise RuntimeError('桥接依据不足')
    shipments = sorted({shipment for shipment, _, _ in owners})
    statement = f'SELECT id,status FROM oms_shipments WHERE id IN ({marks(shipments)}) ORDER BY id'
    lock = '' if isinstance(conn, sqlite3.Connection) else ' FOR UPDATE'
    before = rows(conn, statement + lock, shipments)
    pending = {r['id'] for r in before if r['status'] != outcome}
    if len(before) != len(shipments):
        raise RuntimeError('包裹已变更')
    if not pending:
        return
    changed = carrier_outcome_bridge.bridge_outcome(BridgeConnection(conn, schema), oid, outcome, number, observed)
    after = rows(conn, statement, shipments)
    if (changed != len(pending) or len(after) != len(shipments)
            or any(r['status'] != outcome for r in after)):
        raise RuntimeError('包裹未同步')
    for shipment in pending:
        recorded = conn.execute("""SELECT 1 FROM oms_tracking_events
                WHERE shipment_id=? AND normalized_status=? AND event_fingerprint=?""",
                (shipment, outcome, f'carrier-outcome:{shipment}:{outcome}:{observed}')).fetchone()
        if not recorded:
            raise RuntimeError('跟踪事件未写入')


def persist(conn, schema, entry, e, owners):
    if not {'carrier_status', 'carrier_status_at', *FLAGS} <= schema['orders']:
        entry['skip_reason'] = 'cache_unavailable'
        return
    parcel = entry['parcel_results'][0]
    outcome, number = parcel['outcome'], parcel['tracking_number']
    observed = now_utc().strftime('%Y-%m-%d %H:%M:%S')
    # 原补链会消费终态缓存。将缓存及全部本地副作用纳入同一个逐单保存点，故障不影响同批其他订单。
    conn.execute('SAVEPOINT review_bridge')
    try:
        updated = conn.execute('UPDATE orders SET carrier_status=?,carrier_status_at=? WHERE id=?',
                               (outcome, observed, e.oid))
        if updated.rowcount != 1:
            raise RuntimeError('未更新物流缓存')
        bridge_parcels(conn, schema, e.oid, outcome, number, observed, owners)
    except Exception:
        conn.execute('ROLLBACK TO SAVEPOINT review_bridge')
        entry['skip_reason'] = 'bridge_unavailable'
    else:
        entry['persisted'] = True
    finally:
        conn.execute('RELEASE SAVEPOINT review_bridge')


def finish_probes(conn, selected, results, initial_owners, initial_projection):
    # 网络阶段不保持数据库事务。回写时重新鉴权，按固定顺序锁单并复检整批可见性和全部票号。
    if not selected:
        return
    ids = sorted(oid for oid, _ in selected)
    if isinstance(conn, sqlite3.Connection):
        conn.execute('BEGIN IMMEDIATE')
    else:
        conn.execute(f'SELECT id FROM orders WHERE id IN ({marks(ids)}) ORDER BY id FOR UPDATE', ids).fetchall()
    schema, scope = authorize(conn)
    if not scope.can_probe:
        abort(403)
    current, _, _ = review(conn, schema, scope, {}, ids)
    by_id = {r['order_id']: r for r in current}
    owners = parcel_owners(conn, schema, current)
    for (oid, original), entry in zip(selected, results):
        if not original or not entry['parcel_results']:
            continue
        live = by_id.get(oid)
        if (not live or not live['probe_eligible'] or live['_evidence'].numbers != original['_evidence'].numbers
                or live['_evidence'].eligible != original['_evidence'].eligible
                or live['_evidence'].warehouses != original['_evidence'].warehouses
                or any(live['_evidence'].order.get(k) != original['_evidence'].order.get(k)
                       for k in ('source', 'status', 'carrier_status', 'carrier_status_at', *FLAGS))):
            entry.update(skip_reason='changed', parcel_results=[])
        elif 'skip_reason' not in entry:
            # 缓存还会被后续补链消费。绝不能先写终态再跳过本次桥接。
            if (initial_projection != ticket_projection(schema)
                    or oid not in owners or owners[oid] != initial_owners.get(oid)):
                entry['skip_reason'] = 'ownership_unverified'
                continue
            persist(conn, schema, entry, live['_evidence'], owners[oid])
    conn.commit()


def query_interrupted(error):
    return getattr(error, 'sqlstate', '') == '57014' or (
        isinstance(error, sqlite3.OperationalError) and str(error) == 'interrupted')


def create_blueprint(connect):
    bp = Blueprint('shipping_review', __name__)

    @bp.app_context_processor
    def navigation():
        allowed = False
        if current_user.is_authenticated:
            try:
                with closing(connect()) as conn:
                    authorize(conn, TABLES)
                    allowed = True
            except Exception:
                pass
        return dict(shipping_review_allowed=allowed)

    @bp.before_request
    def protect():
        if not current_user.is_authenticated:
            if session.get('_user_id'):
                abort(403)
            if request.path == '/shipping/review':
                return redirect(url_for('login'))
            abort(401)

    @bp.after_request
    def no_store(response):
        response.headers['Cache-Control'] = 'no-store'
        return response

    @bp.errorhandler(Exception)
    def safe_error(error):
        code = error.code if isinstance(error, HTTPException) else 500
        if query_interrupted(error):
            code = 400
        messages = {400: '参数无效或匹配过多，请缩小查询范围', 401: '请先登录', 403: '无权执行此操作'}
        return jsonify(error=messages.get(code, '异常核对暂不可用')), code

    @bp.get('/shipping/review')
    def page():
        with closing(connect()) as conn:
            _, scope = authorize(conn)
            query = filters(request.args, scope)
        csrf = session.setdefault(CSRF, secrets.token_urlsafe(32)) if scope.can_probe else None
        return render_template('shipping_review.html', csrf=csrf, labels=LABELS, query=query)

    @bp.get(API)
    @bp.get(API + '/export.csv')
    def report():
        with closing(connect()) as conn, search_window(conn, 'q' in request.args):
            schema, scope = authorize(conn)
            query = filters(request.args, scope)
            result, summary, options = review(conn, schema, scope, query)
            if request.path.endswith('.csv'):
                return export_csv(result)
            page, size = query['page'], query['per_page']
            start = (page - 1) * size
            return jsonify(summary=summary, total_exceptions=sum(summary.values()), total=len(result),
                           page=page, per_page=size, filters=options, can_probe_inpost=scope.can_probe,
                           orders=[public_order(r) for r in checked(result[start:start + size])])

    @bp.post(API + '/probe-inpost')
    def probe():
        with closing(connect()) as conn:
            schema, scope = authorize(conn)
            selected = select_probes(conn, schema, scope)
            initial_owners = parcel_owners(conn, schema, (row for _, row in selected))
        results = fetch_outcomes(selected)
        if any(r['parcel_results'] for r in results):
            with closing(connect()) as conn:
                finish_probes(conn, selected, results, initial_owners, ticket_projection(schema))
        return jsonify(results=results, persisted=sum(r['persisted'] for r in results),
                       probed=sum(len(r['parcel_results']) for r in results))

    return bp
