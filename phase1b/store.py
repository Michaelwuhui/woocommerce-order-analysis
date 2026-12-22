"""直连应用数据库，按当前账号重新求交集，避免跨请求复用历史只读会话。"""

from collections import Counter, defaultdict
from datetime import timedelta
import json
import re

import psycopg
from psycopg.rows import dict_row

import db_backend
from legacy_partner_scope import FROZEN_LEGACY_PARTNER_USER_IDS
from .rules import Blocked, created, parse, phone


class Denied(Exception):
    """缺少权限和不存在的对象使用同一个响应。"""


def connect():
    if not db_backend.is_postgres_backend():
        raise Denied()
    config = db_backend._postgres_kwargs()
    config.update(row_factory=dict_row, application_name='woo-cz02-1b')
    return psycopg.connect(**config)


def scope(db, uid):
    if not uid or int(uid) in FROZEN_LEGACY_PARTNER_USER_IDS:
        raise Denied()
    rows = db.execute(
        """
        SELECT cfg.* FROM phase1b.sites cfg JOIN public.sites s ON s.id=cfg.site_id
        JOIN public.users u ON u.id=%s
        WHERE (u.role='admin' OR (u.role='user' AND u.can_ship))
          AND (u.username='admin' OR NOT EXISTS(
                     SELECT FROM public.oms_warehouse_user_permissions WHERE user_id=u.id)
               OR EXISTS(SELECT FROM public.oms_warehouse_user_permissions
                         WHERE user_id=u.id AND warehouse_id=11 AND can_ship AND can_view))
          AND (u.username='admin' OR (
               NOT EXISTS(SELECT FROM public.user_site_exclusions WHERE user_id=u.id AND site_id=s.id)
               AND ((btrim(u.name)<>'' AND s.manager=btrim(u.name))
                 OR EXISTS(SELECT FROM public.user_country_permissions WHERE user_id=u.id AND country=s.country)
                 OR EXISTS(SELECT FROM public.user_site_permissions WHERE user_id=u.id AND site_id=s.id)
                 OR (u.role='admin' AND NOT EXISTS(SELECT FROM public.sites WHERE manager=btrim(u.name) AND btrim(u.name)<>'')
                     AND NOT EXISTS(SELECT FROM public.user_country_permissions WHERE user_id=u.id)
                     AND NOT EXISTS(SELECT FROM public.user_site_permissions WHERE user_id=u.id)))))
        """,
        (uid,),
    ).fetchall()
    return {r['site_id']: r for r in rows}


def lock_orders(db, ids):
    for oid in sorted(ids):
        db.execute('SELECT pg_advisory_xact_lock(1936222576,hashtext(%s))', (oid,))
    db.execute('SELECT id FROM public.orders WHERE id=ANY(%s) ORDER BY id FOR UPDATE', (ids,))


def fetch_orders(db, ids, sites):
    rows = db.execute(
        """
        SELECT o.id,o.woo_id,o.number,o.source,o.status,o.currency,o.total,o.payment_method,
               o.date_created,o.date_created_gmt,o.date_modified,o.date_modified_gmt,o.customer_note,
               o.line_items,o.refunds,o.meta_data,o.shipping_lines,o.billing,o.shipping,
               coalesce(o.warehouse_id,plan.warehouse_id) AS warehouse_id,
               s.country,cfg.*,sub.status AS submission,
               (EXISTS(SELECT FROM public.shipping_logs WHERE order_id=o.id)
                OR EXISTS(SELECT FROM phase1b.holds WHERE order_id=o.id)
                OR EXISTS(SELECT FROM phase1b.receipts WHERE order_id=o.id)
                OR EXISTS(SELECT FROM public.oms_order_fulfillment_state WHERE order_id=o.id
                          AND (has_shortage OR manual_review<>0 OR aggregate_status IN ('cancelled','shipped','delivered')))
                OR EXISTS(SELECT FROM public.oms_fulfillments WHERE order_id=o.id
                          AND (warehouse_id<>11 OR (status NOT IN ('cancelled','superseded')
                          AND (status NOT IN ('planned','ready_to_pick','ready_to_submit') OR
                               coalesce(external_pick_code,'')<>'' OR submitted_at IS NOT NULL OR accepted_at IS NOT NULL))))
                OR EXISTS(SELECT FROM public.oms_fulfillments f
                          LEFT JOIN public.oms_fulfillment_financials fin ON fin.fulfillment_id=f.id
                          WHERE f.order_id=o.id AND (fin.reconciliation_status<>'unbilled' OR fin.statement_month IS NOT NULL
                           OR EXISTS(SELECT FROM public.oms_shipments WHERE fulfillment_id=f.id)
                           OR EXISTS(SELECT FROM public.oms_shipment_fulfillments WHERE fulfillment_id=f.id)))
                OR EXISTS(SELECT FROM public.external_operations WHERE order_id=o.id AND operation_type='ship_order'
                          AND status IN ('pending','external_success','reconciliation_required'))
                OR EXISTS(SELECT FROM public.rec_orders WHERE order_id=o.id)
                OR EXISTS(SELECT FROM public.rec_entries WHERE order_id=o.id)
                OR EXISTS(SELECT FROM public.rec_sources WHERE order_id=o.id)
                OR EXISTS(SELECT FROM public.reconciliation_statement_orders WHERE order_id=o.id)
                OR o.is_problem_return OR o.is_undelivered OR o.delivery_confirmed) AS held
        FROM public.orders o JOIN public.sites s ON s.url=o.source
        JOIN phase1b.sites cfg ON cfg.site_id=s.id
        LEFT JOIN phase1b.allocations plan ON plan.order_id=o.id
        LEFT JOIN phase1b.submissions sub ON sub.order_id=o.id
        WHERE o.id=ANY(%s) AND s.id=ANY(%s)
        """,
        (ids, list(sites)),
    ).fetchall()
    if len(rows) != len(ids):
        raise Denied()
    by_id = {row['id']: row for row in rows}
    # 主键与展示号若能指向两个不同的订单，一期不会出库，必须提前拦截。
    numbers = list({str(o[k]) for o in rows for k in ('woo_id', 'number')})
    owners = defaultdict(set)
    for r in db.execute(
        """SELECT source,id,woo_id,number FROM public.orders
                           WHERE source=ANY(%s) AND (woo_id::text=ANY(%s) OR number=ANY(%s))""",
        (list({o['source'] for o in rows}), numbers, numbers),
    ):
        for key in ('woo_id', 'number'):
            if r[key] is not None:
                owners[r['source'], str(r[key])].add(r['id'])
    for row in rows:
        row['ambiguous'] = len(owners[row['source'], str(row['woo_id'])]) > 1
        row['display_shared'] = len(owners[row['source'], str(row['number'])]) > 1
    return [by_id[key] for key in ids]


def buyer_keys(row):
    bill = parse(row['billing'], dict)
    ship = parse(row['shipping'] or {}, dict)
    email = str(bill.get('email') or '').strip().casefold()
    keys = {email} if email else set()
    for raw in (bill.get('phone'), ship.get('phone')):
        try:
            keys.add(phone(raw))
        except Blocked:
            pass
    return keys


def duplicates(db, rows, sites):
    # 限定在本人可见来源内，结果只输出黄牌，不返回其他订单或买家信息。
    dates = {}
    for row in rows:
        try:
            dates[row['id']] = created(row)
        except Blocked:
            pass
    if not dates:
        return set()
    start = (min(dates.values()) - timedelta(days=4)).date().isoformat()
    end = (max(dates.values()) + timedelta(days=5)).date().isoformat()
    index = defaultdict(list)
    for other in db.execute(
        """SELECT id,billing,shipping,date_created,date_created_gmt FROM public.orders
                               WHERE source=ANY(%s) AND date_created>=%s AND date_created<%s
                               AND status NOT IN ('cancelled','refunded','trash','failed','checkout-draft')""",
        ([s['url'] for s in sites.values()], start, end),
    ):
        try:
            stamp = created(other)
            for key in buyer_keys(other):
                index[key].append((other['id'], stamp))
        except Blocked:
            continue
    result = set()
    for row in rows:
        try:
            if row['id'] in dates and any(
                oid != row['id'] and abs(stamp - dates[row['id']]) <= timedelta(hours=72)
                for key in buyer_keys(row)
                for oid, stamp in index[key]
            ):
                result.add(row['id'])
        except Blocked:
            continue
    return result


def available(db, exclude=None):
    # 已建单仅在库存下次同步前占用。结果未知的单持续保留，直到查清。
    rows = db.execute(
        """SELECT sku_barcode,available_quantity,synced_at FROM public.oms_external_stock
                         WHERE warehouse_id=11"""
    ).fetchall()
    stock = Counter({r['sku_barcode']: r['available_quantity'] for r in rows})
    synced = {r['sku_barcode']: r['synced_at'] for r in rows}
    for sub in db.execute(
        """SELECT demand,status,to_char(updated_at AT TIME ZONE 'UTC','YYYY-MM-DD HH24:MI:SS') AS stamp
                             FROM phase1b.submissions WHERE status IN ('queued','submitting','unknown_outcome','submitted')
                             AND order_id IS DISTINCT FROM %s AND origin='web'""",
        (exclude,),
    ):
        for sku, qty in sub['demand'].items():
            if sub['status'] != 'submitted' or sub['stamp'] >= (synced.get(sku) or ''):
                stock[sku] -= qty
    return stock


def audit(db, uid, oid, action, **details):
    db.execute(
        'INSERT INTO phase1b.audit(operator_id,order_id,action,details) VALUES(%s,%s,%s,%s)',
        (uid, oid, action, json.dumps(details, ensure_ascii=False)),
    )


def list_states(user, ids=None):
    if (
        not db_backend.is_postgres_backend()
        or not user.is_authenticated
        or int(user.id) in FROZEN_LEGACY_PARTNER_USER_IDS
    ):
        return {} if ids is not None else False
    with connect() as db:
        if not db.execute("SELECT to_regnamespace('phase1b') AS installed").fetchone()['installed']:
            return {} if ids is not None else False
        sites = scope(db, user.id)
        if ids is None:
            if any(s['web_push_enabled'] for s in sites.values()):
                return 'push'
            # 推仓关闭后仍须展示已交接的在途单，并允许处理独立开启的回填异常。
            if (
                sites
                and db.execute(
                    """SELECT 1 FROM phase1b.submissions WHERE site_id=ANY(%s)
                    UNION ALL SELECT 1 FROM phase1b.woo_backfill_jobs WHERE site_id=ANY(%s) LIMIT 1""",
                    (list(sites), list(sites)),
                ).fetchone()
            ):
                return 'monitor'
            return False
        if not ids or not sites:
            return {}
        rows = db.execute(
            """
          SELECT o.id, c.web_push_enabled, c.auto_woo_backfill_enabled, c.ready,
            coalesce(o.warehouse_id,plan.warehouse_id) AS warehouse_id,
            j.status AS job, sub.status, coalesce(j.tracking_number,sub.tracking_number) AS tracking,
            coalesce(j.message,sub.message) AS message
          FROM public.orders o JOIN phase1b.sites c ON c.url=o.source
          LEFT JOIN phase1b.allocations plan ON plan.order_id=o.id
          LEFT JOIN phase1b.submissions sub ON sub.order_id=o.id AND sub.site_id=c.site_id
          LEFT JOIN phase1b.woo_backfill_jobs j ON j.order_id=o.id AND j.site_id=c.site_id
          WHERE o.id=ANY(%s) AND c.site_id=ANY(%s)
            AND (sub.order_id IS NOT NULL OR j.order_id IS NOT NULL
                 OR (c.web_push_enabled AND coalesce(o.warehouse_id,plan.warehouse_id)=11 AND o.status='processing'))
          """,
            (ids, list(sites)),
        )
        return {row['id']: row for row in rows}


_PREFIX_RE = re.compile(r'^(?:[a-z][a-z0-9]{1,35}|[0-9]+[a-z][a-z0-9]{0,31})$')


def list_site_configs(user):
    if (
        not db_backend.is_postgres_backend()
        or not getattr(user, 'is_authenticated', False)
        or not user.is_admin()
        or int(user.id) in FROZEN_LEGACY_PARTNER_USER_IDS
    ):
        return {}
    with connect() as db:
        if not db.execute("SELECT to_regclass('phase1b.all_prefixes') AS ok").fetchone()['ok']:
            return {}
        rows = db.execute('SELECT * FROM phase1b.all_prefixes ORDER BY site_id').fetchall()
        return {int(r['site_id']): dict(r) for r in rows}


def _as_bool(val):
    return val in (True, 'true', 'True', 1, '1', 'on', 'yes')


def precheck_site_config(user, site_id, country, url, ck, cs, data):
    if not isinstance(data, dict) or not any(
        k in data for k in ('cz02_prefix', 'cz02_web_push', 'cz02_auto_backfill', 'cz02_auto_push')
    ):
        return None
    if not db_backend.is_postgres_backend():
        return None
    if (
        not getattr(user, 'is_authenticated', False)
        or not user.is_admin()
        or int(user.id) in FROZEN_LEGACY_PARTNER_USER_IDS
    ):
        raise Denied()
    prefix = str(data.get('cz02_prefix') or '').strip().lower()
    auto_push = _as_bool(data.get('cz02_auto_push')) if 'cz02_auto_push' in data else None
    web_push = _as_bool(data.get('cz02_web_push')) or bool(auto_push)
    auto_backfill = _as_bool(data.get('cz02_auto_backfill'))

    with connect() as db:
        if not db.execute("SELECT to_regclass('phase1b.all_prefixes') AS ok").fetchone()['ok']:
            return None
        all_rows = db.execute('SELECT * FROM phase1b.all_prefixes').fetchall()
        existing = next((r for r in all_rows if site_id and int(r['site_id']) == int(site_id)), None)
        if not existing and not prefix and not web_push and not auto_backfill and not auto_push:
            return None
        if str(country or '').strip().upper() != 'PL':
            if existing:
                if web_push or auto_backfill or auto_push:
                    raise Blocked('仅波兰 (PL) 站点可开启捷克 02 仓推单与回填')
                return existing['prefix'], False, False, False
            raise Blocked('仅波兰 (PL) 站点支持绑定捷克 02 仓')
        clean_url = str(url or '').strip().rstrip('/')
        if not re.fullmatch(r'https://[^/\s]+', clean_url):
            raise Blocked('启用捷克 02 仓的站点 URL 必须以 https:// 开头且不含子路径')
        if (web_push or auto_backfill or auto_push) and (not str(ck or '').strip() or not str(cs or '').strip()):
            raise Blocked('开启捷克 02 仓前请填写完整的 Consumer Key 与 Consumer Secret')
        if existing:
            if prefix and prefix != existing['prefix']:
                raise Blocked(
                    f"该站已绑定跨速达单号前缀 {existing['prefix']}，为防止历史及在途仓单断链禁止修改前缀；如需停用请关闭开关"
                )
            resolved_auto = existing.get('auto_push_enabled', False) if auto_push is None else bool(auto_push)
            return existing['prefix'], (web_push or resolved_auto), auto_backfill, resolved_auto
        if not _PREFIX_RE.fullmatch(prefix):
            raise Blocked('请填写 2~36 位小写字母或数字作为跨速达单号前缀（不能为纯数字）')
        for other in all_rows:
            op = other['prefix']
            if (
                op == prefix
                or re.fullmatch(rf'{re.escape(op)}[0-9]+', prefix)
                or re.fullmatch(rf'{re.escape(prefix)}[0-9]+', op)
            ):
                raise Blocked(
                    f"单号前缀 {prefix} 与现有站点 {other['domain']}（前缀 {op}）冲突或存在数字后缀歧义，请改用纯字母结尾前缀（如 {prefix}pl）"
                )
        return prefix, web_push, auto_backfill, bool(auto_push)


def apply_site_config(uid, site_id, prefix, web_push, auto_backfill, auto_push=None):
    if not uid or int(uid) in FROZEN_LEGACY_PARTNER_USER_IDS:
        raise Denied()
    with connect() as db:
        try:
            row = db.execute(
                'SELECT phase1b.configure_site(%s, %s, %s, %s, %s, %s) AS res',
                (
                    int(uid),
                    int(site_id),
                    str(prefix or '').strip().lower(),
                    bool(web_push),
                    bool(auto_backfill),
                    None if auto_push is None else bool(auto_push),
                ),
            ).fetchone()
            db.commit()
            return row['res']
        except psycopg.errors.RaiseException as exc:
            db.rollback()
            msg = getattr(exc.diag, 'message_primary', None) or str(exc)
            raise Blocked(msg) from None
