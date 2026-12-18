"""PostgreSQL reader for the opt-in, internal shipping exception page."""

from datetime import date, datetime, timedelta
import json
import re
from urllib.parse import urlencode, urlsplit

from customer_privacy_scope import get_user_customer_info_sources
from legacy_partner_scope import is_frozen_legacy_partner_user
from shipping_review import BEIJING, GROUPS, REASONS, SERVICES, moment, parse, review_order

MAX_ORDERS = 2000
PAGE_SIZE = 30


class BadFilter(ValueError):
    pass


def pilot(user, config):
    """Only a fully specified pilot is eligible. No automatic site/warehouse defaults."""
    if (
        not config
        or not user.is_authenticated
        or is_frozen_legacy_partner_user(user)
        or is_frozen_legacy_partner_user()
    ):
        return {}
    cfg = parse(config, dict) or {}
    users = cfg.get('users')
    sites = cfg.get('sites')
    if (
        not isinstance(users, list)
        or any(type(u) is not int or u <= 0 for u in users)
        or int(user.id) not in users
        or not isinstance(sites, dict)
    ):
        return {}
    result = {}
    for key, site in sites.items():
        if not re.fullmatch('[1-9][0-9]{0,15}', str(key)) or not isinstance(site, dict):
            return {}
        url, methods, stores = site.get('url'), site.get('methods'), site.get('warehouses')
        if (
            not isinstance(url, str)
            or not re.fullmatch(r'https?://[a-zA-Z0-9.-]+/?', url)
            or not isinstance(methods, dict)
            or not isinstance(stores, dict)
            or not stores
        ):
            return {}
        if any(
            not re.fullmatch(r'[a-zA-Z0-9_.-]+:\d+', str(method))
            or not isinstance(svc, str)
            or svc not in SERVICES
            for method, svc in methods.items()
        ):
            return {}
        for wid, capabilities in stores.items():
            if (
                not isinstance(wid, str)
                or not re.fullmatch('[1-9][0-9]{0,15}', wid)
                or not isinstance(capabilities, dict)
                or any(name not in SERVICES or type(cod) is not bool for name, cod in capabilities.items())
            ):
                return {}
        cz = site.get('cz02')
        if cz is not None and (
            not isinstance(cz, dict)
            or type(cz.get('warehouse')) is not int
            or str(cz['warehouse']) not in stores
            or not isinstance(cz.get('account'), str)
            or not cz['account'].strip()
        ):
            return {}
        result[int(key)] = site
    return result


def scope(conn, user, rules):
    """Intersect pilot, live user, customer scope and explicit OMS warehouse grants."""
    if not rules or is_frozen_legacy_partner_user(user) or is_frozen_legacy_partner_user():
        return {}, {}
    profile = conn.execute(
        """
        SELECT u.username, u.role, u.name, u.can_manage_inventory, u.can_view_shipping, u.can_ship
        FROM users u WHERE u.id=?
        AND NOT EXISTS (SELECT 1 FROM partner_users p WHERE p.user_id=u.id)
    """,
        (user.id,),
    ).fetchone()
    if not profile or any(profile[k] != getattr(user, k) for k in ('username', 'name', 'role')):
        return {}, {}
    if profile['role'] != 'admin' and not (profile['can_ship'] or profile['can_view_shipping']):
        return {}, {}
    full = profile['username'] == 'admin' or bool(profile['can_manage_inventory'])
    sources = get_user_customer_info_sources(user, conn=conn)
    # Explicit exclusions still take precedence in this pilot, even for global staff.
    sites = conn.execute(
        """
        SELECT s.id, s.url FROM sites s WHERE NOT EXISTS
        (SELECT 1 FROM user_site_exclusions x WHERE x.site_id=s.id AND x.user_id=?)
    """,
        (user.id,),
    ).fetchall()
    stores = conn.execute(
        """
        SELECT w.id, w.name FROM warehouses w WHERE ? OR EXISTS
        (SELECT 1 FROM oms_warehouse_user_permissions g
         WHERE g.warehouse_id=w.id AND g.user_id=? AND g.can_view)
    """,
        (full, user.id),
    ).fetchall()
    names = {w['id']: w['name'] for w in stores}
    access = {}
    for site in sites:
        sid, url = site['id'], site['url']
        rule = rules.get(sid)
        if not rule or url != rule['url'] or (sources is not None and url not in sources):
            continue
        allowed = sorted(set(names).intersection(map(int, rule['warehouses'])))
        if not allowed:
            continue
        cz = rule.get('cz02') or {}
        account = cz.get('account') if cz.get('warehouse') in allowed else None
        access[sid] = dict(site_id=sid, source=url, allowed=allowed, unassigned=full, account=account)
    return access, names


def filters(args, access, now):
    valid = {'site', 'warehouse', 'order', 'from', 'to', 'group', 'reason', 'page'}
    if set(args) - valid or any(len(args.getlist(k)) != 1 for k in args):
        raise BadFilter('筛选条件不正确，请重置。')
    site = args.get('site', '')
    warehouse = args.get('warehouse', '')
    oid = args.get('order', '').strip()
    group, reason, page = args.get('group', 'all'), args.get('reason', ''), args.get('page', '1')
    if (
        (site and site not in {str(s) for s in access})
        or (warehouse and warehouse not in {str(w) for s in access.values() for w in s['allowed']})
        or group not in GROUPS
        or (reason and reason not in REASONS)
        or not re.fullmatch('[1-9][0-9]{0,4}', page)
    ):
        raise BadFilter('筛选条件不在可查范围内。')
    if oid and not re.fullmatch('[1-9][0-9]{0,18}-[1-9][0-9]{0,18}', oid):
        raise BadFilter('请填写完整编号，例如 12-301。')
    try:
        today = now.date()
        start = date.fromisoformat(args.get('from') or (today - timedelta(days=6)).isoformat())
        end = date.fromisoformat(args.get('to') or today.isoformat())
    except ValueError:
        raise BadFilter('请检查日期。') from None
    if not oid and not 0 <= (end - start).days < 31:
        raise BadFilter('请按下单日选择 1 至 31 天。')
    return {
        'site': site,
        'warehouse': warehouse,
        'order': oid,
        'group': group,
        'reason': reason,
        'from': str(start),
        'to': str(end),
        'page': int(page),
    }


# Scope precedes filtering, duplicate detection, counting and pagination. Suppress
# whole mixed orders if even one of their warehouses is outside the reader's scope.
VISIBLE = """
WITH pilot AS (
    SELECT * FROM jsonb_to_recordset(CAST(? AS jsonb))
    AS p(site_id bigint, source text, allowed bigint[], unassigned boolean, account text)
), visible AS (
    SELECT o.id, o.source, p.site_id, p.account, o.woo_id
    FROM orders o JOIN pilot p ON p.source=o.source
    WHERE o.woo_id>0 AND o.id=concat(p.site_id,'-',o.woo_id)
      AND (o.warehouse_id IS NULL OR o.warehouse_id=ANY(p.allowed))
      AND NOT EXISTS (SELECT 1 FROM oms_fulfillments f WHERE f.order_id=o.id
                      AND NOT (f.warehouse_id=ANY(p.allowed)))
      AND (p.unassigned OR o.warehouse_id IS NOT NULL OR EXISTS (
           SELECT 1 FROM oms_fulfillments f JOIN oms_order_fulfillment_state st ON st.order_id=f.order_id
           WHERE f.order_id=o.id AND f.revision=st.revision AND f.status NOT IN ('superseded','cancelled')))
      {receipt_scope}
)
"""
RECEIPT_SCOPE = """
    AND NOT EXISTS (SELECT 1 FROM cz02_review_receipts r
                    WHERE r.site_order_key=o.id AND r.account_key IS DISTINCT FROM p.account)
"""
ORDER_ROWS = """
SELECT v.site_id, o.id, o.source, o.woo_id, o.status, o.warehouse_id, o.date_created_gmt,
       o.shipping_lines, o.shipping, o.meta_data, o.payment_method, o.currency, CAST(o.total AS text) AS total,
       o.is_problem_return, o.is_undelivered, COALESCE(o.problem_return_at,o.undelivered_at) AS return_time,
       st.aggregate_status, st.updated_at AS state_time, st.has_shortage, st.manual_review
FROM visible v JOIN orders o ON v.id=o.id
LEFT JOIN oms_order_fulfillment_state st ON st.order_id=o.id
WHERE {selection} ORDER BY o.id LIMIT {limit}
"""
TASKS = """
SELECT f.order_id, f.warehouse_id, f.status, f.updated_at, f.id
FROM oms_fulfillments f JOIN oms_order_fulfillment_state st
 ON st.order_id=f.order_id AND f.revision=st.revision
WHERE f.status NOT IN ('cancelled','superseded')
"""
PARCELS = (
    """
SELECT f.order_id, f.warehouse_id, s.id, s.status, s.updated_at, s.tracking_number, s.carrier_slug
FROM oms_shipments s JOIN ("""
    + TASKS
    + """) f ON f.id=s.fulfillment_id
WHERE s.status<>'cancelled'
"""
)
# A companion fulfillment shares its master's package. Do not add another parcel.
TRACKING = (
    """
, records AS (
    SELECT v.id, lower(trim(l.carrier_slug)) AS carrier, lower(trim(l.tracking_number)) AS code,
           l.shipped_at AS stamp
    FROM shipping_logs l JOIN visible v ON l.order_id=v.id AND l.source=v.source
    WHERE l.status IN ('shipped','delivered','pending_sync')
    UNION ALL
    SELECT v.id, lower(trim(s.carrier_slug)), lower(trim(s.tracking_number)), s.updated_at
    FROM ("""
    + PARCELS
    + """) s JOIN visible v ON v.id=s.order_id
), tracking AS (
    SELECT id, carrier, code, max(stamp) AS stamp FROM records
    WHERE carrier<>'' AND code<>'' GROUP BY id,carrier,code
), duplicates AS (
    SELECT carrier, code, to_jsonb((array_agg(id ORDER BY id))[1:5]) AS related
    FROM tracking
    GROUP BY carrier, code HAVING count(*)>1
)
SELECT t.id, t.stamp, d.related FROM tracking t JOIN duplicates d ON t.carrier=d.carrier AND t.code=d.code
WHERE t.id IN ({keys})
"""
)
LOGS = """
SELECT l.order_id, l.status, l.shipped_at, l.is_partial, l.is_reship
FROM shipping_logs l JOIN orders o ON o.id=l.order_id AND o.source=l.source
WHERE l.order_id IN ({keys}) ORDER BY l.id
"""
OPERATIONS = """
SELECT e.order_id, e.status, e.created_at, e.updated_at,
       e.external_evidence->'shipment_reconciliation'->>'outcome' AS outcome,
       e.external_evidence->>'http_status' AS http_status,
       e.external_evidence->>'phase' AS phase, e.external_evidence->>'confirmation' AS confirmation
FROM external_operations e JOIN sites s ON s.id=e.site_id
JOIN orders o ON o.id=e.order_id AND o.source=s.url
WHERE e.operation_type='ship_order' AND e.order_id IN ({keys})
"""
RECEIPTS = """
SELECT r.site_order_key AS order_id, r.status, r.accepted_at, r.service, r.currency,
       to_jsonb(r)->>'uploaded_at' AS uploaded_at,
       CAST(r.cod_amount AS text) AS cod_amount, r.evidence_ref, r.dispatch_proof,
       EXISTS (SELECT 1 FROM cz02_review_receipts prev
               WHERE prev.account_key=r.account_key AND prev.warehouse_code=r.warehouse_code
                 AND prev.receipt_ref=r.receipt_ref AND prev.site_order_key<>r.site_order_key) AS identity_conflict
FROM cz02_review_receipts r JOIN visible v ON v.id=r.site_order_key AND r.account_key=v.account
WHERE r.site_order_key IN ({keys}) AND r.warehouse_code='CZ02' AND r.owner_key='huang_biao'
  AND NOT EXISTS (SELECT 1 FROM cz02_review_receipts later
                  WHERE later.account_key=r.account_key AND later.warehouse_code=r.warehouse_code
                    AND later.receipt_ref=r.receipt_ref AND later.site_order_key=r.site_order_key
                    AND later.revision>r.revision)
"""


def read_orders(conn, access, choice, with_receipts):
    visible = VISIBLE.format(receipt_scope=RECEIPT_SCOPE if with_receipts else '')
    scope_param = json.dumps(list(access.values()))
    if choice['order']:
        where, params = 'o.id=?', [choice['order']]
    else:
        where, params = 'substr(o.date_created,1,10) BETWEEN ? AND ?', [choice['from'], choice['to']]
    if choice['site']:
        where += ' AND v.site_id=?'
        params.append(int(choice['site']))
    sql = visible + ORDER_ROWS.format(selection=where, limit=MAX_ORDERS + 1)
    rows = {row['id']: dict(row) for row in conn.execute(sql, [scope_param, *params])}
    if len(rows) > MAX_ORDERS:
        return None
    if not rows:
        return []
    ids = list(rows)
    keys = ','.join('?' for _ in ids)
    # Only server-validated composite keys from the same snapshot are reused.
    for field, query in (
        ('logs', LOGS),
        ('tasks', TASKS + ' AND f.order_id IN ({keys})'),
        ('parcels', PARCELS + ' AND f.order_id IN ({keys}) ORDER BY s.id'),
        ('operations', OPERATIONS),
    ):
        for item in conn.execute(query.format(keys=keys), ids):
            rows[item['order_id']].setdefault(field, []).append(dict(item))
    if with_receipts:
        for item in conn.execute(visible + RECEIPTS.format(keys=keys), [scope_param, *ids]):
            rows[item['order_id']].setdefault('receipts', []).append(dict(item))
    for item in conn.execute(visible + TRACKING.format(keys=keys), [scope_param, *ids]):
        order = rows[item['id']]
        order['duplicate'] = True
        order.setdefault('related', set()).update(
            oid for oid in parse(item['related'], list) if oid != item['id']
        )
        stamp = moment(item['stamp'])
        if stamp and (not order.get('duplicate_at') or stamp > order['duplicate_at']):
            order['duplicate_at'] = stamp
    return rows.values()


def report(conn, user, rules, args, now):
    access, names = scope(conn, user, rules)
    if not access:
        raise PermissionError()
    with_receipts = bool(conn.execute("SELECT to_regclass('public.cz02_review_receipts')").fetchone()[0])
    choice = filters(args, access, now)
    rows = read_orders(conn, access, choice, with_receipts)
    results = []
    for row in rows or ():
        item = review_order(row, rules[row['site_id']], names, now)
        if not item or (choice['warehouse'] and int(choice['warehouse']) not in item['warehouses']):
            continue
        if choice['reason'] and choice['reason'] not in item['keys']:
            continue
        results.append(item)
    counts = {key: sum(row['group'] == key for row in results) for key in GROUPS}
    counts['all'] = len(results)
    selected = [r for r in results if choice['group'] in ('all', r['group'])]
    selected.sort(key=lambda r: (list(GROUPS).index(r['group']), r['since'] or now, r['oid']))
    pages = max(1, (len(selected) + PAGE_SIZE - 1) // PAGE_SIZE)
    choice['page'] = min(pages, choice['page'])
    start = (choice['page'] - 1) * PAGE_SIZE

    def link(**changes):
        return '?' + urlencode({**choice, 'page': 1, **changes})

    return dict(
        rows=selected[start : start + PAGE_SIZE],
        counts=counts,
        choice=choice,
        pages=pages,
        link=link,
        too_many=rows is None,
        scanned=len(rows) if rows else 0,
        reasons=REASONS,
        groups=GROUPS,
        total=len(selected),
        now=now,
        sites={s: urlsplit(a['source']).hostname for s, a in access.items()},
        warehouses={wid: names[wid] for a in access.values() for wid in a['allowed']},
        receipts_available=with_receipts and any(a['account'] for a in access.values()),
    )


def load_report(conn, user, rules, args):
    if not hasattr(conn, '_raw'):
        raise RuntimeError('PostgreSQL required')
    conn._raw.execute('SET TRANSACTION ISOLATION LEVEL REPEATABLE READ READ ONLY')
    conn.execute("SET LOCAL statement_timeout='5s'")
    conn.execute("SET LOCAL lock_timeout='350ms'")
    return report(conn, user, rules, args, datetime.now(BEIJING))
