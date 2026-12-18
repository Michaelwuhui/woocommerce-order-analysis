"""Restricted, test-only views of frozen parcels. No queue or transport."""

from decimal import Decimal
from io import BytesIO
import re

from dpd_export import find_recent_duplicate_order_ids
from inpost_export import build_inpost_txt
from parcel_promise import Hold, progress, require
from parcel_store import lab, packages, source
from reconciliation_core import dump, rows
from shipping_export import build_dpd_shipping_workbook
from shipping_review import SERVICES
from shipping_review_store import pilot, scope
from sync_order_versions import revision


def related_links(conn, user, config, page):
    """Only link visible pilot records on the current, already scoped review page."""
    lab(conn)
    rules = pilot(user, config)
    access, _ = scope(conn, user, rules)
    ids = {
        r['oid']
        for r in page
        if r['site'] in access
        and set(access[r['site']]['allowed']) == set(map(int, rules[r['site']]['warehouses']))
    }
    if not ids:
        return set()
    return {
        r[0]
        for r in conn.execute(
            """SELECT order_id FROM parcel_plans WHERE order_id=ANY(?)
          UNION SELECT order_id FROM parcel_review WHERE order_id=ANY(?)""",
            (sorted(ids), sorted(ids)),
        )
    }


def authorized(conn, user, config, oid):
    """Require current site AND every warehouse before returning even a count."""
    lab(conn)
    require(re.fullmatch('[1-9][0-9]{0,15}-[1-9][0-9]{0,17}', oid), 'identity')
    site = int(oid.split('-')[0])
    rules = pilot(user, config)
    access, _ = scope(conn, user, rules)
    require(site in access, 'scope')
    a = access[site]
    all_stores = rows(
        conn,
        """SELECT warehouse_id FROM oms_fulfillments WHERE order_id=?
               UNION SELECT warehouse_id FROM parcel_choices WHERE order_id=?""",
        (oid, oid),
    )
    require(
        all_stores or (a['unassigned'] and set(a['allowed']) == set(map(int, rules[site]['warehouses']))),
        'scope',
    )
    require(all(r['warehouse_id'] in a['allowed'] for r in all_stores), 'scope')
    _, order = source(conn, oid, rules[site])
    require(order['warehouse_id'] is None or order['warehouse_id'] in a['allowed'], 'scope')
    return order, rules[site], a['allowed']


def visible(conn, user, config, oid):
    order, rule, allowed = authorized(conn, user, config, oid)
    parcels = packages(conn, oid, order, rule)
    require(all(p['warehouse'] in allowed for p in parcels), 'scope')
    return order, parcels


def can_export(conn, user, wid):
    profile = conn.execute(
        """SELECT 1 FROM users u WHERE u.id=? AND
       (u.username='admin' OR (u.can_ship AND u.role IN ('user','admin') AND EXISTS (
          SELECT 1 FROM oms_warehouse_user_permissions g WHERE g.user_id=u.id
            AND g.warehouse_id=? AND g.can_view AND g.can_ship)))""",
        (user.id, wid),
    ).fetchone()
    return bool(profile)


def preview(conn, user, config, oid):
    order, rule, allowed = authorized(conn, user, config, oid)
    submission = None
    cz = rule.get('cz02')
    if (
        cz
        and cz['warehouse'] in allowed
        and can_export(conn, user, cz['warehouse'])
        and conn.execute("SELECT to_regclass('public.cz02_submissions')").fetchone()[0]
    ):
        info = conn.execute(
            """SELECT s.invoice_code,s.result FROM cz02_submissions s
            JOIN parcel_choices p ON p.ref=s.ref AND p.order_id=s.order_id
            WHERE s.order_id=? AND s.account_key=? AND p.warehouse_id=?""",
            (oid, cz['account'], cz['warehouse']),
        ).fetchone()
        if info:
            submission = dict(info)
    issue = conn.execute(
        """SELECT reason FROM parcel_review WHERE order_id=?
        UNION ALL SELECT c.reason FROM parcel_checks c JOIN parcel_choices p ON p.ref=c.ref
        WHERE p.order_id=? ORDER BY reason LIMIT 1""",
        (oid, oid),
    ).fetchone()
    if issue:
        if submission and (submission['result'] == 'verified' or issue[0] == 'tracking'):
            submission['attention'] = '运单待复核' if issue[0] == 'tracking' else '回执待复核'
        reason = {
            'mapping': '商品与仓库的库存编号待核实',
            'ownership': '货权或合同待核实',
            'stock': '实物可用库存不足',
            'batch_or_contract': '货权批次数量或合同待核实',
            'unavailable': '仓库回读失败，保留预留并暂停重发',
            'proof': '出库凭证不完整',
            'amount': '包裹金额与付款条件不符',
            'changed': '源站订单或配送配置有变化',
            'service': '配送方式或地址待核实',
            'split_cod': '跨仓代收尚未开放',
            'split_review': '跨仓代收待人工审核，核对客户同意与额外运费承担方',
            'cross_capability': '跨仓代收能力未获仓库确认',
            'manual_upload': '已有仓库记录，请查原客户参考号，暂停重复上传',
            'desk_deferred': '审核人已退回，请补齐依据后重新复核分仓',
            'priority': '有多个可行货盘，优先顺序待确认',
            'tracking': '运单有变化，请核对原单号和新运单',
            'cz02_pending': '仓库提交已锁定，按原参考号核对受理结果',
            'outcome_unknown': '仓库处理结果未知，只查原单，暂停重发',
            'provider_error': '仓库返回异常，请核实原参考号和仓库记录',
            'identity': '仓库账号、客户单号或运单不符，暂停操作',
            'conflict': '仓库状态或出库凭据不一致，需人工核对',
        }.get(issue[0], '配送、货权或仓库凭证冲突')
        return dict(order_id=oid, status='hold', reason=reason, parcels=[], submission=submission)
    parcels = packages(conn, oid, order, rule)
    require(all(p['warehouse'] in allowed for p in parcels), 'scope')
    receipts = {
        r['ref']: r
        for r in rows(
            conn,
            """SELECT h.ref,h.planned_day,
                (SELECT o.evidence::jsonb->>'carrier_phase' FROM parcel_observations o
                 WHERE o.ref=h.ref ORDER BY o.revision DESC LIMIT 1) AS carrier_phase
              FROM parcel_receipt_heads h JOIN parcel_choices p ON p.ref=h.ref WHERE p.order_id=?""",
            (oid,),
        )
    }
    return dict(
        order_id=oid,
        submission=submission,
        status=progress(p['status'] for p in parcels),
        total_cod=f"{Decimal(sum(p['cod'] for p in parcels))/100:.2f}",
        parcels=[
            dict(
                ref=p['ref'],
                warehouse=p['warehouse'],
                method=p['method'],
                service=SERVICES[p['service']],
                status=p['status'],
                planned_day=receipts.get(p['ref'], {}).get('planned_day'),
                carrier_phase=receipts.get(p['ref'], {}).get('carrier_phase'),
                count=sum(p['items'].values()),
                cod=f"{Decimal(p['cod'])/100:.2f}",
                items=p['items'],
                download=can_export(conn, user, p['warehouse'])
                and progress(q['status'] for q in parcels) != 'exception'
                and (p['cod'] > 0 or p['service'] == 'inpost_home')
                and p['status'] == 'label_pending'
                and not p['tracking_number'],
            )
            for p in parcels
        ],
    )


def checked_parcel(conn, user, config, oid, ref, thresholds):
    order, parcels = visible(conn, user, config, oid)
    parcel = next((p for p in parcels if p['ref'] == ref), None)
    require(parcel and can_export(conn, user, parcel['warehouse']), 'scope')
    require(parcel['status'] == 'label_pending' and not parcel['tracking_number'], 'in_flight')
    require(
        all(
            p['status'] not in ('cancelled', 'refused', 'returned', 'returning', 'rejected') for p in parcels
        ),
        'review',
    )
    qty_limit, amount_limit = thresholds
    require(not qty_limit or sum(sum(p['items'].values()) for p in parcels) < qty_limit, 'large')
    require(not amount_limit or Decimal(order['total']) < Decimal(str(amount_limit)), 'large')
    require(revision({'date_modified_gmt': order['date_created_gmt']}), 'duplicate')
    pool = rows(
        conn,
        """SELECT o.id,o.date_created_gmt AS date_created,o.billing,o.shipping,o.meta_data
           FROM orders o JOIN sites s ON s.url=o.source
           WHERE s.country='PL' AND o.status NOT IN ('checkout-draft','trash','cancelled','refunded','failed')""",
    )
    require(oid not in find_recent_duplicate_order_ids(pool, {oid}), 'duplicate')
    return order, parcel, parcels


def export(conn, user, config, oid, ref, thresholds):
    order, parcel, _ = checked_parcel(conn, user, config, oid, ref, thresholds)
    amount = f"{Decimal(parcel['cod'])/100:.2f}"
    row = dict(parcel['target'], customer_number=ref, cod_amount=amount)
    if parcel['service'] == 'dpd_home':
        require(parcel['cod'] > 0, 'cod_template')
        content = build_dpd_shipping_workbook([row])
        return content, 'xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    if parcel['service'] == 'inpost_locker':
        require(parcel['cod'] > 0, 'cod_template')
        return build_inpost_txt([row]), 'txt', 'text/plain; charset=utf-8'
    # No verified home-delivery import layout. Never pass a home address to the locker writer.
    require(parcel['service'] == 'inpost_home', 'service')
    data = dict(preview_only=True, service=parcel['service'], currency='PLN', items=parcel['items'], **row)
    return BytesIO(dump(data).encode()), 'preview.json', 'application/json'


def response(app, conn, user, oid, ref, thresholds):
    from flask import make_response, render_template, send_file

    config = app.config['WOO_PARCEL_PILOT']
    try:
        conn._raw.execute('SET TRANSACTION ISOLATION LEVEL REPEATABLE READ')
        conn.execute("SET LOCAL statement_timeout='5s'")
        conn.execute("SET LOCAL lock_timeout='350ms'")
        if ref:
            file, ext, mime = export(conn, user, config, oid, ref, thresholds(conn))
            return send_file(file, as_attachment=True, mimetype=mime, download_name=f'{ref}.{ext}')
        from parcel_inventory import permitted

        page = preview(conn, user, config, oid)
        page['stock_link'] = permitted(conn, user, config, oid)
        return make_response(render_template('parcel_preview.html', **page))
    except (Hold, PermissionError):
        return make_response('无可用的测试包裹', 404)
    except Exception as error:
        app.logger.warning('Parcel pilot unavailable (%s)', type(error).__name__)
        return make_response('测试核对暂不可用', 503)
    finally:
        conn.rollback()
        conn.close()
