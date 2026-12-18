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


def visible(conn, user, config, oid):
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
    require(all_stores and all(r['warehouse_id'] in a['allowed'] for r in all_stores), 'scope')
    _, order = source(conn, oid, rules[site])
    require(order['warehouse_id'] is None or order['warehouse_id'] in a['allowed'], 'scope')
    parcels = packages(conn, oid, order, rules[site])
    require(all(p['warehouse'] in a['allowed'] for p in parcels), 'scope')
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
    _, parcels = visible(conn, user, config, oid)
    return dict(
        order_id=oid,
        status=progress(p['status'] for p in parcels),
        total_cod=f"{Decimal(sum(p['cod'] for p in parcels))/100:.2f}",
        parcels=[
            dict(
                ref=p['ref'],
                warehouse=p['warehouse'],
                method=p['method'],
                service=SERVICES[p['service']],
                status=p['status'],
                count=sum(p['items'].values()),
                cod=f"{Decimal(p['cod'])/100:.2f}",
                items=p['items'],
                download=can_export(conn, user, p['warehouse'])
                and (p['cod'] > 0 or p['service'] == 'inpost_home')
                and p['status'] == 'label_pending'
                and not p['tracking_number'],
            )
            for p in parcels
        ],
    )


def export(conn, user, config, oid, ref, thresholds):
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
        return make_response(render_template('parcel_preview.html', **preview(conn, user, config, oid)))
    except (Hold, PermissionError):
        return make_response('无可用的测试包裹', 404)
    except Exception as error:
        app.logger.warning('Parcel pilot unavailable (%s)', type(error).__name__)
        return make_response('测试核对暂不可用', 503)
    finally:
        conn.rollback()
        conn.close()
