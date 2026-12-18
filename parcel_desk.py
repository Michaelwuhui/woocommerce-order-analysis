"""Flask handlers for the explicitly enabled, synthetic-only operations desk."""

import secrets
from copy import deepcopy

from flask import make_response, redirect, render_template, request, session, url_for
from psycopg.errors import DeadlockDetected, LockNotAvailable, SerializationFailure, UniqueViolation

from parcel_allocation import OVERRIDES, RETURNS, allocation, decide_allocation
from parcel_inventory import site_access
from parcel_promise import Hold, require
from parcel_recovery import confirm_recovery, recovery
from site_connection_service import SiteConnectionError


def enabled(app):
    desk = app.config.get('WOO_PARCEL_DESK')
    return (
        app.testing
        and app.config.get('WOO_PARCEL_PILOT')
        and isinstance(desk, dict)
        and desk.get('scope') == 'synthetic'
        and isinstance(desk.get('sites'), dict)
    )


def links(app, conn, user, sites):
    if not enabled(app):
        return {}
    result = {}
    for site in sites:
        data = app.config['WOO_PARCEL_DESK']['sites'].get(str(site))
        if not data:
            continue
        try:
            site_access(conn, user, app.config['WOO_PARCEL_PILOT'], site)
        except (PermissionError, Hold):
            continue
        result[site] = bool(data.get('history'))
    return result


def fields(allowed):
    form = request.form
    require(
        set(form) <= allowed | {'csrf', 'confirmed'}
        and not request.files
        and all(len(form.getlist(k)) == 1 for k in form if k != 'selected'),
        'selection',
    )
    expected = session.get('parcel_desk_csrf')
    received = form.get('csrf', '')
    require(expected and received.isascii() and secrets.compare_digest(expected, received), 'csrf')
    require(form.get('confirmed') == 'yes', 'confirmation')
    return form


def response(app, conn, user, *, site=None, oid=None):
    writing = request.method == 'POST'
    try:
        require(enabled(app), 'scope')
        config = deepcopy(app.config['WOO_PARCEL_PILOT'])
        desk = deepcopy(app.config['WOO_PARCEL_DESK'])
        conn._raw.execute(
            'SET TRANSACTION ISOLATION LEVEL SERIALIZABLE'
            if writing
            else 'SET TRANSACTION ISOLATION LEVEL REPEATABLE READ, READ ONLY'
        )
        conn.execute("SET LOCAL statement_timeout='6s'")
        conn.execute("SET LOCAL lock_timeout='1s'")
        if writing:
            require(
                not request.args
                and request.mimetype == 'application/x-www-form-urlencoded'
                and 0 < (request.content_length or 0) <= 32768,
                'selection',
            )
            if oid is None:
                form = fields({'selected', 'filter'})
                require(form.get('filter', 'all') in ('all', 'ready'), 'selection')
                count = confirm_recovery(conn, user, config, desk, site, form.getlist('selected'))
                message = f'已静默补录 {count} 笔，未生成发货、通知或账务任务。'
            else:
                form = fields({'action', 'token', 'reference', 'reason', 'freight', 'consent'})
                action = decide_allocation(
                    conn,
                    user,
                    config,
                    desk,
                    oid,
                    action=form.get('action'),
                    token=form.get('token'),
                    reference=form.get('reference'),
                    reason=form.get('reason', ''),
                    freight=form.get('freight', ''),
                    consent=form.get('consent') == 'yes',
                )
                message = (
                    '已退回待核，未预留库存。'
                    if action == 'defer'
                    else '已按审核方案预留测试库存，未向仓库提交订单。'
                )
            conn.commit()
            session['parcel_desk_result'] = [user.id, request.path, message]
            return redirect(url_for(request.endpoint, **request.view_args), code=303)
        data = (
            recovery(conn, user, config, desk, site)
            if oid is None
            else allocation(conn, user, config, desk, oid)
        )
        if data.get('can_review'):
            session.setdefault('parcel_desk_csrf', secrets.token_urlsafe(32))
        result = session.pop('parcel_desk_result', None)
        message = result[2] if result and result[:2] == [user.id, request.path] else None
        return make_response(
            render_template(
                'parcel_desk.html',
                **data,
                mode='recovery' if oid is None else 'allocation',
                message_ok=message,
                overrides=OVERRIDES,
                returns=RETURNS,
                csrf=session.get('parcel_desk_csrf', ''),
            )
        )
    except (Hold, PermissionError, SiteConnectionError) as exc:
        if not writing or str(exc) in ('scope', 'identity'):
            return make_response('没有可用的试验记录', 404)
        if str(exc) == 'csrf':
            return make_response('请刷新页面后再提交。', 403)
        return make_response('未保存。请核实凭证、选择及最新订单和库存，刷新页面后重新审核。', 409)
    except (SerializationFailure, DeadlockDetected, LockNotAvailable, UniqueViolation):
        return make_response('订单正被处理或已发生变化，本次未保存。请刷新后核对。', 409)
    except Exception as exc:
        app.logger.warning('Parcel desk unavailable (%s)', type(exc).__name__)
        return make_response('核对暂不可用，请稍后重新查看。', 503)
    finally:
        conn.rollback()
        conn.close()
