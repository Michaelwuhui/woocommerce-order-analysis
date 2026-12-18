"""Internal synthetic workbench. Never sends a request, creates an order or publishes stock."""

from copy import deepcopy
from types import SimpleNamespace
import secrets

from flask import make_response, redirect, render_template, request, session, url_for
from psycopg.errors import DeadlockDetected, LockNotAvailable, SerializationFailure, UniqueViolation

from parcel_desk import enabled, fields
from parcel_inventory import permitted, site_access
from parcel_notices import audience, draft, render
from parcel_promise import Hold, digest, require
from parcel_recovery import operator, snapshot
from reconciliation_core import dump, rows
from pilot_checkout import cart, customer_options, restore_delivery, simulate
from pilot_controls import admin, ceiling, controls, issues, restrict, handoff, coordinator


SECTIONS = {
    'checkout': '结账与可售量',
    'notice': '企业微信预览',
    'operations': '异常与回填',
    'care': '售后与成本',
    'limits': '权限与回退',
    'handoff': '研发任务预演',
}
STATUS = {
    'reserved': '已预留',
    'partially_shipped': '部分出库',
    'shipped': '全部出库',
    'delivered': '全部妥投',
    'exception': '需复核',
    'cancelled': '已撤销',
}
FORM_KEYS = {'action', 'token', 'reference', 'reason', 'choice', 'qty', 'evidence', 'note_code'}


def context(app, c, user, site):
    require(enabled(app), 'scope')
    config = deepcopy(app.config['WOO_PARCEL_PILOT'])
    desk = deepcopy(app.config['WOO_PARCEL_DESK'])
    rule, stores = site_access(c, user, config, site)
    cfg = snapshot(desk, site)
    opts = cfg.get('workbench')
    require(isinstance(opts, dict) and opts.get('synthetic') is True, 'scope')
    mode, _ = ceiling(c, site, user.id)
    require(mode != 'off', 'scope')
    return SimpleNamespace(
        c=c,
        user=user,
        site=site,
        config=config,
        desk=desk,
        rule=rule,
        stores=stores,
        cfg=cfg,
        opts=opts,
        review=mode == 'native' and operator(c, user, rule, stores),
    )


def record(ctx, kind, key, payload, oid=None):
    require(ctx.review, 'scope')
    entry = ctx.c.execute(
        """INSERT INTO parcel_lab_events(site_id,reviewer_id,kind,event_key,order_id,detail)
      VALUES(?,?,?,?,?,?) ON CONFLICT(event_key) DO NOTHING RETURNING seq""",
        (ctx.site, ctx.user.id, kind, key, oid, dump(payload)),
    ).fetchone()
    require(entry, 'repeat')
    return entry[0]


def orders(ctx):
    records = rows(
        ctx.c,
        """SELECT id,woo_id,status,date_created_gmt,date_modified_gmt
        FROM orders WHERE source=? AND woo_id>0 AND id=?||'-'||woo_id::text
        ORDER BY id LIMIT 101""",
        (ctx.rule['url'], str(ctx.site)),
    )
    require(len(records) <= 100, 'limit')
    # An old row with no site key or a different warehouse must not disable
    # review of the local operator's other orders or show up in their totals.
    return [r for r in records if permitted(ctx.c, ctx.user, ctx.config, r['id'])]


def notices(ctx):
    target = ctx.opts.get('target')
    results = []
    for r in orders(ctx):
        oid = r['id']
        row = dict(oid=oid, label='待核对', reason='还没有确认包裹进度')
        results.append(row)
        if ctx.c.execute("SELECT 1 FROM parcel_history WHERE order_id=?", (oid,)).fetchone():
            row.update(label='静默跳过', reason='历史补录不生成通知')
            continue
        plan = ctx.c.execute('SELECT 1 FROM parcel_plans WHERE order_id=?', (oid,)).fetchone()
        if not plan:
            continue
        try:
            recipient, version, msg = audience(ctx.c, ctx.config, oid, target)
            state = STATUS[msg['status']]
            row['preview'] = f"订单 {oid} · {state} · 共 {msg['packages']} 包"
            existing = ctx.c.execute(
                """SELECT notice_key FROM parcel_notice_drafts
                  WHERE order_id=? AND target_key=? AND revision_hash=?""",
                (oid, target, version),
            ).fetchone()
            if existing:
                render(ctx.c, ctx.config, existing[0])
                row.update(label='已演练', reason='同一进度不重复生成')
            else:
                row.update(
                    label='可预览',
                    reason='仅生成站点负责人群草稿',
                    token=digest([ctx.user.id, oid, target, recipient, version]),
                )
        except (Hold, PermissionError, KeyError):
            row.pop('preview', None)
            row.update(label='已拦截', reason='负责人、成员权限或包裹状态需要重新核实')
    return dict(rows=results)


def page(ctx, section, query):
    if section == 'cart':
        return cart(ctx.opts['shop'], query)
    if section in ('checkout', 'customer'):
        view = simulate(ctx.c, ctx.site, ctx.rule, ctx.stores, ctx.opts['shop'], query)
        if section == 'customer':
            return customer_options(view)
        for offer in view['options']:
            if offer['allowed']:
                offer['token'] = digest([ctx.user.id, offer['version'], offer['rate']])
        return view
    require(not query, 'selection')
    if section == 'limits':
        return controls(ctx)
    if section == 'handoff':
        require(coordinator(ctx), 'scope')
        return issues(ctx, orders(ctx))
    if section == 'care':
        from pilot_care import finance, care_page

        require(finance(ctx), 'scope')
        return care_page(ctx, orders(ctx))
    if section == 'notice':
        return notices(ctx)
    if section == 'operations':
        from pilot_operations import queue
        from pilot_care import finance, care_page

        current = orders(ctx)
        result = queue(ctx, current)
        if finance(ctx):
            cases = care_page(ctx, current)['rows']
            result['finance_holds'] = sum(
                1
                for item in cases
                if item.get('error') or any(p.get('exception') for p in item.get('parcels', []))
            )
        if admin(ctx):
            result['limits'] = sum(1 for p in controls(ctx)['people'] if not p['review'])
        return result
    raise Hold('scope')


def submit(ctx, section, view, form):
    require(ctx.review, 'scope')
    if section == 'limits':
        return restrict(ctx, view, form, record)
    if section == 'handoff':
        return handoff(ctx, view, form, record)
    if section == 'care':
        from pilot_care import decide

        return decide(ctx, view, form, record)
    if section == 'operations':
        from pilot_operations import change

        return change(ctx, view, form, record)
    action = form.get('action')
    token = form.get('token')
    require(
        token and action == section and set(form) == {'confirmed', 'csrf', 'action', 'token'}, 'selection'
    )
    matches = [r for r in view.get('options', view.get('rows', [])) if r.get('token') == token]
    require(len(matches) == 1, 'changed')
    chosen = matches[0]
    if section == 'checkout':
        restore_delivery(ctx.site, ctx.rule, ctx.opts['shop'], chosen['promise'])
        record(ctx, 'checkout', chosen['version'], chosen['promise'])
        return '模拟承诺已保存，未创建订单或占用库存。'
    if section == 'notice':
        key = draft(ctx.c, ctx.config, chosen['oid'], ctx.opts['target'])
        msg = render(ctx.c, ctx.config, key)
        require(msg['preview_only'], 'changed')
        record(ctx, 'notice', key, dict(state=msg['content']['status']), chosen['oid'])
        return '仅保存内部草稿，未调用企业微信。'
    raise Hold('scope')


def response(app, c, user, site, section):
    writing = request.method == 'POST'
    try:
        preview = section in ('cart', 'customer')
        require((section in SECTIONS or (preview and not writing)) and enabled(app), 'scope')
        c._raw.execute(
            'SET TRANSACTION ISOLATION LEVEL SERIALIZABLE'
            if writing
            else 'SET TRANSACTION ISOLATION LEVEL REPEATABLE READ'
        )
        c.execute("SET LOCAL statement_timeout='5s'")
        c.execute("SET LOCAL lock_timeout='1s'")
        ctx = context(app, c, user, site)
        require(
            len(request.query_string) < 2048 and all(len(request.args.getlist(k)) == 1 for k in request.args),
            'selection',
        )
        if writing:
            require(
                request.mimetype == 'application/x-www-form-urlencoded'
                and 0 < (request.content_length or 0) <= 4096,
                'selection',
            )
            form = fields(FORM_KEYS)
        data = page(ctx, section, request.args.to_dict())
        if section == 'customer':
            return make_response(render_template('pilot_delivery_preview.html', view=data))
        if writing:
            msg = submit(ctx, section, data, form)
            c.commit()
            session['workbench_message'] = [user.id, site, section, msg]
            return redirect(
                url_for('warehouse_lab_page', section=section, site=site, **request.args.to_dict()), code=303
            )
        flash = session.pop('workbench_message', None)
        if ctx.review and not preview:
            session.setdefault('parcel_desk_csrf', secrets.token_urlsafe(32))
        from pilot_care import finance

        visible = {'care': finance(ctx), 'limits': admin(ctx), 'handoff': coordinator(ctx)}

        return make_response(
            render_template(
                'pilot_workbench.html',
                site=site,
                section=section,
                title='修改模拟购物车' if section == 'cart' else SECTIONS[section],
                query=request.args.to_dict() if section in ('cart', 'checkout') else {},
                sections={k: v for k, v in SECTIONS.items() if visible.get(k, True)},
                view=data,
                review=ctx.review,
                csrf=session.get('parcel_desk_csrf', ''),
                result=flash[-1] if flash and flash[:3] == [user.id, site, section] else None,
            )
        )
    except (PermissionError, Hold) as exc:
        if str(exc) == 'csrf':
            return make_response('请刷新后重试。', 403)
        if not writing or str(exc) == 'scope':
            return make_response('没有可用的演练页面。', 404)
        return make_response('未保存。请核对选择、凭证和最新状态后重新操作。', 409)
    except (DeadlockDetected, LockNotAvailable, SerializationFailure, UniqueViolation):
        if section == 'customer':
            return make_response('暂时无法确认配送，请稍后重试。', 503)
        return make_response('记录已变化或正在处理，未重复保存。', 409)
    except Exception as exc:
        app.logger.warning('Pilot preview unavailable (%s)', type(exc).__name__)
        if section == 'customer':
            return make_response('暂时无法确认配送，请稍后重试。', 503)
        return make_response('演练暂不可用，未发起外部操作。', 503)
    finally:
        c.rollback()
        c.close()
