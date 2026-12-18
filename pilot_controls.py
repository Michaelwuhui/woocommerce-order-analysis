"""Additional access ceilings for test workbenches and strictly local issue handoffs."""

from collections import Counter
from types import SimpleNamespace
import json
import re

from legacy_partner_scope import FROZEN_LEGACY_PARTNER_USER_IDS as FROZEN
from parcel_inventory import site_access
from parcel_promise import Hold, digest, positive, require
from parcel_recovery import ID, operator
from parcel_store import lab
from reconciliation_core import rows
from shipping_review_store import pilot

MODES = {'native': '沿用原权限', 'view': '仅查看', 'off': '暂停访问'}
TASKS = {
    'stock': '库存差异',
    'promise': '配送资料待核',
    'tracking': '物流凭证待核',
    'identity': '订单来源待核',
}
BRANCH = 'codex/woo-v2-sync-guard-20261218'


def admin(ctx):
    return (
        ctx.review
        and ctx.user.id in ctx.opts.get('scope_admins', [])
        and bool(
            ctx.c.execute(
                "SELECT 1 FROM users WHERE id=? AND role='admin' AND username='admin' AND can_manage_users",
                (ctx.user.id,),
            ).fetchone()
        )
    )


def ceiling(c, site, uid):
    lab(c)
    require(uid not in FROZEN, 'scope')
    row = c.execute(
        """SELECT seq,detail FROM parcel_lab_events
        WHERE site_id=? AND kind=? ORDER BY seq DESC LIMIT 1""",
        (site, 'role-' + str(uid)),
    ).fetchone()
    if not row:
        return 'native', 0
    detail = json.loads(row['detail'])
    require(detail['subject'] == uid and detail['new'] in MODES, 'scope')
    return detail['new'], row['seq']


def eligible(ctx, uid):
    require(positive(uid) and uid not in FROZEN and uid != ctx.user.id, 'scope')
    row = ctx.c.execute(
        "SELECT id,name,username,role FROM users WHERE id=? AND role='user'", (uid,)
    ).fetchone()
    require(row, 'scope')
    member = SimpleNamespace(**dict(row), is_authenticated=True)
    require(ctx.site in pilot(member, ctx.config), 'scope')
    rule, stores = site_access(ctx.c, member, ctx.config, ctx.site)
    return operator(ctx.c, member, rule, stores)


def controls(ctx):
    require(admin(ctx), 'scope')
    people = []
    for uid in sorted(set(ctx.opts.get('staff', []))):
        try:
            can = eligible(ctx, uid)
        except (Hold, PermissionError):
            continue
        mode, seq = ceiling(ctx.c, ctx.site, uid)
        people.append(
            dict(
                uid=uid,
                current=MODES[mode],
                review=can and mode == 'native',
                key=digest([ctx.site, ctx.user.id, uid, mode, seq, can, sorted(ctx.stores)]),
            )
        )
    recent = rows(
        ctx.c,
        """SELECT kind,reviewer_id,recorded_at,detail FROM parcel_lab_events
            WHERE site_id=? AND kind LIKE 'role-%' ORDER BY seq DESC LIMIT 12""",
        (ctx.site,),
    )
    audit = []
    for row in recent:
        item = json.loads(row['detail'])
        audit.append(
            dict(
                actor=row['reviewer_id'],
                subject=item['subject'],
                old=MODES[item['old']],
                new=MODES[item['new']],
                at=str(row['recorded_at']),
                proof=item['proof'],
            )
        )
    return dict(people=people, history=audit, modes=MODES, protected=sorted(FROZEN))


def restrict(ctx, view, form, record):
    require(
        admin(ctx)
        and form.get('action') == 'limits'
        and set(form) == {'action', 'confirmed', 'token', 'reference', 'choice', 'csrf'},
        'scope',
    )
    found = [p for p in view['people'] if p['key'] == form['token']]
    require(len(found) == 1 and ID.fullmatch(form['reference']), 'changed')
    uid = found[0]['uid']
    eligible(ctx, uid)
    current, seq = ceiling(ctx.c, ctx.site, uid)
    new = form['choice']
    require(new in MODES and new != current, 'selection')
    record(
        ctx,
        'role-' + str(uid),
        digest(['scope', ctx.site, uid, seq]),
        dict(old=current, new=new, subject=uid, proof=form['reference']),
    )
    return '本地演练范围已更新，原账号、合作方冻结规则和线上权限均保持不变。'


def coordinator(ctx):
    return ctx.review and ctx.opts.get('handoff') is True and ctx.user.id in ctx.opts.get('coordinators', [])


def work_item(ctx, issue):
    """No free text, customer/order identifiers, tools, credentials or code paths cross this boundary."""
    mode, _ = ceiling(ctx.c, ctx.site, ctx.user.id)
    require(mode == 'native' and coordinator(ctx) and issue in TASKS, 'scope')
    rev = ctx.opts.get('baseline')
    require(isinstance(rev, str) and re.fullmatch('[0-9a-f]{40}', rev), 'baseline')
    return dict(
        topic=issue,
        environment='synthetic',
        repository='woo-analysis-main',
        workspace='woo-v2-sync-guard',
        branch=BRANCH,
        baseline=rev,
        operation='test-only',
    )


def accept_local(ctx, payload):
    require(
        type(payload) is dict
        and isinstance(payload.get('topic'), str)
        and payload == work_item(ctx, payload['topic']),
        'scope',
    )
    return dict(state='preview', ticket=digest(payload), deploy=False, send=False)


def validate_workspace(ctx, payload, observed):
    """Consume an independent worktree observation in the isolated test runner only.

    No caller-provided command, path or test selector can be executed here.
    """
    receipt = accept_local(ctx, payload)
    require(
        type(observed) is dict
        and set(observed) == {'repository', 'workspace', 'branch', 'baseline', 'clean'}
        and observed['clean'] is True
        and all(observed[k] == payload[k] for k in ('repository', 'workspace', 'branch', 'baseline')),
        'baseline',
    )
    return dict(receipt, baseline=observed['baseline'], operation='test-only', bound=True)


def issues(ctx, orders):
    require(coordinator(ctx), 'scope')
    counts = Counter()
    for row in orders:
        oid = row['id']
        if ctx.c.execute('SELECT 1 FROM parcel_history WHERE order_id=?', (oid,)).fetchone():
            continue
        hold = ctx.c.execute('SELECT reason FROM parcel_review WHERE order_id=?', (oid,)).fetchone()
        if hold:
            reason = hold[0]
            counts[
                (
                    'stock'
                    if reason in ('stock', 'batch_or_contract')
                    else 'identity' if reason in ('identity', 'changed') else 'promise'
                )
            ] += 1
        if ctx.c.execute(
            """SELECT 1 FROM parcel_checks k JOIN parcel_choices p ON p.ref=k.ref
                              WHERE p.order_id=?""",
            (oid,),
        ).fetchone():
            counts['tracking'] += 1
    candidates = []
    for topic, n in sorted(counts.items()):
        payload = work_item(ctx, topic)
        check = accept_local(ctx, payload)
        key = digest(['ticket', ctx.site, check['ticket']])
        prior = ctx.c.execute('SELECT 1 FROM parcel_lab_events WHERE event_key=?', (key,)).fetchone()
        candidates.append(
            dict(
                label=TASKS[topic],
                count=n,
                payload=payload,
                key=key,
                token=None if prior else digest([ctx.user.id, key, n]),
            )
        )
    return dict(rows=candidates)


def handoff(ctx, view, form, record):
    require(
        set(form) == {'action', 'confirmed', 'token', 'csrf'}
        and form['action'] == 'handoff'
        and form['token'],
        'selection',
    )
    matches = [r for r in view['rows'] if r['token'] == form['token']]
    require(len(matches) == 1, 'changed')
    item = matches[0]
    accept_local(ctx, item['payload'])
    record(ctx, 'ticket', item['key'], item['payload'])
    return '已在测试库保存脱敏任务样例，未联系机器人或启动工位。'
