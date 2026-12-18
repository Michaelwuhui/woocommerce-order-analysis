import json
import pytest
from desk_cases import order
from pilot_cases import guard, bench, body
from pilot_controls import accept_local, work_item, ceiling
from pilot_workbench import page, context, submit
from parcel_store import reserve
from parcel_promise import Hold
from test_parcels_postgres import actor, add_member

pytestmark = guard


def configure(c, ctx):
    add_member(c)
    ctx.cfg['users'].append(65)
    ctx.cfg['sites']['1']['packages']['reviewers'].append(65)
    c.execute('UPDATE users SET can_view_inventory=true WHERE id=65')
    c.execute('UPDATE users SET can_manage_users=true WHERE id=1')
    c.execute(
        'INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view,can_ship) VALUES(65,62,true,true)'
    )
    ctx.desk['sites']['1']['workbench'].update(
        staff=[65, 10, 11, 18], scope_admins=[1], coordinators=[1], handoff=True, baseline='1' * 40
    )
    return context(ctx.app, c, actor(c), 1)


def limit(x, choice, reference='LAB-CASE'):
    v = page(x, 'limits', {})
    assert [p['uid'] for p in v['people']] == [65]
    form = body('limits', v['people'][0]['key'], choice=choice, reference=reference)
    submit(x, 'limits', v, form)
    return form


def test_limit_view_disable_restore_and_no_regrant(bench):
    c, ctx, _ = bench
    x = configure(c, ctx)

    def staff():
        return context(ctx.app, c, actor(c, 65), 1)

    assert staff().review
    first = limit(x, 'view')
    assert not staff().review
    for key in ['limits', 'handoff', 'care']:
        with pytest.raises(Hold):
            page(staff(), key, {})
    with pytest.raises(Hold):
        submit(staff(), 'checkout', page(staff(), 'checkout', {}), body('checkout', 'stale'))
    limit(x, 'off')
    with pytest.raises(Hold):
        staff()
    assert ceiling(c, 2, 65) == ('native', 0)
    with pytest.raises(Hold):
        submit(x, 'limits', page(x, 'limits', {}), first)
    c.execute("UPDATE oms_warehouse_user_permissions SET can_ship=false WHERE user_id=65")
    limit(x, 'native')
    assert not staff().review
    history = page(x, 'limits', {})['history']
    assert [p['new'] for p in history] == ['沿用原权限', '暂停访问', '仅查看']
    assert all(
        r['subject'] == 65 and r['actor'] == 1 and r['proof'] == 'LAB-CASE' and r['at'] for r in history
    )
    assert not c.execute(
        'SELECT 1 FROM oms_warehouse_user_permissions WHERE user_id=65 AND can_ship'
    ).fetchone()


@pytest.mark.parametrize(
    'choice,proof', [('super', 'TEST'), ('view', ''), ('off', 'a b'), ('native', 'TEST')]
)
def test_invalid_limit(bench, choice, proof):
    c, ctx, _ = bench
    x = configure(c, ctx)
    with pytest.raises(Hold):
        limit(x, choice, proof)
    assert ceiling(c, 1, 65) == ('native', 0)


def test_admin_both_rights(bench):
    c, ctx, x = bench
    with pytest.raises(Hold):
        page(x, 'limits', {})
    x = configure(c, ctx)
    c.execute('UPDATE users SET can_manage_users=false WHERE id=1')
    with pytest.raises(Hold):
        page(x, 'limits', {})


@pytest.mark.parametrize('uid', [10, 11, 18])
def test_frozen_even_if_synthetic_roles_added(bench, uid):
    c, ctx, _ = bench
    c.execute(
        """INSERT INTO users(id,name,username,role,password_hash,can_ship,can_manage_users,can_view_inventory,can_view_shipping)
        VALUES(?,?,?,'admin','disabled',true,true,true,true)""",
        (uid, 'History', 'test-history-' + str(uid)),
    )
    ctx.cfg['sites']['1']['packages']['reviewers'].append(uid)
    x = configure(c, ctx)
    assert uid in page(x, 'limits', {})['protected']
    with pytest.raises(Hold):
        ceiling(c, 1, uid)
    with pytest.raises((Hold, PermissionError)):
        context(ctx.app, c, actor(c, uid), 1)


@pytest.mark.parametrize(
    'field,value',
    [
        ('command', 'run'),
        ('topic', 'deploy'),
        ('workspace', 'main'),
        ('baseline', 'other'),
        ('order_id', '1-8301'),
        ('branch', 'main'),
        ('environment', 'online'),
        ('send', True),
    ],
)
def test_reject_payload_overrides(bench, field, value):
    x = configure(*bench[:2])
    payload = work_item(x, 'stock')
    assert accept_local(x, payload)['deploy'] is False
    payload[field] = value
    with pytest.raises(Hold):
        accept_local(x, payload)


def test_handoff_sanitized_and_deduplicated(bench):
    c, ctx, x = bench
    with pytest.raises(Hold):
        page(x, 'handoff', {})
    x = configure(c, ctx)
    assert not page(x, 'handoff', {})['rows']
    args = order(c, ctx, ctx.desk, woo=8301, qty=11)
    reserve(c, *args)
    view = page(x, 'handoff', {})
    (r,) = view['rows']
    assert r['count'] == 1 and args[0] not in str(r)
    form = body('handoff', r['token'])
    with pytest.raises(Hold):
        submit(x, 'handoff', view, dict(form, note_code='add text'))
    submit(x, 'handoff', view, form)
    data = c.execute("SELECT detail,order_id FROM parcel_lab_events WHERE kind='ticket'").fetchone()
    assert json.loads(data['detail']) == r['payload'] and data['order_id'] is None
    assert not page(x, 'handoff', {})['rows'][0]['token']
    with pytest.raises(Hold):
        submit(x, 'handoff', view, form)
    x.opts['handoff'] = False
    with pytest.raises(Hold):
        accept_local(x, r['payload'])


@pytest.mark.parametrize(
    'field,value',
    [
        ('workspace', 'woo-v1'),
        ('repository', 'other'),
        ('branch', 'main'),
        ('baseline', 'a' * 40),
        ('clean', False),
        ('clean', 1),
        ('command', 'deploy'),
    ],
)
def test_bind_workspace_uses_independent_observation(bench, field, value):
    from pilot_controls import validate_workspace

    x = configure(*bench[:2])
    payload = work_item(x, 'promise')
    observed = {k: payload[k] for k in ('workspace', 'repository', 'branch', 'baseline')}
    observed['clean'] = True
    ok = validate_workspace(x, payload, observed)
    assert ok['bound'] and ok['state'] == 'preview' and not ok['send'] and not ok['deploy']
    observed[field] = value
    with pytest.raises(Hold):
        validate_workspace(x, payload, observed)


def test_feature_off_still_allows_internal_reconciliation(bench):
    from pilot_controls import validate_workspace

    x = configure(*bench[:2])
    payload = work_item(x, 'promise')
    x.opts['handoff'] = False
    with pytest.raises(Hold):
        validate_workspace(x, payload, {})
    assert page(x, 'checkout', {})['eligible']
    assert not page(x, 'operations', {})['rows']
