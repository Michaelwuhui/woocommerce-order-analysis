import pytest
from pilot_cases import guard, bench, body
from pilot_workbench import page, submit, context
from parcel_promise import Hold
from parcel_seed import place
from parcel_store import reserve
from desk_cases import history
from parcel_recovery import recovery, confirm_recovery
from test_parcels_postgres import scalar, actor, add_member, check, receipt

pytestmark = guard


def offers(x, **kwargs):
    return {o['rate']: o for o in page(x, 'checkout', kwargs)['options']}


@pytest.mark.parametrize('layout', ['classic', 'blocks'])
@pytest.mark.parametrize(
    'address,expected',
    [
        ('home', {'door:1', 'door:2'}),
        ('locker', {'lock:4'}),
        ('both', {'door:1', 'door:2', 'lock:4'}),
        ('neither', set()),
    ],
)
def test_delivery_intersection(bench, layout, address, expected):
    c, ctx, x = bench
    data = offers(x, layout=layout, destination=address)
    assert {k for k, r in data.items() if r['allowed']} == expected
    assert 'Test 99' not in str(data) and 'LAB90K' not in str(data)


def test_cart_counts_once_and_safety(bench):
    c, ctx, x = bench
    r = offers(x, q0='6', q1='4')
    assert not any(o['allowed'] for o in r.values())
    assert r['door:1']['lanes'][0]['inventory'][0]['need'] == 10
    assert all(o['allowed'] for o in offers(x, q0='5', q1='4').values())
    assert not page(x, 'checkout', dict(q0='0'))['options']


@pytest.mark.parametrize(
    'problem',
    [
        'buffer',
        'mismatch',
        'carrier',
        'home',
        'missing',
        'tax',
        'stock',
        'mapping',
        'box',
        'gateway',
        'blocked',
    ],
)
def test_missing_data_does_not_make_promises(bench, problem):
    c, ctx, x = bench
    shop = x.opts['shop']
    if problem == 'buffer':
        shop['safety'].clear()
    elif problem == 'mismatch':
        c.execute('UPDATE inv_stock SET on_hand=15')
    elif problem == 'carrier':
        x.rule['warehouses']['61']['dpd_home'] = False
    elif problem == 'home':
        shop['samples']['classic']['shipping']['address_1'] = 'Inpost Locker 42'
    elif problem == 'missing':
        shop['samples']['classic'].clear()
    elif problem == 'tax':
        shop['tax'] = -100
    elif problem == 'stock':
        c.execute('DELETE FROM inv_stock WHERE warehouse_id=61')
    elif problem == 'mapping':
        c.execute('UPDATE inv_site_sku_map SET is_active=false WHERE site_id=1')
    elif problem == 'box':
        shop['box'] = [9900, 2, 3]
    elif problem == 'gateway':
        shop['layouts']['classic']['verified'] = False
    else:
        shop['layouts']['classic']['rates']['invalid:0'] = 1
    assert 'token' not in offers(x).get('door:1', {})


def test_payment_and_inventory_replay(bench):
    c, ctx, x = bench
    data = offers(x)['door:2']
    assert data['cost']['due'] == data['cost']['cod'] == '26.79'
    zero = offers(x, payment='card', q0='5')['lock:4']
    assert zero['cost']['cod'] == zero['cost']['fee'] == '0.00'
    req = body('checkout', data['token'])
    with pytest.raises(Hold):
        submit(x, 'checkout', page(x, 'checkout', {'q0': '2'}), req)
    submit(x, 'checkout', page(x, 'checkout', {}), req)
    with pytest.raises(Hold):
        submit(x, 'checkout', page(x, 'checkout', {}), req)
    c.execute('UPDATE inv_batches SET qty_remaining=7 WHERE id=502')
    c.execute('UPDATE inv_stock SET on_hand=7 WHERE warehouse_id=62')
    assert offers(x)['door:2']['token'] != data['token']
    with pytest.raises(Hold):
        submit(x, 'checkout', page(x, 'checkout', {}), req)
    assert scalar(c, 'select count(*) from parcel_lab_events') == 1
    assert not scalar(c, 'select count(*) from orders')
    assert not scalar(c, 'select sum(reserved) from inv_stock')
    assert not scalar(c, 'select count(*) from order_notification_jobs')


def test_site_separation(bench):
    c, ctx, x = bench
    other = context(ctx.app, c, actor(c), 2)
    assert offers(x)['door:2']['token'] != offers(other)['door:2']['token']
    ctx.cfg['users'].append(65)
    add_member(c)
    with pytest.raises(Hold):
        context(ctx.app, c, actor(c, 65), 2)


@pytest.mark.parametrize('value', ['-1', '1.5', 'NaN', ' 1', '1000', ''])
def test_bad_quantities(bench, value):
    with pytest.raises(Hold):
        offers(bench[2], q0=value)


def test_silent_import_and_notice_recheck(bench):
    c, ctx, x = bench
    history(ctx.desk, 8800)
    proof = recovery(c, x.user, ctx.cfg, ctx.desk, 1)['rows'][0]['token']
    confirm_recovery(c, x.user, ctx.cfg, ctx.desk, 1, [proof])
    args = place(c, ctx)
    a, b = reserve(c, *args)['refs']
    before = page(x, 'notice', {})
    assert before['rows'][1]['label'] == '静默跳过'
    first = before['rows'][0]
    assert first['token'] and 'example.invalid' not in str(first)
    req = body('notice', first['token'])
    submit(x, 'notice', before, req)
    view = page(x, 'notice', {})
    assert view['rows'][0]['label'] == '已演练'
    with pytest.raises(Hold):
        submit(x, 'notice', view, req)
    check(c, args, receipt(ctx, b))
    changed = page(x, 'notice', {})
    assert changed['rows'][0]['token'] != first['token']
    c.execute("UPDATE sites SET manager='Unknown' WHERE id=1")
    assert 'preview' not in page(x, 'notice', {})['rows'][0]
    assert scalar(c, 'SELECT count(*) FROM parcel_notice_drafts') == 1
    assert not scalar(c, 'SELECT count(*) FROM order_notification_jobs')
