"""Local checkout preview and handoff. Never call a shop or create an order."""

from copy import deepcopy
import json
import pytest

from parcel_promise import Hold
from pilot_cases import guard, bench, body
from pilot_checkout import restore_delivery
from pilot_workbench import page, submit, context
from test_parcels_postgres import actor

pytestmark = guard


@pytest.mark.parametrize('layout', ['classic', 'blocks'])
@pytest.mark.parametrize('site', [1, 2])
@pytest.mark.parametrize('channel', ['door:1', 'door:2', 'lock:4'])
def test_restore_matching_target_and_protect_event_data(bench, site, layout, channel):
    c, ctx, _ = bench
    x = context(ctx.app, c, actor(c), site)
    shop = x.opts['shop']
    out = page(x, 'checkout', dict(layout=layout, q0='2', q1='1'))
    selected = next(r for r in out['options'] if r['rate'] == channel)
    submit(x, 'checkout', out, body('checkout', selected['token']))
    saved = c.execute("SELECT detail FROM parcel_lab_events WHERE kind='checkout'").fetchone()[0]
    for item in ('Test 99', 'LAB90K', '@example.invalid', '000000000'):
        assert item not in saved
    receipt = json.loads(saved)
    target = restore_delivery(site, x.rule, shop, receipt)
    if channel.startswith('door'):
        assert target['shipping']['address_1'] == 'Test 99' and target['meta_data'] == []
    else:
        assert target == dict(
            shipping={'country': 'PL'}, meta_data=[dict(key='_paczkomat_id', value='LAB90K')]
        )
    assert receipt['quantities'] == [[501, 3]]
    assert not c.execute('SELECT 1 FROM orders').fetchone()
    assert not c.execute('SELECT 1 FROM inv_stock WHERE reserved>0').fetchone()
    assert not c.execute('SELECT 1 FROM external_operations').fetchone()


@pytest.mark.parametrize(
    'changed', ['locker', 'address', 'site', 'version', 'rate', 'method', 'layout', 'cross']
)
def test_stale_selection_cannot_be_restored_or_applied(bench, changed):
    c, ctx, x = bench
    shop = x.opts['shop']
    quote = page(x, 'checkout', {})
    row = next(
        item for item in quote['options'] if item['rate'] == ('lock:4' if changed == 'locker' else 'door:1')
    )
    receipt = deepcopy(row['promise'])
    if changed == 'locker':
        shop['samples']['classic']['paczkomat_id'] = 'NEW90K'
    if changed == 'address':
        shop['samples']['classic']['shipping']['address_1'] = 'New sample 3'
    if changed == 'site':
        shop['order']['source'] = 'https://site2.invalid'
    if changed == 'version':
        shop['layouts']['classic']['delivery_version'] = '2.0.0'
    if changed == 'rate':
        shop['layouts']['classic']['rates']['door:1'] += 1
    if changed == 'method':
        x.rule['methods']['door:1'] = 'inpost_locker'
    if changed == 'layout':
        shop['samples']['classic']['shipping_address'] = {}
    site = 2 if changed == 'cross' else 1
    with pytest.raises(Hold):
        restore_delivery(site, x.rule, shop, receipt)
    with pytest.raises(Hold):
        other = context(ctx.app, c, actor(c), 2) if changed == 'cross' else x
        submit(other, 'checkout', page(other, 'checkout', {}), body('checkout', row['token']))
    assert not c.execute("SELECT 1 FROM parcel_lab_events").fetchone()


@pytest.mark.parametrize('layout', ['classic', 'blocks'])
@pytest.mark.parametrize('destination,count', [('both', 3), ('home', 2), ('locker', 1), ('neither', 0)])
def test_customer_view_exposes_only_payable_services(bench, layout, destination, count):
    c, ctx, x = bench
    out = page(x, 'customer', dict(layout=layout, destination=destination))
    assert set(out) == {'options', 'message'}
    assert len(out['options']) == count
    for item in out['options']:
        assert set(item) == {'service', 'fee', 'due', 'cod'}
        assert item['due'] == item['cod']
    assert not any(s in str(out) for s in ('LAB90K', 'Test 99', 'pool', 'stock', 'token', 'source'))
    assert not page(x, 'customer', {'q0': '10'})['options']
    assert not page(x, 'customer', {'q0': '0'})['options']


def test_preview_controls_and_locker_only_service(bench):
    c, ctx, x = bench
    x.rule['packages']['limits']['62']['inpost_locker']['points']['LAB90K']['cod'] = False
    form = dict(destination='locker', payment='cod')
    assert not page(x, 'customer', form)['options']
    prepaid = page(x, 'customer', dict(form, payment='card'))
    assert len(prepaid['options']) == 1 and prepaid['options'][0]['cod'] == '0.00'
    assert page(x, 'cart', form)['options'] == []
    with pytest.raises(Hold):
        page(x, 'cart', dict(form, address='bad'))
    for key in ('cart', 'customer'):
        with pytest.raises(Hold):
            submit(x, key, page(x, key, form), body(key, 'forged'))
    assert not c.execute("SELECT 1 FROM parcel_lab_events").fetchone()


def test_choices_do_not_survive_shortage_or_zero_buffer_information(bench):
    c, ctx, x = bench
    prev = page(x, 'checkout', {'q0': '5'})
    request = body('checkout', prev['options'][0]['token'])
    c.execute('UPDATE inv_stock SET reserved=9')
    assert not page(x, 'customer', {'q0': '5'})['options']
    with pytest.raises(Hold):
        submit(x, 'checkout', page(x, 'checkout', {'q0': '5'}), request)
    assert not c.execute('SELECT 1 FROM parcel_lab_events').fetchone()
