import json
import pytest

from pilot_cases import guard, bench, body
from pilot_workbench import page, submit, context
from parcel_promise import Hold
from test_pilot_care import care_example, take
from test_pilot_controls import configure, limit
from test_parcels_postgres import actor

pytestmark = guard


def quote(x, **params):
    return {o['rate']: o for o in page(x, 'checkout', params)['options']}


@pytest.mark.parametrize(
    'failure', ['tare', 'capacity', 'packing', 'verification', 'weight', 'channel', 'gateway', 'delivery']
)
def test_incomplete_manifest(bench, failure):
    c, ctx, x = bench
    profile = x.opts['shop']['layouts']['classic']
    packing = x.opts['shop']['packing']
    if failure == 'tare':
        packing['tare_grams'] = False
    if failure == 'capacity':
        packing['capacity'] = 1
    if failure == 'packing':
        packing['proof'] = ''
    if failure == 'verification':
        packing['verified'] = 1
    if failure == 'weight':
        packing['tare_grams'] = 2900
    if failure == 'channel':
        profile['pay_by_rate'].pop('door:1')
    if failure == 'delivery':
        profile['delivery_version'] = ''
    if failure == 'gateway':
        profile['gateway_version'] = None
    assert not any(r.get('token') for r in quote(x, q0='1', q1='1').values())


def test_rate_specific_payment_and_frozen_quote(bench):
    c, ctx, x = bench
    info = x.opts['shop']['layouts']['classic']
    prev = quote(x)['door:1']
    info['pay_by_rate']['door:1'] = ['card']
    assert 'token' not in quote(x)['door:1']
    assert quote(x)['door:2']['allowed']
    assert quote(x, payment='card')['door:1']['allowed']
    with pytest.raises(Hold):
        submit(x, 'checkout', page(x, 'checkout', {}), body('checkout', prev['token']))
    v = page(x, 'checkout', {})
    submit(x, 'checkout', v, body('checkout', quote(x)['door:2']['token']))
    d = json.loads(c.execute("SELECT detail FROM parcel_lab_events WHERE kind='checkout'").fetchone()[0])
    assert d['grams'] == 145 and d['packing_proof'] == 'BOX-SAMPLE-01'
    assert d['candidates'] == [dict(pool=ctx.cz, warehouse=62)]
    assert d['stock_hash'] and d['profile_hash'] and 'Test 99' not in str(d)


def test_finance_only_link_and_scope(bench):
    c, ctx, _ = bench
    x = configure(c, ctx)
    care_example(c, ctx, x)
    limit(x, 'view')
    view = page(x, 'operations', {})
    assert view['finance_holds'] == 1 and view['limits'] == 1
    member = context(ctx.app, c, actor(c, 65), 1)
    other = page(member, 'operations', {})
    assert 'limits' not in other and 'finance_holds' not in other


@pytest.mark.parametrize('issue', ['proof', 'paid', 'unmatched_claim', 'unmatched_receipt'])
def test_changed_refund_evidence(bench, issue):
    c, ctx, x = bench
    oid, a, b = care_example(c, ctx, x)
    take(x, 'refund')
    d = json.loads(c.execute("SELECT detail FROM parcel_lab_events WHERE kind='aftercare'").fetchone()[0])
    assert d['original'][0]['batch'] == 502 and d['dispatch'] and d['payment_proof']
    assert d['limit'] == 13000 and d['amount'] == 2000 and d['settled'] == 0 and d['party'] == 'pending'
    cfg = x.opts['care'][oid]
    if issue == 'proof':
        cfg['receipts'][b]['proof'] = 'changed'
    if issue == 'paid':
        cfg['receipts'][b]['paid'] = 1999
    if issue == 'unmatched_claim':
        cfg['claims'][0]['ref'] = 'zzz'
    if issue == 'unmatched_receipt':
        cfg['receipts']['zzz'] = dict(cfg['receipts'][b], proof='extra')
    assert page(x, 'care', {})['rows'][0]['error']


def test_partial_collect_keeps_known_facts(bench):
    c, ctx, x = bench
    oid, a, b = care_example(c, ctx, x)
    x.opts['care'][oid]['receipts'][b]['paid'] = 8000
    info = page(x, 'care', {})['rows'][0]['parcels'][1]
    assert '差异' in info['exception'] and info['money']['paid'] == '80.00'


@pytest.mark.parametrize('missing', ['unknown', 'inactive', 'country', 'proof', 'cod', 'currency', 'cap'])
def test_point_capability_checked_even_with_warehouse_cod(bench, missing):
    from parcel_seed import place
    from parcel_store import reserve

    c, ctx, x = bench
    before = quote(x)['lock:4']
    assert before['allowed']

    def restrict(r):
        points = r['packages']['limits']['62']['inpost_locker']['points']
        point = points['LAB90K']
        if missing == 'unknown':
            points.clear()
        if missing == 'inactive':
            point['active'] = False
        if missing == 'country':
            point['country'] = 'CZ'
        if missing == 'proof':
            point['proof'] = ''
        if missing == 'cod':
            point['cod'] = False
        if missing == 'currency':
            point['currency'] = 'EUR'
        if missing == 'cap':
            point['max_cod'] = '10.00'

    restrict(x.rule)
    assert 'token' not in quote(x)['lock:4']
    assert quote(x)['door:2']['allowed']
    with pytest.raises(Hold):
        submit(x, 'checkout', page(x, 'checkout', {}), body('checkout', before['token']))
    assert quote(x, payment='card')['lock:4']['allowed'] == (missing in ['cod', 'currency', 'cap'])
    args = place(c, ctx, mode='locker')
    restrict(args[1])
    assert reserve(c, *args)['status'] == 'hold'
    assert not c.execute('SELECT 1 FROM inv_stock WHERE reserved>0').fetchone()


def test_locker_limit_inclusive_and_rechecked_before_release(bench):
    c, ctx, x = bench
    point = x.rule['packages']['limits']['62']['inpost_locker']['points']['LAB90K']
    point['max_cod'] = '25.79'
    assert quote(x)['lock:4']['allowed']
    point['max_cod'] = '25.78'
    assert not quote(x)['lock:4']['allowed']
    assert quote(x, payment='card')['lock:4']['allowed']
