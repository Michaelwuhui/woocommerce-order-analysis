import pytest
from parcel_cases import choice, config, sample
from parcel_promise import Hold, minor, promises, progress


def plan(row, rule=None, assign=None):
    rule = rule or config()['sites']['1']
    row = dict(row, id='1-8001')
    return promises(row, rule, assign or {'31': choice(), '32': choice(62)})


def test_grouped_checkout_is_exact_and_has_independent_destinations():
    a, b = plan(sample())
    assert a['cod'] == 11001 and b['cod'] == 13000
    assert a['target']['address'] == 'Test 99' and 'locker_code' not in a['target']
    assert b['target']['locker_code'] == 'LAB90K' and 'address' not in b['target']
    assert a['items'] == {'21': 1} and b['items'] == {'22': 1}
    assert [a['method'], b['method']] == ['door:1', 'lock:4']


@pytest.mark.parametrize('amount', [None, True, 1.2, 'NaN', 'Inf', '-1', '1.011', '1e2', '', '0.001'])
def test_bad_amounts_never_round_or_default_to_zero(amount):
    with pytest.raises(Hold):
        minor(amount)


@pytest.mark.parametrize(
    'bad',
    [
        'no_split',
        'no_split_cod',
        'no_mapping',
        'no_cod',
        'late',
        'extra_item',
        'missing_item',
        'over',
        'free',
        'missing',
        'consent',
        'wrong_service',
        'country',
        'bad_address',
        'incomplete',
        'amount',
        'size',
        'grams',
        'pool',
        'owner',
        'new',
        'refund',
        'unpaid',
        'mixed',
        'field',
        'duplicate',
        'same_key',
    ],
)
def test_uncertainty_stops_entire_order(bad):
    r = config()['sites']['1']
    o = sample()
    a = {'31': choice(), '32': choice(62)}
    d, l = o['shipping_lines']
    p = d['v2_promise']
    if bad == 'no_split':
        del r['packages']['split']
    if bad == 'no_split_cod':
        del r['packages']['split_cod']
    if bad == 'no_mapping':
        del r['methods']['lock:4']
    if bad == 'no_cod':
        r['warehouses']['62']['inpost_locker'] = False
    if bad == 'late':
        o['status'] = 'completed'
    if bad == 'extra_item':
        p['items']['42'] = 1
    if bad == 'missing_item':
        p['items'] = {}
    if bad == 'over':
        p['items']['21'] = 2
    if bad == 'free':
        p['cod'] = '0'
    if bad == 'missing':
        del l['v2_promise']
    if bad == 'consent':
        p['confirmed'] = False
    if bad == 'wrong_service':
        a['31'] = choice(62)
    if bad == 'country':
        p['shipping']['country'] = 'DE'
    if bad == 'bad_address':
        p['shipping']['address_1'] = 'Paczkomat 14'
    if bad == 'incomplete':
        p['shipping']['address_1'] = 'Street'
    if bad == 'amount':
        o['total'] = '240'
    if bad == 'size':
        a['31']['mm'][0] = 505
    if bad == 'grams':
        a['31']['grams'] = 3100
    if bad == 'pool':
        a['31']['pool'] = 'unknown'
    if bad == 'owner':
        r['cz02']['pool'] = 'unknown'
    if bad == 'new':
        r['packages']['limits']['61']['dpd_home']['max_cod'] = '110'
    if bad == 'refund':
        o['refunds'] = [{'id': 2}]
    if bad == 'unpaid':
        o['payment_method'] = 'card'
    if bad == 'mixed':
        o['set_paid'] = 1
    if bad == 'field':
        p['meta_data'] = [dict(key='_paczkomat_id', value='LAB90K')]
    if bad == 'duplicate':
        o['line_items'][1]['id'] = 21
    if bad == 'same_key':
        l['id'] = 31
    with pytest.raises(Hold):
        plan(o, r, a)


def test_verified_prepayment_and_home_delivery_do_not_inherit_cod_or_locker():
    item = sample(mode='home')
    item.update(payment_method='card', transaction_id='test-payment', date_paid_gmt='2026-12-17T01:56:00')
    (p,) = plan(item, assign={'31': choice(62)})
    assert (p['service'], p['cod']) == ('inpost_home', 0)
    assert 'locker_code' not in p['target']
    assert progress(['shipped', 'reserved']) == 'partially_shipped'
    assert progress(['accepted', 'reserved']) == 'reserved'
    assert progress(['shipped', 'returned']) == 'exception'


def test_whole_order_needs_matching_service_stock_and_approved_ranking():
    from parcel_promise import recommend_whole_order

    order = dict(sample(mode='dpd'), id='1-8001')
    order['line_items'].append(dict(order['line_items'][0], id=22))
    rule = config()['sites']['1']
    rule['warehouses']['63'] = {'dpd_home': True}
    limits = rule['packages']['limits']
    limits['63'] = {'dpd_home': dict(limits['61']['dpd_home'], pools=['approved'])}

    def offer(wid, pool, qty):
        return dict(assignments={'31': choice(wid, pool)}, available={'NOTEBOOK': qty})

    options = [offer(62, 'cz', 3), offer(61, 'local', 2), offer(63, 'approved', 1)]
    choose = lambda: recommend_whole_order(order, rule, options)
    assert choose()['warehouse'] == 61
    options[2]['available']['NOTEBOOK'] = 2
    with pytest.raises(Hold, match='priority'):
        choose()
    rule['packages']['pool_priority'] = {'pools': ['cz', 'approved', 'local'], 'approved_ref': 'LAB'}
    assert choose()['warehouse'] == 63
    options.reverse()
    assert choose()['warehouse'] == 63
    rule['packages']['pool_priority']['pools'] = ['local']
    with pytest.raises(Hold, match='priority'):
        choose()
    with pytest.raises(Hold, match='no_whole_order'):
        recommend_whole_order(order, rule, [offer(61, 'local', 1), offer(63, 'approved', 1)])
    with pytest.raises(Hold, match='split_review'):
        recommend_whole_order(sample(), rule, options)
