import pytest
from pilot_cases import guard, bench, body
from pilot_workbench import page, submit
from pilot_care import trace, apportion, money_trace
from parcel_promise import Hold
from parcel_seed import place
from parcel_store import reserve
from test_parcels_postgres import receipt, dispatch, check, scalar

pytestmark = guard


def care_example(c, ctx, x, woo=8001, state='returned'):
    x.opts['finance_reviewers'] = [1]
    args = place(c, ctx, woo, quantity=3)
    a, b = reserve(c, *args)['refs']
    assert check(c, args, dispatch(receipt(ctx, a), status='delivered'))['status'] == 'partially_shipped'
    assert check(c, args, dispatch(receipt(ctx, b)))['status'] == 'shipped'
    assert check(c, args, dispatch(receipt(ctx, b), revision=3, status=state))['status'] in (
        'exception',
        'delivered',
    )
    base = dict(ref=b, receipt='R-' + b, verified=True, batch=502, sku=501, qty=1, received=True)
    x.opts.setdefault('care', {})[args[0]] = dict(
        invoice=dict(goods={a: 11001, b: 13000}, discount=1, shipping=1, tax=0, proof='FEES'),
        receipts={
            b: dict(shipment='R-' + b, paid=13000, shipping=1200, service=300, unit='PLN', proof='FEE-' + b)
        },
        claims=[
            dict(base, kind=k, proof=k + '-' + b, amount=2000)
            for k in ('good', 'damaged', 'refund', 'replace')
        ],
    )
    return args[0], a, b


def take(x, kind):
    v = page(x, 'care', {})
    row = v['rows'][0]
    assert not row.get('error')
    action = next(a for a in row['parcels'][1]['actions'] if a.get('data', {}).get('kind') == kind)
    req = body('care', action['token'])
    submit(x, 'care', v, req)
    with pytest.raises(Hold):
        submit(x, 'care', page(x, 'care', {}), req)


def test_denied_by_default(bench):
    with pytest.raises(Hold):
        page(bench[-1], 'care', {})


def test_original_source_and_independent_receipts(bench):
    c, ctx, x = bench
    oid, a, b = care_example(c, ctx, x)
    first, second = trace(x, oid)['parcels']
    assert first['label'] == '已妥投' and first['money']['net'] == '待核'
    assert second['sources'][0]['batch'] == 502
    assert second['money']['cost'] == '6.00' and second['money']['net'] == '109.00'
    assert first['split']['discount'] == '0.00' and second['split']['discount'] == '0.01'
    assert second['split']['total'] == '130.00'
    assert not scalar(c, 'select count(*) from rec_entries')


def test_good_damaged_refund_and_replacement_are_separate(bench):
    c, ctx, x = bench
    care_example(c, ctx, x)
    for kind in ('good', 'damaged', 'replace', 'refund'):
        take(x, kind)
    assert scalar(c, 'select on_hand from inv_stock where warehouse_id=62') == 8
    assert scalar(c, 'select on_hand from inv_stock where warehouse_id=61') == 7
    assert scalar(c, 'select qty_remaining from inv_batches where id=502') == 8
    assert scalar(c, 'select returned from rec_sources where batch_id=502') == 2
    assert scalar(c, 'select count(*) from parcel_lab_events') == 4
    assert scalar(c, 'select count(*) from orders') == 1
    for table in ('rec_entries', 'order_notification_jobs', 'external_operations'):
        assert not scalar(c, 'select count(*) from ' + table)


@pytest.mark.parametrize(
    'issue', ['damaged', 'partial', 'no_goods', 'no_proof', 'too_much', 'unmatched', 'no_payment']
)
def test_block_unverified_claim(bench, issue):
    c, ctx, x = bench
    oid, a, b = care_example(c, ctx, x, state='refused' if issue == 'damaged' else 'returned')
    cfg = x.opts['care'][oid]
    claim = cfg['claims'][0]
    target = 0
    if issue == 'partial':
        claim['qty'] = 4
    if issue == 'no_goods':
        claim['received'] = False
    if issue == 'no_proof':
        claim['verified'] = False
    if issue == 'too_much':
        target = 2
        cfg['claims'][2]['amount'] = 13001
    if issue == 'unmatched':
        claim['receipt'] = 'other'
    if issue == 'no_payment':
        target = 2
        cfg['receipts'].clear()
    assert 'token' not in trace(x, oid)['parcels'][1]['actions'][target]
    assert not scalar(c, 'select count(*) from parcel_lab_events')


@pytest.mark.parametrize(
    'issue', ['wrong_order', 'wrong_cost', 'wrong_owner', 'reused', 'wrong_currency', 'bad_movement']
)
def test_mismatched_source_blocks(bench, issue):
    c, ctx, x = bench
    oid, a, b = care_example(c, ctx, x)
    cfg = x.opts['care'][oid]
    if issue == 'wrong_order':
        cfg['receipts'][b]['shipment'] = 'other'
    elif issue == 'wrong_cost':
        cfg['invoice']['shipping'] = 2
    elif issue == 'wrong_owner':
        cfg['claims'][0]['batch'] = 501
    elif issue == 'reused':
        cfg['claims'][0]['proof'] = cfg['claims'][1]['proof']
    elif issue == 'wrong_currency':
        cfg['receipts'][b]['unit'] = 'EUR'
    elif issue == 'bad_movement':
        c.execute("UPDATE inv_movements SET qty_delta=0 WHERE movement_type='sale_out'")
    assert page(x, 'care', {})['rows'][0]['error']
    assert not scalar(c, 'select count(*) from parcel_lab_events')


def test_fx_evidence_and_missing_cost():
    row = dict(unit_cost='2.50', currency='EUR', qty=2)
    paid = dict(paid=4000, service=100, shipping=100, unit='PLN', fx={'EUR/PLN': '4.00'}, proof='receipt1')
    assert money_trace([row], paid)['net'] == '待核'
    assert money_trace([row], dict(paid, fx_proof='FX-1'))['net'] == '18.00'
    assert money_trace([dict(row, unit_cost=None)], paid)['net'] == '待核'


def test_rounding_and_coupon_sum():
    order = {'payment_method': 'card', 'total': '29.99'}
    parcels = [dict(ref=k, cod=0) for k in 'ABC']
    out = apportion(
        order, parcels, dict(goods=dict(A=1000, B=1000, C=1000), discount=2, shipping=1, tax=0, proof='S')
    )
    assert sum(row['total'] for row in out.values()) == 2999
    assert [row['total'] for row in out.values()] == [1000, 999, 1000]
