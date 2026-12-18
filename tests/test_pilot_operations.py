from datetime import datetime
import pytest

from pilot_cases import guard, bench, body
from pilot_workbench import page, submit
from pilot_operations import schedule
from parcel_seed import place
from parcel_store import reserve, source
from parcel_promise import Hold, digest
from test_parcels_postgres import scalar, check, receipt, dispatch

pytestmark = guard


def test_ignore_unscoped_rows_without_suppressing_authorized_orders(bench):
    c, ctx, x = bench
    args, a, b = planned(c, ctx, x)
    c.execute("INSERT INTO warehouses(id,name,code,country) VALUES(83,'Outside','OUT83','CZ')")
    c.execute(
        """INSERT INTO orders(id,woo_id,source,warehouse_id) VALUES
        ('1-1900',NULL,'https://site1.invalid',NULL),
        ('2-9999',9999,'https://site1.invalid',NULL),
        ('1-3000',3000,'https://site1.invalid',83)"""
    )
    for section in ('operations', 'notice'):
        result = page(x, section, {})
        assert [r['oid'] for r in result['rows']] == [args[0]]
        assert not any(n in str(result) for n in ('1-1900', '2-9999', '1-3000'))


def current(x):
    return page(x, 'operations', {})['rows'][0]


def planned(c, ctx, x):
    args = place(c, ctx)
    a, b = reserve(c, *args)['refs']
    x.opts['unsubmitted'] = {args[0]: dict(source=digest(source(c, args[0], args[1])[1]), proof='NIL-1')}
    return args, a, b


@pytest.mark.parametrize(
    'clock,created,day,open_now',
    [
        ('09:15:00', '01:00:00', '2026-12-17', False),
        ('14:00:00', '04:00:00', '2026-12-17', True),
        ('14:20:59', '04:00:00', '2026-12-17', True),
        ('14:21:00', '04:00:00', '2026-12-18', False),
        ('14:01:00', '04:00:01', '2026-12-18', False),
        ('15:00:00', '04:00:00', '2026-12-18', False),
    ],
)
def test_manual_windows(clock, created, day, open_now):
    info = schedule('2026-12-17T' + created, datetime.fromisoformat('2026-12-17T' + clock + '+08:00'))
    assert info['day'] == day and info['window'] is open_now


@pytest.mark.parametrize('reason', ['cancel', 'edit', 'supply'])
def test_release_with_proof_is_not_shop_cancellation(bench, reason):
    c, ctx, x = bench
    args, a, b = planned(c, ctx, x)
    req = body('release', current(x)['release'], reason=reason, reference='AP-1')
    assert scalar(c, 'select sum(reserved) from inv_stock') == 2
    submit(x, 'operations', page(x, 'operations', {}), req)
    assert scalar(c, 'select sum(reserved) from inv_stock') == 0
    assert scalar(c, 'select status from orders') == 'processing'
    assert current(x)['label'] == '已解除预留'
    with pytest.raises(Hold):
        submit(x, 'operations', page(x, 'operations', {}), req)
    assert scalar(c, 'select count(*) from parcel_lab_events') == 1
    assert not scalar(c, 'select count(*) from external_operations')


@pytest.mark.parametrize('reason', ['receipt', 'changed', 'upload', 'missing', 'tracking', 'blocked'])
def test_do_not_release_without_original_evidence(bench, reason):
    c, ctx, x = bench
    args, a, b = planned(c, ctx, x)
    req = body('release', current(x)['release'], reason='supply', reference='AP-1')
    if reason == 'receipt':
        check(c, args, receipt(ctx, b))
    elif reason == 'tracking':
        c.execute("UPDATE oms_shipments SET tracking_number='NEW' WHERE id=?", (b,))
    elif reason == 'changed':
        c.execute("UPDATE orders SET total='123.00'")
    elif reason == 'upload':
        x.cfg['uploads'].append(
            dict(oid=args[0], account='lab-account', warehouse='CZ02', reference='ONE8001', tracking='T')
        )
    elif reason == 'missing':
        x.opts['unsubmitted'].clear()
    else:
        req['reference'] = ''
    with pytest.raises(Hold):
        submit(x, 'operations', page(x, 'operations', {}), req)
    assert scalar(c, 'select sum(reserved) from inv_stock') == 2


def test_writeback_requires_dispatch_and_time(bench):
    c, ctx, x = bench
    args, a, b = planned(c, ctx, x)
    base = receipt(ctx, b)
    check(c, args, dict(base, status='picking', tracking='T-' + b, portal_status=10))
    assert not any('token' in part for part in current(x)['parts'])
    assert (
        check(c, args, dispatch(base, portal_status=60, carrier_phase='awaiting_scan'))['status']
        == 'partially_shipped'
    )
    x.opts['as_of'] = '2026-12-18T01:59:59Z'
    assert 'token' not in current(x)['parts'][1]
    x.opts['as_of'] = '2026-12-18T02:00:00Z'
    items = current(x)['parts']
    assert 'token' not in items[0] and items[1]['scan']
    req = body('writeback', items[1]['token'], reference='WB-1')
    submit(x, 'operations', page(x, 'operations', {}), req)
    with pytest.raises(Hold):
        submit(x, 'operations', page(x, 'operations', {}), req)
    assert scalar(c, 'select count(*) from parcel_lab_events') == 1
    assert (
        scalar(
            c,
            "select count(*) from oms_shipments where woo_sync_status='disabled' and notification_status='disabled'",
        )
        == 2
    )
    assert not scalar(c, 'select count(*) from order_notification_jobs')
    assert 'T-' + b not in str(items)


@pytest.mark.parametrize('problem', ['prior', 'changed', 'body', 'duplicate', 'no_code', 'manual'])
def test_manual_references_and_corruption(bench, problem):
    c, ctx, x = bench
    args, a, b = planned(c, ctx, x)
    assert (
        check(c, args, dispatch(receipt(ctx, b), **({} if problem == 'no_code' else {'portal_status': 60})))[
            'status'
        ]
        == 'partially_shipped'
    )
    if problem in ('prior', 'changed'):
        x.opts['already_written'] = {b: 'T-' + b if problem == 'prior' else 'CHANGED'}
    elif problem == 'body':
        c.execute("UPDATE parcel_observations SET body_hash='stale'")
    elif problem == 'duplicate':
        c.execute('UPDATE oms_shipments SET tracking_number=? WHERE id=?', ('T-' + b, a))
    elif problem == 'manual':
        x.cfg['receipts'].append(
            dict(oid=args[0], account='lab-account', warehouse='CZ02', reference='ONE8001')
        )
    assert not any('token' in part for part in current(x)['parts'])
