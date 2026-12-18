"""Dedicated disposable PG only. No external endpoints or worker tasks."""

import os
from concurrent.futures import ThreadPoolExecutor
from copy import deepcopy
from threading import Barrier

import pytest
import db_backend
from parcel_promise import Hold
from parcel_seed import seed, place
from parcel_store import lab, reserve, release, source, packages

pytestmark = pytest.mark.skipif(
    not (
        db_backend.is_postgres_backend()
        and os.getenv('WOO_DB_HOST') == '127.0.0.1'
        and os.getenv('WOO_DB_NAME_OVERRIDE') == 'woo_parcels_test_lab'
    ),
    reason='requires isolated loopback PostgreSQL parcels lab',
)


@pytest.fixture(scope='module')
def ctx():
    c = db_backend.connect()
    try:
        lab(c)
        data = seed(c)
        c.commit()
        return data
    finally:
        c.close()


@pytest.fixture
def db(ctx):
    c = db_backend.connect()
    try:
        lab(c)
        yield c
    finally:
        c.rollback()
        c.close()


def inventory(c):
    return [
        tuple(r)
        for r in c.execute(
            """SELECT s.warehouse_id,s.on_hand,s.reserved,b.qty_remaining,r.reserved
         FROM inv_stock s JOIN inv_batches b USING (warehouse_id,sku_id) JOIN rec_batches r ON r.batch_id=b.id
         WHERE s.sku_id=501 ORDER BY s.warehouse_id"""
        )
    ]


def scalar(c, sql, args=()):
    return c.execute(sql, args).fetchone()[0]


def race(*functions):
    barrier = Barrier(len(functions))

    def run(fn):
        c = db_backend.connect()
        try:
            lab(c)
            barrier.wait(timeout=10)
            r = fn(c)
            c.commit()
            return r
        finally:
            c.close()

    with ThreadPoolExecutor(max_workers=len(functions)) as pool:
        return list(pool.map(run, functions))


def test_full_reservation_replay_cancel_and_no_accounting(db, ctx):
    args = place(db, ctx)
    before = inventory(db)
    assert reserve(db, *args) == dict(status='reserved', refs=['LAB-1-8001-31', 'LAB-1-8001-32'])
    assert [reserve(db, *args)['status'] for _ in range(10)] == ['repeat'] * 10
    assert inventory(db) == [(61, 10, 1, 10, 1), (62, 10, 1, 10, 1)]
    assert scalar(db, 'SELECT count(*) FROM rec_entries') == 0
    assert release(db, *args[:2]) == 'cancelled'
    assert release(db, *args[:2]) == 'repeat'
    assert reserve(db, *args)['status'] == 'repeat'
    assert inventory(db) == before
    assert scalar(db, 'SELECT count(*) FROM inv_movements WHERE order_id=?', (args[0],)) == 4


def test_batch_shortage_rolls_back_the_other_warehouse_before_retry(db, ctx):
    args = place(db, ctx)
    db.execute('UPDATE inv_batches SET qty_remaining=0 WHERE id=502')
    assert reserve(db, *args) == dict(status='hold', reason='batch_or_contract')
    assert scalar(db, 'SELECT count(*) FROM inv_movements WHERE order_id=?', (args[0],)) == 0
    assert scalar(db, 'SELECT count(*) FROM parcel_choices WHERE order_id=?', (args[0],)) == 0
    assert scalar(db, 'SELECT reserved FROM inv_stock WHERE warehouse_id=61') == 0
    db.execute('UPDATE inv_batches SET qty_remaining=10 WHERE id=502')
    assert reserve(db, *args)['status'] == 'reserved'
    assert not scalar(db, 'SELECT count(*) FROM parcel_review WHERE order_id=?', (args[0],))


def test_cross_site_last_stock_and_simultaneous_replay(db, ctx):
    a = place(db, ctx, 8101, 1, 'dpd', 10, date_created_gmt='2026-11-01T02:00:00')
    b = place(db, ctx, 8101, 2, 'dpd', 10, date_created_gmt='2026-11-01T02:00:00')
    db.commit()
    outcomes = race(*[lambda c, x=x: reserve(c, *x)['status'] for x in (a, b, a, b, a, b)])
    assert sorted(outcomes) == ['hold'] * 3 + ['repeat'] * 2 + ['reserved']
    assert inventory(db)[0] == (61, 10, 10, 10, 10)
    winner = a if outcomes[0] != 'hold' else b
    assert release(db, *winner[:2]) == 'cancelled'
    db.commit()


def test_changed_version_and_wrong_pool_leave_reservation_frozen(db, ctx):
    args = place(db, ctx)
    wrong = deepcopy(args)
    wrong[1]['packages']['limits']['61']['dpd_home']['pools'] = [ctx.cz]
    wrong[2]['31']['pool'] = ctx.cz
    assert reserve(db, *wrong)['reason'] == 'ownership'
    assert reserve(db, *args)['status'] == 'reserved'
    db.execute("UPDATE orders SET status='cancelled' WHERE id=?", (args[0],))
    assert reserve(db, *args)['reason'] == 'changed'
    with pytest.raises(Hold):
        release(db, *args[:2])
    assert inventory(db)[0] == (61, 10, 1, 10, 1)


def test_foreign_activity_mapping_and_contract_fail_closed(db, ctx):
    args = place(db, ctx)
    db.execute('UPDATE inv_site_sku_map SET qty_per_item=2 WHERE site_id=1')
    assert reserve(db, *args)['reason'] == 'mapping'
    db.execute("INSERT INTO inv_order_state(order_id,inv_state) VALUES (?,'reserved')", (args[0],))
    assert reserve(db, *args)['reason'] == 'prior_activity'
    db.execute("DELETE FROM rec_orders WHERE order_id=?", (args[0],))
    assert reserve(db, *args)['reason'] == 'ownership'


def actor(c, uid=1):
    from types import SimpleNamespace

    r = c.execute('SELECT id,name,username,role FROM users WHERE id=?', (uid,)).fetchone()
    return SimpleNamespace(**dict(r), is_authenticated=True)


def test_export_files_are_package_specific_and_recheck_revocation(db, ctx):
    from openpyxl import load_workbook
    from parcel_preview import export, preview

    args = place(db, ctx)
    refs = reserve(db, *args)['refs']
    admin = actor(db)
    values = preview(db, admin, ctx.cfg, args[0])
    assert values['total_cod'] == '240.01' and 'example.invalid' not in str(values)

    def read(ref, user=admin):
        return export(db, user, ctx.cfg, args[0], ref, (10, 1500))

    data, ext, _ = read(refs[0])
    assert ext == 'xlsx'
    book = load_workbook(data)
    sheet = book['下单模板']
    assert sheet.max_row == 2 and sheet['T2'].value == 110.01 and sheet['A2'].value == refs[0]
    assert sheet['H2'].value == 'Test 99' and 'LAB90K' not in str(list(sheet.values))
    book.close()
    out, ext, _ = read(refs[1])
    raw = out.getvalue().decode()
    assert ext == 'txt' and raw.endswith(';' + refs[1] + ';130;LAB90K') and 'Test 99' not in raw
    with pytest.raises(Hold):
        read('LAB-2-8001-32')
    with pytest.raises(Hold):
        export(db, admin, ctx.cfg, args[0], refs[0], (2, 1500))
    db.execute("INSERT INTO user_site_exclusions(user_id,site_id) VALUES (1,1)")
    with pytest.raises(Hold):
        read(refs[0])
    assert inventory(db)[1] == (62, 10, 1, 10, 1)


def test_home_is_preview_only_and_no_duplicate_or_modified_export(db, ctx):
    from parcel_preview import export
    import json

    args = place(db, ctx, mode='home')
    (ref,) = reserve(db, *args)['refs']

    def read():
        return export(db, actor(db), ctx.cfg, args[0], ref, (10, 1500))

    data, ext, _ = read()
    obj = json.loads(data.getvalue())
    assert (
        ext == 'preview.json'
        and obj['preview_only']
        and obj['address'] == 'Test 99'
        and 'locker_code' not in obj
    )
    place(db, ctx, 8050, mode='dpd')
    with pytest.raises(Hold, match='duplicate'):
        read()
    db.execute("UPDATE parcel_choices SET cod_minor=0 WHERE ref=?", (ref,))
    with pytest.raises(Hold, match='changed'):
        read()


def test_two_parcels_same_warehouse_share_native_fulfillment(db, ctx):
    from parcel_cases import sample

    row = sample()
    lines = row['shipping_lines']
    lines[0]['instance_id'] = 2
    oid, rule, a = place(db, ctx, shipping_lines=lines)
    a['31'] = a['32']
    assert reserve(db, oid, rule, a)['status'] == 'reserved'
    assert scalar(db, 'SELECT count(*) FROM oms_fulfillments WHERE order_id=?', (oid,)) == 1
    assert scalar(db, 'SELECT count(*) FROM parcel_choices WHERE order_id=?', (oid,)) == 2
    assert inventory(db)[1] == (62, 10, 2, 10, 2)
    assert release(db, oid, rule) == 'cancelled'


def receipt(ctx, ref, **kw):
    cz = ref.endswith('-32')
    fields = dict(
        account='lab-account' if cz else 'local-dpd',
        warehouse='CZ02' if cz else '61',
        pool=ctx.cz if cz else ctx.pool,
        order_id=ref[4:].rsplit('-', 1)[0],
        reference=ref,
        service='inpost_locker' if cz else 'dpd_home',
        receipt='R-' + ref,
        evidence='receipt-proof',
        currency='PLN',
        cod='130.00' if cz else '110.01',
        revision=1,
        accepted_at='2026-12-17T07:00:00Z',
        status='accepted',
    )
    fields.update(kw)
    return fields


def dispatch(e, **kw):
    return dict(
        dict(
            e,
            status='shipped',
            revision=2,
            tracking='T-' + e['reference'],
            dispatch_proof='scan-' + e['reference'],
            dispatched_at='2026-12-17T09:30:00Z',
        ),
        **kw
    )


def sandbox(event, code=200):
    from flask import Flask

    server = Flask(__name__)
    server.testing = True

    @server.get('/mock/cz02/receipts/<ref>')
    def lookup(ref):
        if code == 'timeout':
            raise TimeoutError('TEST')
        return dict(ok=True, data=event), code

    return server.test_client()


def check(c, args, event, code=200):
    from datetime import datetime, timezone
    from parcel_receipts import poll_cz02, observe

    now = datetime(2026, 12, 18, tzinfo=timezone.utc)
    oid, rule = args[:2]
    ref = event['reference']
    if ref.endswith('-32'):
        return poll_cz02(c, sandbox(event, code), oid, ref, rule, now=now)
    return observe(c, oid, ref, rule, event, now=now)


def test_receipt_contract_partial_dispatch_delivery_and_return_are_not_payment(db, ctx):
    args = place(db, ctx)
    a, b = reserve(db, *args)['refs']
    e = receipt(ctx, b)
    assert check(db, args, e) == dict(status='reserved', planned_day='2026-12-17')
    assert inventory(db)[1] == (62, 10, 1, 10, 1)
    with pytest.raises(Hold):
        release(db, *args[:2])
    assert check(db, args, dispatch(e))['status'] == 'partially_shipped'
    assert check(db, args, e)['status'] == 'stale'
    assert check(db, args, dispatch(e))['status'] == 'repeat'
    assert inventory(db) == [(61, 10, 1, 10, 1), (62, 9, 0, 9, 0)]
    assert check(db, args, dispatch(receipt(ctx, a)))['status'] == 'shipped'
    assert check(db, args, dispatch(e, status='delivered', revision=3))['status'] == 'shipped'
    assert check(db, args, dispatch(receipt(ctx, a), status='delivered', revision=3))['status'] == 'delivered'
    assert check(db, args, dispatch(e, status='returned', revision=4))['status'] == 'exception'
    assert inventory(db) == [(61, 9, 0, 9, 0), (62, 9, 0, 9, 0)]
    assert scalar(db, 'SELECT count(*) FROM rec_entries') == 0
    assert (
        scalar(
            db, "SELECT count(*) FROM inv_movements WHERE order_id=? AND movement_type='sale_out'", (args[0],)
        )
        == 2
    )
    assert scalar(db, 'SELECT status FROM orders WHERE id=?', (args[0],)) == 'processing'


@pytest.mark.parametrize('code', ['timeout', 301, 404, 503])
def test_timeout_freezes_both_exports_then_read_only_query_recovers(db, ctx, code):
    args = place(db, ctx)
    a, b = reserve(db, *args)['refs']
    e = receipt(ctx, b, accepted_at='2026-12-17T15:00:01+08:00')
    assert check(db, args, e, code) == dict(status='hold', reason='unavailable')
    with pytest.raises(Hold, match='unknown'):
        release(db, *args[:2])
    assert check(db, args, e) == dict(status='reserved', planned_day='2026-12-18')
    assert scalar(db, 'SELECT count(*) FROM parcel_checks') == 0


@pytest.mark.parametrize(
    'field,value',
    [
        ('order_id', '2-8001'),
        ('account', 'other'),
        ('warehouse', 'HU01'),
        ('pool', 'other'),
        ('service', 'inpost_home'),
        ('cod', '130.01'),
        ('currency', 'EUR'),
        ('accepted_at', '2026-12-17T15:00:00'),
        ('accepted_at', '2030-12-17T15:00:00Z'),
        ('revision', True),
        ('status', 'paid'),
        ('dispatch_proof', ''),
        ('tracking', None),
        ('evidence', ''),
        ('dispatched_at', '2026-12-16T15:00:00Z'),
    ],
)
def test_ambiguous_receipt_no_deduction(db, ctx, field, value):
    args = place(db, ctx)
    _, b = reserve(db, *args)['refs']
    assert check(db, args, dispatch(receipt(ctx, b), **{field: value}))['status'] == 'hold'
    assert inventory(db)[1] == (62, 10, 1, 10, 1)
    with pytest.raises(Hold):
        release(db, *args[:2])


@pytest.mark.parametrize(
    'bad', ['same_version', 'new_tracking', 'new_receipt', 'earlier_state', 'other_proof']
)
def test_receipts_cannot_rebind_or_rewind(db, ctx, bad):
    args = place(db, ctx)
    _, b = reserve(db, *args)['refs']
    e = dispatch(receipt(ctx, b))
    assert check(db, args, e)['status'] == 'partially_shipped'
    change = dict(
        same_version={'evidence': 'changed', 'revision': 2},
        new_tracking={'tracking': 'NEW'},
        new_receipt={'receipt': 'OTHER'},
        earlier_state={'status': 'accepted', 'dispatched_at': None, 'dispatch_proof': None},
        other_proof={'dispatch_proof': 'CHANGED'},
    )[bad]
    assert check(db, args, dict(dict(e, revision=3), **change))['status'] == 'hold'
    assert inventory(db)[1] == (62, 9, 0, 9, 0)
    assert scalar(db, 'SELECT status FROM oms_shipments WHERE id=?', (b,)) == 'shipped'


def test_shared_receipt_or_tracking_is_quarantined(db, ctx):
    a = place(db, ctx)
    b = place(db, ctx, 8002)
    d = place(db, ctx, 8003)
    events = [dispatch(receipt(ctx, reserve(db, *args)['refs'][1])) for args in (a, b, d)]
    assert check(db, a, events[0])['status'] == 'partially_shipped'
    assert check(db, b, dict(events[1], receipt=events[0]['receipt']))['reason'] == 'duplicate'
    assert check(db, d, dict(events[2], tracking=events[0]['tracking']))['reason'] == 'duplicate'
    assert inventory(db)[1] == (62, 9, 2, 9, 2)


def test_cz02_inpost_home_and_concurrent_dispatch_debit_once(db, ctx):
    args = place(db, ctx, 8205, mode='home', date_created_gmt='2026-11-01T00:00:00')
    (ref,) = reserve(db, *args)['refs']
    db.commit()
    event = dispatch(
        receipt(
            ctx,
            ref,
            account='lab-account',
            warehouse='CZ02',
            pool=ctx.cz,
            service='inpost_home',
            cod='240.01',
        )
    )
    from parcel_receipts import poll_cz02
    from datetime import datetime, timezone

    def poll(c):
        return poll_cz02(
            c, sandbox(event), args[0], ref, args[1], now=datetime(2026, 12, 18, tzinfo=timezone.utc)
        )['status']

    assert sorted(race(*([poll] * 5))) == ['repeat'] * 4 + ['shipped']
    assert inventory(db)[1] == (62, 9, 0, 9, 0)
    assert (
        scalar(
            db, "SELECT count(*) FROM inv_movements WHERE order_id=? AND movement_type='sale_out'", (args[0],)
        )
        == 1
    )
