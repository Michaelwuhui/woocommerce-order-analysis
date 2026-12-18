"""Dedicated disposable PG only. No external endpoints or worker tasks."""

import os
from concurrent.futures import ThreadPoolExecutor
from copy import deepcopy
from threading import Barrier

import pytest
import db_backend
from parcel_promise import Hold
from parcel_seed import seed, place, reviewed
from parcel_store import lab, reserve, release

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
    reviewed(db, ctx, wrong)
    assert reserve(db, *wrong)['reason'] == 'ownership'
    reviewed(db, ctx, args)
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
    if cz:
        fields.setdefault('uploaded_at', fields['accepted_at'])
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


@pytest.fixture()
def history(monkeypatch, ctx):
    from datetime import datetime, timezone
    from parcel_history import restore
    from parcel_cases import sample

    monkeypatch.setenv('WOO_SYNC_VERSION_SITES', '1,2')
    monkeypatch.setenv('WOO_PARCEL_HISTORY_GUARD', 'lab')

    def demo(woo=8801, site=1):
        return dict(
            sample(woo, site, mode='dpd'),
            status='completed',
            date_created_gmt='2020-02-01T12:00:00',
            date_modified_gmt='2020-02-03T02:00:00',
            date_created='2020-02-01T13:00:00',
            date_modified='2020-02-03T03:00:00',
        )

    def run(c, orders, site=1, approvals=None):
        return restore(
            c,
            site,
            ctx.cfg['sites'][str(site)],
            orders,
            start=datetime(2020, 2, 1, tzinfo=timezone.utc),
            end=datetime(2020, 2, 5, tzinfo=timezone.utc),
            approvals=approvals,
        )

    return demo, run


def approve(result, oid='1-8801'):
    return {oid: dict(token=result[oid]['token'], evidence='TEST-' + oid, confirmed=True)}


def test_missing_report_approval_and_quiet_replay(db, ctx, history):
    from sync_utils import upsert_orders_in_transaction

    item, run = history
    orders = [item()] * 10
    plans = run(db, orders)
    assert list(plans) == ['1-8801'] and plans['1-8801']['status'] == 'missing'
    assert scalar(db, "SELECT count(*) FROM orders WHERE id='1-8801'") == 0
    before = inventory(db)
    counts = lambda: [
        scalar(db, 'SELECT count(*) FROM ' + table)
        for table in (
            'order_notification_jobs',
            'oms_fulfillments',
            'rec_entries',
            'inv_movements',
            'parcel_notice_drafts',
        )
    ]
    original = counts()
    approvals = approve(plans)
    assert run(db, [dict(item(), total='299')], approvals=approvals)['1-8801']['reason'] == 'changed'
    assert run(db, orders, approvals=approvals) == {'1-8801': dict(status='restored')}
    assert run(db, orders, approvals=approvals) == {'1-8801': dict(status='existing')}
    assert scalar(db, "SELECT count(*) FROM orders WHERE id='1-8801'") == 1
    other = [item(site=2)]
    assert run(db, other, 2, approve(run(db, other, 2), '2-8801'))['2-8801']['status'] == 'restored'
    assert scalar(db, 'SELECT count(*) FROM orders WHERE woo_id=8801') == 2
    update = dict(item(), status='processing', date_modified_gmt='2020-02-04T02:00:00')
    for incoming, expected in [(item(), 'repeat'), (update, 'history')]:
        output = upsert_orders_in_transaction([incoming], db)
        assert output['version_skips'] == {'1-8801': expected}
        assert (
            output['written'] == 0
            and output['planning_candidates'] == []
            and output['version_note_ids'] == []
        )
    assert scalar(db, "SELECT status FROM orders WHERE id='1-8801'") == 'completed'
    assert counts() == original and inventory(db) == before


def test_history_cannot_reuse_evidence_by_changing_case(db, ctx, history):
    item, run = history
    first, second = [item(8801)], [item(8802)]
    assert run(db, first, approvals=approve(run(db, first)))['1-8801']['status'] == 'restored'
    reused = approve(run(db, second), '1-8802')
    reused['1-8802']['evidence'] = 'test-1-8801'
    assert run(db, second, approvals=reused)['1-8802']['reason'] == 'evidence'
    assert not scalar(db, "SELECT count(*) FROM orders WHERE id='1-8802'")


def test_missing_dates_conflicts_and_already_active_orders(db, ctx, history):
    item, run = history
    place(db, ctx, 8801, mode='dpd')
    rows = [
        item(),
        dict(item(8802), status='processing'),
        item(8803),
        dict(item(8803), total='900'),
        dict(item(8804), date_created_gmt='2020-02-05T00:00:00'),
        dict(item(8805), date_modified_gmt=None),
        dict(item(8806), order_key='synthetic-1-8801'),
    ]
    report = run(db, rows)
    assert [r.get('reason', r['status']) for r in report.values()] == [
        'existing',
        'unresolved',
        'conflict',
        'window',
        'missing',
        'identity',
    ]
    assert scalar(db, "SELECT status FROM orders WHERE id='1-8801'") == 'processing'
    with pytest.raises(Hold):
        run(db, [item(site=2)])
    with pytest.raises(Hold):
        run(db, [item()] * 251)


def test_parallel_import_and_sync_cannot_overwrite_each_other(db, ctx, history):
    from sync_utils import upsert_orders_in_transaction

    item, run = history
    oid = '1-8999'
    row = item(8999)
    approval = approve(run(db, [row]), oid)
    db.commit()

    def backfill(c):
        return run(c, [row], approvals=approval)[oid]['status']

    def newer(c):
        return upsert_orders_in_transaction(
            [dict(row, date_modified_gmt='2020-02-04T02:00:00', status='processing')], c
        )['written']

    result = race(backfill, newer, backfill)
    assert (
        result.count('restored') + result[1] == 1
        and scalar(db, 'SELECT count(*) FROM orders WHERE id=?', (oid,)) == 1
    )
    assert scalar(db, 'SELECT status FROM orders WHERE id=?', (oid,)) == (
        'processing' if result[1] else 'completed'
    )


def add_member(db):
    db.execute(
        """INSERT INTO users(id,name,username,password_hash,role,can_ship,can_view_shipping)
            VALUES (65,'Limited','limited','disabled','user',true,true)"""
    )
    db.execute('INSERT INTO user_site_permissions(user_id,site_id) VALUES(65,1)')
    db.execute(
        'INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view,can_ship) VALUES(65,61,true,true)'
    )


def test_notice_generation_and_render_require_every_group_member(db, ctx):
    from parcel_notices import draft, render

    args = place(db, ctx, 8600)
    a, b = reserve(db, *args)['refs']
    add_member(db)
    config = deepcopy(ctx.cfg)
    config['users'].append(65)
    db.execute("UPDATE sites SET manager='Limited' WHERE id=1")
    db.execute("UPDATE sites SET manager=(SELECT name FROM users WHERE id=1) WHERE id=2")
    audience = dict(
        channel='wecom', sites=[1, 2], audience='site_managers', existing=True, verified=True, members=[1, 65]
    )
    config['targets'] = {'team': audience}
    with pytest.raises(Hold):
        draft(db, config, args[0], 'team')
    db.execute(
        'INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view) VALUES (65,62,true)'
    )
    key = draft(db, config, args[0], 'team')
    assert {draft(db, config, args[0], 'team') for _ in range(3)} == {key}
    assert render(db, config, key) == dict(
        preview_only=True, channel='wecom', content=dict(order_id=args[0], status='reserved', packages=2)
    )
    assert scalar(db, 'SELECT count(*) FROM order_notification_jobs') == 0
    db.execute('UPDATE oms_warehouse_user_permissions SET can_view=false WHERE user_id=65')
    with pytest.raises(Hold):
        render(db, config, key)
    db.execute('UPDATE oms_warehouse_user_permissions SET can_view=true WHERE user_id=65')
    audience['members'] = [1]
    with pytest.raises(Hold):
        render(db, config, key)
    audience['members'] = [1, 65]
    db.execute("UPDATE sites SET manager='Changed' WHERE id=1")
    with pytest.raises(Hold, match='manager'):
        render(db, config, key)
    db.execute("UPDATE sites SET manager='Limited' WHERE id=1")
    check(db, args, receipt(ctx, b))
    with pytest.raises(Hold):
        render(db, config, key)
    assert draft(db, config, args[0], 'team') != key


@pytest.mark.parametrize(
    'override',
    [
        {'members': []},
        {'members': [1, 10]},
        {'members': [11]},
        {'members': [18]},
        {'members': [1, 1]},
        {'sites': [2]},
        {'channel': 'email'},
        {'channel': 'telegram'},
        {'channel': 'openbot'},
        {'existing': False},
        {'audience': 'internal'},
        {'verified': False},
        {'audience': 'public'},
    ],
)
def test_unverified_groups_and_external_targets_do_not_get_drafts(db, ctx, override):
    from parcel_notices import draft

    args = place(db, ctx, 8622)
    reserve(db, *args)
    db.execute("UPDATE sites SET manager=(SELECT name FROM users WHERE id=1) WHERE id=1")
    dest = dict(
        channel='wecom', sites=[1], audience='site_managers', existing=True, verified=True, members=[1]
    )
    cfg = dict(ctx.cfg, targets={'team': dict(dest, **override)})
    with pytest.raises(Hold):
        draft(db, cfg, args[0], 'team')
    assert not scalar(db, 'SELECT count(*) FROM parcel_notice_drafts')


def test_lot_discrepancy_blocks_files_debit_and_release(db, ctx):
    from parcel_preview import export

    args = place(db, ctx)
    a, b = reserve(db, *args)['refs']
    db.execute("UPDATE rec_sources SET reserved=0 WHERE order_id=? AND batch_id=502", (args[0],))
    before = inventory(db)
    with pytest.raises(Hold, match='quantity'):
        release(db, *args[:2])
    with pytest.raises(Hold, match='quantity'):
        export(db, actor(db), ctx.cfg, args[0], a, (10, 1500))
    with pytest.raises(Hold, match='quantity'):
        check(db, args, dispatch(receipt(ctx, b)))
    assert inventory(db) == before


def test_internal_hold_and_delivery_plan_are_visible_without_pii(db, ctx):
    from parcel_preview import preview

    args = place(db, ctx, mode='locker')
    db.execute("UPDATE orders SET meta_data='[]' WHERE id=?", (args[0],))
    assert reserve(db, *args)['status'] == 'hold'
    held = preview(db, actor(db), ctx.cfg, args[0])
    assert held['status'] == 'hold' and not held['parcels'] and 'address' not in str(held)
    another = place(db, ctx, 8099)
    _, b = reserve(db, *another)['refs']
    e = receipt(ctx, b, accepted_at='2026-12-17T15:00:01+08:00')
    check(db, another, e, 'timeout')
    assert preview(db, actor(db), ctx.cfg, another[0])['status'] == 'hold'
    check(db, another, e)
    data = preview(db, actor(db), ctx.cfg, another[0])
    assert str(data['parcels'][1]['planned_day']) == '2026-12-18'
    assert not data['parcels'][1]['download']


def test_active_warehouse_permission_required_for_each_file(db, ctx):
    from parcel_preview import export, preview

    args = place(db, ctx)
    a, b = reserve(db, *args)['refs']
    add_member(db)
    config = deepcopy(ctx.cfg)
    config['users'].append(65)
    db.execute(
        'INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view,can_ship) VALUES(65,62,true,false)'
    )
    employee = actor(db, 65)
    assert [i['download'] for i in preview(db, employee, config, args[0])['parcels']] == [True, False]
    assert export(db, employee, config, args[0], a, (10, 1500))[1] == 'xlsx'
    with pytest.raises(Hold):
        export(db, employee, config, args[0], b, (10, 1500))
    db.execute('UPDATE users SET can_ship=false WHERE id=65')
    with pytest.raises(Hold):
        export(db, employee, config, args[0], a, (10, 1500))


def test_same_line_split_quantity_across_two_parcels(db, ctx):
    from parcel_cases import sample

    row = sample(quantity=2)
    lines = row['shipping_lines']
    lines[0]['instance_id'] = 2
    for line in lines:
        line['v2_promise']['items'] = {'21': 1}
    args = place(db, ctx, shipping_lines=lines, line_items=row['line_items'][:1])
    args[2]['31'] = args[2]['32']
    a, b = reserve(db, *args)['refs']
    before = inventory(db)[1][1]
    one = receipt(ctx, a, service='inpost_home', pool=ctx.cz, account='lab-account', warehouse='CZ02')
    assert check(db, args, dispatch(one))['status'] == 'partially_shipped'
    assert inventory(db)[1] == (62, before - 1, 1, before - 1, 1)
    assert check(db, args, dispatch(receipt(ctx, b)))['status'] == 'shipped'
    assert inventory(db)[1] == (62, before - 2, 0, before - 2, 0)
    assert check(db, args, dispatch(one))['status'] == 'repeat'


def test_same_version_payment_dispute_cannot_silently_restore(db, history):
    demo, run = history
    assert (
        run(db, [demo(), dict(demo(), date_paid_gmt='2020-02-01T13:45:00')])['1-8801']['reason'] == 'conflict'
    )


def test_replay_does_not_unfreeze_after_shipment(db, ctx):
    args = place(db, ctx)
    a, b = reserve(db, *args)['refs']
    assert check(db, args, dispatch(receipt(ctx, b)))['status'] == 'partially_shipped'
    snapshot = inventory(db)
    args[2]['31']['grams'] += 10
    assert reserve(db, *args)['reason'] == 'frozen'
    assert inventory(db) == snapshot
    with pytest.raises(Hold):
        release(db, *args[:2])


def test_split_review_requires_payer_reviewer_and_unchanged_order(db, ctx):
    from parcel_store import approve_split

    add_member(db)
    args = place(db, ctx, reviewed_split=False)
    before = inventory(db)
    assert reserve(db, *args)['reason'] == 'split_review'
    for uid, party, ref, reason in [
        (1, None, 'LAB', 'freight_party'),
        (1, ctx.pool, 'LAB', 'freight_party'),
        (1, ctx.terms['our_party_id'], '', 'review_evidence'),
        (65, ctx.terms['our_party_id'], 'LAB', 'reviewer'),
    ]:
        with pytest.raises(Hold, match=reason):
            approve_split(db, *args, reviewer=actor(db, uid), freight_party=party, decision_ref=ref)
    assert scalar(db, 'SELECT count(*) FROM parcel_split_reviews WHERE order_id=?', args[:1]) == 0
    reviewed(db, ctx, args)
    db.execute("UPDATE orders SET date_modified_gmt='2026-12-17T02:03:00' WHERE id=?", args[:1])
    assert reserve(db, *args)['reason'] == 'split_review'
    assert inventory(db) == before
    assert scalar(db, 'SELECT count(*) FROM oms_fulfillments WHERE order_id=?', args[:1]) == 0
    reviewed(db, ctx, args)
    assert reserve(db, *args)['status'] == 'reserved'


@pytest.mark.parametrize(
    "change", [None, dict(confirmed=False), dict(routes=['62/inpost_home']), dict(evidence='')]
)
def test_split_warehouse_support_cannot_be_assumed(db, ctx, change):
    args = deepcopy(place(db, ctx, reviewed_split=False))
    packages = args[1]['packages']
    if change is None:
        del packages['cross_cod']
    else:
        packages['cross_cod'].update(change)
    before = inventory(db)
    assert reserve(db, *args)['reason'] == 'cross_capability'
    with pytest.raises(Hold, match='cross_capability'):
        reviewed(db, ctx, args)
    assert inventory(db) == before


def test_manual_portal_evidence_blocks_reservation_and_late_export(db, ctx):
    from pathlib import Path
    from parcel_preview import export

    first = place(db, ctx, mode='locker')
    second = place(db, ctx, woo=8002, mode='locker')
    (ref,) = reserve(db, *second)['refs']
    before = inventory(db)
    db._raw.execute((Path(__file__).resolve().parents[1] / 'sql/cz02_review_receipts.sql').read_text('utf8'))
    for oid in (first[0], second[0]):
        db.execute(
            """INSERT INTO cz02_review_receipts(account_key,warehouse_code,owner_key,
                    receipt_ref,revision,site_order_key,accepted_at,service,status,currency,evidence_ref)
                    VALUES ('lab-account','CZ02','huang_biao',?,1,?,now(),'inpost_locker','accepted','PLN','lab')""",
            ('portal-' + oid, oid),
        )
    assert reserve(db, *first)['reason'] == 'manual_upload'
    with pytest.raises(Hold, match='manual_upload'):
        export(db, actor(db), ctx.cfg, second[0], ref, (10, 1500))
    assert inventory(db) == before


@pytest.mark.parametrize(
    'change,reason',
    [
        (dict(portal_status=90, deliverTime='2026-12-17T09:30:00Z'), 'conflict'),
        (dict(portal_status=5, statusName='已发货'), 'conflict'),
        (dict(portal_status=60, statusName='退回'), 'conflict'),
        (dict(portal_status=60, dispatch_proof=None), 'proof'),
        (dict(portal_status=60, failMessage='lab'), 'conflict'),
        (dict(uploaded_at='2026-12-17T07:00:01Z'), 'time'),
        (dict(uploaded_at='2026-12-17T00:00:01Z'), 'time'),
    ],
)
def test_portal_time_or_state_conflict_blocks_dispatch(db, ctx, change, reason):
    args = place(db, ctx)
    _, ref = reserve(db, *args)['refs']
    snapshot = inventory(db)
    assert check(db, args, dispatch(receipt(ctx, ref), **change)) == dict(status='hold', reason=reason)
    assert inventory(db) == snapshot


def test_cutoff_uses_upload_not_acceptance_or_missing_time(db, ctx):
    args = place(db, ctx)
    _, ref = reserve(db, *args)['refs']
    event = receipt(ctx, ref, uploaded_at='2026-12-17T06:20:00Z', accepted_at='2026-12-17T07:10:00Z')
    assert check(db, args, event)['planned_day'] == '2026-12-17'
    assert check(db, args, dispatch(event, portal_status=60))['status'] == 'partially_shipped'
    other = place(db, ctx, woo=8002)
    _, ref = reserve(db, *other)['refs']
    assert check(db, other, receipt(ctx, ref, uploaded_at=None)) == dict(status='reserved', planned_day=None)


def test_two_sites_concurrently_claiming_one_manual_waybill(db, ctx, monkeypatch):
    from psycopg.errors import SerializationFailure

    from desk_cases import history, setup_desk
    from parcel_recovery import confirm_recovery, recovery

    monkeypatch.setenv('WOO_SYNC_VERSION_SITES', '1,2')
    monkeypatch.setenv('WOO_PARCEL_HISTORY_GUARD', 'lab')
    ready = Barrier(2)

    def claim(site):
        c = db_backend.connect()
        try:
            c._raw.execute('SET TRANSACTION ISOLATION LEVEL SERIALIZABLE')
            c.execute("SET LOCAL statement_timeout='6s'")
            c.execute("SET LOCAL lock_timeout='1s'")
            lab(c)
            desk = setup_desk(ctx)
            for woo in (96801, 96802):
                history(desk, woo, site=site, upload='shipped')
            for name in ('uploads', 'receipts'):
                desk['sites'][str(site)][name][1]['tracking'] = 'LAB-COMMON-WAYBILL'
            args = (c, actor(c), ctx.cfg, desk, site)
            preview = recovery(*args)
            assert preview['ready'] == 2
            keys = [r['token'] for r in preview['rows']]
            ready.wait(timeout=10)
            try:
                assert confirm_recovery(*args, keys) == 2
                c.commit()
                return site
            except (Hold, SerializationFailure) as error:
                c.rollback()
                if isinstance(error, Hold):
                    assert str(error) == 'changed'
                return None
        finally:
            c.close()

    with ThreadPoolExecutor(max_workers=2) as workers:
        results = list(workers.map(claim, [1, 2]))
    assert results.count(None) == 1
    winner = next(n for n in results if n)
    for table, key in (
        ('orders', 'id'),
        ('parcel_history', 'order_id'),
        ('parcel_history_dispatch', 'order_id'),
        ('parcel_desk_decisions', 'order_id'),
    ):
        rows = db.execute(
            f"SELECT {key} FROM {table} WHERE {key} IN ('1-96801','1-96802','2-96801','2-96802')"
        )
        assert {r[0] for r in rows} == {f'{winner}-96801', f'{winner}-96802'}


@pytest.mark.parametrize('first', ['history', 'receipt'])
def test_history_and_receipt_compete_for_one_waybill(db, ctx, monkeypatch, first):
    """Both readers pass their previews. A single unique key decides the commit."""
    from threading import Event

    import parcel_recovery
    import parcel_waybill
    from desk_cases import history, setup_desk
    from psycopg.errors import SerializationFailure

    monkeypatch.setenv('WOO_SYNC_VERSION_SITES', '1,2')
    monkeypatch.setenv('WOO_PARCEL_HISTORY_GUARD', 'lab')
    woo = 97811 if first == 'history' else 97821
    desk = setup_desk(ctx)
    history(desk, woo, upload='shipped')
    args = place(db, ctx, woo, 2)
    ref = reserve(db, *args)['refs'][1]
    event = dispatch(receipt(ctx, ref), tracking=f'TRK1{woo}')
    db.commit()
    both_ready = Barrier(2, timeout=8)
    committed = Event()
    real_claim = parcel_waybill.claim

    def overlap(c, key, **identity):
        current = 'history' if identity.get('history_order') else 'receipt'
        both_ready.wait()
        if current != first:
            assert committed.wait(timeout=8)
        return real_claim(c, key, **identity)

    monkeypatch.setattr(parcel_waybill, 'claim', overlap)
    monkeypatch.setattr(parcel_recovery, 'claim', overlap)

    def run(role):
        c = db_backend.connect()
        try:
            if role == 'history':
                c._raw.execute('SET TRANSACTION ISOLATION LEVEL SERIALIZABLE')
            lab(c)
            c.execute("SET LOCAL statement_timeout='6s'")
            if role == 'history':
                params = c, actor(c), ctx.cfg, desk, 1
                view = parcel_recovery.recovery(*params)
                assert view['ready'] == 1
                try:
                    assert parcel_recovery.confirm_recovery(*params, [view['rows'][0]['token']]) == 1
                except (SerializationFailure, Hold) as exc:
                    if isinstance(exc, Hold):
                        assert str(exc) == 'changed'
                    c.rollback()
                    return False
                success = True
            else:
                result = check(c, args, event)
                success = result['status'] == 'partially_shipped'
                if not success:
                    assert result == dict(status='hold', reason='duplicate')
            c.commit()
            if role == first:
                committed.set()
            return success
        finally:
            c.close()

    with ThreadPoolExecutor(max_workers=2) as pool:
        assert list(pool.map(run, ('history', 'receipt'))) == [first == 'history', first == 'receipt']
    assert scalar(db, 'SELECT count(*) FROM orders WHERE id=?', (f'1-{woo}',)) == int(first == 'history')
    assert scalar(
        db, "SELECT count(*) FROM inv_movements WHERE order_id=? AND movement_type='sale_out'", (args[0],)
    ) == int(first == 'receipt')
    assert scalar(
        db, 'SELECT count(*) FROM parcel_waybill_claims WHERE history_order=? OR parcel_ref=?',
        (f'1-{woo}', ref),
    ) == 1
    assert not scalar(db, 'SELECT count(*) FROM order_notification_jobs WHERE order_id=?', (args[0],))
