"""Fresh isolated PostgreSQL only. Fake provider and independently committed OMS connections."""

from concurrent.futures import ThreadPoolExecutor
from datetime import timedelta
import os
from threading import Barrier

import pytest
import requests

import db_backend
from cz02_api import INVOICE, STOCK, STATUS, TRACKS
from cz02_cases import NOW, POINTS, PREFIXES, Portal, catalogue
from cz02_pilot import Cz02Pilot
from parcel_cases import sample
from parcel_preview import export, preview
from parcel_promise import Hold
from parcel_seed import place
from parcel_store import reserve, release
from test_parcels_postgres import actor, ctx, db, inventory, scalar

pytestmark = pytest.mark.skipif(
    not (
        db_backend.is_postgres_backend()
        and os.getenv('WOO_DB_HOST') == '127.0.0.1'
        and os.getenv('WOO_DB_NAME_OVERRIDE') == 'woo_preview_test_synthetic'
    ),
    reason='requires isolated loopback PostgreSQL CZ02 lab',
)


def setup_order(db, ctx, woo, mode='home'):
    details = sample(woo, mode=mode)
    billing = dict(
        details['billing'],
        phone=f'{woo:09d}',
        email=f'order{woo}@example.invalid',
        first_name='Demo',
        last_name='Buyer',
    )
    overrides = dict(billing=billing)
    if mode == 'home':
        overrides['shipping'] = dict(details['shipping'], address_1='Test ' + str(woo))
    args = place(db, ctx, woo, mode=mode, **overrides)
    ref = reserve(db, *args)['refs'][-1]
    user = actor(db)
    db.commit()
    remote = Portal()
    pilot = Cz02Pilot(
        connect=db_backend.connect,
        api=remote.client(),
        config=ctx.cfg,
        prefixes=PREFIXES,
        catalog=catalogue(),
        points=POINTS,
        thresholds=(10, 1500),
        clock=lambda: NOW,
    )
    return pilot, remote, (user, args[0], ref)


def test_committed_claim_before_post_double_click_then_delivery_and_return(db, ctx):
    pilot, remote, order = setup_order(db, ctx, 9201)
    plan = pilot.review(*order)
    assert 'phone' not in str(plan) and 'example.invalid' not in str(plan)
    assert plan['invoice'] == 'ONE9201' and plan['units'] == 1 and plan['cod_pln'] == '240.01'
    gate = Barrier(2, timeout=8)

    def sync_preflight():
        gate.wait()
        return []

    remote.responses[TRACKS] = sync_preflight

    def create_once():
        with pilot.transaction() as c:
            assert scalar(c, "SELECT result FROM cz02_submissions WHERE ref=?", (order[-1],)) == 'pending'
        return [dict(invoiceCode='ONE9201', pickCode='777777777777777777779201')]

    remote.responses[INVOICE] = create_once

    def submit(_):
        try:
            return pilot.submit(*order, review_token=plan['review_token'])['status']
        except Hold as exc:
            return str(exc)

    with ThreadPoolExecutor(max_workers=2) as workers:
        assert sorted(workers.map(submit, range(2))) == ['created', 'unknown']
    assert sum(path == INVOICE for path, _ in remote.calls) == 1
    page = preview(db, order[0], ctx.cfg, order[1])
    assert page['status'] == 'hold' and page['submission'] == {
        'invoice_code': 'ONE9201',
        'result': 'created',
    }
    assert 'example.invalid' not in str(page) and '777777777777777777779201' not in str(page)
    with pytest.raises(Hold):
        export(db, order[0], ctx.cfg, *order[1:], (10, 1500))
    with pytest.raises(Hold):
        release(db, order[1], ctx.cfg['sites']['1'])
    before = inventory(db)
    db.rollback()
    pilot.clock = lambda: NOW + timedelta(days=1)
    remote.status('ONE9201', '已关联物流号', '777777777777777777779201', False)
    assert pilot.refresh(*order) == dict(status='reserved', planned_day=None)
    assert inventory(db) == before
    db.rollback()
    remote.status('ONE9201', pick='777777777777777777779201')
    remote.responses[TRACKS][0]['statusName'] = '未上线'
    assert pilot.refresh(*order)['status'] == 'shipped'
    assert pilot.refresh(*order)['status'] == 'repeat'
    assert preview(db, order[0], ctx.cfg, order[1])['parcels'][0]['carrier_phase'] == 'awaiting_scan'
    assert inventory(db)[1][1] == before[1][1] - 1
    db.rollback()
    remote.responses[TRACKS][0]['statusName'] = '配送中'
    assert pilot.refresh(*order)['status'] == 'shipped'
    assert preview(db, order[0], ctx.cfg, order[1])['parcels'][0]['carrier_phase'] == 'in_transit'
    db.rollback()
    remote.status('ONE9201', '已签收', '777777777777777777779201')
    assert pilot.refresh(*order)['status'] == 'delivered'
    remote.status('ONE9201', '已退回', '777777777777777777779201')
    assert pilot.refresh(*order)['status'] == 'exception'
    assert inventory(db)[1][1] == before[1][1] - 1
    assert scalar(db, 'SELECT count(*) FROM order_notification_jobs') == 0
    assert scalar(db, 'SELECT count(*) FROM rec_entries') == 0
    assert scalar(db, 'SELECT status FROM orders WHERE id=?', (order[1],)) == 'processing'
    assert scalar(db, 'SELECT count(*) FROM parcel_observations WHERE ref=?', (order[-1],)) == 5


def test_label_before_picking_never_consumes_stock_or_proves_dispatch(db, ctx):
    pilot, remote, order = setup_order(db, ctx, 9214)
    remote.responses[INVOICE] = [dict(invoiceCode='ONE9214', pickCode='777777777777777777779214')]
    assert pilot.submit(*order, review_token=pilot.review(*order)['review_token'])['status'] == 'created'
    pilot.clock = lambda: NOW + timedelta(days=1)
    before = inventory(db)
    db.rollback()
    for state in ('已关联物流号', '开始拣货', '拣货中', '待复核', '已打包'):
        remote.status('ONE9214', state, pick='777777777777777777779214', sent=False)
        remote.responses[TRACKS] = []
        assert pilot.refresh(*order)['status'] in ('reserved', 'repeat')
        assert inventory(db) == before
        db.rollback()
    remote.status('ONE9214', '开始拣货', pick='777777777777777777779214', sent=False)
    assert pilot.refresh(*order) == dict(status='hold', reason='regression')
    assert inventory(db) == before


def test_carrier_scan_cannot_revert_or_double_consume(db, ctx):
    pilot, remote, order = setup_order(db, ctx, 9215)
    remote.responses[INVOICE] = [dict(invoiceCode='ONE9215', pickCode='777777777777777777779215')]
    pilot.submit(*order, review_token=pilot.review(*order)['review_token'])
    pilot.clock = lambda: NOW + timedelta(days=1)
    remote.status('ONE9215', pick='777777777777777777779215')
    remote.responses[TRACKS][0]['statusName'] = '配送中'
    assert pilot.refresh(*order)['status'] == 'shipped'
    dispatched = inventory(db)
    db.rollback()
    remote.responses[TRACKS][0]['statusName'] = '未上线'
    assert pilot.refresh(*order) == dict(status='hold', reason='regression')
    assert inventory(db) == dispatched


def test_unknown_after_timeout_can_only_lookup_same_reference(db, ctx):
    pilot, remote, order = setup_order(db, ctx, 9202, 'locker')
    remote.responses[INVOICE] = requests.Timeout('private')
    token = pilot.review(*order)['review_token']
    assert pilot.submit(*order, review_token=token) == dict(status='unknown', invoice='ONE9202')
    assert pilot.refresh(*order) == dict(status='hold', reason='unavailable')
    with pytest.raises(Hold):
        pilot.submit(*order, review_token=token)
    assert [x for path, x in remote.calls if path == INVOICE][0][0]['polandParcelLocker'] == 'LAB90K'
    pilot.clock = lambda: NOW + timedelta(days=1)
    remote.status('ONE9202', pick='TR9202')
    assert pilot.refresh(*order)['status'] == 'shipped'
    assert scalar(db, 'SELECT result FROM cz02_submissions WHERE ref=?', (order[-1],)) == 'verified'
    assert sum(path == INVOICE for path, _ in remote.calls) == 1
    remote.status('ONE9202', pick='NEW9202')
    assert pilot.refresh(*order) == dict(status='hold', reason='tracking')
    held = preview(db, order[0], ctx.cfg, order[1])
    assert held['submission']['attention'] == '运单待复核'
    assert held['status'] == 'hold' and not held['parcels']
    assert scalar(db, 'SELECT tracking_number FROM oms_shipments WHERE id=?', (order[-1],)) == 'TR9202'


def test_manual_invoice_read_only_and_no_second_upload(db, ctx):
    pilot, remote, order = setup_order(db, ctx, 9203)
    pilot.clock = lambda: NOW + timedelta(days=1)
    remote.status('ONE9203', pick='TR9203')
    before = inventory(db)
    with pytest.raises(Hold, match='identity'):
        pilot.manual_check(*order[:2], original_reference='9203')
    assert remote.calls == []
    with pytest.raises(Hold, match='tracking'):
        pilot.manual_check(*order[:2], original_reference='ONE9203', original_tracking='PREVIOUS')
    check = pilot.manual_check(*order[:2], original_reference='ONE9203', original_tracking='TR9203')
    assert check['status'] == 'shipped' and check['read_only'] and check['tracking'] == 'TR9203'
    assert scalar(db, 'SELECT count(*) FROM parcel_checks WHERE ref=?', (order[-1],)) == 0
    with pytest.raises(Hold, match='manual_upload'):
        pilot.submit(*order, review_token=pilot.review(*order)['review_token'])
    assert scalar(db, 'SELECT reason FROM parcel_checks WHERE ref=?', (order[-1],)) == 'manual_upload'
    assert all(path != INVOICE for path, _ in remote.calls)
    assert scalar(db, 'SELECT count(*) FROM cz02_submissions WHERE ref=?', (order[-1],)) == 0
    assert before == inventory(db)


def test_review_changed_or_revoked_and_source_cancellation_during_preflight(db, ctx):
    pilot, remote, order = setup_order(db, ctx, 9204)
    token = pilot.review(*order)['review_token']
    pilot.catalog['NOTEBOOK']['productSkuName'] = 'OTHER'
    with pytest.raises(Hold, match='changed'):
        pilot.submit(*order, review_token=token)
    pilot.catalog = catalogue()
    pilot.api.account = 'other'
    with pytest.raises(Hold, match='identity'):
        pilot.review(*order)
    pilot.api.account = 'lab-account'
    pilot.api.allow_create = False
    with pytest.raises(Hold, match='disabled'):
        pilot.submit(*order, review_token=token)
    assert not remote.calls
    pilot.api.allow_create = True
    remote.responses[STOCK][0]['available_quantity'] = 0
    with pytest.raises(Hold, match='stock'):
        pilot.submit(*order, review_token=token)
    remote.responses[STOCK][0]['available_quantity'] = 2

    def cancel():
        with pilot.transaction() as c:
            c.execute("UPDATE orders SET status='cancelled' WHERE id=?", (order[1],))
        return []

    remote.responses[STATUS] = cancel
    with pytest.raises(Hold, match='changed'):
        pilot.submit(*order, review_token=token)
    assert all(path != INVOICE for path, _ in remote.calls)


def test_approved_split_uses_only_own_items_and_rejects_cod_difference(db, ctx):
    pilot, remote, order = setup_order(db, ctx, 9205, 'split')
    plan = pilot.review(*order)
    assert plan['cod_pln'] == '130.00' and plan['units'] == 1
    assert pilot.submit(*order, review_token=plan['review_token'])['status'] == 'created'
    payload = next(data[0] for path, data in remote.calls if path == INVOICE)
    assert 'Test 99' not in str(payload)
    assert payload['consignee'] == 'Demo Buyer'
    event = remote.status('ONE9205', pick='6' * 24)
    event['invoicePrice'] = '130.01'
    pilot.clock = lambda: NOW + timedelta(days=1)
    frozen = inventory(db)
    assert pilot.refresh(*order) == dict(status='hold', reason='amount')
    assert inventory(db) == frozen
    assert not scalar(db, 'SELECT count(*) FROM parcel_observations WHERE ref=?', (order[-1],))


def test_pending_lookup_requires_current_warehouse_grants_and_never_edits_the_source(db, ctx):
    from copy import deepcopy
    from test_parcels_postgres import add_member

    pilot, remote, order = setup_order(db, ctx, 9206)
    add_member(db)
    db.execute(
        "INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view,can_ship) VALUES(65,62,true,false)"
    )
    employee = actor(db, 65)
    db.commit()
    pilot.config = deepcopy(ctx.cfg)
    pilot.config['users'].append(65)
    with pytest.raises(Hold, match='scope'):
        pilot.review(employee, *order[1:])
    assert remote.calls == []
    remote.responses[INVOICE] = [dict(invoiceCode='ONE9206', pickCode='777777777777777777779206')]
    token = pilot.review(*order)['review_token']
    assert pilot.submit(*order, review_token=token)['status'] == 'created'
    page = preview(db, employee, pilot.config, order[1])
    assert not page['submission'] and 'ONE9206' not in str(page)
    db.rollback()
    calls = len(remote.calls)
    with pytest.raises(Hold, match='scope'):
        pilot.refresh(employee, *order[1:])
    assert len(remote.calls) == calls
    pilot.clock = lambda: NOW + timedelta(days=1)
    remote.status('ONE9206', pick='777777777777777777779206')
    tracking = remote.responses.pop(TRACKS)
    remote.responses[TRACKS] = []
    assert pilot.refresh(*order) == dict(status='hold', reason='unavailable')
    remote.responses[TRACKS] = tracking
    assert pilot.refresh(*order)['status'] == 'shipped'
    assert scalar(db, 'SELECT status FROM orders WHERE id=?', (order[1],)) == 'processing'


@pytest.fixture(autouse=True)
def simulated_create_clock(tmp_path, monkeypatch):
    import cz02_api

    monkeypatch.setattr(cz02_api, 'sleep', lambda seconds: None)
    monkeypatch.setattr(cz02_api, 'Path', type('Home', (), {'home': lambda: tmp_path}))
