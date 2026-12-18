"""Run only on an empty synthetic database. Every test rolls back its transaction."""

import os

import pytest
import db_backend
from desk_cases import history, order, overlap, setup_desk
from parcel_allocation import allocation, decide_allocation
from parcel_promise import Hold
from parcel_recovery import confirm_recovery, recovery
from parcel_seed import seed
from parcel_store import lab, reserve
from reconciliation_inventory import bind_batch
from test_parcels_postgres import actor, add_member, scalar

pytestmark = pytest.mark.skipif(
    not (
        db_backend.is_postgres_backend()
        and os.getenv('WOO_DB_HOST') == '127.0.0.1'
        and os.getenv('WOO_DB_NAME_OVERRIDE') == 'woo_parcels_test_lab'
    ),
    reason='isolated PostgreSQL desk lab only',
)


@pytest.fixture
def case(monkeypatch):
    monkeypatch.setenv('WOO_SYNC_VERSION_SITES', '1,2')
    monkeypatch.setenv('WOO_PARCEL_HISTORY_GUARD', 'lab')
    c = db_backend.connect()
    try:
        lab(c)
        ctx = seed(c)
        desk = setup_desk(ctx)
        args = (c, actor(c), ctx.cfg, desk)
        yield c, ctx, desk, args
    finally:
        c.rollback()
        c.close()


def groups(args, site=1):
    return {r['oid']: r['group'] for r in recovery(*args, site)['rows']}


def choose(args, oid='1-8001', i=0):
    return allocation(*args, oid)['cards'][i]


def apply(args, token, oid='1-8001', **kw):
    return decide_allocation(*args, oid, token=token, reference='REVIEW-01', action='reserve', **kw)


def test_missing_and_local_are_independent(case):
    c, ctx, desk, args = case
    order(c, ctx, desk, 8002)
    order(c, ctx, desk, 8003)
    history(desk, 8002, 'processing', proof=False)
    history(desk, 8004, proof=False)
    history(desk, 8005, 'processing', proof=False)
    assert groups(args) == {'1-8002': 'existing', '1-8004': 'evidence', '1-8005': 'pending'}
    desk['sites']['1']['history']['complete'] = True
    assert groups(args)['1-8003'] == 'local'
    assert not allocation(*args, '1-8003')['cards']
    assert choose(args, '1-8002')['recommended']
    c.execute("UPDATE orders SET total='200.00' WHERE id='1-8002'")
    assert groups(args)['1-8002'] == 'conflict'
    assert '金额或费用' in next(r['reason'] for r in recovery(*args, 1)['rows'] if r['oid'] == '1-8002')
    assert not allocation(*args, '1-8002')['cards']


def test_verified_history_insert_once_no_jobs(case):
    c, ctx, desk, args = case
    history(desk, 8001, upload='shipped')
    history(desk, 8002, 'cancelled')
    history(desk, 8003, 'refunded')
    history(desk, 8001, site=2)
    view = recovery(*args, 1)
    tokens = [r['token'] for r in view['rows']]
    assert len(tokens) == 3 and 'TRK' not in str(view) and 'example.invalid' not in str(view)
    with pytest.raises(Hold):
        confirm_recovery(*args, 2, tokens)
    assert confirm_recovery(*args, 1, tokens) == 3
    assert set(groups(args).values()) == {'restored'}
    assert groups(args, 2) == {'2-8001': 'ready'}
    assert not allocation(*args, '1-8001')['cards']
    with pytest.raises(Hold):
        confirm_recovery(*args, 1, tokens)
    assert scalar(c, "select count(*) from parcel_desk_decisions where action='restore'") == 3
    for table in (
        'rec_entries',
        'rec_sources',
        'order_notification_jobs',
        'oms_fulfillments',
        'inv_movements',
        'parcel_plans',
        'shipping_logs',
        'parcel_notice_drafts',
    ):
        assert not scalar(c, f'select count(*) from {table}')


def test_window_deduplicate_and_changed_selection(case):
    c, ctx, desk, args = case
    a = history(desk, 8011, date_created_gmt='2026-12-16T00:00:00')
    cfg = desk['sites']['1']
    cfg['history']['orders'].append(dict(a))
    history(desk, 8012, date_created_gmt='2026-12-18T00:00:00', date_modified_gmt='2026-12-18T01:00:00')
    history(desk, 8013)
    view = recovery(*args, 1)
    assert view['source_count'] == 3 and view['ready'] == 2
    tokens = [r['token'] for r in view['rows'] if 'token' in r]
    cfg['proofs'][-1]['confirmed'] = False
    for invalid in [[], [tokens[0]] * 2, tokens, ['unknown']]:
        with pytest.raises(Hold):
            confirm_recovery(*args, 1, invalid)
    assert not scalar(c, "SELECT count(*) FROM parcel_history")
    assert not scalar(c, "SELECT count(*) FROM orders WHERE id='1-8011'")


@pytest.mark.parametrize(
    'case_id',
    [
        'same_key',
        'status',
        'version',
        'same_stamp',
        'wrong_reference',
        'tracking',
        'two_sites',
        'prior',
        'duplicate',
        'wrong_account',
    ],
)
def test_conflicting_evidence(case, case_id):
    c, ctx, desk, args = case
    row = history(desk, 8011, upload='shipped')
    cfg = desk['sites']['1']
    if case_id == 'same_key':
        history(desk, 8012, order_key=row['order_key'])
    elif case_id == 'same_stamp':
        cfg['history']['orders'].append(dict(row, status='refunded'))
    elif case_id == 'status':
        cfg['proofs'][0]['status'] = 'refunded'
    elif case_id == 'version':
        row['total'] = '90.00'
    elif case_id == 'wrong_reference':
        cfg['receipts'][0]['reference'] = 'TWO8011'
    elif case_id == 'wrong_account':
        cfg['receipts'][0]['account'] = 'other'
    elif case_id == 'tracking':
        cfg['receipts'][0]['tracking'] = 'CHANGED'
    elif case_id == 'two_sites':
        history(desk, 8011, site=2, upload='shipped')
        desk['sites']['2']['uploads'][0]['tracking'] = cfg['uploads'][0]['tracking']
    elif case_id == 'duplicate':
        cfg['receipts'].append(dict(cfg['receipts'][0]))
    elif case_id == 'prior':
        cfg['receipts'][0]['dispatched_gmt'] = '2026-12-16T00:00:00Z'
    assert groups(args)['1-8011'] == 'conflict'


@pytest.mark.parametrize('status', ['picking', 'missing'])
def test_manual_upload_is_not_dispatch(case, status):
    c, ctx, desk, args = case
    history(desk, 8001, upload=status)
    assert groups(args)['1-8001'] == 'manual'
    order(c, ctx, desk)
    assert not allocation(*args, '1-8001')['cards']


def test_known_key_cannot_move_to_a_different_order(case):
    c, ctx, desk, args = case
    order(c, ctx, desk)
    original = history(desk, 8001, 'processing', proof=False)
    history(desk, 8002, order_key=original['order_key'])
    assert groups(args) == {'1-8001': 'existing', '1-8002': 'conflict'}
    assert not allocation(*args, '1-8001')['cards']
    assert scalar(c, "SELECT status FROM orders WHERE id='1-8001'") == 'processing'
    assert not scalar(c, "SELECT count(*) FROM orders WHERE id='1-8002'")


def test_revoke_shipping_between_preview_and_confirm(case):
    c, ctx, desk, _ = case
    order(c, ctx, desk)
    history(desk, 8011)
    add_member(c)
    ctx.cfg['users'].append(65)
    ctx.cfg['sites']['1']['packages']['reviewers'].append(65)
    c.execute('UPDATE users SET can_view_inventory=true WHERE id=65')
    c.execute(
        "INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view,can_ship) VALUES(65,62,true,true)"
    )
    args = (c, actor(c, 65), ctx.cfg, desk)
    token = choose(args)['token']
    proof = recovery(*args, 1)['rows'][0]['token']
    c.execute("UPDATE oms_warehouse_user_permissions SET can_ship=false WHERE user_id=65 AND warehouse_id=62")
    assert not recovery(*args, 1)['can_review']
    assert not choose(args).get('token')
    with pytest.raises(Hold):
        apply(args, token)
    with pytest.raises(Hold):
        confirm_recovery(*args, 1, [proof])
    assert not scalar(c, 'SELECT count(*) FROM parcel_desk_decisions')


@pytest.mark.parametrize('twin', [False, True])
def test_unchanged_time_does_not_mask_payment_change(case, twin):
    c, ctx, desk, args = case
    order(c, ctx, desk)
    if twin:
        history(desk, 8001, 'processing', proof=False)
    history(desk, 8001, 'processing', proof=False, date_paid_gmt='2026-12-17T01:55:00')
    assert groups(args) == {'1-8001': 'conflict'}
    assert not allocation(*args, '1-8001')['cards']
    assert not scalar(c, 'SELECT sum(reserved) FROM inv_stock')


def test_scope_rechecked_before_save(case):
    c, ctx, desk, args = case
    add_member(c)
    ctx.cfg['users'].append(65)
    order(c, ctx, desk)
    history(desk, 8011)
    token = choose(args)['token']
    proof = recovery(*args, 1)['rows'][0]['token']
    for fn, target in ((allocation, '1-8001'), (recovery, 1)):
        with pytest.raises((Hold, PermissionError)):
            fn(c, actor(c, 65), ctx.cfg, desk, target)
    ctx.cfg['sites']['1']['packages']['reviewers'] = []
    assert 'token' not in choose(args)
    with pytest.raises(Hold):
        apply(args, token)
    with pytest.raises(Hold):
        confirm_recovery(*args, 1, [proof])


@pytest.mark.parametrize('mode,wid', [('dpd', 61), ('home', 62), ('locker', 62)])
def test_only_promised_delivery_is_offered(case, mode, wid):
    c, ctx, desk, args = case
    oid, rule, _ = order(c, ctx, desk, mode=mode)
    card = choose(args)
    assert card['recommended'] and next(iter(card['assignment'].values()))['warehouse'] == wid
    assert apply(args, card['token']) == 'reserve'
    assert allocation(*args, oid)['assigned']
    with pytest.raises(Hold):
        apply(args, card['token'])
    assert scalar(c, 'SELECT sum(reserved) FROM inv_stock') == 1
    assert scalar(c, 'SELECT count(*) FROM parcel_desk_decisions') == 1


def test_frozen_order_and_state_changes(case):
    c, ctx, desk, args = case
    oid, _, _ = order(c, ctx, desk)
    key = choose(args)['token']
    history(desk, 8001, 'cancelled', proof=False, date_modified_gmt='2026-12-17T03:00:00')
    assert not allocation(*args, oid)['cards']
    with pytest.raises(Hold):
        apply(args, key)
    assert not scalar(c, 'SELECT count(*) FROM parcel_plans')


def test_overlap_uses_approved_order_and_rejects_stale_inventory(case):
    c, ctx, desk, args = case
    overlap(ctx)
    order(c, ctx, desk)
    card = choose(args)
    assert card['recommended'] and card['assignment']['31']['pool'] == ctx.cz
    assert 'token' not in choose(args, i=1)
    c.execute('UPDATE inv_stock SET on_hand=9 WHERE warehouse_id=62')
    c.execute('UPDATE inv_batches SET qty_remaining=9 WHERE id=502')
    with pytest.raises(Hold):
        apply(args, card['token'])
    assert not scalar(c, 'select sum(reserved) from inv_stock')


def test_manual_exception_must_be_authorized(case):
    c, ctx, desk, args = case
    overlap(ctx, priority=False)
    order(c, ctx, desk)
    assert not any(card.get('token') for card in allocation(*args, '1-8001')['cards'])
    desk['sites']['1']['override_reviewers'] = [1]
    key = choose(args)['token']
    with pytest.raises(Hold):
        apply(args, key)
    assert apply(args, key, reason='manual') == 'reserve'
    assert scalar(c, 'SELECT reason FROM parcel_desk_decisions') == 'manual'


def test_return_and_review(case):
    c, ctx, desk, args = case
    original = order(c, ctx, desk)
    report = allocation(*args, '1-8001')
    assert (
        decide_allocation(
            *args, '1-8001', action='defer', reason='contact', token=report['ticket'], reference='LAB-RETURN'
        )
        == 'defer'
    )
    assert reserve(c, *original)['reason'] == 'desk_deferred'
    assert not scalar(c, 'select sum(reserved) from inv_stock')
    with pytest.raises(Hold):
        apply(args, report['cards'][0]['token'])
    assert apply(args, choose(args)['token']) == 'reserve'
    assert scalar(c, 'select count(*) from parcel_desk_decisions') == 2


def test_double_cod_review(case):
    c, ctx, desk, args = case
    order(c, ctx, desk, mode='split')
    card = choose(args)
    assert card['cross'] and [p['amount'] for p in card['packages']] == ['110.01', '130.00']
    for payload in ({}, {'consent': True}, {'consent': True, 'freight': 'unknown'}):
        with pytest.raises(Hold):
            apply(args, card['token'], **payload)
        assert not scalar(c, 'select sum(reserved) from inv_stock')
    assert apply(args, card['token'], consent=True, freight=ctx.terms['our_party_id']) == 'reserve'
    assert scalar(c, 'select sum(reserved) from inv_stock') == 2
    assert not scalar(c, 'select count(*) from rec_entries')


def test_same_sku_other_owner_cannot_be_reserved(case):
    c, ctx, desk, args = case
    ctx.terms['preferred_batches'] = [503, 501, 502]
    c.execute('UPDATE inv_batches SET qty_remaining=4 WHERE id=502')
    c.execute(
        "INSERT INTO inv_batches(id,warehouse_id,sku_id,batch_no,qty_received,qty_remaining) VALUES (503,62,501,'B3',6,6)"
    )
    bind_batch(c, 503, ctx.pool, '2', 'PLN', 1)
    order(c, ctx, desk, qty=3)
    assert apply(args, choose(args)['token']) == 'reserve'
    assert scalar(c, 'SELECT reserved FROM rec_batches WHERE batch_id=502') == 3
    assert scalar(c, 'SELECT reserved FROM rec_batches WHERE batch_id=503') == 0


def test_unchanged_stock_totals_stale_owner_evidence(case):
    c, ctx, desk, args = case
    order(c, ctx, desk)
    key = choose(args)['token']
    c.execute("UPDATE rec_batches SET unit_cost='3.0' WHERE batch_id=502")
    with pytest.raises(Hold):
        apply(args, key)
    assert not scalar(c, 'select sum(reserved) from inv_stock')


def test_all_lines_must_fit_together_before_priority(case):
    from parcel_cases import sample

    c, ctx, desk, args = case
    overlap(ctx)
    c.execute('UPDATE inv_batches SET qty_remaining=6 WHERE id=502')
    c.execute('UPDATE inv_stock SET on_hand=6 WHERE warehouse_id=62')
    lines = sample(mode='split', quantity=4)['line_items']
    order(c, ctx, desk, line_items=lines)
    card = choose(args)
    assert card['recommended'] and card['assignment']['31']['warehouse'] == 61
    assert card['packages'][0]['items'] == [dict(sku='NOTEBOOK', qty=8)]
    assert '需要 8 件，可用 6 件' in choose(args, i=1)['shortages'][0]
    assert apply(args, card['token']) == 'reserve'
    assert scalar(c, 'select reserved from inv_stock where warehouse_id=61') == 8
    assert scalar(c, 'select reserved from inv_stock where warehouse_id=62') == 0


def test_atomic_split_rollback_when_inventory_changes(case, monkeypatch):
    import reconciliation_inventory as stock

    c, ctx, desk, args = case
    order(c, ctx, desk, mode='split')
    key = choose(args)['token']
    original = stock.reserve
    seen = []

    def fail_second(conn, oid, item, wid, *pos, **kw):
        seen.append(wid)
        return wid != 62 and original(conn, oid, item, wid, *pos, **kw)

    monkeypatch.setattr(stock, 'reserve', fail_second)
    with pytest.raises(Hold):
        apply(args, key, consent=True, freight=ctx.terms['our_party_id'])
    assert seen == [61, 62]
    assert not scalar(c, 'select sum(reserved) from inv_stock')
    for table in (
        'rec_sources',
        'oms_fulfillments',
        'parcel_split_reviews',
        'parcel_desk_decisions',
        'parcel_plans',
    ):
        assert not scalar(c, 'select count(*) from ' + table)


@pytest.mark.parametrize('bad', ['wrong_scope', 'wrong_host', 'window', 'partial_permissions'])
def test_invalid_input_or_permissions_fail_closed(case, bad):
    c, ctx, desk, args = case
    row = history(desk, 8801)
    if bad == 'wrong_scope':
        desk['scope'] = 'other'
    elif bad == 'wrong_host':
        row['source'] = 'https://site2.invalid'
    elif bad == 'window':
        desk['sites']['1']['history']['end'] = '2026-12-18T00:00:00'
    else:
        add_member(c)
        ctx.cfg['users'].append(65)
        c.execute("UPDATE users SET can_view_inventory=true WHERE id=65")
        args = (c, actor(c, 65), ctx.cfg, desk)
    with pytest.raises((Hold, PermissionError)):
        recovery(*args, 1)
    assert not scalar(c, 'SELECT count(*) FROM parcel_history')


@pytest.mark.parametrize('block', ['short', 'oversize', 'missing', 'no_cod', 'unknown', 'cancelled'])
def test_no_silent_fallback(case, block):
    c, ctx, desk, args = case
    oid, rule, _ = order(c, ctx, desk, qty=11 if block == 'short' else 1)
    if block == 'oversize':
        desk['sites']['1']['packing'][oid]['31']['grams'] = 50000
    elif block == 'missing':
        desk['sites']['1']['packing'].clear()
    elif block == 'no_cod':
        rule['warehouses']['62']['inpost_home'] = False
    elif block == 'unknown':
        c.execute("UPDATE orders SET shipping_lines='[]' WHERE id=?", (oid,))
    elif block == 'cancelled':
        c.execute("UPDATE orders SET status='cancelled' WHERE id=?", (oid,))
    assert not any(card.get('token') for card in allocation(*args, oid)['cards'])
    assert not scalar(c, 'SELECT sum(reserved) FROM inv_stock')
