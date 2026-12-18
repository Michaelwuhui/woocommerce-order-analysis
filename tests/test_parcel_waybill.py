"""An isolated manual import and a package receipt must never own the same InPost number."""
import pytest

from desk_cases import history
from parcel_promise import Hold
from parcel_recovery import confirm_recovery, recovery
from parcel_seed import place
from parcel_store import reserve
from test_parcel_desk import case, groups, pytestmark  # noqa: F401 -- shared disposable lab
from test_parcel_recovery_replay import ready_tokens, register, tracking
from test_parcels_postgres import check, dispatch, inventory, receipt, scalar


def package(c, ctx, site=2, woo=9822):
    args = place(c, ctx, woo, site)
    _, ref = reserve(c, *args)['refs']
    return args, receipt(ctx, ref)


@pytest.mark.parametrize('stage', ['label_ready', 'shipped'])
@pytest.mark.parametrize('site', [1, 2])
def test_package_then_separate_history_snapshot(case, site, stage):
    c, ctx, desk, args = case
    live, initial = package(c, ctx, site=site)
    event = dict(initial, status=stage, tracking='TRK19811')
    if stage == 'shipped':
        event = dispatch(event, tracking=event['tracking'])
    assert check(c, live, event)['status'] != 'hold'
    history(desk, 9811, upload='shipped')
    tracking(desk, 'trk19811')
    view = recovery(*args, 1)
    assert view['rows'][0]['group'] == 'conflict'
    assert not view['ready'] and 'token' not in view['rows'][0]
    assert not any(value in str(view) for value in ('9822', 'TRK19811', 'trk19811'))


@pytest.mark.parametrize('stage', ['label_ready', 'shipped'])
@pytest.mark.parametrize('site', [1, 2])
def test_history_then_package_blocks_debit(case, site, stage):
    c, ctx, desk, args = case
    history(desk, 9811, upload='shipped')
    register(args)
    live, initial = package(c, ctx, site=site)
    before = inventory(c)
    event = dict(initial, status=stage, tracking='TRK19811')
    if stage == 'shipped':
        event = dispatch(event, tracking=event['tracking'])
    assert check(c, live, event) == {'status': 'hold', 'reason': 'duplicate'}
    assert inventory(c) == before
    assert scalar(c, 'select count(*) from parcel_history') == 1
    assert scalar(c, 'select count(*) from parcel_observations') == 0
    assert scalar(c, 'select count(*) from oms_shipments where tracking_number is not null') == 0
    assert scalar(c, 'select count(*) from order_notification_jobs') == 0


@pytest.mark.parametrize('input_kind', ['prior_oms', 'label', 'other_carrier', 'different', 'same_order'])
def test_compare_preexisting_labels_without_changing_existing_order(case, input_kind):
    c, ctx, desk, args = case
    live, initial = package(c, ctx)
    ref = initial['reference']
    if input_kind == 'label':
        c.execute(
            """INSERT INTO cz02_submissions(ref,order_id,account_key,invoice_code,reviewed_by,
               review_hash,amount_minor,channel_code,tracking,result,claimed_at)
               VALUES(?,?,'lab-account','TWO9822',1,'review',13000,'LAB','TRK19811','created',now())""",
            (ref, live[0]),
        )
    else:
        slug = 'dpd' if input_kind == 'other_carrier' else 'inpost'
        code = 'OTHER' if input_kind == 'different' else '  trk19811 '
        c.execute('UPDATE oms_shipments SET tracking_number=?,carrier_slug=? WHERE id=?', (code, slug, ref))
    history(desk, 9811, upload='shipped')
    if input_kind == 'same_order':
        from parcel_waybill import package_conflicts

        assert not package_conflicts(c, {live[0]: 'TRK19811'})
    expect = 'ready' if input_kind in ('other_carrier', 'different') else 'conflict'
    assert groups(args) == {'1-9811': expect}
    assert scalar(c, 'select count(*) from parcel_waybill_claims') == 0


def test_old_history_without_shared_claim_still_blocks_waybill(case):
    c, ctx, desk, args = case
    history(desk, 9811, upload='shipped')
    register(args)
    # Reproduce the previous schema's test data without changing the archived lab.
    c.execute("DELETE FROM parcel_waybill_claims WHERE history_order='1-9811'")
    live, initial = package(c, ctx)
    before = inventory(c)
    assert check(c, live, dispatch(initial, tracking='TRK19811'))['reason'] == 'duplicate'
    assert before == inventory(c)


def test_accepted_without_waybill_can_be_rechecked_before_debit(case):
    c, ctx, desk, args = case
    live, initial = package(c, ctx)
    assert check(c, live, initial)['status'] == 'reserved'
    assert not scalar(c, 'select count(*) from parcel_waybill_claims')
    history(desk, 9811, upload='shipped')
    register(args)
    before = inventory(c)
    assert check(c, live, dispatch(initial, tracking='TRK19811'))['reason'] == 'duplicate'
    assert before == inventory(c)
    assert scalar(c, 'select count(*) from parcel_observations') == 1
    assert scalar(c, 'select count(*) from parcel_waybill_claims') == 1


def test_replayed_label_and_dispatch_share_one_claim(case):
    c, ctx, desk, args = case
    live, initial = package(c, ctx)
    label = dict(initial, status='label_ready', tracking='LAB-PARCEL-9')
    sent = dispatch(initial, tracking='LAB-PARCEL-9')
    before = inventory(c)
    assert check(c, live, label)['status'] == 'reserved'
    assert before == inventory(c)
    assert check(c, live, sent)['status'] == 'partially_shipped'
    after = inventory(c)
    assert before != after
    assert check(c, live, label)['status'] == 'stale'
    assert check(c, live, sent)['status'] == 'repeat'
    check(c, live, dict(sent, status='delivered', revision=3))
    assert after == inventory(c)
    assert scalar(c, "SELECT count(*) FROM inv_movements WHERE movement_type='sale_out'") == 1
    claims = c.execute('SELECT * FROM parcel_waybill_claims').fetchall()
    assert len(claims) == 1 and 'LAB-PARCEL-9' not in str(tuple(claims[0]))
    assert claims[0]['parcel_ref'] == initial['reference'] and claims[0]['history_order'] is None


def test_stale_history_selection_after_first_waybill_does_not_restore_sibling(case):
    c, ctx, desk, args = case
    history(desk, 9810, upload='delivered')
    history(desk, 9811, upload='shipped')
    keys = ready_tokens(args)
    assert len(keys) == 2
    live, initial = package(c, ctx)
    assert check(c, live, dispatch(initial, tracking='TRK19811'))['status'] == 'partially_shipped'
    before = inventory(c)
    with pytest.raises(Hold, match='changed'):
        confirm_recovery(*args, 1, keys)
    assert groups(args) == {'1-9810': 'ready', '1-9811': 'conflict'}
    assert not scalar(c, 'select count(*) from parcel_history')
    assert not scalar(c, 'select count(*) from parcel_desk_decisions')
    register(args)
    assert scalar(c, 'select order_id from parcel_history') == '1-9810'
    assert before == inventory(c)


def test_failed_debit_does_not_leak_an_uncommitted_claim(case, monkeypatch):
    import parcel_receipts

    c, ctx, desk, args = case
    live, initial = package(c, ctx)
    before = inventory(c)

    def fail(*unused):
        raise Hold('stock')

    monkeypatch.setattr(parcel_receipts, 'consume', fail)
    assert check(c, live, dispatch(initial, tracking='TRK19811'))['reason'] == 'stock'
    assert before == inventory(c)
    assert not scalar(c, 'select count(*) from parcel_waybill_claims')
    assert not scalar(c, 'select count(*) from parcel_observations')
    assert not scalar(c, 'select count(*) from oms_shipments where tracking_number is not null')
