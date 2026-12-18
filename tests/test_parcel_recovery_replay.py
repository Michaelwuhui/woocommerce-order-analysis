"""Subsequent history imports must recheck identities beyond the current page."""
import pytest

from desk_cases import history, setup_desk
from pilot_cases import bench  # noqa: F401 -- shared workbench fixture
from pilot_workbench import page
from parcel_promise import Hold
from parcel_recovery import confirm_recovery, recovery
from test_parcel_desk import case, groups, pytestmark  # noqa: F401 -- shared lab fixture and guard
from test_parcels_postgres import scalar


def ready_tokens(args, site=1):
    return [r['token'] for r in recovery(*args, site)['rows'] if 'token' in r]


def register(args, site=1):
    keys = ready_tokens(args, site)
    assert len(keys) == 1
    assert confirm_recovery(*args, site, keys) == 1


def tracking(desk, value, site=1):
    for name in ('uploads', 'receipts'):
        desk['sites'][str(site)][name][0]['tracking'] = value


@pytest.mark.parametrize('site', [1, 2])
@pytest.mark.parametrize('number', ['TRK18001', 'trk18001'])
def test_reused_waybill_in_another_snapshot(case, site, number):
    c, ctx, desk, args = case
    history(desk, 8001, upload='shipped')
    register(args)
    desk.update(setup_desk(ctx))
    history(desk, 8022, site=site, upload='delivered')
    tracking(desk, number, site)
    view = recovery(*args, site)
    assert view['rows'][0]['group'] == 'conflict'
    assert not view['ready'] and 'token' not in view['rows'][0]
    assert '1-8001' not in str(view) and number not in str(view)
    assert scalar(c, 'select count(*) from parcel_history') == 1


def test_prefix_reassigned_in_next_import(case):
    c, ctx, desk, args = case
    history(desk, 8001, upload='shipped')
    register(args)
    desk.update(setup_desk(ctx))
    desk['prefixes'] = {'1': 'TWO', '2': 'ONE'}
    history(desk, 8001, site=2, upload='delivered')
    assert groups(args, 2) == {'2-8001': 'conflict'}


@pytest.mark.parametrize('change', ['waybill', 'proof'])
def test_restored_order_with_changed_evidence_is_not_a_clean_repeat(case, change):
    c, ctx, desk, args = case
    history(desk, 8001, upload='shipped')
    register(args)
    if change == 'waybill':
        tracking(desk, 'NEW-01')
    else:
        desk['sites']['1']['proofs'][0]['evidence'] = 'OTHER'
    assert groups(args) == {'1-8001': 'conflict'}
    assert scalar(c, 'select count(*) from orders') == 1


@pytest.mark.parametrize('change', ['repeat', 'case', 'progress', 'no_ledger', 'withdrawn'])
def test_repeat_preserves_prior_dispatch_and_stays_quiet(case, change):
    c, ctx, desk, args = case
    history(desk, 8001, upload='shipped')
    register(args)
    before = tuple(c.execute('select * from parcel_history_dispatch').fetchone())
    assert before[0] == '1-8001' and all(len(h) == 64 for h in before[1:])
    assert 'TRK18001' not in str(before) and 'ONE8001' not in str(before)
    cfg = desk['sites']['1']
    if change == 'case':
        tracking(desk, 'trk18001')
    elif change == 'progress':
        cfg['receipts'][0]['status'] = 'delivered'
    elif change == 'no_ledger':
        cfg['uploads'].clear()
        cfg['receipts'].clear()
    elif change == 'withdrawn':
        cfg['proofs'][0]['confirmed'] = False
    assert groups(args) == {'1-8001': 'conflict' if change == 'withdrawn' else 'restored'}
    assert not ready_tokens(args)
    assert tuple(c.execute('select * from parcel_history_dispatch').fetchone()) == before
    assert scalar(c, 'select count(*) from parcel_desk_decisions') == 1
    for table in ('order_notification_jobs', 'oms_fulfillments', 'inv_movements', 'rec_entries', 'shipping_logs'):
        assert not scalar(c, 'select count(*) from ' + table)


def test_new_dispatch_for_prior_order_needs_review(case):
    c, ctx, desk, args = case
    history(desk, 8001)
    register(args)
    desk.update(setup_desk(ctx))
    history(desk, 8001, upload='shipped')
    assert groups(args) == {'1-8001': 'conflict'}
    assert not scalar(c, 'select count(*) from parcel_history_dispatch')


@pytest.mark.parametrize('site', [1, 2])
def test_unrelated_order_can_still_be_selected(case, site):
    c, ctx, desk, args = case
    history(desk, 8001, upload='shipped')
    register(args)
    desk.update(setup_desk(ctx))
    history(desk, 8010, site=site, upload='shipped')
    tracking(desk, 'TRK18001', site)
    history(desk, 8011, site=site, upload='shipped')
    assert groups(args, site) == {f'{site}-8010': 'conflict', f'{site}-8011': 'ready'}
    register(args, site)
    assert scalar(c, 'select count(*) from orders') == 2
    assert scalar(c, 'select count(*) from parcel_history_dispatch') == 2


def test_same_woo_number_different_site_can_be_recovered(case):
    c, ctx, desk, args = case
    for site in (1, 2):
        desk.update(setup_desk(ctx))
        history(desk, 8001, site=site, upload='shipped')
        register(args, site)
    assert scalar(c, 'select count(*) from parcel_history_dispatch') == 2


@pytest.mark.parametrize('outdated_preview', [False, True])
def test_cross_site_claim_after_preview_rolls_back_whole_selection(case, monkeypatch, outdated_preview):
    import parcel_recovery

    c, ctx, desk, args = case
    history(desk, 8020, site=2, upload='shipped')
    history(desk, 8021, site=2, upload='shipped')
    second = recovery(*args, 2)
    keys = ready_tokens(args, 2)
    assert len(keys) == 2
    other = setup_desk(ctx)
    history(other, 8001, upload='shipped')
    tracking(other, 'TRK28021')
    register((*args[:3], other))
    if outdated_preview:
        # Simulate a competing site committing after the last application check.
        # The actual unique constraint must still undo the first row and audit entry.
        monkeypatch.setattr(parcel_recovery, 'recovery', lambda *args: second)
    with pytest.raises(Hold, match='changed'):
        confirm_recovery(*args, 2, keys)
    for table in ('parcel_history_dispatch', 'parcel_history', 'parcel_desk_decisions', 'orders'):
        assert scalar(c, 'select count(*) from ' + table) == 1
    assert scalar(c, 'select order_id from parcel_history_dispatch') == '1-8001'
    assert not scalar(c, 'select count(*) from order_notification_jobs')


def test_case_insensitive_proof_in_a_separate_import(case):
    c, ctx, desk, args = case
    history(desk, 8001)
    register(args)
    desk.update(setup_desk(ctx))
    history(desk, 8002)
    desk['sites']['1']['proofs'][0]['evidence'] = 'lab-1-8001'
    assert groups(args) == {'1-8002': 'conflict'}
    assert not ready_tokens(args)
    assert scalar(c, 'select count(*) from parcel_history') == 1


@pytest.mark.parametrize('change', ['repeat', 'missing', 'renumbered', 'changed_proof', 'missing_source'])
def test_review_queue_keeps_changed_history_silent(bench, change):
    c, ctx, x = bench
    history(x.desk, 8001, upload='shipped')
    register((c, x.user, x.config, x.desk))
    if change == 'missing':
        x.cfg['receipts'].clear()
    elif change == 'renumbered':
        tracking(x.desk, 'REPLACED')
    elif change == 'changed_proof':
        x.cfg['proofs'][0]['evidence'] = 'OTHER'
    elif change == 'missing_source':
        x.cfg['history'].update(orders=[], complete=True)
        for field in ('uploads', 'proofs', 'receipts'):
            x.cfg[field].clear()
    row = page(x, 'operations', {})['rows'][0]
    assert row['label'] == ('历史补录' if change == 'repeat' else '历史补录待核')
    assert not row['parts'] and 'release' not in row and 'token' not in row
    assert not any(code in str(row) for code in ['REPLACED', 'TRK18001', 'OTHER'])
    assert page(x, 'notice', {})['rows'][0]['label'] == '静默跳过'
    assert not scalar(c, 'select count(*) from order_notification_jobs')
    assert not scalar(c, 'select count(*) from parcel_lab_events')
