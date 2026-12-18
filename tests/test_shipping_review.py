"""Pure review rules, including evidence that must never authorize another action."""

from datetime import datetime
from types import SimpleNamespace

import pytest
from werkzeug.datastructures import MultiDict

from shipping_review import BEIJING, review_order
from shipping_review_store import BadFilter, filters, pilot

NOW = datetime(2026, 12, 18, 12, tzinfo=BEIJING)
POLICY = {
    'url': 'https://demo.invalid',
    'methods': {'courier:2': 'dpd_home', 'locker:4': 'inpost_locker', 'courier:3': 'inpost_home'},
    'warehouses': {'1': {'dpd_home': True}, '2': {'inpost_locker': True, 'inpost_home': False}},
    'cz02': {'warehouse': 2, 'account': 'lab'},
}


def check(**values):
    row = dict(
        id='1-560',
        site_id=1,
        warehouse_id=1,
        status='processing',
        payment_method='cod',
        currency='PLN',
        total='90',
        shipping_lines=[dict(method_id='courier', instance_id=2)],
        shipping=dict(address_1='Demo 1', postcode='001', city='Lab'),
        meta_data=[],
    )
    return review_order({**row, **values}, POLICY, {1: 'A', 2: 'B'}, NOW)


def operation(status, **data):
    return dict(
        {
            'status': status,
            'created_at': '2026-12-18 02:00:00',
            'updated_at': '2026-12-18 03:00:00',
            'confirmation': '',
            'phase': '',
            'outcome': '',
            'http_status': '',
        },
        **data,
    )


def receipt(**data):
    return dict(
        {
            'identity_conflict': False,
            'accepted_at': '2026-12-17T07:00:00Z',
            'service': 'inpost_locker',
            'status': 'picking',
            'evidence_ref': 'proof',
            'currency': 'PLN',
            'cod_amount': '90',
        },
        **data,
    )


def locker(r, **data):
    return check(
        **dict(
            {
                'warehouse_id': 2,
                'shipping_lines': [dict(method_id='locker', instance_id=4)],
                'shipping': {},
                'meta_data': [dict(key='_paczkomat_id', value='LAB01')],
                'receipts': [r],
            },
            **data,
        )
    )


@pytest.mark.parametrize(
    ('op', 'group', 'issues'),
    [
        (operation('local_committed', confirmation='verified_get'), 'clear', []),
        (operation('notified', outcome='verified'), 'clear', []),
        (operation('failed', http_status=400), 'action', ['rejected']),
        (operation('failed', http_status=400, phase='retry_preflight'), 'action', ['unknown']),
        (operation('failed', http_status=503), 'action', ['unknown']),
        (operation('external_success', outcome='verified'), 'action', ['unknown']),
        (operation('reconciliation_required', outcome='read_failed'), 'action', ['unknown']),
        (operation('pending'), 'action', ['unknown']),
    ],
)
def test_confirmed_sync_requires_both_sides(op, group, issues):
    r = check(operations=[op])
    assert (r['group'], r['keys']) == (group, issues)


def test_recovered_timeout_does_not_clear_unrelated_risks():
    r = check(
        operations=[operation('pending'), operation('local_committed', outcome='verified')],
        duplicate=True,
        status='partial-shipped',
    )
    assert r['keys'] == ['duplicate', 'unknown', 'partial']
    assert r['age'] == '2 小时 0 分'
    assert r['latest'].hour == 11


def test_complete_last_parcel_not_partial_and_pending_is_not_dispatch():
    log = dict(status='shipped', is_partial=True, is_reship=False, shipped_at='2026-12-17 10:10:00')
    assert check(logs=[log])['keys'] == ['partial']
    assert check(logs=[log, dict(log, is_partial=False)]) is None
    r = check(logs=[dict(log, status='pending_sync')])
    assert r['keys'] == ['unknown'] and r['log_count'] == 0
    assert check(status='completed', has_shortage=True, aggregate_status='stock_shortage') is None
    assert check(status='cancelled', logs=[log])['keys'] == ['conflict']


@pytest.mark.parametrize(
    ('when', 'plan'),
    [
        ('2026-12-17T06:59:59Z', '12-17'),
        ('2026-12-17T07:00:00Z', '12-17'),
        ('2026-12-17T15:00:01+08:00', '12-18'),
        ('2025-12-31T15:01:00+08:00', '01-01'),
    ],
)
def test_cutoff_uses_confirmed_upload_in_beijing(when, plan):
    r = locker(receipt(accepted_at=when, uploaded_at=when))
    assert r['group'] == 'watch' and f'计划 {plan}' in r['evidence'][0]
    assert r['packages'] == 0 and r['log_count'] == 0


def test_delayed_acceptance_does_not_move_an_upload_to_tomorrow():
    r = locker(receipt(accepted_at='2026-12-17T15:05:00+08:00', uploaded_at='2026-12-17T14:58:00+08:00'))
    assert '计划 12-17' in r['evidence'][0]
    assert '上传时间待核' in locker(receipt())['evidence'][0]
    assert 'conflict' in locker(receipt(uploaded_at='2026-12-17T15:15:00+08:00'))['keys']


@pytest.mark.parametrize(
    ('changes', 'key'),
    [
        ({'identity_conflict': True}, 'conflict'),
        ({'accepted_at': '2026-12-17T15:00:00'}, 'conflict'),
        ({'accepted_at': '2099-01-01T14:00:00Z'}, 'conflict'),
        ({'evidence_ref': '  '}, 'conflict'),
        ({'status': 'delivered'}, 'receipt'),
        ({'status': 'shipped', 'dispatch_proof': ' '}, 'receipt'),
        ({'status': 'returned'}, 'return'),
        ({'status': 'refused'}, 'return'),
        ({'status': 'rejected'}, 'rejected'),
        ({'cod_amount': 'NaN'}, 'charge'),
        ({'cod_amount': None}, 'charge'),
        ({'cod_amount': '91'}, 'charge'),
        ({'currency': 'EUR'}, 'charge'),
        ({'service': 'inpost_home'}, 'service'),
    ],
)
def test_receipt_requires_independent_evidence(changes, key):
    r = locker(receipt(**changes))
    assert key in r['keys'] and r['group'] != 'clear'


def test_only_confirmed_receipt_is_clear_and_prepaid_must_never_be_recharged():
    r = receipt(status='shipped', dispatch_proof='do-not-display')
    assert locker(r)['group'] == 'clear'
    assert 'do-not-display' not in str(locker(r))
    assert 'charge' in locker(r, payment_method='card')['keys']
    assert 'charge' in locker(r, payment_method='cod', warehouse_id=1)['keys']
    assert 'conflict' in locker(r, receipts=[r, dict(r)])['keys']
    assert 'conflict' in locker(r, status='cancelled')['keys']


def test_address_and_multiple_lines_are_never_inferred():
    assert check() is None
    assert check(warehouse_id=None)['keys'] == ['unassigned']
    assert check(shipping={})['keys'] == ['service']
    assert check(meta_data=[dict(key='paczkomat_key', value='ABC90')])['keys'] == ['service']
    assert check(shipping_lines=[dict(method_id='courier', instance_id=24)])['keys'] == ['service']
    assert check(shipping_lines=[dict(method_id='courier', instance_id=2)] * 2)['keys'] == ['service']
    assert check(shipping_lines='not json')['keys'] == ['service']
    assert check(warehouse_id=2, shipping_lines=[dict(method_id='courier', instance_id=3)])['keys'] == [
        'charge'
    ]
    for metadata in (
        [],
        [{'key': '_paczkomat_id', 'value': '?'}],
        [{'key': '_billing_inpost', 'value': 'LAB01'}, {'key': '_paczkomat_id', 'value': 'LAB02'}],
    ):
        assert 'service' in locker(receipt(), meta_data=metadata)['keys']


@pytest.mark.parametrize(
    'query',
    [
        {'order': '560'},
        {'order': '1-0'},
        {'from': '2026-01-01'},
        {'page': '-1'},
        {'from': '2100-01-01'},
        {'warehouse': '3'},
        {'group': 'other'},
        {'unsafe': '1'},
    ],
)
def test_bad_filters(query):
    with pytest.raises(BadFilter):
        filters(MultiDict(query), {1: {'allowed': [1, 2]}}, NOW)


def test_explicit_pilot_only():
    user = SimpleNamespace(id=22, is_authenticated=True)
    valid = {'users': [22], 'sites': {'1': POLICY}}
    assert pilot(user, valid) == {1: POLICY}
    for val in (
        None,
        {},
        'not json',
        dict(valid, users=[True]),
        dict(valid, users=[23]),
        dict(valid, sites={'1': dict(POLICY, methods={'free:1': 'unknown'})}),
        dict(valid, sites={'1': dict(POLICY, warehouses={'1': {'dpd_home': 'true'}})}),
    ):
        assert not pilot(user, val)
    assert not pilot(SimpleNamespace(id=10, is_authenticated=True), dict(valid, users=[10]))
