from datetime import datetime
import pytest
import requests

from cz02_api import Cz02Client, INVOICE, STOCK, STATUS, TRACKS
from cz02_cases import BASE, POINTS, PREFIXES, Portal, Reply, catalogue
from cz02_invoice import invoice, batch_day, stock_check, manual_reference
from parcel_cases import choice, config, sample
from parcel_promise import promises, Hold
from shipping_review import BEIJING


def payload(mode='home', *, points=POINTS, items=None, prepaid=False):
    rule = config()['sites']['1']
    order = dict(sample(mode=mode), id='1-8001', number='DISPLAY')
    order['billing'].update(first_name='Lab', last_name='Example')
    if prepaid:
        order.update(payment_method='card', transaction_id='lab', date_paid_gmt='2026-12-17T01:55:00')
    choices = (
        {'31': choice(), '32': choice(62)}
        if mode == 'split'
        else {'32' if mode == 'locker' else '31': choice(62)}
    )
    p = promises(order, rule, choices)[-1]
    return invoice(
        order, p, rule, prefixes=PREFIXES, points=points, catalog=catalogue() if items is None else items
    )


def test_two_services_prepaid_and_grouped_cod():
    home = payload()
    assert home['invoiceCode'] == 'ONE8001' and home['storehouseCode'] == 'CZ02'
    assert home['invoicePrice'] == '240.01' and home['currency'] == 'PLN' and home['contry'] == '波兰'
    assert (
        home['detail'] == 'Test 99'
        and 'polandParcelLocker' not in home
        and home['channelCode'].endswith('55HU')
    )
    assert home['tel'] == '48000000000' and home['addressExt1'] == '.'
    assert payload(prepaid=True)['invoicePrice'] == '0.00'
    locker = payload('locker')
    assert locker['detail'] == 'Locker road 9' and locker['polandParcelLocker'] == 'LAB90K'
    assert locker['channelCode'].endswith('55ZTG') and 'Test 99' not in str(locker)
    split = payload('split')
    assert split['invoicePrice'] == '130.00' and split['invoiceDetailsCreateRequests'][0]['quantity'] == 1
    assert 'Test 99' not in str(split) and 'tenantCode' not in split
    with pytest.raises(Hold, match='locker'):
        payload('locker', points={})


@pytest.mark.parametrize(
    'key', ['productName', 'productSkuName', 'hsCode', 'nsPid', 'mPid', 'productSkuBarcode', 'productType']
)
def test_never_invent_declaration_fields(key):
    items = catalogue()
    del items['NOTEBOOK'][key]
    with pytest.raises(Hold):
        payload(items=items)


def test_reference_is_site_scoped():
    assert manual_reference(PREFIXES, '2-8001') == 'TWO8001'
    for prefixes in ({}, {'1': 'ABC', '2': 'abc'}, {'1': 'A1'}):
        with pytest.raises(Hold):
            manual_reference(prefixes, '1-8001')


@pytest.mark.parametrize(
    ('at', 'created', 'ok'),
    [
        ('13:59:59', '03:00:00', False),
        ('14:00:00', '04:00:00', True),
        ('14:20:59', '04:00:01', False),
        ('14:20:59', '03:59:59', True),
        ('14:21:00', '03:59:59', False),
        ('14:05:00', 'wrong', False),
    ],
)
def test_fixed_batch(at, created, ok):
    now = datetime.fromisoformat('2026-12-17T' + at).replace(tzinfo=BEIJING)
    row = {'date_created_gmt': '2026-12-17T' + created}
    if ok:
        assert batch_day(row, now) == '2026-12-17'
    else:
        with pytest.raises(Hold):
            batch_day(row, now)


@pytest.mark.parametrize(
    'url',
    [
        'http://cod.kuasuda.com/apicall',
        'https://cod.kuasuda.com.evil.invalid/apicall',
        'https://user@cod.kuasuda.com/apicall',
        BASE + '?login',
        BASE + '/..',
    ],
)
def test_only_explicit_https_no_session_or_hu_fallback(url, monkeypatch):
    monkeypatch.setenv('WMS_SALT', 'unused')
    with pytest.raises(Hold, match='endpoint'):
        Cz02Client(account='lab', base_url=url, salt='fixture')
    with pytest.raises(Hold, match='credential'):
        Cz02Client(account='lab', base_url=BASE, salt='')


def test_inventory_and_write_guard():
    server = Portal()
    api = server.client(write=False)
    levels = api.inventory()
    assert levels == {'BOOK01': 2} and server.calls == [(STOCK, {'storehouseCode': 'CZ02'})]
    with pytest.raises(Hold, match='disabled'):
        api.create(payload())
    assert len(server.calls) == 1
    stock_check(payload(), levels)
    invalid = payload()
    invalid['invoiceDetailsCreateRequests'][0]['quantity'] = 3
    with pytest.raises(Hold, match='stock'):
        stock_check(invalid, levels)
    with pytest.raises(Hold, match='stock'):
        stock_check(payload(), {})
    server.responses[STOCK] *= 2
    with pytest.raises(Hold, match='mapping'):
        api.inventory()
    server.responses[STOCK] = [
        dict(product_sku_barcode='X', quantity=1, lock_quantity=1, available_quantity=1)
    ]
    with pytest.raises(Hold, match='stock'):
        api.inventory()


def test_documented_status_without_customer_number_is_correlated_by_separate_track_lookup():
    server = Portal()
    api = server.client()
    assert api.lookup('ONE8001') is None
    info = server.status('ONE8001')
    result = api.lookup('ONE8001')
    assert result == dict(
        status='shipped',
        tracking='TRACK01',
        accepted_at='2026-12-17T06:11:00+00:00',
        dispatched_at='2026-12-17T07:10:00+00:00',
    )
    assert server.calls[-2:] == [
        (STATUS, {'invoiceCodes': ['ONE8001']}),
        (TRACKS, {'queryType': 1, 'queryNo': ['ONE8001']}),
    ]
    api.clock_zone = None
    with pytest.raises(Hold, match='timezone'):
        api.lookup('ONE8001')

    info.update(createTime='2026-12-17T06:11:00Z', outboundTime='2026-12-17T07:10:00Z')
    assert api.lookup('ONE8001') == result


@pytest.mark.parametrize(
    'bad',
    [
        'other',
        'duplicate',
        'pick',
        'no_proof',
        'amount_source',
        'return',
        'time',
        'fail',
        'mismatch',
        'negative',
        'different_account',
        'wrong_warehouse',
        'missing_ref',
    ],
)
def test_never_use_conflicting_evidence(bad):
    server = Portal()
    a = server.status('ONE8001')
    b = server.responses[TRACKS][0]
    if bad == 'other':
        a.update(invoiceCode='OTHER')
    if bad == 'duplicate':
        server.responses[STATUS] *= 2
    if bad == 'pick':
        b.update(expressNo='CHANGED')
    if bad == 'no_proof':
        server.responses[TRACKS] = []
    if bad == 'amount_source':
        a.update(errorMsg='private data')
    if bad == 'return':
        a.update(status=90, deliverTime=a['outboundTime'])
    if bad == 'time':
        del a['outboundTime']
    if bad == 'fail':
        a.update(failMessage='why')
    if bad == 'mismatch':
        b.update(statusName='拒收')
    if bad == 'negative':
        b.update(isOut=0)
    if bad == 'different_account':
        a.update(tenantCode='other')
    if bad == 'wrong_warehouse':
        a.update(storehouseCode='HU01')
    if bad == 'missing_ref':
        del b['orderNo']
    with pytest.raises(Hold):
        server.client().lookup('ONE8001')


@pytest.mark.parametrize(
    'result',
    [
        requests.Timeout('private'),
        requests.ConnectionError('private'),
        Reply({'code': 1, 'datas': {}}, 302),
        Reply({}, 503),
        Reply(ValueError('private')),
        Reply({'code': 0, 'message': 'private'}),
        Reply({'code': 1, 'datas': [dict(invoiceCode='ONE8001', errorMsg='private')]}),
        dict(pickCode='A', invoiceCode='OTHER'),
        None,
    ],
)
def test_creation_failures_are_never_replayed_or_echoed(result):
    server = Portal()
    server.responses[INVOICE] = result
    with pytest.raises(Hold) as exc:
        server.client().create(payload())
    assert str(exc.value) in ('provider_error', 'outcome_unknown')
    assert server.calls == [(INVOICE, [payload()])]


def test_label_does_not_confirm_dispatch():
    server = Portal()
    api = server.client()
    assert api.create(payload()) == 'TRACK01'
    info = server.status('ONE8001', '已关联物流号', sent=False)
    assert api.lookup('ONE8001')['status'] == 'label_ready'
    info['deliverTime'] = '2026-12-17 15:10:00'
    with pytest.raises(Hold, match='conflict'):
        api.lookup('ONE8001')


def test_readonly_cli_never_falls_back_or_discloses_stock_or_credentials(monkeypatch, capsys):
    from scripts.cz02_readonly import main

    monkeypatch.setenv('WMS_SALT', 'old-credential')
    monkeypatch.setenv('KUASUDA_TOKEN', 'portal-only')
    for k in ('CZ02_API_ACCOUNT', 'CZ02_API_SALT', 'CZ02_API_BASE_URL'):
        monkeypatch.delenv(k, raising=False)
    portal = Portal()
    monkeypatch.setattr(requests.Session, 'post', lambda _, url, **kw: portal.post(url, **kw))
    portal.trust_env = False
    assert main([]) == 2
    monkeypatch.setenv('CZ02_API_ACCOUNT', 'lab-only')
    monkeypatch.setenv('CZ02_API_BASE_URL', BASE)
    monkeypatch.setenv('CZ02_API_SALT', 'example-fixture')
    assert main([]) == 0 and portal.calls == []
    assert main(['--inventory']) == 0
    assert portal.calls == [(STOCK, {'storehouseCode': 'CZ02'})]
    out = capsys.readouterr().out
    assert 'rows=1' in out and all(
        x not in out for x in ('BOOK01', 'example-fixture', 'old-credential', 'portal-only')
    )


def test_no_proxy_leakage_or_unverified_redirect_with_real_request_serialization(monkeypatch):
    import json
    import requests.adapters

    captured = []

    def respond(self, request, **kwargs):
        assert kwargs.get('verify') is True and not kwargs.get('proxies')
        captured.append(request)
        response = requests.Response()
        response.status_code = 302
        response.headers['Location'] = 'https://other.invalid/capture'
        response._content = b'{}'
        response.request = request
        return response

    monkeypatch.setattr(requests.adapters.HTTPAdapter, 'send', respond)
    monkeypatch.setenv('HTTPS_PROXY', 'http://other.invalid')
    client = Cz02Client(account='lab', base_url=BASE, salt='test-value', allow_create=True)
    try:
        with pytest.raises(Hold, match='outcome_unknown'):
            client.create(payload())
    finally:
        client.close()
    assert len(captured) == 1 and captured[0].url == BASE + INVOICE
    assert captured[0].headers['salt'] == 'test-value' and json.loads(captured[0].body) == [payload()]
