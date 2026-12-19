"""Offline, fail-closed tests. No real SSH program, address book, credentials or endpoints."""

from argparse import Namespace
from concurrent.futures import ThreadPoolExecutor
from copy import deepcopy
import gzip
import http.client
import json
import ssl
import threading
import time

import pytest

import cz02_api as api
from cz02_cases import Portal
from cz02_invoice import shipping_detail, province_for
from cz02_v2 import BASE_URL, STATUS, STOCK, INVOICE
from parcel_promise import Hold
from scripts import cz02_single_3727 as one
from test_cz02_api import payload

PICK = '3' * 24


def args(review=None, **kw):
    data = dict(
        confirm=one.CONFIRM if review else None, review=review, include_stock_ids=False, status_only=False
    )
    return Namespace(**{**data, **kw})


def fake_order():
    return dict(
        id='39-3727',
        woo_id=3727,
        number='3101',
        date_created_gmt='2026-12-19T05:25:33',
        date_modified_gmt='2026-12-19T05:25:35',
        paid=False,
        problem=False,
        conflict=False,
        warehouse_id=None,
        total='372.40',
        payment_method='cod',
        currency='PLN',
        status='processing',
        refunds=[],
        shipping=dict(country='PL'),
        billing=dict(
            phone='500000001', email='example@example.invalid', first_name='Synthetic', last_name='Buyer'
        ),
        shipping_lines=[dict(method_id='inpost_paczkomaty', id='15')],
        points=['CWI02M', 'CWI02M, Czarnochowice 32-020'],
        line_items=[dict(id=1, sku='W50K-WI', quantity=3), dict(id=2, sku='W50K-LI', quantity=2)],
    )


class Lab:
    def __init__(self):
        self.order = fake_order()
        self.events = []
        self.rows = {}
        self.created = None
        self.returned = [dict(invoiceCode=one.REF, status=5, statusName='已关联物流号', pickCode=PICK)]
        self.ack = PICK
        self.available = 5
        self.hook = lambda: None
        self.lose_response = False

    def remote(self, program):
        if not program.startswith(one.WIRE):
            assert 'READ ONLY' in program and 'ROLLBACK' in program
            return [deepcopy(self.order)]
        values = []
        exec(program, {'print': lambda s: values.append(json.loads(s))})
        return values[0]

    def connection(self, host, **kwargs):
        assert host == 'cod.wy-spd.com'
        lab = self

        class Connection:
            status = 200

            def request(self, method, url, data, headers):
                outer = json.loads(data)
                inner = json.loads(outer['data'])
                assert outer['appKey'] == '907-2' and method == 'POST'
                path = url.removeprefix('/apicall')
                if path == STOCK:
                    lab.events.append('stock')
                    self.rows = [
                        dict(
                            product_sku_barcode=k,
                            quantity=lab.available,
                            lock_quantity=0,
                            available_quantity=lab.available,
                        )
                        for k in one.GOODS
                    ]
                elif path == STATUS:
                    (ref,) = inner['invoiceCodes']
                    lab.events.append(ref)
                    self.rows = lab.rows.get(ref, [])
                else:
                    assert path == INVOICE and len(inner) == 1 and one.ATTEMPT.exists()
                    assert lab.created is None
                    lab.created = inner
                    lab.events.append('write')
                    lab.rows[one.REF] = lab.returned
                    if lab.lose_response:
                        raise Hold('relay')
                    self.rows = [dict(invoiceCode=one.REF, pickCode=lab.ack)]

            def getresponse(self):
                return self

            def read(self, limit):
                return json.dumps(dict(code=1, datas=self.rows)).encode()

            def close(self):
                pass

        return Connection()

    def tick(self, n):
        self.events.append(n)
        if n == 3.5:
            self.hook()


@pytest.fixture
def lab(tmp_path, monkeypatch):
    def forbidden(*a, **kw):
        pytest.fail('test attempted external I/O')

    monkeypatch.setattr(one.subprocess, 'run', forbidden)
    monkeypatch.setattr(api.requests.Session, 'post', forbidden)
    monkeypatch.setattr(api, 'Path', type('Home', (), {'home': lambda: tmp_path}))
    monkeypatch.setattr(one, 'STATE', tmp_path)
    monkeypatch.setattr(one, 'ATTEMPT', tmp_path / 'pilot.attempt')
    monkeypatch.setattr(one, 'ROOT', tmp_path)
    for d in ('state', 'data', 'config'):
        (tmp_path / d).mkdir()
    (tmp_path / 'config/.env').write_text('KUASUDA_API_SECRET=fixture-only', 'utf8')
    (tmp_path / 'state/uploaded_orders.json').write_text('{}')
    (tmp_path / 'config/my_sites.json').write_text(
        json.dumps({'sites': [dict(enabled=True, domain=one.SITE, prefix='hifancypl')]})
    )
    (tmp_path / 'data/inpost_points_pl.json.gz').write_bytes(
        gzip.compress(json.dumps({one.LOCKER: one.POINT}).encode())
    )
    (tmp_path / 'data/cz02_skus.json').write_text(
        json.dumps({k: dict(series='Sample', flavor=k, sku=k) for k in one.GOODS})
    )
    state = Lab()
    monkeypatch.setattr(api, 'sleep', state.tick)
    monkeypatch.setattr(http.client, 'HTTPSConnection', state.connection)
    monkeypatch.setattr(one, 'hk', state.remote)
    monkeypatch.setattr(ssl, 'create_default_context', lambda: object())
    return state


def test_preview_is_read_only_and_redacted(lab):
    result = one.run(args())
    assert lab.events == ['stock', one.ALIAS, one.REF] and lab.created is None and not one.ATTEMPT.exists()
    assert not any(
        s in str(result) for s in ('Synthetic', 'Buyer', '500000001', 'example.invalid', 'fixture-only')
    )
    (p,) = result['data']
    assert p['invoiceCode'] == one.REF and p['addressExt1'] == '' and p['province'] == 'Małopolskie'
    assert p['productType'] == 'S' and p['packType'] == '0'
    for x in p['invoiceDetailsCreateRequests']:
        assert x['productName'] == '电子配件'
        assert set(x) == {'productName', 'productSkuName', 'productSkuBarcode', 'quantity'}
    alt = one.run(args(include_stock_ids=True))
    for x in alt['data'][0]['invoiceDetailsCreateRequests']:
        assert x['mPid'] == x['nsPid'] == x['productSkuBarcode'] and 'hsCode' not in x
    assert alt['review'] != result['review']
    with pytest.raises(Hold, match='changed'):
        one.run(args(result['review'], include_stock_ids=True))
    assert lab.created is None


@pytest.mark.parametrize(
    'key,value',
    [
        ('number', '3102'),
        ('woo_id', 3102),
        ('conflict', True),
        ('warehouse_id', 11),
        ('paid', True),
        ('problem', True),
        ('currency', 'EUR'),
        ('status', 'cancelled'),
        ('refunds', [1]),
        ('total', '372.41'),
        ('points', ['CWI02N']),
        ('line_items', []),
        ('shipping_lines', []),
        ('payment_method', 'bacs'),
    ],
)
def test_order_pin(lab, key, value):
    lab.order[key] = value
    with pytest.raises(Hold):
        one.run(args())
    assert lab.events == []


@pytest.mark.parametrize('code', [one.REF, one.ALIAS])
def test_any_previous_upload_blocks_create(lab, code):
    review = one.run(args())['review']
    lab.rows[code] = [dict(invoiceCode=code)]
    with pytest.raises(Hold, match='duplicate'):
        one.run(args(review))
    assert not one.ATTEMPT.exists() and lab.created is None


def test_only_reviewed_exact_phrase_can_submit(lab):
    for bad in (
        args('fake', confirm='确认'),
        args('fake', confirm=one.CONFIRM + ' '),
        args(confirm=one.CONFIRM),
        args('fake', status_only=True),
    ):
        with pytest.raises(Hold, match='approval'):
            one.run(bad)
    assert lab.events == []
    review = one.run(args())['review']
    lab.order['billing']['email'] = 'changed@example.invalid'
    with pytest.raises(Hold, match='changed'):
        one.run(args(review))
    lab.available = 2
    with pytest.raises(Hold, match='stock'):
        one.run(args())
    assert not one.ATTEMPT.exists()


@pytest.mark.parametrize('change', ['ledger', 'order', 'alias', 'primary'])
def test_recheck_within_lock(lab, change):
    review = one.run(args())['review']

    def change_during_wait():
        if change == 'ledger':
            (one.ROOT / 'state/uploaded_orders.json').write_text(
                json.dumps({'x': dict(cust_order_no=one.REF)})
            )
        elif change == 'order':
            lab.order['status'] = 'cancelled'
        else:
            key = one.ALIAS if change == 'alias' else one.REF
            lab.rows[key] = [dict(invoiceCode=key)]

    lab.hook = change_during_wait
    with pytest.raises(Hold, match='local_duplicate|changed|duplicate'):
        one.run(args(review))
    assert lab.created is None and not one.ATTEMPT.exists()


@pytest.mark.parametrize('ack', [None, PICK])
def test_exactly_one_write_and_verified_status(lab, ack):
    lab.ack = ack
    preview = one.run(args())
    request = args(preview['review'])
    result = one.run(request)
    assert result == dict(
        mode='verified_readback', invoiceCode=one.REF, statusName='已关联物流号', status=5, pickCode=PICK
    )
    assert lab.events[-6:] == [3.5, one.ALIAS, one.REF, 'write', 3.0, one.REF]
    assert one.redacted(*lab.created) == preview['data']
    with pytest.raises(Hold, match='prior_attempt'):
        one.run(request)
    assert one.run(args(status_only=True))['pickCode'] == PICK
    assert lab.events.count('write') == 1


@pytest.mark.parametrize(
    'change',
    [
        {'pickCode': '1' * 24},
        {'pickCode': '３' * 24},
        {'pickCode': None},
        {'pickCode': '3' * 23},
        {'invoiceCode': one.ALIAS},
        {'invoicePrice': '372.41'},
        {'tenantCode': '907-1'},
        {'status': 60},
        {'polandParcelLocker': 'OTHER'},
        {'currency': 'EUR'},
        {'channelCode': 'other'},
        'empty',
        'timeout',
    ],
)
def test_after_write_never_retry_or_trust_create(lab, change):
    review = one.run(args())['review']
    if change == 'timeout':
        lab.lose_response = True
    elif change == 'empty':
        lab.returned = []
    else:
        lab.returned[0].update(change)
    with pytest.raises(Hold, match='outcome_unknown'):
        one.run(args(review))
    with pytest.raises(Hold, match='prior_attempt'):
        one.run(args(review))
    assert lab.events.count('write') == 1 and one.ATTEMPT.exists()


def test_serial_across_clients_and_real_endpoint_off_by_default(lab, monkeypatch):
    invoice = dict(payload(), invoiceCode=one.REF)
    client = api.Cz02Client(account='907-2', base_url=BASE_URL, salt='test')
    assert client.clock_zone.key == 'Asia/Shanghai'
    with pytest.raises(Hold, match='disabled'):
        client.create(invoice)
    client.allow_create = True
    with pytest.raises(Hold, match='approval'):
        client.create(invoice)
    with pytest.raises(Hold, match='scope'):
        client.create(dict(invoice, invoiceCode='wrong'))
    steps = []
    start = threading.Barrier(2)

    def tick(n):
        steps.append((threading.get_ident(), n))
        time.sleep(0.01)

    def submit(n):
        start.wait(timeout=4)
        return Portal().client().create(dict(invoice, invoiceCode='Lab' + str(n)))

    monkeypatch.setattr(api, 'sleep', tick)
    with ThreadPoolExecutor(2) as executor:
        assert list(executor.map(submit, [1, 2])) == ['6' * 24] * 2
    assert [n for _, n in steps] == [3.5, 3, 3.5, 3]
    assert steps[0][0] == steps[1][0] != steps[2][0] == steps[3][0]


def test_polish_detail():
    assert province_for('32-020') == 'Małopolskie'
    assert shipping_detail('Powroźnik 67c', 'Powroźnik', 'Małopolskie') == '67c'
    assert shipping_detail('MAŁOPOLSKIE, POWROŹNIK', 'Powroźnik', 'Małopolskie') == '1'
    assert shipping_detail('Długa 531', 'Czarnochowice', 'Małopolskie') == 'Długa 531'
    with pytest.raises(Hold, match='address'):
        shipping_detail('Nowy 18', 'Now', 'Region')
