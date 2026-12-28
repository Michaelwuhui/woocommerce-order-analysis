from datetime import datetime, timedelta, timezone
import json
import time
from unittest.mock import Mock

import pytest
from phase1b import rules
from phase1b.transport import Provider, Rejected, Unavailable, CREATE, STATUS

NOW = datetime.now(timezone.utc)


def order(**fields):
    return (
        dict(
            woo_id=234,
            number='872',
            prefix='strefa',
            country='PL',
            web_push_enabled=True,
            ready=True,
            status='processing',
            warehouse_id=11,
            held=False,
            currency='PLN',
            payment_method='cod',
            total='333.01',
            line_items=[dict(sku='40K-BOI', quantity=1)],
            refunds='[]',
            shipping={},
            billing=dict(
                first_name='测试',
                phone='+48 500-123-456',
                email='test@example.test',
                city='Powroźnik',
                postcode='32-020',
                address_1='Małopolskie Powroźnik 67c',
            ),
            meta_data=[],
            shipping_lines=[],
            date_created_gmt=(NOW - timedelta(hours=2)).isoformat(),
        )
        | fields
    )


def test_catalog_and_lockers():
    assert len(rules.catalog()) == 80
    points, _ = rules.lockers()
    assert len(points) == 33378
    for code in rules.catalog().values():
        payload, demand, _, _ = rules.build(order(line_items=[dict(sku=code, quantity=2)] * 2), now=NOW)
        assert demand[code] == 4
        assert payload['invoiceDetailsCreateRequests'] == [
            dict(productName='电子配件', productSkuBarcode=code, productSkuName=code, quantity=4)
        ]


def test_locker_and_suggestions():
    src = order(meta_data=[dict(key='_billing_inpost', value='CWI02M, 测试')])
    payload = rules.build(src, now=NOW)[0]
    assert (
        payload['channelCode'],
        payload['addressExt1'],
        payload['detail'],
        payload['city'],
        payload['zipCode'],
    ) == ('欧洲备货-55ZTG', '', 'Długa 531', 'Czarnochowice', '32-020')
    src.update(meta_data=[], shipping_lines=[dict(meta_data=[dict(key='locker', value='NEW999ZZ')])])
    with pytest.raises(rules.LockerFix) as info:
        rules.build(src, now=NOW)
    choices = info.value.candidates
    assert 1 <= len(choices) <= 3 and all('32-020' in item['address'] for item in choices)
    assert rules.build(src, now=NOW, replacement=choices[0]['code'])[0]['polandParcelLocker'] == choices[0]['code']
    with pytest.raises(rules.Blocked):
        rules.build(src, now=NOW, replacement='POP-WAW640')
    points, areas = rules.lockers()
    postal = next(
        code for i in range(100000) if (code := f'{i//1000:02}-{i%1000:03}') not in areas and code[:4] in areas
    )
    assert all(points[item['code']][2][:4] == postal[:4] for item in rules.suggestions(postal))


def test_note_lockers_match_whole_codes_only():
    note = 'Paczkomat: jrc01m, JRC01M. Nie POP-WAW640! 12-345, xCIL01M, CWI02M-X, ZZ999X.'
    matches = rules.note_lockers(note)
    assert [p['code'] for p in matches] == ['JRC01M', 'POP-WAW640']
    assert matches[0]['address'] == 'NSZZ Solidarności 8, 63-200 Jarocin'
    assert rules.note_lockers(None) == []
    assert not rules.note_lockers('123456789, 63-200, NOWY123, ABC-1234')


def test_missing_locker_never_autoselects_note():
    src = order(customer_note='Proszę o JRC01M', shipping_lines=[dict(method_id='inpost_paczkomaty:4')])
    src['billing']['postcode'] = '63-200'
    with pytest.raises(rules.LockerFix) as info:
        rules.build(src, now=NOW)
    assert info.value.code == ''
    assert [c['code'] for c in info.value.candidates] == ['BCHO01M', 'CIL01BAPP', 'CIL01M']
    with pytest.raises(rules.Blocked, match='推荐范围'):
        rules.build(src, replacement='JRC01M', now=NOW)
    payload, _, original, _ = rules.build(src, now=NOW, replacement='JRC01M', allow_manual=True)
    assert original == ''
    assert payload['polandParcelLocker'] == 'JRC01M' and payload['channelCode'] == '欧洲备货-55ZTG'
    assert (payload['zipCode'], payload['city'], payload['detail']) == ('63-200', 'Jarocin', 'NSZZ Solidarności 8')
    with pytest.raises(rules.Blocked, match='不在白名单'):
        rules.build(src, now=NOW, replacement='ZZ999X', allow_manual=True)


def test_manual_locker_without_nearby_suggestions():
    src = order(meta_data=[dict(key='_paczkomat_id', value='NEW999ZZ')])
    src['billing']['postcode'] = ''
    with pytest.raises(rules.LockerFix) as info:
        rules.build(src, now=NOW)
    assert not info.value.candidates
    payload = rules.build(src, now=NOW, replacement='POP-WAW640', allow_manual=True)[0]
    assert (payload['zipCode'], payload['city'], payload['province']) == ('00-001', 'Warszawa', 'Mazowieckie')


def test_manual_locker_cannot_change_delivery_or_valid_original():
    home = order(customer_note='JRC01M')
    assert rules.build(home, now=NOW)[0]['channelCode'] == '欧洲备货-55HU'
    with pytest.raises(rules.Blocked, match='上门订单'):
        rules.build(home, now=NOW, replacement='JRC01M', allow_manual=True)
    src = order(customer_note='JRC01M', meta_data=[dict(key='_paczkomat_id', value='CWI02M')])
    assert rules.build(src, now=NOW)[0]['polandParcelLocker'] == 'CWI02M'
    with pytest.raises(rules.Blocked, match='原柜号已有效'):
        rules.build(src, now=NOW, replacement='JRC01M', allow_manual=True)
    src['meta_data'].append(dict(key='locker_code', value='BCHO01M'))
    with pytest.raises(rules.Blocked, match='多个不同柜号'):
        rules.build(src, now=NOW, replacement='JRC01M', allow_manual=True)


def test_fixed_fields_and_home():
    payload, _, _, warnings = rules.build(order(), now=NOW)
    assert not warnings and rules.codes(order()) == ['strefa234', 'strefa872']
    assert 'polandParcelLocker' not in payload
    assert (
        dict(
            storehouseCode='CZ02',
            packType='0',
            contry='波兰',
            currency='PLN',
            productType='S',
            invoiceCode='strefa234',
            channelCode='欧洲备货-55HU',
            addressExt1='.',
            tel='48500123456',
            detail='67c',
            province='Małopolskie',
            invoicePrice='333.01',
        ).items()
        <= payload.items()
    )
    assert rules.detail('Warszawska 5', 'Warszawa', 'Mazowieckie') == 'Warszawska 5'
    assert rules.detail('ul. Wola', 'Wola', 'Mazowieckie') == '1'
    assert len({rules.province_for(f'{i:02}-000') for i in range(100)}) == 16


@pytest.mark.parametrize(
    'method,total,price', [('cod', '1.10', '1.10'), ('card', '234.22', '0.00'), ('other', '0.00', '0.00')]
)
def test_amount(method, total, price):
    assert rules.build(order(payment_method=method, total=total), now=NOW)[0]['invoicePrice'] == price


@pytest.mark.parametrize(
    'fields',
    [
        dict(country='HU'),
        dict(held=True),
        dict(warehouse_id=10),
        dict(status='cancelled'),
        dict(refunds=[dict(id=1)]),
        dict(web_push_enabled=False),
        dict(ready=False),
        dict(line_items=[]),
        dict(total='0.00'),
        dict(total='5.001'),
        dict(currency='EUR'),
        dict(line_items=[dict(sku='40K-BR', quantity=1), dict(sku='旧仓', quantity=1)]),
        dict(line_items=[dict(sku='40K-BR', quantity=0)]),
        dict(shipping={'phone': '+44 012345678'}),
        dict(shipping={'city': 'Warszawa', 'address_1': 'Długa'}),
        dict(shipping={'country': 'CZ'}),
        dict(meta_data=[dict(key='_tracking_number', value='已有单号')]),
        dict(billing=order()['billing'] | dict(email='bad@')),
        dict(refunds=None),
        dict(number='异常编号'),
        dict(shipping_lines=[dict(method_title='DPD')]),
    ],
)
def test_reject(fields):
    with pytest.raises(rules.Blocked):
        rules.build(order(**fields), now=NOW)


def test_warning_boundaries():
    for hours, qty, amount, count in [(120, 10, '799.99', 0), (119, 10, '799', 1), (119, 11, '800', 2)]:
        src = order(
            date_created_gmt=(NOW - timedelta(minutes=hours)).isoformat(),
            total=amount,
            line_items=[dict(sku='40K-BR', quantity=qty)],
        )
        assert len(rules.build(src, now=NOW)[3]) == count
    assert len(rules.build(order(), now=NOW, duplicate=True)[3]) == 1


def test_wire_and_deadline():
    calls = []

    class Adapter:
        def post(self, url, **kw):
            calls.append((url, kw))
            assert not kw['allow_redirects'] and kw['json']['appKey'] == '907-2'
            assert 'sign' in kw['json']
            return type(
                'Reply', (), dict(status_code=200, content=b'{}', json=lambda self: dict(code=1, datas=[]))
            )()

    client = Provider('测试', Adapter())
    assert client.lookup([f'strefa{i}' for i in range(151)]) == {}
    assert [len(json.loads(kw['json']['data'])['invoiceCodes']) for _, kw in calls] == [75, 75, 1]
    assert all(url.endswith(STATUS) for url, _ in calls)
    client.create({'invoiceCode': 'strefa234'})
    assert calls[-1][0].endswith(CREATE) and json.loads(calls[-1][1]['json']['data']) == [
        {'invoiceCode': 'strefa234'}
    ]
    with pytest.raises(Unavailable):
        client.lookup(['strefa123'], deadline=time.monotonic() - 1)

    class RejectAdapter:
        def post(self, url, **kw):
            return type(
                'Reply',
                (),
                dict(
                    status_code=200,
                    content=b'{}',
                    json=lambda self: dict(
                        code=1, datas=[dict(invoiceCode='strefa235', errorMsg='详细地址中不允许包含省市信息')]
                    ),
                ),
            )()

    with pytest.raises(Rejected, match='详细地址中不允许包含省市信息'):
        Provider('测试', RejectAdapter()).create({'invoiceCode': 'strefa235'})


@pytest.mark.parametrize(
    'bad',
    [
        dict(storehouseCode='CZ01'),
        dict(tenantCode='其他'),
        dict(pickCode='5'),
        dict(statusName='已取消', status=None),
        dict(statusName='已取消'),
        dict(errorMsg='异常'),
    ],
)
def test_remote_guard(bad):
    row = dict(invoiceCode='a1', status=5, pickCode='1' * 24) | bad
    with pytest.raises(rules.Blocked):
        rules.identify_remote(['a1'], {'a1': row})
    with pytest.raises(rules.Blocked):
        rules.identify_remote(['a1', 'a2'], {'a1': row, 'a2': row})


def test_inventory_deadline_and_signature_file(monkeypatch, tmp_path):
    salt = tmp_path / 'salt'
    salt.write_text('本机测试签名盐\n', encoding='utf8')
    monkeypatch.setenv('CZ02_SALT_FILE', str(salt))
    session = Mock()
    provider = Provider(session=session)
    with pytest.raises(Unavailable, match='查询超时'):
        provider.fetch_inventory(deadline=time.monotonic() - 1)
    session.post.assert_not_called()
    reply = session.post.return_value
    reply.status_code, reply.content = 200, b'{}'
    row = dict(productSkuBarcode='9K-SW', tenantCode='907-2', storehouseCode='CZ02',
               quantity='10', lock_quantity='2', available_quantity='8')
    for ok_code in (1, '1'):
        reply.json.return_value = dict(code=ok_code, datas=[row])
        assert provider.fetch_inventory() == [row]
    for payload in (dict(code=True, datas=[row]), dict(code=0, datas=[row]), dict(code=1, datas=[None]),
                    dict(code=1, datas=[dict(row, available_quantity=-1)]),
                    dict(code=1, datas=[dict(row, available_quantity=True)])):
        reply.json.return_value = payload
        with pytest.raises(Unavailable):
            provider.fetch_inventory()
