"""合成订单经过真实应用、SQLite 与原有登录和权限判断，不连接业务库。"""
import csv
from decimal import Decimal
from io import BytesIO, StringIO
import json
from pathlib import Path
import shutil

from flask import g, render_template
from openpyxl import load_workbook
import pytest

from cz02_reconciliation import calculate_fees
from phase1c.lab import API, MONTH, PAGE, WAY, csrf, login, query, seed, sqlite_lab
from phase1c.lab import RESHIP, check_cross_month, check_partial_cost, ledger, partial_cost_order, two_tickets, use_order_meta
from phase1c.migration import ARCHIVE, DEFAULT, TABLE, migrate, rollback

RULES = API + '/rules'
LINES = [dict(id=1, name='测试甲', sku='A', quantity=5, total='150'),
         dict(id=2, name='测试乙', sku='B', quantity=7, total='250')]


@pytest.fixture(scope='module')
def lab():
    with sqlite_lab() as (website, db):
        yield website, Path(website.DB_FILE)


@pytest.fixture
def case(lab, tmp_path, monkeypatch):
    import inv_common

    website, source = lab
    path = tmp_path / 'copy.sqlite'
    shutil.copyfile(source, path)
    monkeypatch.setattr(website, 'DB_FILE', str(path))
    monkeypatch.setattr(inv_common, 'DB_FILE', str(path))
    db = website.get_db_connection()
    try:
        yield website, db, login(website)
    finally:
        db.close()


@pytest.mark.parametrize('updates,expected', [
    ({}, ('1.50', '8.50', '122.00', '61.00')),
    ({'payment_method': 'stripe'}, ('0.00', '7.00', '134.00', '67.00')),
    ({'is_undelivered': 1}, ('1.50', '13.10', '-104.80', None)),
    ({'is_problem_return': 1, 'product_loss_amount': 20}, ('1.50', '13.10', '-144.80', None)),
    ({'is_problem_return': 1, 'is_undelivered': 1}, ('1.50', '13.10', '-114.80', None)),
    ({'status': 'cancelled'}, ('1.50', '8.50', '-78.00', None)),
])
def test_hand_checks(case, updates, expected):
    _, db, client = case
    seed(db, **updates)
    data = query(client)
    row, = data['orders']
    assert (row['cod_eur'], row['fulfillment_eur'], row['profit_cny'], row['margin_pct']) == expected
    assert row['profit_cny'] == data['summary']['profit_cny'] == data['skus'][0]['profit_cny']
    assert row['parcels'][0]['weight_source'] == '无实重，按首重'
    assert not row['incomplete']
    if row['returned']:
        assert row['revenue_cny'] == row['purchase_cny'] == '0.00'
        assert row['return_eur'] == '4.10' and row['unpacking_eur'] == '0.50'
        assert row['loss_cny'] == ('40.00' if 'product_loss_amount' in updates else
                                   '10.00' if 'is_problem_return' in updates else '0.00')


def test_twelve_units_and_override(case):
    _, db, client = case
    seed(db, lines=LINES, total='400', weight_kg='2.4')
    data = query(client)
    row, = data['orders']
    assert [row[k] for k in ('operation_eur', 'packaging_eur', 'delivery_eur', 'cod_eur', 'fulfillment_eur',
                              'purchase_cny', 'profit_cny', 'profit_pln')] == [
        '3.10', '0.60', '4.50', '2.00', '10.20', '120.00', '598.40', '299.20']
    assert row['quantity'] == 12 and data['summary']['parcels'] == 1
    assert row['parcels'][0]['weight_source'] == 'orders.weight_kg'
    for key in ('revenue_cny', 'fulfillment_cny', 'fulfillment_eur', 'profit_cny'):
        assert sum(Decimal(s[key]) for s in data['skus']) == Decimal(row[key])
    other = query(client, include_shelving_fee='true')['orders'][0]
    assert other['shelving_eur'] == '6.00' and other['fulfillment_eur'] == '16.20'
    assert other['profit_cny'] == '550.40'
    assert query(client)['orders'][0] == row


@pytest.mark.parametrize('qty,kg,base,delivery', [
    (10, '2', '2.50', '3.90'), (11, '2.001', '2.80', '4.50'), (12, '3', '3.10', '4.50'),
    (13, '3.001', '3.40', '5.10')])
def test_boundaries(qty, kg, base, delivery):
    parts = calculate_fees(DEFAULT, qty, Decimal(kg), True, Decimal('602'), Decimal(8), False, False)
    assert parts['delivery_eur'] == Decimal(delivery) and parts['operation_eur'] == Decimal(base)
    assert parts['cod_eur'] == Decimal('1.51')


@pytest.mark.parametrize('sql,reason', [
    ("DELETE FROM exchange_rates WHERE currency='EUR'", '缺有效汇率 EUR'),
    ("DELETE FROM exchange_rates WHERE currency='PLN'", '缺有效汇率 PLN'),
    ("UPDATE exchange_rates SET rate_to_cny=0 WHERE currency='EUR'", '缺有效汇率 EUR'),
    ("UPDATE exchange_rates SET year_month='2027-01'", '缺有效汇率 EUR'),
    ("UPDATE product_costs SET cost_currency='AUD'", '缺有效汇率 AUD'),
    ("UPDATE product_costs SET cost_price=0", '采购单价无效'),
    ("UPDATE product_costs SET warehouse_id=1", '缺有效采购成本'),
    ("UPDATE product_costs SET effective_date='2027-01-01'", '缺有效采购成本'),
    ("DELETE FROM product_mappings", '缺商品映射'),
    ("DELETE FROM cz02_fulfillment_rates", '缺有效履约费率'),
    ("UPDATE orders SET currency='CZK'", '缺有效汇率 CZK'),
    ("UPDATE orders SET payment_method='  '", '缺支付方式'),
    ("UPDATE orders SET line_items='[]'", '缺商品明细'),
])
def test_missing_is_not_zero(case, sql, reason):
    _, db, client = case
    seed(db)
    db.execute(sql)
    db.commit()
    data = query(client, status='incomplete')
    row, = data['orders']
    assert reason in ' '.join(row['reasons']) and row['incomplete']
    assert row['profit_cny'] is row['profit_pln'] is row['margin_pct'] is None
    if reason == '缺支付方式':
        assert row['cod_eur'] is None
    assert data['summary']['incomplete'] == 1 and data['summary']['verified'] == 0
    assert data['summary']['profit_cny'] is data['summary']['margin_pct'] is None
    assert all(s['profit_cny'] is None for s in data['skus'])
    csv_rows = read_csv(client)
    assert csv_rows[0]['净毛利 CNY'] == '' and reason in csv_rows[0]['待补原因']
    assert csv_rows[0]['结算'].startswith('待补')
    sheet = read_excel(client).active
    assert sheet.cell(2, [c.value for c in sheet[1]].index('净毛利 CNY') + 1).value is None


def test_partial_mix_and_historical_rates(case):
    _, db, client = case
    db.execute("UPDATE exchange_rates SET year_month='2026-11'")
    db.execute("INSERT INTO exchange_rates VALUES(3,'2026-10','AUD',4,NULL)")
    db.execute("UPDATE product_costs SET cost_currency='AUD',cost_price=2.5")
    seed(db)
    seed(db, '2-2', lines=[LINES[0], dict(name='缺失', sku='C', quantity=1)])
    data = query(client)
    rows = {r['order_id']: r for r in data['orders']}
    assert rows['2-1']['rates']['EUR'] == dict(month='2026-11', rate='8', source='历史回退')
    assert rows['2-1']['rates']['AUD']['month'] == '2026-10'
    assert rows['2-2']['profit_cny'] is None and rows['2-2']['purchase_cny'] is None
    assert data['summary']['known_purchase_cny'] == '60.00'
    assert data['summary']['missing_cost'] == 1
    assert data['summary']['verified'] == 1 and data['summary']['revenue_cny'] == '400.00'
    assert data['summary']['profit_cny'] == '122.00' and data['summary']['margin_pct'] == '61.00'
    assert data['skus'][0]['incomplete'] == 1 and data['skus'][0]['profit_cny'] == '122.00'


def test_round_per_order_then_sum(case):
    _, db, client = case
    db.execute("UPDATE exchange_rates SET rate_to_cny=2.005 WHERE currency='PLN'")
    for n in range(3):
        seed(db, 'r' + str(n), total='1')
    data = query(client)
    assert [r['revenue_cny'] for r in data['orders']] == ['2.01'] * 3
    assert data['summary']['revenue_cny'] == '6.03' and data['summary']['profit_cny'] == '-227.97'


def test_actual_oms_and_duplicate_returns(case):
    _, db, client = case
    for n in range(2):
        seed(db, str(n), shipped_at=None, warehouse_id=None, is_undelivered=n, status='processing',
             date_created='2026-09-09')
        db.execute("INSERT INTO oms_fulfillments VALUES(?,?,11,'shipped',NULL)", (str(n), str(n)))
        db.execute("INSERT INTO oms_shipments VALUES(?,?,?,'returned','2026-12-02',2.4)", (str(n), str(n), str(n)))
        db.execute("INSERT INTO oms_shipment_fulfillments VALUES(?,?)", (str(n), str(n)))
    db.commit()
    data = query(client, status='returned')
    assert data['summary']['parcels'] == data['summary']['returned'] == 2
    assert data['summary']['profit_cny'] == '-219.20'
    for row in data['orders']:
        assert row['delivery_eur'] == '4.50' and row['return_eur'] == '4.10'
        assert row['parcels'][0]['weight_source'] == 'oms_shipments.weight_kg'
    assert not query(client, status='normal')['orders']


def log(db, oid, way, at, reship=False, items=None, status='shipped', source='https://a.invalid'):
    db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,is_reship,items_json,status)
        VALUES (?,1,?,?,?,?,?,?)""", (oid, source, way, at, int(reship), json.dumps(items) if items else None, status))
    db.commit()


def test_reships_scope_and_month(case):
    _, db, client = case
    seed(db, lines=LINES, total='400', shipped_at=None, date_created='2026-11-30', payment_method='stripe')
    for _ in range(2):
        log(db, '2-1', WAY, '2026-11-30 16:00:00')
        log(db, '2-1', '8' * 24, '2026-12-18 02:00:00', True, [dict(item_id=2, qty='2')])
        log(db, '2-1', '9' * 24, '2026-12-31 16:00:00', True)
    log(db, '2-1', '3' * 24, '2026-12-02', True, status='pending_sync')
    log(db, '2-1', '4' * 24, '2026-12-02', True, source='https://b.invalid')
    log(db, '2-1', '5' * 24, '2026-12-03')
    row, = query(client)['orders']
    assert len(row['parcels']) == 2 and row['parcels'][1]['quantity'] == 2
    assert row['quantity'] == 14 and [s['quantity'] for s in query(client)['skus']] == [5, 9]
    assert row['parcels'][0]['tracking'] == WAY
    assert row['revenue_cny'] == '800.00' and row['purchase_cny'] == '120.00'
    assert row['fulfillment_eur'] == '14.60' and row['profit_cny'] == '563.20'
    row, = query(client, '2027-01')['orders']
    assert row['reship_only'] and len(row['parcels']) == 1
    assert row['revenue_cny'] == row['purchase_cny'] == '0.00'
    assert row['profit_cny'] == '-60.80' and row['margin_pct'] is None


def test_route_isolation_cancel_and_partner_history(case):
    _, db, client = case
    db.execute("INSERT INTO inv_market_warehouses VALUES('PL',11,0,1)")
    for oid, updates in [
        ('other', dict(warehouse_id=1)), ('old', dict(warehouse_id=None, date_created='2026-12-02')),
        ('route', dict(warehouse_id=None)), ('partner', dict(partner_id=1)),
        ('view', {}), ('locked', {}), ('cancelled', dict(status='cancelled', shipped_at=None)),
        ('failed', dict(status='failed', shipped_at=None)), ('ready', dict(status='processing', shipped_at=None)),
        ('fallback', dict(shipped_at=None)), ('dispatched', dict(status='failed', shipped_at=None)),
        ('elsewhere', dict(shipping='{"country":"HU"}')),
    ]:
        seed(db, oid, **updates)
    log(db, 'dispatched', '7' * 24, '2026-12-22')
    db.executescript("""CREATE VIEW phase1a_partner_orders AS SELECT * FROM orders WHERE id='view';
        INSERT INTO reconciliation_statements(id,partner_id,period_year,period_month) VALUES(1,1,2026,12);
        INSERT INTO reconciliation_statement_orders(statement_id,order_id) VALUES(1,'locked');""")
    result = query(client)
    assert {r['order_id'] for r in result['orders']} == {'route', 'fallback', 'dispatched'}
    assert '替代' in next(r for r in result['orders'] if r['order_id'] == 'fallback')['parcels'][0]['time_source']
    hu = query(client, destination_country='HU')
    assert hu['orders'][0]['order_id'] == 'elsewhere' and hu['summary']['missing_rule'] == 1


def read_csv(client):
    result = client.get(API + '/export.csv?month=' + MONTH)
    assert result.status_code == 200
    return list(csv.DictReader(StringIO(result.data.decode('utf-8-sig'))))


def read_excel(client):
    result = client.get(API + '/export.xlsx?month=' + MONTH)
    assert result.status_code == 200
    return load_workbook(BytesIO(result.data))


def test_export_scope_csv_formula_and_xlsx(case):
    website, db, client = case
    seed(db, number='  =1+1', lines=[dict(id=1, sku='@SUM(2)', name='测试甲', quantity=1)])
    seed(db, 'hidden', site='b')
    finance = login(website, 2)
    assert query(client, manager='乙')['summary']['orders'] == 1
    assert query(client, site=2)['summary']['orders'] == 1
    assert query(finance, manager='乙')['summary']['orders'] == 0
    assert query(finance)['summary']['orders'] == 1
    row, = read_csv(finance)
    assert row['订单号'].startswith("'") and WAY in row['运单号']
    assert row['净毛利 CNY'] == '122.00' and 'hidden' not in str(row)
    book = read_excel(finance)
    assert book.active.max_row == 2 and book.active['M2'].value == WAY
    assert book.worksheets[1]['A2'].value.startswith("'")
    assert all(c.data_type != 'f' and 'hidden' not in str(c.value)
               for sheet in book for cells in sheet for c in cells)
    for path in (API, PAGE, API + '/export.csv', API + '/export.xlsx'):
        assert finance.get(path + '?site=3').status_code == 403
    assert 'b.invalid' not in finance.get(PAGE).get_data(as_text=True)


def menu(website, uid):
    if uid is None:
        # 访客沿用项目独立的登录模板，公共后台模板需要登录用户。
        page = login(website, None).get('/login')
        assert page.status_code == 200
        return page.get_data(as_text=True)
    with website.app.test_request_context('/'):
        g._login_user = website.load_user(uid)
        return render_template('base.html')


@pytest.mark.parametrize('uid', [None, 10, 11, 18, 3, 4, 5, 6, 7, 8, 9])
def test_no_access_or_menu_or_writes(case, uid):
    website, db, _ = case
    seed(db, 'hidden')
    before = list(db.iterdump())
    client = login(website, uid)
    with client.session_transaction() as session:
        session['rec_csrf'] = 'synthetic'
    for path in (PAGE, API, RULES, API + '/export.csv', API + '/export.xlsx'):
        response = client.get(path)
        assert response.status_code == 403 and b'hidden' not in response.data
    for method in ('post', 'put'):
        response = getattr(client, method)(RULES, json=dict(DEFAULT, effective_date='2027-01-01'),
                                           headers={'X-Rec-CSRF': 'synthetic'})
        assert response.status_code == 403
    assert PAGE not in menu(website, uid)
    assert before == list(db.iterdump())


def test_reader_and_admin_rule_versions_and_rollback(case):
    website, db, client = case
    seed(db, 'early', shipped_at='2026-12-10')
    seed(db, 'late', shipped_at='2026-12-21')
    for uid in (1, 2):
        assert PAGE in menu(website, uid)
        for path in (PAGE, API, RULES, API + '/export.csv', API + '/export.xlsx'):
            assert login(website, uid).get(path).status_code == 200
    read = login(website, 2)
    assert 'id="ruleForm"' not in read.get(PAGE).get_data(as_text=True)
    new = dict(DEFAULT, effective_date='2026-12-21', operation_eur='3.50', include_shelving_fee=True)
    with read.session_transaction() as session:
        session['rec_csrf'] = 'synthetic'
    for method in ('post', 'put'):
        assert getattr(read, method)(RULES, json=new, headers={'X-Rec-CSRF': 'synthetic'}).status_code == 403
        assert getattr(client, method)(RULES, json=new).status_code == 403
    headers = csrf(client)
    assert client.put(RULES, headers=headers, json=dict(DEFAULT, revision=1)).status_code == 409
    assert client.post(RULES, json=new, headers=headers).status_code == 200
    assert client.post(RULES, json=new, headers=headers).status_code == 409
    late, early = query(client)['orders']
    assert early['fulfillment_eur'] == '8.50' and late['fulfillment_eur'] == '10.00'
    assert query(client, include_shelving_fee='false')['orders'][0]['fulfillment_eur'] == '9.50'
    edit = dict(new, revision=1, operation_eur='4.50')
    assert client.put(RULES, json=edit, headers=headers).status_code == 200
    assert query(client)['orders'][0]['fulfillment_eur'] == '11.00'
    assert client.put(RULES, json=edit, headers=headers).status_code == 409
    assert client.post(RULES, json=dict(new, effective_date='2027-01-01'), headers=headers).status_code == 200
    assert client.put(RULES, json=dict(edit, revision=2), headers=headers).status_code == 409
    before = query(client)
    rules = client.get(RULES).get_json()
    assert len(rules['rules']) == 3
    costs = list(db.execute('SELECT * FROM product_costs'))
    for _ in range(2):
        rollback(db)
    assert db.execute(f'SELECT count(*) FROM {ARCHIVE}').fetchone()[0] == 3
    assert client.get(API).status_code == 503
    for _ in range(2):
        migrate(db)
    assert client.get(RULES).get_json() == rules and query(client) == before
    assert list(db.execute('SELECT * FROM product_costs')) == costs


@pytest.mark.parametrize('change', [
    {'warehouse_id': 1}, {'warehouse_id': '11'}, {'destination_country': 'pl'}, {'destination_country': 'XXL'},
    {'effective_date': '2027-02-29'}, {'extra_unit_eur': '-0.01'}, {'cod_min_eur': '1.005'},
    {'operation_eur': 'NaN'}, {'packaging_eur': None}, {'delivery_eur': '1e2'},
    {'included_units': True}, {'step_kg': 0}, {'base_kg': '0.0001'}, {'cod_percent': '101'},
    {'include_shelving_fee': 1}, {'include_shelving_fee': 'false'}, {'other': 1},
])
def test_bad_rules_no_write(case, change):
    _, db, client = case
    data = dict(DEFAULT, effective_date='2027-01-01')
    data.update(change)
    assert client.post(RULES, json=data, headers=csrf(client)).status_code == 400
    assert db.execute(f'SELECT COUNT(*) FROM {TABLE}').fetchone()[0] == 1


@pytest.mark.parametrize('args', ['month=2026-13', 'status=bad', 'include_shelving_fee=0',
                                  'month=2026-12&month=2026-11', 'destination_country=1', 'partner_id=1'])
def test_bad_filters(case, args):
    _, _, client = case
    assert client.get(API + '?' + args).status_code == 400


def test_wise_ui_and_api_mock(case, monkeypatch):
    import wise_exchange_rates as wise

    _, db, client = case
    db.execute("INSERT INTO settings VALUES('wise_auto_rate_currencies','PLN,AUD,CZK,HUF')")
    db.commit()
    settings = client.get('/settings').get_data(as_text=True)
    assert 'PLN, AUD, CZK, HUF, EUR' in settings and 'value="EUR"' in settings
    assert 'js/cz02_reconciliation.js' in settings
    url = '/api/exchange-rates/auto-config'
    assert client.get(url).get_json()['config']['currencies'] == wise.DEFAULT_CURRENCIES
    assert client.post(url, json={'currencies': wise.DEFAULT_CURRENCIES[:-1]}).status_code == 200
    assert 'EUR' not in client.get(url).get_json()['config']['currencies']
    assert client.post(url, json={'currencies': ['EUR']}).get_json()['config']['currencies'] == ['EUR']
    calls = []

    def mock(code, target, session):
        calls.append((code, str(target)))
        return dict(rate_to_cny=8, provider_timestamp_utc='2026-11-20', source='模拟', source_url='模拟')

    monkeypatch.setattr(wise, 'fetch_wise_historical_rate', mock)
    result = client.post('/api/exchange-rates/sync-wise', json={'year_month': '2026-11'}).get_json()
    assert result['updated_count'] == 1 and calls == [('EUR', '2026-11-20')]
    assert db.execute("SELECT rate_to_cny FROM exchange_rates WHERE year_month='2026-11'").fetchone()[0] == 8


def test_scoped_admin_manager_and_exclusions(case):
    website, db, _ = case
    seed(db)
    seed(db, 'second', site='b')
    db.execute("UPDATE users SET name='甲',role='admin' WHERE id=3")
    db.execute('DELETE FROM user_site_permissions WHERE user_id=3')
    db.commit()
    manager = login(website, 3)
    assert [o['order_id'] for o in query(manager)['orders']] == ['2-1']
    assert manager.get(API + '/export.xlsx?site=3').status_code == 403
    db.execute('INSERT INTO user_site_exclusions(user_id,site_id) VALUES(3,2)')
    db.commit()
    assert manager.get(API).status_code == 403
    assert PAGE not in menu(website, 3)


def test_same_way_never_double_bills_or_loses_original(case):
    _, db, client = case
    seed(db)
    log(db, '2-1', WAY, '2026-12-19')
    log(db, '2-1', WAY, '2026-12-20', True)
    row, = query(client)['orders']
    assert row['profit_cny'] == '122.00' and len(row['parcels']) == 1 and not row['reship_only']
    log(db, '2-1', '4' * 24, '2026-12-22', True)
    log(db, '2-1', '5' * 24, '2026-12-23', True)
    row, = query(client)['orders']
    assert len(row['parcels']) == 3 and row['revenue_cny'] == '200.00'
    assert row['operation_eur'] == '7.50' and row['cod_eur'] == '4.50'
    assert row['profit_cny'] == '-14.00'


def test_before_first_rule_and_unconfirmed_time(case):
    _, db, client = case
    seed(db, 'nov', shipped_at='2026-11-20')
    seed(db, 'estimate', shipped_at=None)
    db.execute("UPDATE exchange_rates SET year_month='2026-11'")
    db.commit()
    history, = query(client, '2026-11')['orders']
    estimate, = query(client)['orders']
    assert history['incomplete'] and history['fulfillment_eur'] is history['profit_cny'] is None
    assert history['parcels'][0]['effective_date'] is None
    assert estimate['incomplete'] and estimate['profit_cny'] is None and '替代' in estimate['reasons'][0]


def test_other_currency_and_versioned_cost(case):
    _, db, client = case
    db.execute("INSERT INTO exchange_rates VALUES(3,'2026-12','CZK',0.35,NULL)")
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                VALUES(2,1,'EUR',2,11,'2026-12-19'),(3,1,'EUR',20,11,'2026-12-20')""")
    seed(db, currency='CZK', total='2000')
    row, = query(client)['orders']
    assert row['total'] == '2000.00' and row['currency'] == 'CZK'
    assert row['purchase_cny'] == '16.00' and row['cod_eur'] == '1.75'
    assert row['profit_cny'] == '614.00' and row['profit_pln'] == '307.00'
    assert row['items'][0]['cost_date'] == '2026-12-19'


def test_missing_one_schema_and_wrong_warehouse(case):
    _, db, client = case
    seed(db, status='processing', shipped_at=None)
    db.executescript("""CREATE VIEW invalid_legacy_view AS SELECT * FROM nonexistent_legacy_table;
        INSERT INTO oms_fulfillments VALUES('f','2-1',11,'shipped','2026-12-21');""")
    assert query(client)['orders'][0]['profit_cny'] == '122.00'
    db.execute("UPDATE warehouses SET code='OTHER' WHERE id=11")
    db.commit()
    assert client.get(API).status_code == 403
    with pytest.raises(RuntimeError, match='CZ02'):
        migrate(db)


def test_fx_helper_keeps_callers_connection_and_original_cache(case, monkeypatch):
    website, db, _ = case
    old_connect = website.get_db_connection
    calls = []

    def counted():
        calls.append(1)
        return old_connect()

    monkeypatch.setattr(website, 'get_db_connection', counted)
    with website.app.test_request_context('/orders'):
        assert website.get_cny_rate('EUR', MONTH) == (8, MONTH)
        assert website.get_cny_rate('EUR', MONTH) == (8, MONTH)
        assert len(calls) == 1
    with website.app.test_request_context(API):
        assert website.get_cny_rate('EUR', MONTH, db_conn=db) == (8, MONTH)
        assert website.get_cny_rate('PLN', '2027-01', db_conn=db) == (2, MONTH)
        assert website.get_cny_rate('AUD', MONTH, db_conn=db) == (None, None)
        assert db.execute('SELECT 1').fetchone()[0] == 1 and len(calls) == 1


def test_related_shipment_cannot_cross_site(case):
    website, db, _ = case
    seed(db, 'a', shipped_at=None, status='processing')
    seed(db, 'b', site='b', shipped_at=None, status='processing')
    db.executescript("""
        INSERT INTO oms_fulfillments VALUES('fa','a',11,'shipped',NULL),('fb','b',11,'shipped',NULL);
        INSERT INTO oms_shipments VALUES('secret','fb','private','shipped','2026-12-21',1);
        INSERT INTO oms_shipment_fulfillments VALUES('secret','fa');
    """)
    assert query(login(website, 2))['orders'] == []


@pytest.fixture
def audit(case):
    """另用独立汇率与采购价复算，防止舍入边界被整数夹具掩盖。"""
    _, db, client = case
    db.executescript("""
        UPDATE exchange_rates SET rate_to_cny=7.75 WHERE currency='EUR';
        UPDATE exchange_rates SET rate_to_cny=1.75 WHERE currency='PLN';
        UPDATE product_costs SET cost_price=9.25;
    """)
    return db, client


def prepare_transitions(db):
    db.executescript("""
        ALTER TABLE oms_shipments ADD COLUMN delivered_at TEXT;
        ALTER TABLE oms_shipments ADD COLUMN updated_at TEXT;
        ALTER TABLE oms_fulfillments ADD COLUMN updated_at TEXT;
        ALTER TABLE oms_fulfillments ADD COLUMN row_version INTEGER DEFAULT 1;
        CREATE TABLE IF NOT EXISTS oms_domain_events(
            id INTEGER PRIMARY KEY,aggregate_type TEXT,aggregate_id TEXT,event_type TEXT,from_status TEXT,to_status TEXT,
            actor_type TEXT,actor_id TEXT,actor_name TEXT,correlation_id TEXT,reason TEXT,payload_json TEXT);
    """)


@pytest.mark.parametrize('status,also_fulfillment', [
    ('pickup_ready', False), ('exception', False), ('expired', False), ('exception', True)])
def test_audit_oms_transitions(audit, status, also_fulfillment):
    from fulfillment_service import transition_fulfillment, transition_shipment

    db, client = audit
    seed(db, total='80', status='processing', shipped_at=None, date_created='2026-09-01')
    db.execute("INSERT INTO oms_fulfillments VALUES('f','2-1',11,'shipped','2026-12-19')")
    db.execute("INSERT INTO oms_shipments VALUES('s','f',?,'shipped','2026-12-19',3.001)", (WAY,))
    prepare_transitions(db)
    assert query(client)['orders'][0]['profit_cny'] == '55.57'
    assert transition_shipment(db, 's', status)['status'] == status
    if also_fulfillment:
        assert transition_fulfillment(db, 'f', 'exception')['status'] == 'exception'
    db.commit()
    data = query(client)
    row, = data['orders']
    assert (row['delivery_eur'], row['profit_cny']) == ('5.10', '55.57')
    assert data['summary']['parcels'] == data['summary']['verified'] == 1
    ticket, = row['parcels']
    assert ticket['tracking'] == WAY and ticket['weight_kg'] == '3.001'
    assert ticket['weight_source'] == 'oms_shipments.weight_kg'


def test_audit_preallocated_is_not_dispatched(audit, monkeypatch):
    import fulfillment_service as service

    db, client = audit
    seed(db, total='80', status='processing', shipped_at=None)
    db.execute("INSERT INTO oms_fulfillments VALUES('f','2-1',11,'packed',NULL)")
    db.execute("INSERT INTO oms_shipments VALUES('s','f',?,'label_ready',NULL,3.001)", (WAY,))
    prepare_transitions(db)
    assert not query(client)['orders']
    # 状态机从预分配直接转入异常会自动写入时间，不能据此认作已出库。
    monkeypatch.setattr(service, 'utcnow', lambda: '2026-12-21 03:00:00')
    assert service.transition_shipment(db, 's', 'exception')['shipped_at']
    db.commit()
    assert not query(client)['orders']
    # 后续真实在途后再次异常，以最近一次流转为准。
    service.transition_shipment(db, 's', 'in_transit')
    service.transition_shipment(db, 's', 'exception')
    db.commit()
    assert query(client)['orders'][0]['profit_cny'] == '55.57'


@pytest.mark.parametrize('first,second', [(True, False), (False, True), (True, True), (False, False)])
def test_audit_returns_by_way_and_month(audit, first, second):
    db, client = audit
    seed(db, total='80', is_undelivered=int(first))
    for i, (way, at, returned) in enumerate(((WAY, '2026-12-19', first), ('9' * 24, '2027-01-03', second))):
        for _ in range(2):
            log(db, '2-1', way, at, bool(i), status='returned' if returned else 'shipped')
        db.execute("INSERT INTO oms_fulfillments VALUES(?,'2-1',11,?,?)",
                   (str(i), 'returned' if returned else 'shipped', at))
        db.execute('INSERT INTO oms_shipments VALUES(?,?,?,?,?,NULL)',
                   (str(i), str(i), way, 'returned' if returned else 'delivered', at))
    db.commit()
    dec, = query(client)['orders']
    jan, = query(client, '2027-01')['orders']
    assert (dec['profit_cny'], jan['profit_cny']) == (
        '-101.53' if first else '64.87', '-101.53' if second else '-65.88')
    for row, returned in ((dec, first), (jan, second)):
        ticket, = row['parcels']
        assert row['returned'] is ticket['returned'] is returned
        assert (row['return_eur'], row['unpacking_eur']) == (('4.10', '0.50') if returned else ('0.00', '0.00'))
    assert not dec['reship_only'] and jan['reship_only']
    assert jan['purchase_cny'] == jan['revenue_cny'] == '0.00'
    assert query(client, '2027-01', status='returned')['orders'] == ([jan] if second else [])


def test_audit_only_reship_returned_same_month(audit):
    db, client = audit
    seed(db, total='80')
    log(db, '2-1', WAY, '2026-12-19')
    log(db, '2-1', '9' * 24, '2026-12-21', True, status='returned')
    row, = query(client)['orders']
    assert [p['returned'] for p in row['parcels']] == [False, True]
    assert (row['revenue_cny'], row['purchase_cny'], row['fulfillment_eur']) == ('140.00', '9.25', '21.60')
    assert row['profit_cny'] == '-36.65'


def test_audit_order_flag_mirrors_reship_way(audit):
    db, client = audit
    seed(db, total='80', tracking_number='9' * 24, is_undelivered=1, carrier_status='returned')
    log(db, '2-1', WAY, '2026-12-19')
    log(db, '2-1', '9' * 24, '2027-01-03', True, status='returned')
    dec, = query(client)['orders']
    jan, = query(client, '2027-01')['orders']
    assert (dec['profit_cny'], jan['profit_cny']) == ('64.87', '-101.53')
    assert not dec['returned'] and jan['returned']


@pytest.mark.parametrize('mapping,price,profit', [
    ('并存', '33.00', '41.12'), ('仅精准', '33.00', '41.12'), ('完整名通用', '33.00', '41.12'),
    ('原名回退', '9.25', '64.87'), ('缺失', None, None)])
def test_audit_variation_mapping(audit, mapping, price, profit):
    db, client = audit
    item = dict(id=1, name='样品', quantity=1, meta_data=[dict(key='pa_smak', value='gold', display_value='金色')])
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(2,2,'CNY',33,11,'2026-01-01')""")
    if mapping in ('并存', '原名回退', '完整名通用'):
        db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('样品','',1)")
    if mapping in ('并存', '完整名通用'):
        db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('样品','https://a.invalid',1)")
    if mapping in ('并存', '仅精准', '完整名通用'):
        db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('样品 - 金色',?,2)",
                   ('' if mapping == '完整名通用' else 'https://a.invalid',))
    if mapping == '并存':
        db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('样品 - 金色','',1)")
    db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('样品 - 金色','https://b.invalid',1)")
    seed(db, total='80', lines=[item])
    row, = query(client)['orders']
    assert (row['purchase_cny'], row['profit_cny']) == (price, profit)
    assert row['incomplete'] == (price is None)
    if price is None:
        assert '缺商品映射' in row['reasons'][0]


def test_audit_partial_fee_totals_and_exports(audit):
    db, client = audit
    rule = dict(DEFAULT, destination_country='HU', effective_date='2026-12-20')
    assert client.post(RULES, json=rule, headers=csrf(client)).status_code == 200
    seed(db, total='80', shipping='{"country":"HU"}')
    for _ in range(2):
        log(db, '2-1', '9' * 24, '2026-12-21', True)
    params = dict(month=MONTH, destination_country='HU')
    data = query(client, **params)
    row, = data['orders']
    assert row['incomplete'] and row['reasons'] == ['2026-12-19 缺有效履约费率']
    assert [p['fulfillment_eur'] for p in row['parcels']] == [None, '8.50']
    assert row['fulfillment_eur'] is row['profit_cny'] is None
    summary = data['summary']
    assert summary['verified'] == 0 and summary['missing_rule'] == 1 and summary['parcels'] == 2
    assert summary['profit_cny'] is data['skus'][0]['profit_cny'] is None
    csv_response = client.get(API + '/export.csv', query_string=params)
    excel_response = client.get(API + '/export.xlsx', query_string=params)
    assert csv_response.status_code == excel_response.status_code == 200
    record, = csv.DictReader(StringIO(csv_response.data.decode('utf-8-sig')))
    book = load_workbook(BytesIO(excel_response.data))

    def excel_row(title):
        header, values = book[title].values
        return dict(zip(header, values))

    detail, totals = excel_row('逐单对账'), excel_row('指标与已知小计')
    assert record['净毛利 CNY'] == '' and detail['净毛利 CNY'] is totals['已核实毛利 CNY'] is None
    for label, key, expected in [('操作 EUR', 'operation_eur', '2.50'), ('派送 EUR', 'delivery_eur', '3.90'),
                                 ('包材 EUR', 'packaging_eur', '0.60'), ('COD EUR', 'cod_eur', '1.50')]:
        assert summary[key] == row[key] == record[label] == expected
        assert Decimal(str(detail[label])) == Decimal(str(totals[label])) == Decimal(expected)
    assert summary['fulfillment_eur'] == data['skus'][0]['fulfillment_eur'] == '8.50'
    assert summary['fulfillment_cny'] == '65.88' and totals['履约 EUR'] == Decimal('8.50')
    assert record['已知履约 EUR'] == '8.50' and detail['已知履约 EUR'] == Decimal('8.50')
    seed(db, 'hu-2', total='80', shipping='{"country":"HU"}', shipped_at='2026-12-23')
    mixed = query(client, **params)
    assert mixed['summary']['operation_eur'] == '5.00' and mixed['summary']['fulfillment_eur'] == '17.00'
    assert mixed['summary']['profit_cny'] == mixed['skus'][0]['profit_cny'] == '64.87'


@pytest.mark.parametrize('trigger', ['auto', 'manual'])
@pytest.mark.parametrize('source', ['wise_history_page', 'wise_rates_api'])
def test_audit_wise_decimal_to_profit(audit, monkeypatch, trigger, source):
    from datetime import datetime, timezone
    import wise_exchange_rates as wise

    db, client = audit
    seed(db, total='80')
    db.execute("DELETE FROM exchange_rates WHERE currency='EUR'")
    wise.save_wise_auto_rate_config(db, currencies=['EUR'], enabled=True)
    now = datetime(2026, 12, 21, tzinfo=timezone.utc)
    timestamp = int(datetime(2026, 12, 20, tzinfo=timezone.utc).timestamp()) * 1000
    monkeypatch.setattr(wise, '_now_utc', lambda now_utc=None: now)
    calls = []

    def fake(url, **kwargs):
        calls.append(url)
        response = wise.requests.Response()
        response.status_code = 200
        if 'history+live' in url:
            payload = '[{"time":%d,"value":7.704115}]' % timestamp
        elif source == 'wise_history_page':
            payload = ('<script id="__NEXT_DATA__" type="application/json">'
                       '{"props":{"pageProps":{"model":{"historicalRate":'
                       '{"value":7.704115,"providerTimestamp":%d}}}}}</script>') % timestamp
        else:
            response.status_code, payload = 503, ''
        response._content = payload.encode()
        return response

    monkeypatch.setattr(wise.requests, 'get', fake)
    if trigger == 'auto':
        summary = wise.run_auto_sync_if_due(db, now_utc=now)
    else:
        response = client.post('/api/exchange-rates/sync-wise', json={'year_month': MONTH})
        assert response.status_code == 200
        summary = response.get_json()
    assert summary['success'] and summary['trigger'] == trigger and summary['updated_count'] == 1
    sync, = summary['results']
    assert sync['source'] == source and len(calls) == (1 if source == 'wise_history_page' else 3)
    stored, = db.execute("SELECT CAST(rate_to_cny AS TEXT) FROM exchange_rates WHERE currency='EUR'").fetchone()
    row, = query(client)['orders']
    assert (str(sync['rate_to_cny']), stored, row['rates']['EUR']['rate'], row['fulfillment_cny'], row['profit_cny']) == (
        '7.70412', '7.70412', '7.70412', '65.49', '65.26')



@pytest.mark.parametrize('explicit', [True, False])
def test_round3_order_meta_identifies_reship(audit, explicit):
    db, client = audit
    two_tickets(db)
    if not explicit:
        db.execute("UPDATE shipping_logs SET status='shipped' WHERE is_reship")
    use_order_meta(db, RESHIP, RESHIP)
    check_cross_month(client, '-101.53', '0.00')
    assert query(client, status='normal')['orders'][0]['profit_cny'] == '64.87'
    assert query(client, '2027-01', status='returned')['orders'][0]['return_eur'] == '4.10'


@pytest.mark.parametrize('meta', [True, False])
@pytest.mark.parametrize('amount,profit,loss', [('12', '-122.53', '21.00'), (None, '-110.78', '9.25')])
def test_round3_problem_belongs_to_reship(audit, meta, amount, profit, loss):
    db, client = audit
    two_tickets(db, problem=True, loss=amount, flag=False)
    if meta:
        use_order_meta(db, RESHIP)
    check_cross_month(client, profit, loss)


def test_round3_same_month_loss_once(audit):
    db, client = audit
    two_tickets(db, problem=True, loss='12')
    db.execute("UPDATE shipping_logs SET shipped_at='2026-12-25' WHERE is_reship")
    use_order_meta(db, RESHIP)
    data, (record,), (detail,), totals, _ = ledger(client)
    row, = data['orders']
    assert [p['returned'] for p in row['parcels']] == [False, True]
    assert row['loss_cny'] == record['货损 CNY'] == '21.00' and detail['货损 CNY'] == totals['货损 CNY'] == 21
    assert (row['revenue_cny'], row['purchase_cny'], row['profit_cny']) == ('140.00', '9.25', '-57.65')
    assert not query(client, '2027-01')['orders']


def test_round3_partial_reship_loss_uses_actual_units_and_version(audit):
    db, client = audit
    lines = [dict(id=1, name='测试甲', sku='A', quantity=2), dict(id=2, name='测试乙', sku='B', quantity=1)]
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(2,1,'CNY',14,11,'2026-12-21')""")
    seed(db, total='80', tracking_number=RESHIP, is_problem_return=1, shipped_at=None, lines=lines)
    log(db, '2-1', WAY, '2026-12-19', status='delivered')
    for _ in range(2):
        log(db, '2-1', RESHIP, '2026-12-21', True, [dict(item_id=1, qty=1)], status='returned')
    data = query(client)
    row, = data['orders']
    assert [p['is_problem_return'] for p in row['parcels']] == [False, True]
    assert (row['purchase_cny'], row['loss_cny'], row['profit_cny']) == ('27.75', '14.00', '-69.15')
    assert [sku['loss_cny'] for sku in data['skus']] == ['14.00', '0.00']


@pytest.mark.parametrize('ways', [[], [''], [WAY, RESHIP], ['2' * 24]])
def test_round3_unresolved_return_not_verified(audit, ways):
    db, client = audit
    two_tickets(db, problem=True, loss='12')
    db.execute("UPDATE shipping_logs SET status='shipped'")
    use_order_meta(db, *ways)
    for month in (MONTH, '2027-01'):
        data, (record,), (detail,), totals, _ = ledger(client, month)
        row, = data['orders']
        assert row['incomplete'] and '归属待核' in ' '.join(row['reasons'])
        assert row['loss_cny'] is row['return_eur'] is row['profit_cny'] is None
        assert data['summary']['verified'] == 0 and data['summary']['profit_cny'] is None
        assert record['净毛利 CNY'] == '' and '归属待核' in record['待补原因']
        assert detail['净毛利 CNY'] is totals['已核实毛利 CNY'] is None
        assert not query(client, month, status='normal')['orders']
        assert query(client, month, status='incomplete')['orders'] == [row]


def test_round3_conflicting_direct_and_meta(audit):
    db, client = audit
    two_tickets(db)
    db.execute('ALTER TABLE orders ADD COLUMN meta_data TEXT')
    db.execute('UPDATE orders SET meta_data=?', (json.dumps([dict(key='_tracking_number', value=WAY)]),))
    db.commit()
    for month in (MONTH, '2027-01'):
        row, = query(client, month)['orders']
        assert row['incomplete'] and row['profit_cny'] is None and '归属待核' in ' '.join(row['reasons'])


def test_round3_single_return_without_way_or_only_one_return_evidence(audit):
    db, client = audit
    two_tickets(db)
    use_order_meta(db)
    check_cross_month(client, '-101.53', '0.00')
    db.execute("UPDATE shipping_logs SET status='pending_sync' WHERE is_reship")
    db.execute("UPDATE shipping_logs SET status='shipped' WHERE NOT is_reship")
    db.commit()
    row, = query(client)['orders']
    assert row['returned'] and row['profit_cny'] == '-101.53'


@pytest.mark.parametrize('has_log', [True, False])
def test_round3_preallocation_clock(audit, monkeypatch, has_log):
    import fulfillment_service as service

    db, client = audit
    seed(db, total='80', status='processing', shipped_at=None)
    db.execute("INSERT INTO oms_fulfillments VALUES('f','2-1',11,'packed',NULL)")
    db.execute("INSERT INTO oms_shipments VALUES('s','f',?,'label_ready',NULL,3.001)", (WAY,))
    prepare_transitions(db)
    monkeypatch.setattr(service, 'utcnow', lambda: '2026-12-27 01:00:00')
    assert service.transition_shipment(db, 's', 'exception')['shipped_at'] == '2026-12-27 01:00:00'
    db.commit()
    assert not query(client)['orders']
    monkeypatch.setattr(service, 'utcnow', lambda: '2027-01-03 04:00:00')
    service.transition_fulfillment(db, 'f', 'shipped')
    service.transition_shipment(db, 's', 'in_transit')
    db.commit()
    if has_log:
        log(db, '2-1', WAY, '2027-01-03 04:00:00')
    for status in ('in_transit', 'exception'):
        service.transition_shipment(db, 's', status)
        db.commit()
        dec, jan = query(client), query(client, '2027-01')
        assert (dec['summary']['profit_cny'], jan['summary']['profit_cny']) == (None, '55.57')
        assert not dec['orders']
        row, = jan['orders']
        ticket, = row['parcels']
        assert ticket['shipped_at'].startswith('2027-01-03') and ticket['weight_kg'] == '3.001'
        assert ticket['time_source'] == ('shipping_logs.shipped_at' if has_log else 'oms_fulfillments.shipped_at')
        assert ticket['time_confirmed'] and ticket['delivery_eur'] == '5.10'
        _, (record,), (detail,), _, _ = ledger(client, '2027-01')
        assert record['净毛利 CNY'] == '55.57' and str(detail['净毛利 CNY']) == '55.57'


def test_round3_unconfirmed_transition_time_is_not_profit(audit, monkeypatch):
    import fulfillment_service as service

    db, client = audit
    seed(db, total='80', status='processing', shipped_at=None)
    db.execute("INSERT INTO oms_fulfillments VALUES('f','2-1',11,'packed',NULL)")
    db.execute("INSERT INTO oms_shipments VALUES('s','f',?,'label_ready',NULL,3.001)", (WAY,))
    prepare_transitions(db)
    monkeypatch.setattr(service, 'utcnow', lambda: '2026-12-27 01:00:00')
    service.transition_shipment(db, 's', 'exception')
    monkeypatch.setattr(service, 'utcnow', lambda: '2027-01-23 04:00:00')
    service.transition_shipment(db, 's', 'in_transit')
    db.commit()
    assert not query(client)['orders']
    row, = query(client, '2027-01', status='incomplete')['orders']
    ticket, = row['parcels']
    assert not ticket['time_confirmed'] and ticket['time_source'] == 'oms_shipments.updated_at（替代）'
    assert row['profit_cny'] is None and '替代时间' in row['reasons'][0]


def test_round3_partial_purchase(audit):
    db, client = audit
    partial_cost_order(db)
    check_partial_cost(db, client)


def test_round3_never_share_cents_between_orders(audit):
    db, client = audit
    db.execute("UPDATE product_costs SET cost_currency='PLN', cost_price=1.10")
    for oid in ('p1', 'p2'):
        seed(db, oid, lines=[dict(id=1, name='测试甲', sku='A', quantity=1),
                             dict(id=2, name='无映射', sku='B', quantity=1)])
    data = query(client, status='incomplete')
    assert [row['known_purchase_cny'] for row in data['orders']] == ['1.93', '1.93']
    assert data['summary']['known_purchase_cny'] == data['skus'][0]['purchase_cny'] == '3.86'
    assert data['skus'][1]['purchase_cny'] is None and data['summary']['profit_cny'] is None


def test_auto_product_recognition_fallback(audit):
    db, client = audit
    db.execute("INSERT OR REPLACE INTO brands(id, name, aliases) VALUES(99, 'FumotTest', '[\"RandMTest\"]')")
    db.execute(
        "INSERT INTO product_costs(id, brand_id, puff_count, cost_currency, cost_price, warehouse_id, effective_date) "
        "VALUES(99, 99, 40000, 'CNY', 46, 11, '2026-12-01')"
    )
    seed(db, 'auto-1', total='100', lines=[
        dict(id=1, name='FumotTest Leopard 40000 Puffs - STRAWBERRY ICE', sku='40K-SI', quantity=1, total='100')
    ])
    data = query(client)
    assert data['summary']['verified'] == 1 and data['summary']['missing_cost'] == 0
    assert data['orders'][0]['purchase_cny'] == '46.00' and data['orders'][0]['profit_cny'] == '63.12'
