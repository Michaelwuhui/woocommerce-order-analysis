"""出库证据和币对回归。两库共享合成案例，实跑业务查询、接口、导出和离线页面。"""
from contextlib import closing, contextmanager
from datetime import datetime, timezone
from decimal import Decimal
import json
import sys
from unittest.mock import patch
from urllib.parse import urlsplit

import pytest
from playwright.sync_api import expect, sync_playwright

import cz02_reconciliation as rec
import db_backend
from phase1c.lab import API, MONTH, PAGE, csrf, ledger, query
from phase1c.migration import DEFAULT
from phase1c.test_parcel_evidence import JAN, database
from phase1c.verify_browser import BASE
import wise_exchange_rates as wise


@pytest.fixture(scope='module')
def audit(database):
    db, client, sites, pg = database
    headers = csrf(client)
    for day, price in [('2027-01-01', '4.50'), ('2027-01-10', '5.50')]:
        rule = dict(DEFAULT, effective_date=day, operation_eur=price)
        assert client.post(API + '/rules', json=rule, headers=headers).status_code == 200
    return db, client, sites, pg


@pytest.fixture
def site(audit):
    db, _, sites, _ = audit
    key = next(sites)
    db.execute("INSERT INTO sites(id,url,country,manager,consumer_key,consumer_secret) VALUES(?,?,'PL','甲','','')",
               (key, f'https://r{key}.invalid'))
    db.commit()
    return key


def order(db, site, oid, status='processing', reship=None):
    meta = [dict(key='_wc_shipment_tracking_items', value=[dict(tracking_number=reship)])] if reship else []
    lines = [dict(id=1, sku='A', name='测试甲', quantity=1)]
    db.execute("""INSERT INTO orders(id,woo_id,number,source,status,currency,total,payment_method,line_items,
        warehouse_id,date_created,meta_data,is_undelivered,is_problem_return,product_loss_amount)
        VALUES(?,?,?, ?,?,'PLN',80,'cod',?,11,'2026-12-18',?,?,?,?)""",
               (oid, int(oid), oid, f'https://r{site}.invalid', status, json.dumps(lines), json.dumps(meta),
                int(bool(reship)), int(bool(reship)), 12 if reship else None))


def log(db, site, oid, way, at, reship=False, status='shipped'):
    db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,
        is_reship,status,items_json) VALUES(?,?,?,?,?,?,?,?)""",
               (oid, int(oid), f'https://r{site}.invalid', way, at, reship, status,
                json.dumps([dict(item_id=1, qty=1)])))


def snapshot(client, site, month=MONTH):
    """绕过序列化直接计算一次，再对比同筛选条件下的真实 HTTP 接口和两种文件。"""
    app = sys.modules['app']
    data, records, details, totals, skus = ledger(client, month, site=site)
    with app.app.test_request_context(API), closing(app.get_db_connection()) as conn:
        sites = rec.rows(conn, 'SELECT id,url,country,manager FROM sites WHERE id=?', (site,))
        result = rec.report(conn, rec.columns(conn, rec.DATA_TABLES), sites, data['filters'],
                            app.get_cny_rate, app.normalize_raw_name, app._is_pre_czech_switch_order,
                            app.get_full_product_name)
        assert json.loads(app.app.json.dumps(result)) == data
    pending = query(client, month, site=site, status='incomplete')
    assert pending['orders'] == [row for row in data['orders'] if row['incomplete']]
    summary = data['summary']
    for key, label in [('profit_cny', '已核实毛利 CNY'), ('loss_cny', '货损 CNY'),
                       ('revenue_cny', '有效收入 CNY'), ('known_purchase_cny', '已知采购 CNY'),
                       ('fulfillment_eur', '履约 EUR'), ('delivery_eur', '派送 EUR')]:
        assert same_money(summary[key], totals[label])
    for row, csv, excel in zip(data['orders'], records, details, strict=True):
        assert row['order_id'] == csv['系统订单'] == excel['系统订单']
        for key, label in [('profit_cny', '净毛利 CNY'), ('loss_cny', '货损 CNY'), ('return_eur', '退件 EUR'),
                           ('delivery_eur', '派送 EUR'), ('operation_eur', '操作 EUR'), ('purchase_cny', '消耗采购 CNY'),
                           ('revenue_cny', '有效收入 CNY'), ('known_fulfillment_eur', '已知履约 EUR'),
                           ('fulfillment_cny', '履约 CNY')]:
            assert (row[key] or '') == csv[label] and same_money(row[key], excel[label])
        assert ' / '.join(row['reasons']) == csv['待补原因'] == (excel['待补原因'] or '')
        assert csv['结算'].startswith('待补') == excel['结算'].startswith('待补') == row['incomplete']
        assert json.loads(csv['逐票费用、重量与依据']) == json.loads(excel['逐票费用、重量与依据']) == row['parcels']
    assert len(skus) == len(data['skus']) == int(bool(data['orders']))
    if skus:
        sku = data['skus'][0]
        assert sku['profit_cny'] == summary['profit_cny'] and same_money(sku['profit_cny'], skus[0]['已核实毛利 CNY'])
        assert sku['incomplete'] == summary['incomplete'] == skus[0]['待补']
        assert sku['revenue_cny'] == summary['revenue_cny'] and sku['loss_cny'] == summary['loss_cny']
        assert sku['purchase_cny'] == summary['known_purchase_cny']
        for key, label in [('revenue_cny', '有效收入 CNY'), ('purchase_cny', '消耗采购 CNY'),
                           ('loss_cny', '货损 CNY'), ('fulfillment_eur', '履约 EUR')]:
            assert same_money(sku[key], skus[0][label])
    print('核对', site, month, '订单/核实/待补/已知履约/货损/毛利',
          *(summary[k] for k in ('orders', 'verified', 'incomplete', 'fulfillment_eur', 'loss_cny', 'profit_cny')))
    return data


def same_money(value, actual):
    return actual is None if value is None else actual is not None and Decimal(value) == Decimal(str(actual))


@pytest.fixture(scope='module')
def browser_check(audit):
    _, client, _, _ = audit
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True, args=['--disable-background-networking',
            '--disable-component-update', '--disable-sync', '--no-proxy-server', '--host-resolver-rules=MAP * ~NOTFOUND'])
        try:
            context = browser.new_context(offline=True, service_workers='block')

            def serve(route):
                url = urlsplit(route.request.url)
                if route.request.method != 'GET' or not route.request.url.startswith(BASE + '/'):
                    return route.abort()
                if url.path not in (API, PAGE, API + '/rules') and not url.path.startswith('/static/'):
                    return route.fulfill(status=200, json=[])
                with client.get(url.path + '?' + url.query) as result:
                    route.fulfill(status=result.status_code, body=result.data, content_type=result.content_type)

            context.route('**/*', serve)
            page = context.new_page()
            errors = []
            page.on('pageerror', lambda error: errors.append(str(error)))

            def check(data):
                site, month = data['filters']['site'], data['filters']['month']
                summary = data['summary']
                for width in (1440, 390):
                    page.set_viewport_size(dict(width=width, height=900))
                    page.goto(f'{BASE}{PAGE}?month={month}&site={site}')
                    expect(page.locator('#state')).to_contain_text(f"共 {summary['orders']} 单")
                    for label, key in [('核实毛利 CNY', 'profit_cny'), ('待补订单', 'incomplete'), ('已核实订单', 'verified')]:
                        value = summary[key]
                        expect(page.locator('#cards .metric').filter(has_text=label).locator('strong')).to_have_text(
                            '—' if value is None else str(value))
                    for label, key in [('货损 CNY', 'loss_cny'), ('履约 EUR', 'fulfillment_eur'),
                                       ('已知采购 CNY', 'known_purchase_cny'), ('派送 EUR', 'delivery_eur')]:
                        expect(page.locator('#known > span').filter(has_text=label).locator('b')).to_have_text(
                            summary[key] or '—')
                    for row in data['orders']:
                        detail = page.locator('[data-order="' + row['order_id'] + '"]')
                        detail.locator('summary').click()
                        expect(detail.locator('summary')).to_contain_text((row['profit_cny'] or '—') + ' CNY')
                        expect(detail.locator('.ticket')).to_have_count(len(row['parcels']))
                        for reason in row['reasons']:
                            expect(detail).to_contain_text(reason)
                    if data['orders']:
                        expect(page.locator('#skus td:last-child')).to_have_text(summary['profit_cny'] or '—')
                    assert page.evaluate('document.documentElement.scrollWidth') == width
                    page.select_option('[name=status]', 'incomplete')
                    page.wait_for_function("new URL(location.href).searchParams.get('status') === 'incomplete'")
                    expect(page.locator('#orders details')).to_have_count(summary['incomplete'])
                    assert not errors and page.evaluate('document.documentElement.scrollWidth') == width
                    print('离线页面', width, month, '核实/待补/毛利', summary['verified'], summary['incomplete'], summary['profit_cny'])

            yield check
        finally:
            browser.close()


def test_dispatch_with_and_without_events(audit, site, browser_check):
    import fulfillment_service as service

    db, client, _, pg = audit
    for oid, status in [('601', 'processing'), ('602', 'cancelled'), ('603', 'failed')]:
        order(db, site, oid, status)
        way = oid.zfill(24)
        db.execute("INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status) VALUES(?,?,11,'packed')", (oid, oid))
        db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,weight_kg)
                      VALUES(?,?,?,'label_ready',3.001)""", (oid, oid, way))
        with patch.object(service, 'utcnow', return_value='2026-12-27 02:00:00'):
            assert service.transition_shipment(db, oid, 'exception')['shipped_at'] == '2026-12-27 02:00:00'
        if oid == '601':
            with patch.object(service, 'utcnow', return_value='2027-01-03 01:00:00'):
                service.transition_fulfillment(db, oid, 'shipped')
                service.transition_shipment(db, oid, 'in_transit')
            log(db, site, oid, way, '2027-01-03 01:00:00')
    db.commit()
    visible = [snapshot(client, site, m) for m in (MONTH, JAN)]
    assert not visible[0]['orders'] and visible[1]['summary']['profit_cny'] == '40.07'
    # 只有表结构但轨迹尚未同步时，也不能把预分配异常日期当成已核实的出库日。
    db.execute("""UPDATE oms_domain_events SET aggregate_type='unavailable'
                  WHERE aggregate_type='shipment' AND aggregate_id IN ('601','602','603')""")
    db.commit()
    assert not query(client, MONTH, site=site)['orders']
    assert query(client, JAN, site=site)['orders'] == visible[1]['orders']
    db.execute("UPDATE oms_domain_events SET aggregate_type='shipment' WHERE aggregate_type='unavailable'")
    assert db.execute("SELECT count(*) FROM oms_domain_events WHERE aggregate_type='shipment'").fetchone()[0] == 4
    if pg:
        db.execute('REVOKE SELECT ON oms_domain_events FROM woo_analysis_app')
        assert not db.execute("SELECT has_table_privilege('woo_analysis_app','oms_domain_events','SELECT')").fetchone()[0]
    else:
        db.execute('ALTER TABLE oms_domain_events RENAME TO unavailable_events')
    db.commit()
    dec, jan = [snapshot(client, site, m) for m in (MONTH, JAN)]
    browser_check(dec)
    browser_check(jan)
    assert not dec['orders'] and jan['orders'] == visible[1]['orders']
    row, = jan['orders']
    assert (row['order_id'], row['delivery_eur'], row['profit_cny']) == ('601', '5.10', '40.07')
    parcel, = row['parcels']
    assert parcel['time_source'] == 'shipping_logs.shipped_at' and parcel['weight_kg'] == '3.001'
    assert parcel['time_confirmed'] and parcel['operation_eur'] == '4.50' and parcel['effective_date'] == '2027-01-01'
    # 无同号日志时仍可用唯一关联履约单的真实时间，后续异常不能倒退至预分配月。
    db.execute("UPDATE shipping_logs SET status='pending_sync' WHERE order_id='601'")
    if not pg:
        db.execute('ALTER TABLE unavailable_events RENAME TO oms_domain_events')
    with patch.object(service, 'utcnow', return_value='2027-01-07 04:00:00'):
        service.transition_shipment(db, '601', 'exception')
        service.transition_fulfillment(db, '601', 'exception')
    if not pg:
        db.execute('ALTER TABLE oms_domain_events RENAME TO unavailable_events')
    else:
        assert not db.execute("SELECT has_table_privilege('woo_analysis_app','oms_domain_events','SELECT')").fetchone()[0]
    db.commit()
    assert not snapshot(client, site)['orders']
    row, = snapshot(client, site, JAN)['orders']
    assert row['profit_cny'] == '40.07' and row['parcels'][0]['time_source'] == 'oms_fulfillments.shipped_at'


@pytest.mark.parametrize('first', ['2026-12-31 15:00:00', '2027-01-10 01:00:00'])
def test_equal_rank_time_conflict(audit, site, browser_check, first):
    db, client, _, _ = audit
    second = '2027-01-03 01:00:00'
    for reverse in (False, True):
        oid = str(site * 10 + int(reverse))
        way = ('9' + oid).zfill(24)
        order(db, site, oid, reship=way)
        log(db, site, oid, oid.zfill(24), '2026-12-19', status='delivered')
        for when in ((second, first) if reverse else (first, second)):
            log(db, site, oid, way, when, True, 'returned')
    db.commit()
    dec, jan = [snapshot(client, site, m) for m in (MONTH, JAN)]
    browser_check(dec)
    browser_check(jan)
    assert not jan['orders'] and dec['summary']['verified'] == 0 and dec['summary']['incomplete'] == 2
    assert dec['summary']['profit_cny'] is None and dec['summary']['fulfillment_eur'] == '17.00'
    for row in dec['orders']:
        assert '出库时间冲突' in ' '.join(row['reasons']) and row['profit_cny'] is None
        assert first[:10] in row['reasons'][0] and second[:10] in row['reasons'][0]
        assert (row['revenue_cny'], row['purchase_cny'], row['loss_cny']) == ('140.00', '9.25', '0.00')
        assert row['return_eur'] == '0.00' and row['known_fulfillment_eur'] == '8.50'
        assert len(row['parcels']) == 1 and not row['returned']
    db.execute("UPDATE shipping_logs SET shipped_at=? WHERE source=? AND is_reship", (second, f'https://r{site}.invalid'))
    db.commit()
    # 等价时区写法也必须去重，不能错误识别为跨日冲突。
    for row in dec['orders']:
        oid = row['order_id']
        log(db, site, oid, ('9' + oid).zfill(24), '2027-01-03T09:00:00+08:00', True, 'returned')
    db.commit()
    dec, jan = [snapshot(client, site, m) for m in (MONTH, JAN)]
    assert (dec['summary']['profit_cny'], jan['summary']['profit_cny']) == ('129.74', '-276.06')
    for row in dec['orders']:
        assert row['profit_cny'] == '64.87' and row['loss_cny'] == '0.00'
    for row in jan['orders']:
        assert row['profit_cny'] == '-138.03' and row['loss_cny'] == '21.00' and len(row['parcels']) == 1
    if first.startswith('2026'):
        browser_check(dec)
        browser_check(jan)


def test_equivalent_instants_and_stronger_evidence(audit, site):
    db, client, _, _ = audit
    oid = str(site * 10)
    way = ('9' + oid).zfill(24)
    order(db, site, oid, reship=way)
    log(db, site, oid, oid.zfill(24), '2026-12-19', status='delivered')
    for at in ('2026-12-31 16:00:00', '2027-01-01T00:00:00+08:00'):
        log(db, site, oid, way, at, True, 'returned')
    db.commit()
    row, = snapshot(client, site, JAN)['orders']
    parcel, = row['parcels']
    assert row['profit_cny'] == '-138.03' and parcel['shipped_at'] == '2027-01-01T00:00:00+08:00'
    # 同号实发包裹提供更高优先级的确证时，低级日志之间的冲突不能覆盖确证。
    log(db, site, oid, way, '2026-12-31 15:00:00', True, 'returned')
    db.execute("INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status) VALUES(?,?,11,'shipped')", (oid, oid))
    db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,shipped_at)
                  VALUES(?,?,?,'shipped','2027-01-03')""", (oid, oid, way))
    db.commit()
    assert snapshot(client, site)['summary']['profit_cny'] == '64.87'
    row, = snapshot(client, site, JAN)['orders']
    parcel, = row['parcels']
    assert row['profit_cny'] == '-138.03' and parcel['time_source'] == 'oms_shipments.shipped_at'


@contextmanager
def isolated_rates(db, pg):
    """PG 只在应用自身会话的临时表实写，不给原表或事件表增加任何权限。"""
    if not pg:
        db.execute("DELETE FROM exchange_rates WHERE currency='EUR'")
        db.commit()
        try:
            yield db
        finally:
            db.execute("DELETE FROM exchange_rates WHERE currency='EUR'")
            db.execute("INSERT INTO exchange_rates VALUES(1,'2026-12','EUR',7.75,NULL)")
            db.commit()
        return
    with closing(sys.modules['app'].get_db_connection()) as connection:
        assert connection.execute('SELECT current_user').fetchone()[0] == 'woo_analysis_app'
        assert not connection.execute("SELECT has_table_privilege(current_user,'public.exchange_rates','INSERT')").fetchone()[0]
        connection.execute('CREATE TEMP TABLE settings(key TEXT PRIMARY KEY, value TEXT)')
        connection.execute("""CREATE TEMP TABLE exchange_rates(id SERIAL PRIMARY KEY, year_month TEXT, currency TEXT,
            rate_to_cny NUMERIC, updated_at TEXT, UNIQUE(year_month,currency))""")
        connection.execute("INSERT INTO exchange_rates(year_month,currency,rate_to_cny) VALUES('2026-12','PLN',1.75)")
        connection.commit()
        # 同一合成会话贯穿写入、回读和导出，退出时关闭连接，临时表随会话回收。
        with patch.object(db_backend, 'connect', return_value=connection), patch.object(connection, 'close'):
            yield connection


@pytest.mark.parametrize('trigger', ['auto', 'manual'])
@pytest.mark.parametrize('case', ['错源', '错目标', '颠倒', '混合', '正常', '仅历史'])
def test_wise_fallback_pair(audit, site, browser_check, trigger, case):
    db, client, _, pg = audit
    oid = str(site * 100)
    order(db, site, oid)
    log(db, site, oid, oid.zfill(24), '2026-12-19')
    db.commit()
    now = datetime(2026, 12, 21, tzinfo=timezone.utc)
    ts = int(datetime(2026, 12, 20, tzinfo=timezone.utc).timestamp()) * 1000
    wrong = dict(source='PLN', target='CNY', value='1.75', time=ts)
    if case == '错目标':
        wrong.update(source='EUR', target='USD')
    elif case == '颠倒':
        wrong.update(source='CNY', target='EUR')
    valid = dict(source='EUR', target='CNY', value='7.704115', time=ts)
    quotes = {'正常': [valid], '混合': [
        wrong, dict(wrong, source='EUR', sourceCurrency={'code': 'PLN'}),
        dict(wrong, source='EUR', targetCurrency={'code': 'USD'}), valid, dict(wrong, source='EUR', target='PLN')
    ]}.get(case, [wrong])
    calls = []

    def fake(url, **kwargs):
        calls.append(url)
        response = wise.requests.Response()
        if 'history+live' in url:
            assert kwargs['params']['source'] == 'EUR' and kwargs['params']['target'] == 'CNY'
            response.status_code = 200
            response._content = json.dumps(quotes).replace('"7.704115"', '7.704115').replace('"1.75"', '1.75').encode()
        else:
            response.status_code, response._content = 503, b''
        return response

    with isolated_rates(db, pg) as conn, patch.object(wise, '_now_utc', return_value=now), \
            patch.object(wise.requests, 'get', side_effect=fake):
        if case == '仅历史':
            conn.execute("INSERT INTO exchange_rates(year_month,currency,rate_to_cny) VALUES('2026-11','EUR',7.75)")
        wise.save_wise_auto_rate_config(conn, enabled=True, currencies=['EUR'])
        if trigger == 'auto':
            result = wise.run_auto_sync_if_due(conn, now_utc=now)
        else:
            response = client.post('/api/exchange-rates/sync-wise', json={'year_month': MONTH, 'currencies': ['EUR']})
            result = response.get_json()
            assert response.status_code in (200, 207), result
        assert len(calls) == 3 and result['trigger'] == trigger
        values = [r[0] for r in conn.execute("""SELECT CAST(rate_to_cny AS TEXT) FROM exchange_rates
            WHERE currency='EUR' AND year_month='2026-12'""").fetchall()]
        data = snapshot(client, site)
        row, = data['orders']
        print('合成币对', trigger, case, '更新/实写/履约/毛利', result['updated_count'], values,
              row['fulfillment_cny'], row['profit_cny'])
        if trigger == 'manual' and case in ('错源', '混合', '仅历史'):
            browser_check(data)
        success = case in ('正常', '混合')
        assert result['success'] is success and result['updated_count'] == int(success)
        assert result['failed_count'] == int(not success)
        assert values == (['7.70412'] if success else [])
        if trigger == 'manual':
            assert response.status_code == (200 if success else 207)
        if success:
            assert row['rates']['EUR']['rate'] == '7.70412'
            assert (row['fulfillment_cny'], row['profit_cny']) == ('65.49', '65.26')
        elif case == '仅历史':
            assert row['rates']['EUR']['month'] == '2026-11' and row['rates']['EUR']['source'] == '历史回退'
            assert (row['fulfillment_cny'], row['profit_cny']) == ('65.88', '64.87')
        else:
            assert row['incomplete'] and '缺有效汇率 EUR' in row['reasons']
            assert row['fulfillment_cny'] is row['profit_cny'] is data['summary']['profit_cny'] is None
            assert data['summary']['missing_rate'] == 1 and data['summary']['verified'] == 0
            assert (row['revenue_cny'], row['purchase_cny'], row['delivery_eur']) == ('140.00', '9.25', '3.90')
            assert (row['operation_eur'], row['packaging_eur'], row['cod_eur']) == ('2.50', '0.60', None)
