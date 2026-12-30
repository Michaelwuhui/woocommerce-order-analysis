"""用项目履约表和原状态机验证残缺轨迹、争议原票及补证后的逐月对账。"""
from contextlib import closing, ExitStack
from decimal import Decimal as D, ROUND_HALF_UP
from itertools import count
import sqlite3
from unittest.mock import patch

import pytest

import db_backend
from phase1c import lab, test_postgres as pg17
from phase1c.lab import API, MONTH, csrf, ledger, login, query
from phase1c.migration import DEFAULT
from phase1c.test_time_and_currency import JAN, browser_check, log, order, site, snapshot

START = '2027-01-03 01:00:00'
LATE = '2027-01-10 01:00:00'
EARLY = '2026-12-22 01:00:00'


def oms_schema():
    """从项目迁移产生的空表取结构，避免只用手写缩减表模拟首次发运。"""
    from inv_migrations import up_006, up_020

    with closing(sqlite3.connect(':memory:')) as conn:
        conn.executescript('CREATE TABLE warehouses(id INTEGER,code TEXT,country TEXT);'
                           'CREATE TABLE settings(key TEXT PRIMARY KEY,value TEXT);')
        up_006(conn)
        up_020(conn)
        return ''.join(conn.execute('SELECT sql FROM sqlite_master WHERE name=?', (name,)).fetchone()[0] + ';'
                       for name in ('oms_fulfillments', 'oms_shipments', 'oms_shipment_fulfillments', 'oms_domain_events'))


@pytest.fixture(scope='module', params=['sqlite', 'postgres'])
def audit(request):
    pg = request.param == 'postgres'
    schema = oms_schema()
    common = lab.COMMON.replace('CREATE TABLE oms_', 'CREATE TABLE IF NOT EXISTS oms_')
    with ExitStack() as stack:
        if pg:
            env, raw = stack.enter_context(pg17.cluster())
            schema = schema.replace('INTEGER PRIMARY KEY AUTOINCREMENT', 'SERIAL PRIMARY KEY')
            with patch.object(pg17, 'COMMON', common), patch.object(
                    pg17, 'SCHEMA', schema + pg17.SCHEMA.replace('CREATE TABLE oms_', 'CREATE TABLE IF NOT EXISTS oms_')):
                pg17.install(env, raw)
            raw.execute('ALTER TABLE shipping_logs ADD COLUMN woo_order_id INTEGER')
            website = pg17.offline_postgres(env, stack)
            raw.row_factory = db_backend._compat_row_factory
            db = db_backend.PgCompatConnection(None, raw)
        else:
            with patch.object(lab, 'COMMON', schema + common):
                website, raw = stack.enter_context(lab.sqlite_lab())
            db = raw
        lab.use_order_meta(raw)
        db.execute("UPDATE exchange_rates SET rate_to_cny=7.75 WHERE currency='EUR'")
        db.execute("UPDATE exchange_rates SET rate_to_cny=1.75 WHERE currency='PLN'")
        db.execute("UPDATE product_costs SET cost_price=9.25")
        db.commit()
        client = login(website)
        headers = csrf(client)
        for day, fee in [('2027-01-01', '4.50'), ('2027-01-10', '5.25')]:
            rule = dict(DEFAULT, effective_date=day, operation_eur=fee)
            assert client.post(API + '/rules', json=rule, headers=headers).status_code == 200
        yield db, client, count(40), pg


def expected(operation, delivery):
    due = D('80') * D('1.75')
    fx = D('7.75')
    cod = max(D('1.50'), due / fx * D('0.02'))
    fee = D(operation) + D('0.60') + D(delivery) + cod
    return str(fee), str(due - D('9.25') - (fee * fx).quantize(D('0.01'), rounding=ROUND_HALF_UP))


def shipment(db, site, oid, status='processing', *, preallocated=True):
    import fulfillment_service as service

    order(db, site, oid, status)
    db.execute("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
                  VALUES(?,?,11,'packed',?)""", (oid, oid, oid))
    db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,weight_kg)
                  VALUES(?,?,?,'label_ready',3.001)""", (oid, oid, oid.zfill(24)))
    if preallocated:
        clock = '2026-12-27 02:00:00'
        with patch.object(service, 'utcnow', return_value=clock):
            assert service.transition_shipment(db, oid, 'exception')['shipped_at'] == clock


def advance(db, oid, when, state, *, dispatch=False):
    import fulfillment_service as service

    with patch.object(service, 'utcnow', return_value=when):
        if dispatch:
            assert service.transition_fulfillment(db, oid, 'shipped')['shipped_at'] == when
        assert service.transition_shipment(db, oid, state)['status'] == state


def retain_events(db, oid, *states):
    marks = ','.join('?' for _ in states)
    clause = f'AND to_status NOT IN ({marks})' if states else ''
    db.execute(f"""UPDATE oms_domain_events SET aggregate_type='missing'
                   WHERE aggregate_id=? AND aggregate_type='shipment' {clause}""", (oid, *states))


@pytest.mark.parametrize('mode', ['完整', '全缺', '缺首段', '中间残段', '仅签收末段', '不可读', '缺首再异常', '实发再异常'])
def test_dispatch_origin(audit, site, browser_check, mode):
    db, client, _, pg = audit
    oid = str(site * 100)
    shipment(db, site, oid, preallocated=mode != '实发再异常')
    advance(db, oid, START, 'shipped' if mode == '实发再异常' else 'in_transit', dispatch=True)
    log(db, site, oid, oid.zfill(24), START)
    if mode.endswith('再异常'):
        advance(db, oid, LATE, 'exception')
    elif mode != '缺首段':
        advance(db, oid, '2027-01-08 02:00:00', 'pickup_ready')
        advance(db, oid, LATE, 'delivered')
    if mode == '全缺':
        retain_events(db, oid)
    elif mode in ('缺首段', '中间残段', '仅签收末段', '缺首再异常'):
        retain_events(db, oid, {'仅签收末段': 'delivered', '中间残段': 'pickup_ready',
                                '缺首再异常': 'exception'}.get(mode, 'in_transit'))
        if mode == '缺首再异常':
            db.execute("UPDATE oms_domain_events SET aggregate_type='missing' WHERE aggregate_id=? AND from_status='label_ready'", (oid,))
    elif mode == '不可读':
        db.execute('REVOKE SELECT ON oms_domain_events FROM woo_analysis_app' if pg
                   else 'ALTER TABLE oms_domain_events RENAME TO hidden_events')
    db.commit()
    try:
        for with_log in (True, False):
            if not with_log:
                db.execute("UPDATE shipping_logs SET status='pending_sync' WHERE order_id=?", (oid,))
                db.commit()
            dec, jan = [query(client, month, site=site) for month in (MONTH, JAN)]
            print(mode, '有日志' if with_log else '仅履约', '12月/1月 票数、操作、派送、履约、毛利',
                  *[tuple(r['summary'][k] for k in ('parcels', 'operation_eur', 'delivery_eur',
                                                   'fulfillment_eur', 'profit_cny')) for r in (dec, jan)])
            assert not dec['orders'] and jan['summary']['parcels'] == jan['summary']['verified'] == 1
            row, = jan['orders']
            ticket, = row['parcels']
            assert ticket['shipped_at'] == '2027-01-03T09:00:00+08:00' and ticket['time_confirmed']
            if mode != '实发再异常':
                assert ticket['time_source'] == ('shipping_logs.shipped_at' if with_log else 'oms_fulfillments.shipped_at')
            assert (ticket['weight_kg'], ticket['weight_source']) == ('3.001', 'oms_shipments.weight_kg')
            assert (row['operation_eur'], row['delivery_eur']) == ('4.50', '5.10')
            assert (row['fulfillment_eur'], row['profit_cny']) == expected('4.50', '5.10') == ('11.70', '40.07')
            if mode in ('缺首段', '仅签收末段') and with_log:
                assert snapshot(client, site, JAN) == jan
                browser_check(jan)
    finally:
        if mode == '不可读':
            db.execute('GRANT SELECT ON oms_domain_events TO woo_analysis_app' if pg
                       else 'ALTER TABLE hidden_events RENAME TO oms_domain_events')
            db.commit()


def test_preassigned_without_dispatch(audit, site):
    db, client, _, _ = audit
    for n, status in enumerate(('processing', 'cancelled', 'failed')):
        oid = str(site * 100 + n)
        shipment(db, site, oid, status)
        retain_events(db, oid)
        other = str(site * 100 + 10 + n)
        shipment(db, site, other, status, preallocated=False)
        if status != 'processing':
            advance(db, other, START, 'cancelled')
    db.commit()
    for month in (MONTH, JAN):
        assert not query(client, month, site=site)['orders']


def test_unproven_origin_keeps_weight(audit, site):
    db, client, _, _ = audit
    oid = str(site * 100)
    shipment(db, site, oid)
    advance(db, oid, START, 'in_transit')
    advance(db, oid, LATE, 'delivered')
    retain_events(db, oid, 'delivered')
    db.commit()
    assert not query(client, MONTH, site=site)['orders']
    data = snapshot(client, site, JAN)
    row, = data['orders']
    parcel, = row['parcels']
    assert row['incomplete'] and not parcel['time_confirmed'] and parcel['weight_kg'] == '3.001'
    assert not row['shipped_at']
    assert row['profit_cny'] is row['operation_eur'] is parcel['effective_date'] is None
    # 另一张补发票的日志不能替代原票起点，也不应继承原票实重。
    log(db, site, oid, ('8' + oid).zfill(24), START, reship=True)
    db.commit()
    row, = snapshot(client, site, JAN)['orders']
    original, reship = row['parcels']
    assert not original['time_confirmed'] and original['weight_kg'] == '3.001'
    assert reship['time_confirmed'] and reship['weight_kg'] is None and reship['delivery_eur'] == '3.90'
    assert row['known_fulfillment_eur'] == '10.50' and row['profit_cny'] is None


@pytest.mark.parametrize('alt', [LATE, EARLY])
def test_conflicting_original_dates(audit, site, browser_check, alt):
    db, client, _, _ = audit
    for n, sequence in enumerate(((START, alt), (alt, START))):
        oid = str(site * 100 + n)
        order(db, site, oid)
        for when in (*sequence, sequence[0], '2027-01-03T09:00:00+08:00'):
            log(db, site, oid, oid.zfill(24), when, status='delivered')
    db.commit()
    dates = sorted([START[:10], alt[:10]])
    cross = alt == EARLY
    for month in ([MONTH, JAN] if cross else [JAN]):
        data = snapshot(client, site, month)
        summary = data['summary']
        assert summary['orders'] == summary['incomplete'] == 2 and summary['verified'] == summary['parcels'] == 0
        assert summary['profit_cny'] is summary['operation_eur'] is summary['fulfillment_eur'] is None
        sku, = data['skus']
        assert sku['orders'] == sku['incomplete'] == 2 and sku['profit_cny'] is None
        pending, records, details, totals, _ = ledger(client, month, site=site, status='incomplete')
        assert pending['orders'] == data['orders'] and totals['已核实'] == 0
        for row, csv, excel in zip(data['orders'], records, details, strict=True):
            reason = ' '.join(row['reasons'])
            assert row['incomplete'] and not row['shipped_at'] and not row['reship_only']
            assert row['profit_cny'] is row['operation_eur'] is row['fulfillment_eur'] is None
            assert '出库时间冲突' in reason and all(day in reason for day in dates)
            way = row['order_id'].zfill(24)
            assert way in reason and way in csv['运单号'] and excel['运单号'] == way
            assert csv['出库时间（北京时间）'] == '' and excel['出库时间（北京时间）'] is None
            assert csv['净毛利 CNY'] == '' and excel['净毛利 CNY'] is None
            assert csv['待补原因'] == excel['待补原因'] == reason
            assert row['pending_parcels'][0]['candidate_dates'] == dates and not row['parcels']
        if cross:
            assert summary['revenue_cny'] is summary['known_purchase_cny'] is summary['loss_cny'] is None
        else:
            assert summary['revenue_cny'] == '280.00' and summary['known_purchase_cny'] == '18.50'
            assert summary['delivery_eur'] == '7.80' and summary['cod_eur'] == '3.00'
        assert not query(client, month, site=site, manager='乙')['orders']
        assert not query(client, month, site=2)['orders']
        browser_check(data)
    assert not query(client, '2027-02', site=site)['orders']
    if not cross:
        assert not query(client, MONTH, site=site)['orders']
    for resolved in (START, LATE):
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE source=?', (resolved, f'https://r{site}.invalid'))
        for n in range(2):
            oid = str(site * 100 + n)
            log(db, site, oid, oid.zfill(24), resolved[:10] + 'T09:00:00+08:00', status='delivered')
        db.commit()
        assert not query(client, MONTH, site=site)['orders']
        repaired = snapshot(client, site, JAN)
        op = '4.50' if resolved == START else '5.25'
        fee, profit = expected(op, '3.90')
        assert repaired['summary']['verified'] == repaired['summary']['parcels'] == 2
        assert repaired['summary']['profit_cny'] == str(2 * D(profit)) == ('98.74' if resolved == START else '87.12')
        for row in repaired['orders']:
            assert len(row['parcels']) == 1 and row['operation_eur'] == op
            assert (row['fulfillment_eur'], row['profit_cny']) == (fee, profit)
        if resolved == START:
            browser_check(repaired)


def test_original_conflict_and_dated_reship(audit, site):
    db, client, _, _ = audit
    oid = str(site * 100)
    original, replacement = oid.zfill(24), ('9' + oid).zfill(24)
    order(db, site, oid, reship=replacement)
    for when in (START, EARLY):
        log(db, site, oid, original, when, status='delivered')
        log(db, site, oid, replacement, LATE, reship=True, status='returned')
    db.commit()
    dec, jan = [snapshot(client, site, month) for month in (MONTH, JAN)]
    assert dec['summary']['incomplete'] == jan['summary']['incomplete'] == 1
    assert dec['summary']['loss_cny'] is dec['summary']['revenue_cny'] is dec['summary']['profit_cny'] is None
    row, = jan['orders']
    assert row['known_fulfillment_eur'] == '15.85' and row['loss_cny'] == '21.00'
    assert len(row['parcels']) == 1 and row['parcels'][0]['tracking'] == replacement and row['profit_cny'] is None
    assert row['revenue_cny'] is row['purchase_cny'] is None
    db.execute("UPDATE shipping_logs SET shipped_at=? WHERE order_id=? AND shipped_at=?", (LATE, oid, EARLY))
    db.commit()
    row, = snapshot(client, site, JAN)['orders']
    assert row['revenue_cny'] == '140.00' and row['purchase_cny'] == '9.25' and row['loss_cny'] == '21.00'
    assert row['profit_cny'] is None and row['known_fulfillment_eur'] == '15.85'
    assert len(row['parcels']) == 1 and row['quantity'] == 1 and row['items'][0]['dispatched_units'] == 1
    db.execute("UPDATE shipping_logs SET shipped_at=? WHERE order_id=? AND NOT is_reship", (START, oid))
    db.commit()
    assert not query(client, MONTH, site=site)['orders']
    row, = snapshot(client, site, JAN)['orders']
    assert len(row['parcels']) == 2 and row['loss_cny'] == '21.00' and row['purchase_cny'] == '9.25'
    assert row['revenue_cny'] == '140.00' and row['fulfillment_eur'] == '26.35' and row['profit_cny'] == '-94.46'


def test_missing_date_without_other_tickets(audit, site):
    db, client, _, _ = audit
    oid = str(site * 100)
    order(db, site, oid)
    log(db, site, oid, oid.zfill(24), None, status='delivered')
    db.commit()
    row, = snapshot(client, site)['orders']
    assert not row['shipped_at'] and not row['parcels'] and '缺出库时间' in row['reasons'][0]
    assert row['operation_eur'] is row['revenue_cny'] is row['profit_cny'] is None
    assert not query(client, JAN, site=site)['orders']


def test_same_month_cost_change_and_weight(audit, site):
    db, client, _, _ = audit
    oid = str(site * 100)
    order(db, site, oid)
    db.execute("UPDATE orders SET weight_kg=3.001 WHERE id=?", (oid,))
    db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('测试甲',?,2)", (f'https://r{site}.invalid',))
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(2,2,'CNY',9.25,11,'2026-12-01'),(3,2,'CNY',12,11,'2027-01-06')""")
    for when in (START, '2027-01-08 01:00:00'):
        log(db, site, oid, oid.zfill(24), when, status='delivered')
    db.commit()
    data = snapshot(client, site, JAN)
    row, = data['orders']
    assert not row['shipped_at'] and not row['parcels'] and row['pending_parcels'][0]['weight_kg'] == '3.001'
    assert row['revenue_cny'] == '140.00' and row['delivery_eur'] == '5.10' and row['operation_eur'] == '4.50'
    assert row['purchase_cny'] is row['known_purchase_cny'] is data['skus'][0]['purchase_cny'] is None
    assert data['summary']['profit_cny'] is row['profit_cny'] is None


FEB = '2027-02'


@pytest.mark.parametrize('registered', [True, False])
def test_return_without_dispatch_month(audit, site, browser_check, registered):
    """包裹更新时间只能定位待核单，不能确定货损汇率或采购版本。"""
    db, client, _, _ = audit
    db.execute("""INSERT INTO exchange_rates(id,year_month,currency,rate_to_cny)
                  VALUES(3,'2027-01','PLN',1.75),(4,'2027-02','PLN',2.05)
                  ON CONFLICT(year_month,currency) DO NOTHING""")
    ids = [str(site * 100 + n) for n in range(2)]
    for oid in ids:
        shipment(db, site, oid)
        advance(db, oid, START, 'in_transit')
        advance(db, oid, '2027-02-15 01:00:00', 'returned')
        if oid == ids[1]:
            retain_events(db, oid, 'returned')
        assert tuple(db.execute('SELECT status,shipped_at FROM oms_fulfillments WHERE id=?', (oid,)).fetchone()) == (
            'packed', None)
        db.execute("""UPDATE orders SET is_undelivered=1,is_problem_return=1,product_loss_amount=?
                      WHERE id=?""", (12 if registered else None, oid))
    db.commit()
    for month in (MONTH, JAN):
        assert not query(client, month, site=site)['orders']
    data = snapshot(client, site, FEB)
    assert data['summary']['returned'] == data['summary']['incomplete'] == 2
    assert data['summary']['verified'] == 0 and data['summary']['loss_cny'] is None
    filtered, records, details, totals, skus = ledger(client, FEB, site=site, status='returned')
    assert filtered['orders'] == data['orders']
    assert totals['货损 CNY'] is skus[0]['货损 CNY'] is None
    for row, csv, excel in zip(data['orders'], records, details, strict=True):
        ticket, = row['parcels']
        assert not row['shipped_at'] and not ticket['time_confirmed'] and ticket['weight_kg'] == '3.001'
        assert row['profit_cny'] is row['fulfillment_eur'] is row['loss_cny'] is None
        assert ticket['loss_cny'] is row['items'][0]['loss_cny'] is None
        assert csv['货损 CNY'] == '' and excel['货损 CNY'] is None
        if registered:
            assert '12.00 PLN' in row['loss_source'] == csv['货损依据'] == excel['货损依据']
    if registered:
        browser_check(data)
    # 分次补同号证据，另一单仍在二月待核。逐单换算舍入后再汇总。
    fee = sum(map(D, ('4.50', '0.60', '5.10', '1.50', '4.10', '0.50')))
    loss = D('12') * D('1.75') if registered else D('9.25')
    profit = -(fee * D('7.75')).quantize(D('0.01'), rounding=ROUND_HALF_UP) - loss
    for n, oid in enumerate(ids, 1):
        log(db, site, oid, oid.zfill(24), START)
        db.commit()
        rest = query(client, FEB, site=site)['summary']
        assert rest['orders'] == 2 - n and rest['loss_cny'] is rest['profit_cny'] is None
        jan = snapshot(client, site, JAN)
        assert jan['summary']['verified'] == n and jan['summary']['loss_cny'] == str(loss * n)
        assert jan['summary']['profit_cny'] == str(profit * n)
        for row in jan['orders']:
            assert row['returned'] and row['shipped_at'][:10] == START[:10] and row['loss_cny'] == str(loss)
            assert row['fulfillment_eur'] == str(fee) == '16.30'
            assert row['profit_cny'] == str(profit) == ('-147.33' if registered else '-135.58')
    if registered:
        browser_check(jan)


@pytest.mark.parametrize('reverse,registered', [(False, True), (True, True), (False, False)])
def test_return_conflicting_reship(audit, site, browser_check, reverse, registered):
    """原票已签收，退回补发只争议操作费。其余分项和单次货损须可见。"""
    db, client, _, _ = audit
    oid = str(site * 100)
    way = ('9' + oid).zfill(24)
    order(db, site, oid, reship=way)
    if not registered:
        db.execute('UPDATE orders SET product_loss_amount=NULL WHERE id=?', (oid,))
    log(db, site, oid, oid.zfill(24), START, status='delivered')
    for when in ((LATE, START) if reverse else (START, LATE)):
        log(db, site, oid, way, when, True, 'returned')
    log(db, site, oid, way, '2027-01-03T09:00:00+08:00', True, 'returned')
    db.commit()
    data = snapshot(client, site, JAN)
    row, = data['orders']
    summary = data['summary']
    assert row['returned'] and row['incomplete'] and summary['returned'] == summary['incomplete'] == 1
    assert not query(client, JAN, site=site, status='normal')['orders']
    assert not query(client, JAN, site=site, manager='乙')['orders']
    assert summary['verified'] == 0 and summary['parcels'] == row['quantity'] == 1
    assert row['parcels'][0]['fulfillment_eur'] == row['known_fulfillment_eur'] == '10.50'
    assert row['operation_eur'] == '4.50' and row['fulfillment_eur'] is row['profit_cny'] is None
    loss = D('12') * D('1.75') if registered else D('9.25')
    assert row['loss_cny'] == row['items'][0]['loss_cny'] == summary['loss_cny'] == str(loss)
    assert (row['revenue_cny'], row['purchase_cny']) == ('140.00', '9.25')
    ticket, = row['pending_parcels']
    assert ticket['tracking'] == way and ticket['candidate_dates'] == [START[:10], LATE[:10]]
    assert ticket['operation_eur'] is ticket['fulfillment_eur'] is None
    assert ticket['loss_cny'] == str(loss) and ticket['quantity'] == 1
    assert all(text in row['reasons'][0] for text in (way, START[:10], LATE[:10]))
    parts = [('packaging_eur', '包材', '1.20'), ('delivery_eur', '派送', '7.80'), ('cod_eur', 'COD', '3.00'),
             ('return_eur', '退件', '4.10'), ('unpacking_eur', '拆包', '0.50')]
    for status in ('returned', 'incomplete'):
        filtered, records, details, totals, skus = ledger(client, JAN, site=site, status=status)
        assert filtered['orders'] == [row] and totals['已核实'] == 0
        assert D(str(skus[0]['货损 CNY'])) == loss and skus[0]['已核实毛利 CNY'] is None
        assert records[0]['履约 EUR'] == '' and details[0]['履约 EUR'] is None
        assert records[0]['结算'] == details[0]['结算'] == '待补 · 拒收退回'
        for key, name, expected_value in parts:
            label = name + ' EUR'
            assert row[key] == summary[key] == records[0][label] == expected_value
            assert D(str(details[0][label])) == D(str(totals[label])) == D(expected_value)
    if not reverse and registered:
        browser_check(data)
    for when, op in [(START, '4.50'), (LATE, '5.25')]:
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE order_id=? AND is_reship', (when, oid))
        db.commit()
        fixed = snapshot(client, site, JAN)
        row, = fixed['orders']
        assert query(client, JAN, site=site, status='returned')['orders'] == [row]
        assert fixed['summary']['verified'] == 1 and len(row['parcels']) == 2 and not row['pending_parcels']
        fee = D('4.50') + D(op) + sum(D(value) for _, _, value in parts)
        profit = D('80') * D('1.75') - D('9.25') - loss - (fee * D('7.75')).quantize(D('.01'), rounding=ROUND_HALF_UP)
        assert row['loss_cny'] == str(loss) and row['fulfillment_eur'] == str(fee) and row['profit_cny'] == str(profit)
        if registered:
            assert (str(fee), str(profit)) == (('25.60', '-88.65') if when == START else ('26.35', '-94.46'))


def test_return_reship_cost_versions(audit, site):
    """同月操作费相同，候选日跨成本版本。补发只含一支，不套整单支数或原票货本。"""
    db, client, _, _ = audit
    oid = str(site * 100)
    way = ('9' + oid).zfill(24)
    order(db, site, oid, reship=way)
    db.execute('UPDATE orders SET product_loss_amount=NULL,line_items=? WHERE id=?',
               ('[{"id":1,"sku":"A","name":"测试甲","quantity":3}]', oid))
    db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('测试甲',?,3)", (f'https://r{site}.invalid',))
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(4,3,'CNY',9.25,11,'2026-12-01'),(5,3,'CNY',12,11,'2027-01-06')""")
    log(db, site, oid, oid.zfill(24), START, status='delivered')
    for when in (START, '2027-01-08 01:00:00'):
        log(db, site, oid, way, when, True, 'returned')
    db.commit()
    row, = snapshot(client, site, JAN)['orders']
    assert row['returned'] and row['operation_eur'] == '9.00' and row['unpacking_eur'] == '0.50'
    assert row['purchase_cny'] == '27.75' and row['loss_cny'] is row['profit_cny'] is None
    for when, cost in [(START, '9.25'), ('2027-01-08 01:00:00', '12.00')]:
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (when, way))
        db.commit()
        row, = snapshot(client, site, JAN)['orders']
        assert row['loss_cny'] == cost and row['purchase_cny'] == '27.75' and row['quantity'] == 4


def test_return_reship_month_and_multiple_tickets(audit, site):
    """十二月原票只挂争议提示。一月出现独立定日补发后，仅在一月保留同月可证的分项。"""
    db, client, _, _ = audit
    oid = str(site * 100)
    way, extra, dated = [(prefix + oid).zfill(24) for prefix in '987']
    order(db, site, oid, reship=way)
    log(db, site, oid, oid.zfill(24), EARLY, status='delivered')
    for when in (START, LATE):
        log(db, site, oid, way, when, True, 'returned')
        log(db, site, oid, extra, when, True, 'delivered')
    db.commit()
    assert not query(client, JAN, site=site)['orders']
    dec, = snapshot(client, site)['orders']
    assert not dec['returned'] and dec['loss_cny'] == '0.00' and len(dec['pending_parcels']) == 2
    assert all(text in ' '.join(dec['reasons']) for text in (way, extra, START[:10], LATE[:10]))
    log(db, site, oid, dated, START, True, 'delivered')
    db.commit()
    for n, resolved in enumerate((None, extra, way)):
        if resolved:
            db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (LATE, resolved))
            db.commit()
        jan = snapshot(client, site, JAN)
        row, = jan['orders']
        assert row['reship_only'] and row['returned'] and row['loss_cny'] == '21.00'
        assert row['revenue_cny'] == row['purchase_cny'] == '0.00'
        assert (row['packaging_eur'], row['delivery_eur'], row['cod_eur']) == ('1.80', '11.70', '4.50')
        assert (row['return_eur'], row['unpacking_eur']) == ('4.10', '0.50')
        assert len(row['parcels']) == n + 1 and len(row['pending_parcels']) == 2 - n
        assert row['incomplete'] == (n < 2) and (row['profit_cny'] is None) == (n < 2)
        assert query(client, JAN, site=site, status='returned')['orders'] == [row]
        dec, = query(client, MONTH, site=site)['orders']
        assert dec['loss_cny'] == '0.00' and not dec['returned'] and dec['revenue_cny'] == '140.00'
        assert dec['incomplete'] == (n < 2)


def test_return_reship_sku_and_currency_month(audit, site):
    """原票跨月，定日补发只含乙，争议退件只含甲。不能把甲的货损漏掉或分给乙。"""
    db, client, _, _ = audit
    oid = str(site * 100)
    way, dated = [('9' + oid).zfill(24), ('7' + oid).zfill(24)]
    order(db, site, oid, reship=way)
    db.execute('UPDATE orders SET line_items=? WHERE id=?',
               ('[{"id":1,"sku":"A","name":"测试甲","quantity":1},{"id":2,"sku":"B","name":"测试甲","quantity":1}]', oid))
    db.execute("""INSERT INTO exchange_rates(id,year_month,currency,rate_to_cny)
                  VALUES(3,'2027-01','PLN',1.75),(4,'2027-02','PLN',2.05)
                  ON CONFLICT(year_month,currency) DO NOTHING""")
    log(db, site, oid, oid.zfill(24), EARLY, status='delivered')
    log(db, site, oid, dated, START, True, 'delivered')
    db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?', ('[{"item_id":2,"qty":1}]', dated))
    for when in (LATE, START):
        log(db, site, oid, way, when, True, 'returned')
    db.commit()
    jan, _, _, totals, skus = ledger(client, JAN, site=site)
    assert [(s['sku'], s['loss_cny'], s['quantity']) for s in jan['skus']] == [('A', '21.00', None), ('B', '0.00', 1)]
    assert [(s['SKU'], s['货损 CNY']) for s in skus] == [('A', 21), ('B', 0)] and totals['货损 CNY'] == 21
    assert jan['summary']['parcels'] == 1 and jan['summary']['profit_cny'] is None
    # 新证据跨过月界，两个候选月都不可套用各自汇率，也不额外建立待核补发月。
    feb = '2027-02-03 01:00:00'
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=? AND shipped_at=?', (feb, way, LATE))
    db.commit()
    row, = query(client, JAN, site=site)['orders']
    assert row['pending_parcels'][0]['candidate_dates'] == [START[:10], feb[:10]]
    assert row['loss_cny'] == '0.00' and row['return_eur'] == '0.00' and row['profit_cny'] is None
    assert not query(client, JAN, site=site, status='returned')['orders']
    assert not query(client, FEB, site=site)['orders']
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (feb, way))
    db.commit()
    feb_data = snapshot(client, site, FEB)
    assert feb_data['summary']['verified'] == 1 and feb_data['summary']['loss_cny'] == '24.60'
    assert feb_data['skus'][0]['sku'] == 'A' and feb_data['skus'][0]['loss_cny'] == '24.60'
    assert query(client, JAN, site=site)['summary']['loss_cny'] == '0.00'


JAN8 = '2027-01-08 01:00:00'
FEB1 = '2027-02-01 01:00:00'


@pytest.fixture(scope='module')
def billing(audit):
    """同月费率相同但货本不同，跨月另有不同汇率。只在本组新增合成站点。"""
    db, client, _, _ = audit
    db.execute('ALTER TABLE shipping_logs ADD COLUMN weight_kg NUMERIC')
    db.execute("""INSERT INTO exchange_rates(id,year_month,currency,rate_to_cny)
                  VALUES(3,'2027-01','PLN',1.75),(4,'2027-02','PLN',2.05)
                  ON CONFLICT(year_month,currency) DO NOTHING""")
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(101,100,'CNY',9.25,11,'2026-12-01'),(102,100,'CNY',14,11,'2027-01-06')""")
    for key in range(100, 111):
        url = f'https://r{key}.invalid'
        db.execute("INSERT INTO sites(id,url,country,manager,consumer_key,consumer_secret) VALUES(?,?,'PL','甲','','')",
                   (key, url))
        db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('测试甲',?,100)", (url,))
    db.commit()
    return db, client


def check_dispatch_totals(data, records, details, totals, tickets, qty):
    assert data['summary']['parcels'] == totals['票数'] == tickets * len(records)
    for row, csv, excel in zip(data['orders'], records, details, strict=True):
        assert row['confirmed_parcel_count'] == excel['票数'] == tickets
        assert csv['票数'] == str(tickets)
        assert row['quantity'] == excel['出库支数'] == qty
        assert csv['出库支数'] == (str(qty) if qty is not None else '')
        assert sum(p['time_confirmed'] for p in row['parcels']) == tickets


def test_billing_same_fees_different_cost(billing, browser_check):
    db, client = billing
    way = '91001'.zfill(24)
    order(db, 100, '1001', reship=way)
    log(db, 100, '1001', '1001'.zfill(24), START, status='delivered')
    for when in (START, JAN8, '2027-01-03T09:00:00+08:00'):
        log(db, 100, '1001', way, when, True, 'returned')
    db.execute("UPDATE orders SET id='100-1001',product_loss_amount=NULL,line_items=? WHERE id='1001'",
               ('[{"id":1,"sku":"A","name":"测试甲","quantity":3}]',))
    db.execute("UPDATE shipping_logs SET order_id='100-1001' WHERE order_id='1001'")
    db.commit()
    data = snapshot(client, 100, JAN)
    row, = data['orders']
    ticket, = row['pending_parcels']
    assert ticket['fulfillment_eur'] == '15.10' and ticket['candidate_dates'] == [START[:10], JAN8[:10]]
    assert not ticket['shipped_at'] and not ticket['time_confirmed'] and ticket['quantity'] == 1
    parts = ('9.00', '1.20', '7.80', '3.00', '4.10', '0.50')
    assert tuple(row[k + '_eur'] for k in ('operation', 'packaging', 'delivery', 'cod', 'return', 'unpacking')) == parts
    eur = sum(map(D, parts))
    cny = (eur * D('7.75')).quantize(D('.01'), rounding=ROUND_HALF_UP)
    pln = (cny / D('1.75')).quantize(D('.01'), rounding=ROUND_HALF_UP)
    assert (str(eur), str(cny), str(pln)) == ('25.60', '198.40', '113.37')
    assert row['loss_cny'] is row['fulfillment_eur'] is row['profit_cny'] is data['summary']['profit_cny'] is None
    assert data['summary']['verified'] == 0 and data['skus'][0]['quantity'] == 3
    for status in ('all', 'incomplete', 'returned'):
        result, records, details, totals, skus = ledger(client, JAN, site=100, status=status)
        assert result['orders'] == [row]
        for code, amount in [('EUR', eur), ('CNY', cny), ('PLN', pln)]:
            name = 'fulfillment_' + code.lower()
            assert row['known_' + name] == data['summary'][name] == records[0]['已知履约 ' + code] == str(amount)
            assert D(str(details[0]['已知履约 ' + code])) == D(str(totals['履约 ' + code])) == amount
            assert records[0]['履约 ' + code] == '' and details[0]['履约 ' + code] is None
            if code != 'PLN':
                assert D(str(skus[0]['履约 ' + code])) == D(data['skus'][0][name]) == amount
        check_dispatch_totals(result, records, details, totals, 1, 3)
    assert not query(client, JAN, site=100, status='normal')['orders']
    browser_check(data)
    for day, loss, profit in [(START, '9.25', '-95.40'), (JAN8, '14.00', '-100.15')]:
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (day, way))
        db.commit()
        fixed = snapshot(client, 100, JAN)
        row, = fixed['orders']
        assert row['fulfillment_eur'] == row['known_fulfillment_eur'] == '25.60'
        assert row['loss_cny'] == loss and row['profit_cny'] == profit
        assert D(profit) == D(80) * D('1.75') - D(3) * D('9.25') - D(loss) - cny
        assert fixed['summary']['verified'] == 1 and fixed['summary']['parcels'] == 2 and row['quantity'] == 4


def pending_return(db, key, oid, terminal):
    shipment(db, key, oid)
    advance(db, oid, START, 'in_transit')
    advance(db, oid, '2027-02-15 01:00:00', 'returned')
    if terminal:
        retain_events(db, oid, 'returned')
    db.execute('UPDATE orders SET is_undelivered=1,is_problem_return=1,product_loss_amount=12 WHERE id=?', (oid,))
    assert tuple(db.execute('SELECT status,shipped_at FROM oms_fulfillments WHERE id=?', (oid,)).fetchone()) == (
        'packed', None)


@pytest.mark.parametrize('key,extra', [(101, False), (102, True)])
def test_billing_location_not_dispatch(billing, browser_check, key, extra):
    db, client = billing
    for n in (1, 2):
        oid = str(key * 10 + n)
        pending_return(db, key, oid, n == 2)
        if extra:
            log(db, key, oid, ('9' + oid).zfill(24), '2027-02-10 01:00:00', True, 'delivered')
    db.commit()
    assert not query(client, JAN, site=key)['orders']
    data = snapshot(client, key, FEB)
    assert data['summary']['orders'] == data['summary']['incomplete'] == data['summary']['returned'] == 2
    assert data['summary']['verified'] == 0 and data['summary']['loss_cny'] is data['summary']['profit_cny'] is None
    assert data['summary']['parcels'] == (2 if extra else 0)
    assert data['skus'][0]['quantity'] == (2 if extra else None)
    result, records, details, totals, _ = ledger(client, FEB, site=key, status='returned')
    assert data['orders'] == result['orders']
    check_dispatch_totals(result, records, details, totals, int(extra), 1 if extra else None)
    for row, csv, excel in zip(result['orders'], records, details, strict=True):
        assert not row['shipped_at'] and row['loss_cny'] is row['profit_cny'] is None
        assert '12.00 PLN' in row['loss_source'] == csv['货损依据'] == excel['货损依据']
        assert not row['parcels'][0]['time_confirmed'] and row['parcels'][0]['weight_kg'] == '3.001'
        assert f'定日出库 {int(extra)} 票' in csv['待补原因'] == excel['待补原因']
        if extra:
            assert row['known_fulfillment_eur'] == '11.25' and row['rates']['PLN']['rate'] == '2.05'
        else:
            assert row['rates'] == {} and csv['汇率与来源'] == excel['汇率与来源'] == '{}'
            assert row['known_fulfillment_eur'] is None and 'rate' not in row['missing']
    browser_check(data)


@pytest.mark.parametrize('key,extra', [(103, False), (110, True)])
def test_billing_conflict_preserves_evidence(billing, browser_check, key, extra):
    db, client = billing
    for n, dates in enumerate(((START, FEB1), (FEB1, START))):
        oid = str(key * 10 + n)
        pending_return(db, key, oid, bool(n))
        for day in (*dates, '2027-01-03T09:00:00+08:00'):
            log(db, key, oid, oid.zfill(24), day)
        if extra:
            log(db, key, oid, ('9' + oid).zfill(24), '2027-02-10 01:00:00', True, 'delivered')
    db.commit()
    for month in (JAN, FEB):
        has_reship = extra and month == FEB
        data = snapshot(client, key, month)
        assert data['summary']['orders'] == data['summary']['incomplete'] == 2
        assert data['summary']['parcels'] == 2 * int(has_reship) and data['summary']['verified'] == 0
        assert data['summary']['loss_cny'] is None and data['summary']['returned'] == 2
        result, records, details, totals, _ = ledger(client, month, site=key, status='returned')
        assert result['orders'] == data['orders']
        for row, csv, excel in zip(result['orders'], records, details, strict=True):
            assert '12.00 PLN' in row['loss_source'] == csv['货损依据'] == excel['货损依据']
            assert row['loss_cny'] is row['profit_cny'] is row['fulfillment_eur'] is None
            if has_reship:
                assert row['known_fulfillment_eur'] == '11.25' and row['rates']['PLN']['rate'] == '2.05'
                assert row['parcels'][0]['is_reship'] and not row['parcels'][0]['returned']
            else:
                assert row['rates'] == {} and csv['汇率与来源'] == excel['汇率与来源'] == '{}'
                assert not row['parcels'] and row['known_fulfillment_eur'] is None
            ticket, = row['pending_parcels']
            assert ticket['weight_kg'] == '3.001' and ticket['candidate_dates'] == [START[:10], FEB1[:10]]
            for fact in (ticket['tracking'], '3.001 kg', 'oms_shipments.weight_kg', START[:10], FEB1[:10], '待核'):
                assert fact in csv['待补原因'] == excel['待补原因']
        check_dispatch_totals(result, records, details, totals, int(has_reship), 1 if has_reship else None)
        browser_check(data)
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE source=? AND NOT is_reship',
               (START, f'https://r{key}.invalid'))
    db.commit()
    feb = query(client, FEB, site=key)['summary']
    assert feb['orders'] == feb['verified'] == 2 * int(extra) and feb['returned'] == 0
    repaired = snapshot(client, key, JAN)
    assert repaired['summary']['profit_cny'] == '-294.66' and repaired['summary']['verified'] == 2
    for row in repaired['orders']:
        assert (row['fulfillment_eur'], row['loss_cny'], row['profit_cny']) == ('16.30', '21.00', '-147.33')
        assert row['quantity'] == row['confirmed_parcel_count'] == 1 and not row['pending_parcels']


def test_billing_several_reships_and_sku_rounding(billing):
    db, client = billing
    oid, way, other = '1041', '91041'.zfill(24), '81041'.zfill(24)
    order(db, 104, oid, reship=way)
    db.execute('UPDATE orders SET product_loss_amount=NULL,line_items=? WHERE id=?',
               ('[{"id":1,"sku":"A","name":"测试甲","quantity":2},{"id":2,"sku":"B","name":"测试甲","quantity":1}]', oid))
    log(db, 104, oid, oid.zfill(24), START, status='delivered')
    for day in (JAN8, START, JAN8):
        log(db, 104, oid, way, day, True, 'returned')
        log(db, 104, oid, other, day, True, 'delivered')
    db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?', ('[{"item_id":2,"qty":1}]', other))
    db.commit()
    for n, resolved in enumerate((None, other, way)):
        if resolved:
            db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (START, resolved))
            db.commit()
        data, records, details, totals, skus = ledger(client, JAN, site=104)
        row, = data['orders']
        assert row['known_fulfillment_eur'] == '36.10' and row['known_fulfillment_cny'] == '279.78'
        check_dispatch_totals(data, records, details, totals, n + 1, n + 3)
        assert [s['quantity'] for s in data['skus']] == [2 + (n == 2), 1 + (n >= 1)]
        assert [s['fulfillment_eur'] for s in data['skus']] == ['22.10', '14.00']
        assert [s['fulfillment_cny'] for s in data['skus']] == ['171.28', '108.50']
        assert sum(D(str(s['履约 CNY'])) for s in skus) == D(str(totals['履约 CNY'])) == D('279.78')
        assert row['purchase_cny'] == '27.75' and row['revenue_cny'] == '140.00'
        assert row['loss_cny'] == ('9.25' if n == 2 else None)
        assert row['profit_cny'] == ('-176.78' if n == 2 else None)


@pytest.mark.parametrize('key,mode', [(105, '费率变化'), (106, '分项抵消'), (107, '实重冲突'), (108, '商品冲突')])
def test_billing_uncertain_components(billing, key, mode):
    db, client = billing
    oid = str(key * 10)
    way = ('9' + oid).zfill(24)
    first, second = START, LATE if mode == '费率变化' else JAN8
    if mode == '分项抵消':
        first, second = '2027-03-03', '2027-03-10'
        for when, op, pack in [('2027-03-01', '4.50', '0.60'), (second, '4.80', '0.30')]:
            rule = dict(DEFAULT, effective_date=when, operation_eur=op, packaging_eur=pack)
            assert client.post(API + '/rules', json=rule, headers=csrf(client)).status_code == 200
    order(db, key, oid, reship=way)
    db.execute('UPDATE orders SET line_items=? WHERE id=?',
               ('[{"id":1,"sku":"A","name":"测试甲","quantity":2},{"id":2,"sku":"B","name":"测试甲","quantity":1}]', oid))
    log(db, key, oid, oid.zfill(24), first, status='delivered')
    for day in (second, first):
        log(db, key, oid, way, day, True, 'returned')
    if mode == '实重冲突':
        db.execute('UPDATE shipping_logs SET weight_kg=CASE WHEN shipped_at=? THEN 2.4 ELSE 3.001 END WHERE tracking_number=?',
                   (first, way))
    if mode == '商品冲突':
        db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=? AND shipped_at=?',
                   ('[{"item_id":2,"qty":1}]', way, second))
    db.commit()
    data, records, details, totals, _ = ledger(client, first[:7], site=key)
    row, = data['orders']
    ticket, = row['pending_parcels']
    assert row['profit_cny'] is row['fulfillment_eur'] is None and row['returned']
    assert [s['fulfillment_eur'] for s in data['skus']] == ['7.00', '3.50']
    if mode == '商品冲突':
        assert ticket['fulfillment_eur'] == '15.10' and row['known_fulfillment_eur'] == '25.60'
        assert '商品或支数冲突' in ' '.join(row['reasons'])
    else:
        assert ticket['fulfillment_eur'] is None and row['known_fulfillment_eur'] == '10.50'
        if mode == '实重冲突':
            assert ticket['delivery_eur'] is None and ticket['weight_conflict']
        else:
            assert ticket['operation_eur'] is None
            if mode == '分项抵消':
                assert ticket['packaging_eur'] is None
    check_dispatch_totals(data, records, details, totals, 1, 3)


def test_billing_multiple_location_dates(billing):
    """同号包裹两份残段的更新时间即使同月，也没有一天可作为计费日。"""
    db, client = billing
    oid = '1091'
    shipment(db, 109, oid)
    advance(db, oid, START, 'in_transit')
    second = '1092'
    db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,weight_kg)
                  VALUES(?,?,?,'label_ready',3.001)""", (second, oid, oid.zfill(24)))
    advance(db, second, '2026-12-27 02:00:00', 'exception')
    advance(db, second, JAN8, 'in_transit')
    db.commit()
    data = snapshot(client, 109, JAN)
    row, = data['orders']
    ticket, = row['pending_parcels']
    assert row['known_fulfillment_eur'] is row['delivery_eur'] is row['revenue_cny'] is row['profit_cny'] is None
    assert data['summary']['parcels'] == 0 and row['quantity'] is None and row['rates'] == {}
    assert ticket['candidate_dates'] == [START[:10], JAN8[:10]] and ticket['weight_kg'] == '3.001'
    assert '替代时间' in row['reasons'][0] and not query(client, MONTH, site=109)['orders']
    log(db, 109, oid, oid.zfill(24), START)
    db.commit()
    row, = snapshot(client, 109, JAN)['orders']
    assert row['quantity'] == row['confirmed_parcel_count'] == 1 and row['profit_cny'] == '40.07'


@pytest.fixture(scope='module')
def evidence_screen(billing):
    """原浏览器夹具的事件循环可能仍在使用，另开独立的离线浏览器，串行读取同一合成客户端。"""
    from concurrent.futures import ThreadPoolExecutor
    from urllib.parse import urlsplit
    from playwright.sync_api import sync_playwright
    from phase1c.verify_browser import BASE

    _, client = billing
    errors = []

    def serve(route):
        url = urlsplit(route.request.url)
        if route.request.method != 'GET' or not route.request.url.startswith(BASE + '/'):
            return route.abort()
        if url.path not in (lab.PAGE, API, API + '/rules') and not url.path.startswith('/static/'):
            return route.fulfill(status=200, json=[])
        with client.get(url.path + '?' + url.query) as result:
            route.fulfill(status=result.status_code, body=result.data, content_type=result.content_type)

    def open_page():
        pw = stack.enter_context(sync_playwright())
        browser = pw.chromium.launch(headless=True, args=['--disable-background-networking',
            '--disable-component-update', '--disable-sync', '--no-proxy-server', '--host-resolver-rules=MAP * ~NOTFOUND'])
        stack.callback(browser.close)
        context = browser.new_context(offline=True, service_workers='block')
        context.route('**/*', serve)
        page = context.new_page()
        page.set_default_timeout(5000)
        page.on('pageerror', lambda error: errors.append(str(error)))
        return page

    with ThreadPoolExecutor(max_workers=1) as worker:
        stack = ExitStack()
        try:
            page = worker.submit(open_page).result()

            def verify(data):
                worker.submit(check_evidence_screen, page, data).result()
                assert not errors

            yield verify
        finally:
            worker.submit(stack.close).result()


def check_evidence_screen(page, data):
    from urllib.parse import parse_qs, urlsplit
    from playwright.sync_api import expect
    from phase1c.verify_browser import BASE

    filters, summary = data['filters'], data['summary']
    site, month, status = (filters[k] for k in ('site', 'month', 'status'))
    previous = parse_qs(urlsplit(page.url).query)
    if previous.get('site') != [site]:
        page.goto(f'{BASE}{lab.PAGE}?month={month}&site={site}&status={status}')
    elif previous.get('status') != [status] and previous.get('month') == [month]:
        page.select_option('[name=status]', status)
    else:
        # 同单逐次补证后从原页面重查，检查旧证据是否清空。
        page.locator('[name=month]').fill(month)
        page.locator('#filters button').click()
    expect(page.locator('#result')).to_be_visible()
    current = parse_qs(urlsplit(page.url).query)
    assert all(current.get(k) == [filters[k]] for k in ('site', 'month', 'status'))
    for width in (1440, 390):
        page.set_viewport_size(dict(width=width, height=900))
        card = page.locator('#cards strong').first.inner_text()
        assert card == f"{summary['orders']} / {summary['parcels']}"
        assert page.locator('#orders details').count() == len(data['orders'])
        assert page.locator('#skus td:nth-child(3)').all_inner_texts() == [
            str(sku['quantity']) if sku['quantity'] is not None else '—' for sku in data['skus']]
        assert page.locator('#known > span').filter(has_text='履约 EUR').locator('b').inner_text() == (
            summary['fulfillment_eur'] or '—')
        for row in data['orders']:
            detail = page.locator('[data-order="' + row['order_id'] + '"]')
            title = detail.locator('summary')
            if detail.get_attribute('open') is not None:
                title.click()
            assert f"/ {row['confirmed_parcel_count']} 票" in title.inner_text()
            title.click()
            assert detail.locator('.ticket').count() == len(row['parcels'])
            tickets = detail.locator('.ticket, .pending-ticket')
            evidence = row['parcels'] + row['pending_parcels']
            assert tickets.count() == len(evidence)
            assert not detail.locator('img,script').count()
            for box, ticket in zip(tickets.all(), evidence, strict=True):
                text = box.inner_text()
                assert (ticket['tracking'] or '运单 —') in text and (ticket.get('weight_source') or '—') in text
                if ticket['time_confirmed']:
                    assert '定日出库' in text and ticket['shipped_at'] in text and '未定日' not in text
                else:
                    assert '未定日' in text and '不计出库票数和支数' in text
                    assert '原始商品 ' + str(ticket.get('quantity') or '—') + ' 支' in text
                    if ticket['shipped_at']:
                        assert '仅供定位 ' + ticket['shipped_at'] in text and '3.001 kg' in text
                        assert ticket['shipped_at'][:10] not in title.inner_text()
                    for day in ticket.get('candidate_dates', []):
                        assert day in text
                    assert ('已计入已知履约' if ticket.get('fulfillment_eur') else '未计入已知履约') in text
                    if ticket.get('packaging_eur') and ticket['operation_eur'] is None:
                        assert '操作待核' in text and '已知分项' in text
                if ticket.get('is_problem_return'):
                    assert '本票货损 ' + (ticket.get('loss_cny') or '—') + ' CNY' in text
                fees = box.locator('.stats span').evaluate_all(
                    'nodes => Object.fromEntries(nodes.map(n => [n.firstChild.textContent, n.lastChild.textContent]))')
                for key, name in EVIDENCE_FEES.items():
                    assert fees[name] == (ticket.get(key) or '—')
            print('实屏', width, site, month, status, '卡片', card, '折叠', title.locator('.line > span').last.inner_text(),
                  '逐票', [t.get('fulfillment_eur') for t in evidence])
        assert page.evaluate('[innerWidth, document.body.scrollWidth, document.documentElement.scrollWidth]') == [width] * 3


EVIDENCE_FEES = dict(operation_eur='操作', packaging_eur='包材', delivery_eur='派送', cod_eur='COD',
                     return_eur='退件', unpacking_eur='拆包', shelving_eur='上架', fulfillment_eur='小计 EUR')


def evidence_ledger(client, screen, key, month, tickets, units, status='all'):
    import json

    data, records, details, totals, skus = ledger(client, month, site=key, status=status)
    check_dispatch_totals(data, records, details, totals, tickets, units)
    screen(data)
    if not records:
        assert not data['skus'] and totals['票数'] == 0
        return
    row, = data['orders']
    csv, excel = records[0], details[0]
    assert skus[0]['出库支数'] == data['skus'][0]['quantity'] == units
    for label, field in [('逐票费用、重量与依据', 'parcels'), ('待核逐票费用、重量与依据', 'pending_parcels')]:
        assert json.loads(csv[label]) == json.loads(excel[label]) == row[field]
    tips = csv['未定日票说明']
    assert tips == (excel['未定日票说明'] or '')
    evidence = row['parcels'] + row['pending_parcels']
    assert len({p['tracking'] for p in evidence}) == len(evidence)
    for ticket in evidence:
        if ticket['time_confirmed']:
            assert ticket['tracking'] not in tips
            continue
        assert tips.count(ticket['tracking']) == 1 and '不计出库票数和支数' in tips
        assert ('已计入已知履约' if ticket.get('fulfillment_eur') else '未计入已知履约') in tips
        if ticket['shipped_at']:
            assert '仅供定位' in tips and '原始商品 1 支' in tips and not csv['出库时间（北京时间）']
        if ticket.get('packaging_eur') and ticket['operation_eur'] is None:
            assert '操作待核' in tips and '已知分项' in tips
    if all(p['time_confirmed'] for p in evidence):
        assert tips == ''
    for field, label in [('known_fulfillment_eur', '已知履约 EUR'), ('loss_cny', '货损 CNY'),
                         ('fulfillment_eur', '履约 EUR'), ('profit_cny', '净毛利 CNY')]:
        assert csv[label] == (row[field] or '')
        assert excel[label] is None if row[field] is None else D(str(excel[label])) == D(row[field])
    return row


def evidence_order(db, key, *, extra=False, terminal=False, later=None, reverse=False):
    url = f'https://r{key}.invalid'
    db.execute("INSERT INTO sites(id,url,country,manager,consumer_key,consumer_secret) VALUES(?,?,'PL','甲','','')",
               (key, url))
    db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('测试甲',?,100)", (url,))
    number = '702' if extra or later else '701'
    oid = str(key) + number
    way = ('9' + oid).zfill(24)
    if not later:
        pending_return(db, key, oid, terminal)
        log(db, key, oid, oid.zfill(24), None)
        if extra:
            log(db, key, oid, way, '2027-02-10 01:00:00', True, 'delivered')
    else:
        order(db, key, oid, reship=way)
        log(db, key, oid, oid.zfill(24), START, status='delivered')
        times = (later, START) if reverse else (START, later)
        for when in (*times, times[0], '2027-01-03T09:00:00+08:00'):
            log(db, key, oid, way, when, True, 'returned')
        if later == JAN8:
            db.execute('UPDATE orders SET product_loss_amount=NULL,line_items=? WHERE id=?',
                       ('[{"id":1,"sku":"A","name":"测试甲","quantity":3}]', oid))
    db.execute('UPDATE orders SET number=? WHERE id=?', (f'{key}-{number}', oid))
    db.commit()
    return oid, way


@pytest.mark.parametrize('key,extra,terminal', [(201, False, False), (202, True, False),
                                               (203, False, True), (204, True, True)])
def test_evidence_location(billing, evidence_screen, key, extra, terminal):
    db, client = billing
    oid, _ = evidence_order(db, key, extra=extra, terminal=terminal)
    for status in ('all', 'incomplete', 'returned'):
        row = evidence_ledger(client, evidence_screen, key, FEB, int(extra), 1 if extra else None, status)
        assert not row['pending_parcels'] and row['parcels'][0]['weight_kg'] == '3.001'
        assert not row['shipped_at'] and row['loss_cny'] is row['profit_cny'] is None
        assert '12.00 PLN' in row['loss_source']
        assert (row['known_fulfillment_eur'], row['known_fulfillment_cny']) == (
            ('11.25', '87.19') if extra else (None, None))
    assert evidence_ledger(client, evidence_screen, key, FEB, 0, None, 'normal') is None
    log(db, key, oid, oid.zfill(24), START)
    db.commit()
    feb = evidence_ledger(client, evidence_screen, key, FEB, int(extra), 1 if extra else None)
    assert (feb['fulfillment_eur'] == '11.25' and not feb['incomplete']) if extra else feb is None
    jan = evidence_ledger(client, evidence_screen, key, JAN, 1, 1)
    assert (jan['fulfillment_eur'], jan['loss_cny'], jan['profit_cny']) == ('16.30', '21.00', '-147.33')


@pytest.mark.parametrize('key,later,reverse', [(205, JAN8, False), (206, LATE, False),
                                              (207, JAN8, True), (208, LATE, True)])
def test_evidence_reship(billing, evidence_screen, key, later, reverse):
    db, client = billing
    _, way = evidence_order(db, key, later=later, reverse=reverse)
    complete = later == JAN8
    units = 3 if complete else 1
    row = evidence_ledger(client, evidence_screen, key, JAN, 1, units)
    ticket, = row['pending_parcels']
    assert ticket['tracking'] == way and ticket['candidate_dates'] == [START[:10], later[:10]]
    assert row['parcels'][0]['fulfillment_eur'] == '10.50'
    assert row['fulfillment_eur'] is row['profit_cny'] is None
    if complete:
        assert ticket['fulfillment_eur'] == '15.10' and row['loss_cny'] is None
        assert (row['known_fulfillment_eur'], row['known_fulfillment_cny'], row['known_fulfillment_pln']) == (
            '25.60', '198.40', '113.37')
        corrected = [(START, '25.60', '9.25', '-95.40'), (JAN8, '25.60', '14.00', '-100.15')]
    else:
        assert ticket['operation_eur'] is ticket['fulfillment_eur'] is None
        assert row['known_fulfillment_eur'] == '10.50' and row['loss_cny'] == '21.00'
        assert tuple(row[k + '_eur'] for k in ('packaging', 'delivery', 'cod', 'return', 'unpacking')) == (
            '1.20', '7.80', '3.00', '4.10', '0.50')
        corrected = [(START, '25.60', '21.00', '-88.65'), (LATE, '26.35', '21.00', '-94.46')]
    for when, fee, loss, profit in corrected:
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (when, way))
        db.commit()
        fixed = evidence_ledger(client, evidence_screen, key, JAN, 2, units + 1)
        assert not fixed['pending_parcels'] and not fixed['incomplete']
        assert (fixed['fulfillment_eur'], fixed['loss_cny'], fixed['profit_cny']) == (fee, loss, profit)


def test_evidence_sequential(billing, evidence_screen):
    db, client = billing
    oid, way = evidence_order(db, 209, later=JAN8)
    other = '8209702'.zfill(24)
    for day in (LATE, START, LATE):
        log(db, 209, oid, other, day, True, 'delivered')
    db.commit()
    for n, track in enumerate((None, other, way)):
        if track:
            db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (START, track))
            db.commit()
        row = evidence_ledger(client, evidence_screen, 209, JAN, 1 + n, 3 + n)
        assert len(row['pending_parcels']) == 2 - n
        assert row['known_fulfillment_eur'] == ('36.10' if n else '25.60')
        assert row['profit_cny'] == ('-176.78' if n == 2 else None)


def test_evidence_original_only(billing, evidence_screen, site):
    """原票跨月待核，无退件。长运单保持文本，动态内容不能变成标签或公式。"""
    db, client = billing
    oid = str(site * 1000)
    order(db, site, oid)
    order(db, site, str(int(oid) + 1), status='cancelled')
    way = '=1+1<img src=x onerror=alert(1)>'
    for when in (START, FEB1, START):
        log(db, site, oid, way, when, status='delivered')
    db.commit()
    for month in (JAN, FEB):
        row = evidence_ledger(client, evidence_screen, site, month, 0, None)
        assert not row['parcels'] and not row['returned'] and row['profit_cny'] is None
        assert row['pending_parcels'][0]['tracking'] == way and len(row['pending_parcels']) == 1
        _, (csv,), (excel,), _, _ = ledger(client, month, site=site)
        assert csv['运单号'] == excel['运单号'] == "'" + way
        assert csv['待核逐票费用、重量与依据'].startswith('[')
        assert not excel['未定日票说明'].startswith(('=', '+', '-', '@'))
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE order_id=?', (START, oid))
    db.commit()
    assert evidence_ledger(client, evidence_screen, site, FEB, 0, None) is None
    assert evidence_ledger(client, evidence_screen, site, JAN, 1, 1)['profit_cny'] == '49.37'


def test_evidence_mixed_sources(billing, evidence_screen):
    """一张定位原票、一定日补发和一跨月争议补发，两个来源的待核证据各显示一次。"""
    db, client = billing
    oid, _ = evidence_order(db, 210, extra=True)
    way = '8210702'.zfill(24)
    for day in (START, FEB1, FEB1):
        log(db, 210, oid, way, day, True, 'delivered')
    db.commit()
    row = evidence_ledger(client, evidence_screen, 210, FEB, 1, 1)
    assert len(row['parcels']) == 2 and len(row['pending_parcels']) == 1
    assert row['known_fulfillment_eur'] == '11.25' and row['profit_cny'] is None
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (FEB1, way))
    db.commit()
    row = evidence_ledger(client, evidence_screen, 210, FEB, 2, 2)
    assert not row['pending_parcels'] and not row['parcels'][0]['time_confirmed']
    assert row['known_fulfillment_eur'] == '22.50' and row['profit_cny'] is None
    log(db, 210, oid, oid.zfill(24), START)
    db.commit()
    row = evidence_ledger(client, evidence_screen, 210, FEB, 2, 2)
    assert row['reship_only'] and not row['incomplete'] and row['fulfillment_eur'] == '22.50'


@pytest.fixture(scope='module')
def receipt_lab(billing):
    db, _ = billing
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(103,101,'CNY',33,11,'2026-12-01')""")
    db.commit()
    return billing


def receipt_order(db, key, *, counts=(3,), original=START, returned=False, loss=12):
    """原票通过项目状态机出库，补票只认同号明细。甲按日变价，乙固定每支 33 元。"""
    import json

    url = f'https://r{key}.invalid'
    db.execute("INSERT INTO sites(id,url,country,manager,consumer_key,consumer_secret) VALUES(?,?,'PL','甲','','')",
               (key, url))
    db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('测试甲',?,100),('测试乙',?,101)",
               (url, url))
    oid, way = str(1000 + key), str(100 * key + 1).zfill(24)
    internal = str(700000 + key)
    shipment(db, key, internal, preallocated=False)
    db.execute('UPDATE oms_shipments SET weight_kg=1 WHERE id=?', (internal,))
    advance(db, internal, original, 'shipped', dispatch=True)
    advance(db, internal, original, 'delivered')
    items = [dict(id=i, sku=sku, name=name, product_id=10 * i, variation_id=10 * i + 1, quantity=n)
             for i, (sku, name, n) in enumerate(zip('AB', ('测试甲', '测试乙'), counts), 1)]
    meta = [dict(key='_wc_shipment_tracking_items', value=[dict(tracking_number=way)])] if returned else []
    number = f'{key}-{oid}'
    db.execute("""UPDATE orders SET id=?,woo_id=?,number=?,line_items=?,meta_data=?,is_undelivered=?,
                  is_problem_return=?,product_loss_amount=? WHERE id=?""",
               (number, int(oid), number, json.dumps(items), json.dumps(meta), int(returned), int(returned),
                loss if returned else None, internal))
    db.execute("UPDATE oms_fulfillments SET order_id=? WHERE id=?", (number, internal))
    return way


def receipt_log(db, key, way, when, items, *, returned=False, weight=None):
    import json

    oid = 1000 + key
    db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,
                  is_reship,status,items_json,weight_kg) VALUES(?,?,?,?,?,?,?,?,?)""",
               (f'{key}-{oid}', oid, f'https://r{key}.invalid', way, when, True,
                'returned' if returned else 'delivered', json.dumps(items) if items is not None else None, weight))


def receipt_part(n, item=1):
    return dict(item_id=item, product=10 * item + 1, qty=n)


def receipt_ledger(client, key, tickets, qty, *, screen=None, status='all', **options):
    """同一筛选下，核对两种导出的逐单依据、指标和每个商品行。"""
    import json
    from phase1c.test_time_and_currency import same_money

    data, records, details, totals, skus = ledger(client, JAN, site=key, status=status, **options)
    check_dispatch_totals(data, records, details, totals, tickets, qty)
    row, = data['orders']
    summary = data['summary']
    csv, excel = records[0], details[0]
    for field, label in [('items', '商品与采购依据'), ('parcels', '逐票费用、重量与依据'),
                         ('pending_parcels', '待核逐票费用、重量与依据')]:
        assert json.loads(csv[label]) == json.loads(excel[label]) == row[field]
    assert csv['未定日票说明'] == (excel['未定日票说明'] or '')
    for ticket in row['pending_parcels']:
        assert ticket['tracking'] in csv['运单号'] == excel['运单号']
        assert f"原始商品 {ticket.get('quantity') or '—'} 支" in csv['未定日票说明']
        assert '不计出库票数和支数' in csv['未定日票说明']
    fields = [('fulfillment_eur', '履约 EUR'), ('fulfillment_cny', '履约 CNY'),
              ('loss_cny', '货损 CNY'), ('profit_cny', '已核实毛利 CNY')]
    for field, label in fields:
        known = field.startswith('fulfillment')
        name = '已知' + label if known else '净毛利 CNY' if field == 'profit_cny' else label
        amount = row['known_' + field if known else field]
        assert amount == summary[field] and same_money(amount, totals[label])
        assert (amount or '') == csv[name] and same_money(amount, excel[name])
    lines = {line['sku']: line for line in row['items']}
    for sku, exported in zip(data['skus'], skus, strict=True):
        assert sku['sku'] == exported['SKU']
        line = lines[sku['sku']]
        assert sku['quantity'] == line['dispatched_units'] == exported['出库支数']
        for field, label in fields:
            assert line[field] == sku[field] and same_money(sku[field], exported[label])
    if screen:
        screen(data)
    return row, data['skus']


@pytest.mark.parametrize('key', [91, 92, 93])
def test_receipt_unique_fee(receipt_lab, evidence_screen, key):
    import json

    db, client = receipt_lab
    separate = key == 93
    way = receipt_order(db, key, original=EARLY if separate else START)
    pair = [(START, 1), (START if separate else JAN8, 2)]
    if key == 92:
        pair.reverse()
    for when, qty in pair + pair[:1]:
        receipt_log(db, key, way, when, [receipt_part(qty)])
    db.commit()
    row, (sku,) = receipt_ledger(client, key, 1, None if separate else 3, screen=evidence_screen)
    ticket, = row['parcels'] if separate else row['pending_parcels']
    assert ticket['quantity'] is row['profit_cny'] is None and row['incomplete']
    assert ticket['operation_eur'] == '4.50' and ticket['fulfillment_eur'] == '10.50'
    fee = sum(map(D, ('4.50', '0.60', '3.90', '1.50'))) * (1 if separate else 2)
    cny = (fee * D('7.75')).quantize(D('0.01'), rounding=ROUND_HALF_UP)
    assert row['known_fulfillment_eur'] == sku['fulfillment_eur'] == str(fee)
    assert row['known_fulfillment_cny'] == sku['fulfillment_cny'] == str(cny)
    assert sku['quantity'] == (None if separate else 3)
    if separate:
        assert not row['pending_parcels'] and row['reship_only']
        assert query(client, MONTH, site=key)['summary']['parcels'] == 1
    else:
        assert ticket['candidate_dates'] == [START[:10], JAN8[:10]]
        # 先统一数量，日期仍然待核。不能既给定日票加支数，又把争议票重算一次。
        db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?',
                   (json.dumps([receipt_part(1)]), way))
        db.commit()
        row, (sku,) = receipt_ledger(client, key, 1, 3, status='incomplete', screen=evidence_screen)
        assert row['pending_parcels'][0]['quantity'] == 1 and sku['fulfillment_cny'] == '162.75'
        assert row['profit_cny'] is None
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (START, way))
        db.commit()
        row, (sku,) = receipt_ledger(client, key, 2, 4, screen=evidence_screen)
        assert not row['pending_parcels'] and sku['profit_cny'] == row['profit_cny'] == '-50.50'


@pytest.mark.parametrize('key,other,reverse', [(94, 2, False), (95, 12, False), (301, 2, True), (302, 12, True)])
def test_receipt_fixed_loss(receipt_lab, key, other, reverse):
    import json

    db, client = receipt_lab
    way = receipt_order(db, key, original=EARLY, counts=(4, other), returned=True)
    for n in ((other, 1) if reverse else (1, other)):
        receipt_log(db, key, way, START, [receipt_part(n, 2)], returned=True)
    db.commit()
    row, (a, b) = receipt_ledger(client, key, 1, None, status='returned')
    assert row['loss_cny'] == b['loss_cny'] == str(D('12') * D('1.75')) == '21.00'
    assert a['loss_cny'] == '0.00' and a['quantity'] is b['quantity'] is None
    assert row['unpacking_eur'] is row['profit_cny'] is row['known_fulfillment_eur'] is None
    assert row['operation_eur'] == ('4.50' if other == 2 else None)
    assert [row[k + '_eur'] for k in ('packaging', 'delivery', 'cod', 'return')] == ['0.60', '3.90', '1.50', '4.10']
    row, (_, b) = receipt_ledger(client, key, 1, None, include_shelving_fee='true')
    assert row['shelving_eur'] is None and b['loss_cny'] == '21.00'
    # 同一归属不能证明货本。撤销登记金额后必须等到支数补齐。
    db.execute('UPDATE orders SET product_loss_amount=NULL WHERE id=?', (row['order_id'],))
    db.commit()
    row, (_, b) = receipt_ledger(client, key, 1, None)
    assert row['loss_cny'] is b['loss_cny'] is None
    db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?',
               (json.dumps([receipt_part(2, 2)]), way))
    db.commit()
    row, (b,) = receipt_ledger(client, key, 1, 2)
    assert b['sku'] == 'B' and row['loss_cny'] == b['loss_cny'] == '66.00'
    assert row['unpacking_eur'] == '1.00' and row['fulfillment_eur'] == '15.60' and not row['incomplete']


@pytest.mark.parametrize('key', [80, 96])
def test_receipt_pending_quantity(receipt_lab, evidence_screen, key):
    db, client = receipt_lab
    multi = key == 80
    counts = (4, 2) if multi else (3,)
    way = receipt_order(db, key, counts=counts, returned=True)
    for when in ((None, None) if multi else (START, FEB1)):
        receipt_log(db, key, way, when, [receipt_part(2, len(counts))], returned=True,
                    weight=None if multi else '4.001')
    db.commit()
    row, skus = receipt_ledger(client, key, 1, sum(counts), screen=evidence_screen)
    ticket, = row['pending_parcels']
    assert ticket['tracking'] == way and ticket['quantity'] == 2 and not ticket['time_confirmed']
    assert ticket['candidate_dates'] == ([] if multi else [START[:10], FEB1[:10]])
    assert [s['quantity'] for s in skus] == list(counts) and row['known_fulfillment_eur'] == '10.50'
    assert row['profit_cny'] is None and '12.00 PLN' in row['loss_source']
    if not multi:
        assert ticket['weight_kg'] == '4.001'
        feb = query(client, FEB, site=key)
        assert not feb['orders']
        evidence_screen(feb)
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (START, way))
    db.commit()
    row, skus = receipt_ledger(client, key, 2, sum(counts) + 2, screen=evidence_screen)
    assert not row['pending_parcels'] and row['loss_cny'] == skus[-1]['loss_cny'] == '21.00'
    assert [s['quantity'] for s in skus] == ([4, 4] if multi else [5])
    fee = D('10.50') * 2 + D('4.10') + D('0.50') * 2 + (D('0') if multi else D('1.80'))
    purchase = D('9.25') * counts[0] + (D('33') * 2 if multi else D('0'))
    gross = D('80') * D('1.75') - (fee * D('7.75')).quantize(D('0.01'), rounding=ROUND_HALF_UP) - 21 - purchase
    assert row['fulfillment_eur'] == str(fee) == ('26.10' if multi else '27.90')
    assert row['profit_cny'] == str(gross) == ('-186.28' if multi else '-124.98')
    assert not query(client, JAN, site=key, status='incomplete')['orders']


def test_receipt_multiple_parcels_round_once(receipt_lab, evidence_screen):
    db, client = receipt_lab
    key = 303
    way = receipt_order(db, key, counts=(4, 3), original=EARLY)
    other = str(key * 100 + 2).zfill(24)
    for when, parts in [(START, [receipt_part(1, 2)]), (JAN8, [receipt_part(1, 2)] * 2),
                        (JAN8, [receipt_part(2, 2)])]:
        receipt_log(db, key, way, when, parts)
    receipt_log(db, key, other, START, [receipt_part(1)])
    db.commit()
    row, (a, b) = receipt_ledger(client, key, 1, 1, screen=evidence_screen)
    assert len(row['pending_parcels']) == 1 and row['pending_parcels'][0]['quantity'] is None
    assert a['quantity'] == 1 and b['quantity'] is None and row['profit_cny'] is None
    assert a['fulfillment_eur'] == b['fulfillment_eur'] == '10.50'
    assert (a['fulfillment_cny'], b['fulfillment_cny']) == ('81.38', '81.37')
    assert row['known_fulfillment_cny'] == '162.75'
    assert query(client, MONTH, site=key)['summary']['parcels'] == 1


@pytest.mark.parametrize('key,parts', [
    (304, [receipt_part(2, 2)]), (305, [dict(item_id=1, product=10, qty=2)]),
    (306, [receipt_part(1), receipt_part(1, 2)]), (307, [receipt_part(4)]),
    (308, [receipt_part(0)]), (309, []), (310, [dict(item_id=1, qty=1, quantity=2)]),
])
def test_receipt_unproven_owner(receipt_lab, key, parts):
    """不同商品、变体、分配比例或无效明细不能把登记金额硬摊给任一商品。"""
    db, client = receipt_lab
    way = receipt_order(db, key, counts=(3, 3), original=EARLY, returned=True)
    for items in ([receipt_part(1)], parts):
        receipt_log(db, key, way, START, items, returned=True)
    db.commit()
    row, skus = receipt_ledger(client, key, 1, None)
    assert row['loss_cny'] == '21.00' and row['unpacking_eur'] is row['profit_cny'] is None
    assert all(s['loss_cny'] is s['fulfillment_eur'] is s['quantity'] is None for s in skus)
    db.execute("UPDATE shipping_logs SET status='delivered' WHERE tracking_number=?", (way,))
    db.execute('UPDATE orders SET is_undelivered=0,is_problem_return=0,product_loss_amount=NULL WHERE id=?',
               (row['order_id'],))
    db.commit()
    row, skus = receipt_ledger(client, key, 1, None)
    if key in (304, 305, 306):
        assert row['known_fulfillment_eur'] == '10.50'
    assert all(s['fulfillment_eur'] is None for s in skus)


@pytest.mark.parametrize('key,dates,parts,total', [
    (311, (None, None), (None, None), None),
    (312, (START, FEB1), ([receipt_part(1)], [receipt_part(2)]), None),
    (313, (None, None), ([receipt_part(0)], [receipt_part(1)]), None),
    (314, (START, JAN8), (None, None), None),
    (315, (None, None), ([receipt_part(1), receipt_part(2, 2)], [receipt_part(2), receipt_part(1, 2)]), 3),
])
def test_receipt_unknown_or_shared_total(receipt_lab, key, dates, parts, total):
    db, client = receipt_lab
    way = receipt_order(db, key, counts=(4, 2))
    for when, items in zip(dates, parts, strict=True):
        receipt_log(db, key, way, when, items)
    db.commit()
    row, skus = receipt_ledger(client, key, 1, 6)
    ticket, = row['pending_parcels']
    assert ticket['quantity'] == total and not ticket['time_confirmed']
    assert 'items' not in ticket and row['profit_cny'] is None
    assert [s['quantity'] for s in skus] == [4, 2]
    assert row['known_fulfillment_eur'] == '10.50' and [s['fulfillment_eur'] for s in skus] == ['7.00', '3.50']


def ratio_order(db, key, *, returned=False, previous=False, reverse=False, equal=False, group=None):
    """同一补票三份回执，首份按等价时区重复。合并情形下甲分两行，每行同一变体。"""
    import json

    original = EARLY if previous else START
    way = receipt_order(db, key, counts=(4, 6), original=original, returned=returned, loss='13.37')
    oid = f'{key}-{key + 1000}'
    db.execute('UPDATE orders SET total=91.45 WHERE id=?', (oid,))
    if group:
        lines = [dict(id=i, sku='A', name='测试甲', product_id=10, variation_id=11, quantity=2) for i in (1, 3)]
        if group == '多款':
            lines.append(dict(id=2, sku='B', name='测试乙', product_id=20, variation_id=21, quantity=6))
        db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(lines), oid))
    dates = [(START, 1), (START if previous else JAN8, 2), ('2027-01-03T09:00:00+08:00', 1)]
    for when, n in reversed(dates) if reverse else dates:
        parts = [dict(item_id=3 if group and n == 2 else 1, product=11, qty=n)]
        if group != '单款':
            parts.append(receipt_part(n if equal else 2 * n, 2))
        receipt_log(db, key, way, when, parts[::-1] if n == 2 else parts, returned=returned)
    db.commit()
    return way, oid


@pytest.mark.parametrize('key,returned,reverse', [(401, False, False), (402, False, True),
                                                   (403, True, False), (404, True, True)])
def test_ratio_fixed_and_resolved(receipt_lab, evidence_screen, key, returned, reverse):
    import json

    db, client = receipt_lab
    way, oid = ratio_order(db, key, returned=returned, reverse=reverse)
    row, skus = receipt_ledger(client, key, 1, 10, screen=evidence_screen)
    pending, = row['pending_parcels']
    assert pending['candidate_dates'] == [START[:10], JAN8[:10]] and pending['quantity'] is None
    assert row['total'] == '91.45' and row['currency'] == 'PLN' and row['revenue_cny'] == '160.04'
    assert row['purchase_cny'] == '235.00' and [s['quantity'] for s in skus] == [4, 6]
    assert row['incomplete'] and row['profit_cny'] is row['fulfillment_eur'] is None
    assert pending['operation_eur'] == '4.50' and pending['cod_eur'] == '1.50'
    fee = D('4.50') + D('0.60') + D('3.90') + D('1.50')
    assert fee == D('10.50') and row['parcels'][0]['fulfillment_eur'] == str(fee)
    if returned:
        assert pending['unpacking_eur'] is pending['fulfillment_eur'] is None
        loss = (D('13.37') * D('1.75')).quantize(D('.01'), rounding=ROUND_HALF_UP)
        assert '13.37 PLN' in row['loss_source'] and row['loss_cny'] == pending['loss_cny'] == str(loss) == '23.40'
        assert [s['loss_cny'] for s in skus] == ['7.80', '15.60']
        assert sum(D(s['loss_cny']) for s in skus) == loss
        assert row['known_fulfillment_cny'] == '81.38'
        db.execute('UPDATE orders SET product_loss_amount=NULL WHERE id=?', (oid,))
        db.commit()
        uncertain, lines = receipt_ledger(client, key, 1, 10)
        assert uncertain['loss_cny'] is None and all(s['loss_cny'] is None for s in lines)
        db.execute('UPDATE orders SET product_loss_amount=13.37 WHERE id=?', (oid,))
    else:
        assert pending['fulfillment_eur'] == '10.50'
        assert row['known_fulfillment_eur'] == str(2 * fee) == '21.00'
        assert row['known_fulfillment_cny'] == '162.75'
        # 甲的人民币份额为 (4.20 + 3.50) × 7.75 = 59.675，乙补订单尾差。
        assert [(s['fulfillment_eur'], s['fulfillment_cny']) for s in skus] == [
            ('7.70', '59.68'), ('13.30', '103.07')]
        assert sum(D(s['fulfillment_cny']) for s in skus) == 2 * fee * D('7.75')
        extra, _ = receipt_ledger(client, key, 1, 10, include_shelving_fee='true')
        assert extra['pending_parcels'][0]['shelving_eur'] is extra['pending_parcels'][0]['fulfillment_eur'] is None
    db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?',
               (json.dumps([receipt_part(1), receipt_part(2, 2)]), way))
    db.commit()
    interim, _ = receipt_ledger(client, key, 1, 10)
    assert interim['pending_parcels'][0]['quantity'] == 3 and interim['profit_cny'] is None
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (START, way))
    db.commit()
    fixed, skus = receipt_ledger(client, key, 2, 13, screen=evidence_screen)
    assert not fixed['incomplete'] and not fixed['pending_parcels'] and [s['quantity'] for s in skus] == [5, 8]
    assert fixed['profit_cny'] == ('-304.51' if returned else '-237.71')


def test_ratio_half_prior_month(receipt_lab, evidence_screen):
    db, client = receipt_lab
    ratio_order(db, 405, previous=True, equal=True)
    row, skus = receipt_ledger(client, 405, 1, None, screen=evidence_screen)
    assert row['reship_only'] and row['incomplete'] and row['profit_cny'] is None
    assert (row['known_fulfillment_eur'], row['known_fulfillment_cny']) == ('10.50', '81.38')
    assert [(s['fulfillment_eur'], s['fulfillment_cny'], s['quantity']) for s in skus] == [
        ('5.25', '40.69', None), ('5.25', '40.69', None)]
    assert query(client, MONTH, site=405)['summary']['parcels'] == 1


@pytest.mark.parametrize('key,group,returned,previous', [
    (406, '单款', False, True), (407, '单款', True, True), (408, '多款', False, True),
    (409, '多款', True, True), (410, '多款', False, False)])
def test_ratio_sku_only(receipt_lab, evidence_screen, key, group, returned, previous):
    import json
    from phase1c.test_time_and_currency import same_money

    db, client = receipt_lab
    ratio_order(db, key, returned=returned, previous=previous, group=group, reverse=key % 2 == 0)
    data, records, details, totals, exports = ledger(client, JAN, site=key)
    check_dispatch_totals(data, records, details, totals, 1, None if previous else 10)
    row, = data['orders']
    assert json.loads(records[0]['商品与采购依据']) == json.loads(details[0]['商品与采购依据']) == row['items']
    assert row['incomplete'] and row['profit_cny'] is None
    fields = [('fulfillment_eur', '履约 EUR'), ('fulfillment_cny', '履约 CNY'), ('loss_cny', '货损 CNY')]
    if previous:
        assert all(line['fulfillment_eur'] is line['fulfillment_cny'] is line['dispatched_units'] is None
                   for line in row['items'])
        if returned:
            assert all(line['loss_cny'] is None for line in row['items'])
            expected = [(None, None, '23.40')] if group == '单款' else [(None, None, '7.80'), (None, None, '15.60')]
        else:
            expected = [('10.50', '81.38', '0.00')] if group == '单款' else [
                ('3.50', '27.13', '0.00'), ('7.00', '54.25', '0.00')]
    else:
        # 行只能认原票，SKU 同时认两票。不可将两笔 81.38 直接相加。
        assert [line['fulfillment_eur'] for line in row['items']] == ['2.10', '2.10', '6.30']
        expected = [('7.70', '59.68', '0.00'), ('13.30', '103.07', '0.00')]
    assert [tuple(s[k] for k, _ in fields) for s in data['skus']] == expected
    for sku, exported in zip(data['skus'], exports, strict=True):
        assert sku['orders'] == sku['incomplete'] == exported['待补'] == exported['订单'] == 1
        assert sku['sku'] == exported['SKU'] and sku['quantity'] == exported['出库支数']
        assert all(same_money(sku[k], exported[label]) for k, label in fields)
    for field, label in fields:
        value = row[('known_' if field.startswith('fulfillment') else '') + field]
        assert value == data['summary'][field] and same_money(value, totals[label])
        if value is not None:
            assert sum(D(s[field]) for s in data['skus']) == D(value)
    evidence_screen(data)


@pytest.mark.parametrize('key,mode', [
    (411, '不等比例'), (412, '商品冲突'), (413, '父商品'), (414, '缺变体'), (415, '超量'),
    (416, '非法'), (417, '缺支数'), (418, '空串'), (419, '不同变体'), (420, '父商品未定变体')])
def test_ratio_reject_conflicts(receipt_lab, key, mode):
    """两份等比例明细也不能盖过第三份反证，换成同名 SKU 仍要核实变体。"""
    import json

    db, client = receipt_lab
    group = '单款' if key >= 419 else None
    way, oid = ratio_order(db, key, returned=True, previous=True, group=group)
    if group:
        items = json.loads(db.execute('SELECT line_items FROM orders WHERE id=?', (oid,)).fetchone()[0])
        if mode == '不同变体':
            items[1]['variation_id'] = 12
        else:
            for item in items:
                item.pop('variation_id')
        db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(items), oid))
        logs = db.execute('SELECT id,items_json FROM shipping_logs WHERE tracking_number=?', (way,)).fetchall()
        for record in logs:
            part, = json.loads(record['items_json'])
            part['product'] = 10 if mode == '父商品未定变体' else (11 if part['item_id'] == 1 else 12)
            db.execute('UPDATE shipping_logs SET items_json=? WHERE id=?', (json.dumps([part]), record['id']))
    else:
        other = {'不等比例': [receipt_part(1), receipt_part(1, 2)], '商品冲突': [receipt_part(1, 2)],
                 '父商品': [dict(item_id=1, product=10, qty=1), receipt_part(2, 2)],
                 '缺变体': [dict(item_id=1, qty=1), receipt_part(2, 2)],
                 '超量': [receipt_part(4), receipt_part(8, 2)],
                 '缺支数': [dict(item_id=1, product=11), receipt_part(2, 2)]}
        raw = {'空串': '', '非法': '[{'}.get(mode, json.dumps(other.get(mode)))
        db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=? AND shipped_at=?',
                   (raw, way, '2027-01-03T09:00:00+08:00'))
    for returned in (True, False):
        if not returned:
            db.execute("UPDATE shipping_logs SET status='delivered' WHERE tracking_number=?", (way,))
            db.execute('UPDATE orders SET is_undelivered=0,is_problem_return=0,product_loss_amount=NULL WHERE id=?', (oid,))
        db.commit()
        data, _, _, _, skus = ledger(client, JAN, site=key)
        row, = data['orders']
        assert row['incomplete'] and row['profit_cny'] is None
        field, label = ('loss_cny', '货损 CNY') if returned else ('fulfillment_eur', '履约 EUR')
        assert all(s[field] is None for s in row['items'] + data['skus']) and all(s[label] is None for s in skus)
        if returned:
            assert row['loss_cny'] == '23.40'


@pytest.mark.parametrize('key,mode', [(421, '费率'), (422, '实重'), (423, '成本'), (424, '归属'), (425, '跳档')])
def test_ratio_unsettled_amounts(receipt_lab, key, mode):
    import json

    db, client = receipt_lab
    way = receipt_order(db, key, counts=(4, 8), original=EARLY, returned=mode in ('成本', '归属'),
                        loss=None if mode == '成本' else '13.37')
    for n, day in [(1, START), (4 if mode == '跳档' else 2, LATE if mode == '费率' else JAN8)]:
        parts = [receipt_part(n), receipt_part(2 * n, 2)]
        receipt_log(db, key, way, day, parts, returned=mode in ('成本', '归属'), weight=n + 2 if mode == '实重' else 1)
    # 当月另有定日票时，既不能把未证费用挪给它，也不能挪用它的货本或退回归属。
    other = str(key * 100 + 2).zfill(24)
    receipt_log(db, key, other, START, [receipt_part(1, 2)])
    if mode == '归属':
        meta = [dict(key='_wc_shipment_tracking_items', value=[dict(tracking_number=w) for w in (way, other)])]
        db.execute('UPDATE orders SET meta_data=? WHERE id=?', (json.dumps(meta), f'{key}-{1000 + key}'))
    if mode == '成本':
        db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?',
                   (json.dumps([receipt_part(1), receipt_part(2, 2)]), way))
    db.commit()
    data, _, _, _, exports = ledger(client, JAN, site=key)
    row, = data['orders']
    pending, = row['pending_parcels']
    assert row['incomplete'] and row['profit_cny'] is None and row['quantity'] == row['confirmed_parcel_count'] == 1
    if mode in ('成本', '归属'):
        assert row['return_pending'] == (mode == '归属')
        assert row['loss_cny'] is None and all(s['loss_cny'] is None for s in row['items'] + data['skus'])
        assert all(s['货损 CNY'] is None for s in exports)
    else:
        assert pending['delivery_eur' if mode == '实重' else 'operation_eur'] is pending['fulfillment_eur'] is None
        assert row['known_fulfillment_eur'] == '10.50'
        assert row['items'][0]['fulfillment_eur'] is None and row['items'][1]['fulfillment_eur'] == '10.50'
        assert [(s['sku'], s['fulfillment_eur']) for s in data['skus']] == [('A', None), ('B', '10.50')]


def original_receipts(db, key, times, *, packed=True, qty=1):
    import json

    oid = str(10000 + key)
    way = oid.zfill(24)
    db.execute("INSERT INTO sites(id,url,country,manager,consumer_key,consumer_secret) VALUES(?,?,'PL','甲','','')",
               (key, f'https://r{key}.invalid'))
    if packed:
        pending_return(db, key, oid, False)
    else:
        order(db, key, oid)
    items = [dict(id=1, name='测试甲', sku='A', quantity=qty, product_id=50, variation_id=51)]
    db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(items), oid))
    for when in times:
        log(db, key, oid, way, when)
    db.execute('UPDATE shipping_logs SET items_json=? WHERE order_id=?',
               (json.dumps([dict(item_id=1, product=51, qty=1)]), oid))
    db.commit()
    return oid, way


@pytest.mark.parametrize('key,reverse', [(426, False), (427, True)])
def test_ratio_pending_original_months(receipt_lab, evidence_screen, key, reverse):
    db, client = receipt_lab
    dates = [START, FEB1, '2027-01-03T09:00:00+08:00', FEB1]
    oid, way = original_receipts(db, key, reversed(dates) if reverse else dates)
    assert not query(client, MONTH, site=key)['orders']
    for month in (JAN, FEB):
        row = evidence_ledger(client, evidence_screen, key, month, 0, None)
        ticket, = row['pending_parcels']
        assert ticket['tracking'] == way and not ticket['is_reship'] and ticket['quantity'] == 1
        assert ticket['candidate_dates'] == [START[:10], FEB1[:10]] and ticket['weight_kg'] == '3.001'
        assert row['incomplete'] and not row['rates'] and not row['parcels'] and '12.00 PLN' in row['loss_source']
        assert row['purchase_cny'] is row['known_purchase_cny'] is row['loss_cny'] is row['profit_cny'] is None
        assert row['items'][0]['dispatched_units'] is row['items'][0]['purchase_cny'] is None
        _, (csv,), (excel,), totals, (sku,) = ledger(client, month, site=key)
        assert '原始商品 1 支' in csv['未定日票说明'] == excel['未定日票说明']
        assert excel['运单号'] == way and csv['运单号'].endswith(way)
        assert totals['票数'] == 0 and totals['已知采购 CNY'] is sku['消耗采购 CNY'] is sku['货损 CNY'] is None
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE order_id=?', (START, oid))
    db.commit()
    row = evidence_ledger(client, evidence_screen, key, JAN, 1, 1)
    assert not row['pending_parcels'] and not row['incomplete'] and row['parcels'][0]['tracking'] == way
    assert (row['fulfillment_eur'], row['loss_cny'], row['profit_cny']) == ('16.30', '21.00', '-147.33')
    assert not query(client, FEB, site=key)['orders']


@pytest.mark.parametrize('key,mode', [(428, '一致'), (429, '空缺'), (430, '数量冲突'), (431, '变体冲突'),
                                      (432, '非法'), (433, '另号补票'), (434, '另号原票'), (435, '同量异行'),
                                      (436, '部分缺失')])
def test_ratio_original_no_date(receipt_lab, evidence_screen, key, mode):
    import json

    db, client = receipt_lab
    oid, way = original_receipts(db, key, [None, None], packed=False, qty=4)
    other = ('9' + oid).zfill(24)
    if mode.startswith('另号'):
        log(db, key, oid, other, None, reship=mode == '另号补票')
        db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?',
                   (json.dumps([dict(item_id=1, product=51, qty=3)]), other))
    if mode in ('空缺', '另号补票', '另号原票'):
        db.execute('UPDATE shipping_logs SET items_json=NULL WHERE tracking_number=?', (way,))
    elif mode != '一致':
        if mode == '同量异行':
            items = [dict(id=i, sku='A', name='测试甲', product_id=50, variation_id=51, quantity=4) for i in (1, 2)]
            db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(items), oid))
        part = dict(item_id=2 if mode == '同量异行' else 1, product=50 if mode == '变体冲突' else 51,
                    qty=2 if mode == '数量冲突' else 1)
        raw = {'非法': '[{', '部分缺失': None}.get(mode, json.dumps([part]))
        db.execute('UPDATE shipping_logs SET items_json=? WHERE id=(SELECT max(id) FROM shipping_logs WHERE order_id=?)',
                   (raw, oid))
    db.commit()
    data, (csv,), (excel,), totals, (sku,) = ledger(client, MONTH, site=key)
    row, = data['orders']
    ticket = next(p for p in row['pending_parcels'] if p['tracking'] == way)
    assert ticket['quantity'] == (1 if mode == '一致' else None) and not ticket['candidate_dates']
    assert not row['rates'] and not row['parcels'] and row['incomplete'] and row['purchase_cny'] is None
    assert row['confirmed_parcel_count'] == totals['票数'] == 0 and row['quantity'] is sku['出库支数'] is None
    assert json.loads(csv['待核逐票费用、重量与依据']) == json.loads(excel['待核逐票费用、重量与依据']) == row['pending_parcels']
    note = csv['未定日票说明']
    assert note == excel['未定日票说明']
    original, = [tip for tip in note.split(' / ') if way in tip]
    assert ('原始商品 1 支' if mode == '一致' else '原始商品 — 支') in original
    if mode.startswith('另号'):
        assert '原始商品 3 支' in note and '原始商品 3 支' not in original
    evidence_screen(data)


def test_ratio_original_location_log(receipt_lab, evidence_screen):
    """只有 OMS 更新时间可以定位时，无日期的同号日志仍可单独证明支数。"""
    db, client = receipt_lab
    oid, way = original_receipts(db, 437, [None, None], qty=4)
    for qty in (1, None):
        if qty is None:
            db.execute('UPDATE shipping_logs SET items_json=NULL WHERE order_id=?', (oid,))
            db.commit()
        data, (csv,), (excel,), totals, (sku,) = ledger(client, FEB, site=437)
        row, = data['orders']
        ticket, = row['parcels']
        assert not ticket['time_confirmed'] and ticket['quantity'] == qty and ticket['tracking'] == way
        assert not row['rates'] and row['incomplete'] and row['loss_cny'] is row['purchase_cny'] is None
        assert row['confirmed_parcel_count'] == totals['票数'] == 0 and row['quantity'] is sku['出库支数'] is None
        assert f"原始商品 {qty or '—'} 支" in csv['未定日票说明'] == excel['未定日票说明']
        evidence_screen(data)


def round2_setup(db, client):
    """独立合成站点和三月汇率。两款商品整个期间使用 10 元的采购成本。"""
    db.execute('ALTER TABLE orders ADD COLUMN tracking_number TEXT')
    db.execute("INSERT INTO exchange_rates(id,year_month,currency,rate_to_cny) VALUES"
               "(31,'2027-03','PLN',1.75),(32,'2027-03','EUR',7.75)")
    for key in (501, 502, 503):
        url = f'https://r{key}.invalid'
        db.execute("INSERT INTO sites(id,url,country,manager,consumer_key,consumer_secret) VALUES(?,?,'PL','甲','','')",
                   (key, url))
        db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('三月甲',?,?),('三月乙',?,?)",
                   (url, key, url, key))
        db.execute("INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)"
                   " VALUES(?,?,'CNY',10,11,'2026-12-01')", (key, key))
    db.commit()
    march_rule(client, '2027-03-01')


def march_rule(client, day):
    rule = dict(DEFAULT, effective_date=day, operation_eur='4.50')
    assert client.post(API + '/rules', json=rule, headers=csrf(client)).status_code == 200


def march_orders(db, key=501):
    """六单覆盖正序、倒序、跨行、普通退回、跨行退回及同日对照。"""
    import json

    for n in range(1, 7):
        oid, way = str(31000 + n), str(30000 + n).zfill(24)
        grouped, returned = n in (3, 5), n in (4, 5)
        order(db, key, oid, reship=way if returned else None)
        lines = [dict(id=1, name='三月甲', sku=f'A{n}', product_id=50, variation_id=51, quantity=2 if grouped else 4),
                 dict(id=2, name='三月乙', sku=f'B{n}', product_id=60, variation_id=61, quantity=6)]
        if grouped:
            lines.append(dict(lines[0], id=3))
        db.execute("UPDATE orders SET total=91.45,date_created='2027-02-20',line_items=?,product_loss_amount=? WHERE id=?",
                   (json.dumps(lines), '13.37' if returned else None, oid))
        log(db, key, oid, str(20000 + n).zfill(24), '2027-02-22', status='delivered')
        original = [dict(item_id=line['id'], product=line['variation_id'], qty=line['quantity']) for line in lines]
        db.execute('UPDATE shipping_logs SET items_json=? WHERE order_id=?', (json.dumps(original), oid))
        early = '2027-03-03 01:00:00'
        receipts = [(early, 1), (early if n == 6 else '2027-03-08 01:00:00', 2),
                    ('2027-03-03T09:00:00+08:00', 1), (early, 1)]
        for when, qty in reversed(receipts) if n in (2, 5) else receipts:
            parts = [dict(item_id=3 if grouped and qty == 2 else 1, product=51, qty=qty),
                     dict(item_id=2, product=61, qty=qty)]
            db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,
                          is_reship,status,items_json) VALUES(?,?,?,?,?,?,?,?)""",
                       (oid, int(oid), f'https://r{key}.invalid', way, when, True,
                        'returned' if returned else 'delivered', json.dumps(parts[::-1] if qty == 2 else parts)))
    db.commit()


def located_original(db, number, *, count=4, created=False):
    """原单只可定位。履约仍为 packed，预分配进入异常时的时间没有实发效力。"""
    import json

    oid, way = str(number), str(number).zfill(24)
    if created:
        order(db, 502, oid, status='shipped')
        db.execute("UPDATE orders SET date_created='2027-02-18',tracking_number=?,weight_kg=3.001 WHERE id=?", (way, oid))
    else:
        shipment(db, 502, oid, preallocated=False)
        advance(db, oid, '2026-12-29 01:00:00', 'exception')
        advance(db, oid, START, 'in_transit')
        advance(db, oid, '2027-02-18 01:00:00', 'returned')
        assert tuple(db.execute('SELECT status,shipped_at FROM oms_fulfillments WHERE id=?', (oid,)).fetchone()) == (
            'packed', None)
    lines = [dict(id=1, sku=f'原{oid}', name='三月甲', product_id=50, variation_id=51, quantity=count)]
    db.execute('UPDATE orders SET line_items=?,is_undelivered=1,is_problem_return=1,product_loss_amount=12 WHERE id=?',
               (json.dumps(lines), oid))
    db.commit()
    return oid, way


def location_log(db, oid, way, raw, reship=False):
    db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,
                  is_reship,status,items_json) VALUES(?,?,?,?,NULL,?,'shipped',?)""",
               (oid, int(oid), 'https://r502.invalid', way, reship, raw))
    db.commit()

@pytest.fixture(scope='module', params=['sqlite', 'postgres'])
def round2_lab(request):
    """单独建库，以免其他用例的三月费率版本参与对照。"""
    from contextlib import contextmanager

    with contextmanager(audit.__wrapped__)(request) as (db, client, _, _):
        round2_setup(db, client)
        yield db, client


def march_ledger(client):
    import json
    from phase1c.test_time_and_currency import same_money

    data, records, details, totals, skus = ledger(client, '2027-03', site=501)
    summary = data['summary']
    assert (summary['orders'], summary['incomplete'], summary['parcels'], summary['returned']) == (6, 6, 1, 2)
    assert (totals['订单'], totals['待补'], totals['票数'], totals['拒收退回']) == (6, 6, 1, 2)
    for field, name, value in [('fulfillment_eur', '履约 EUR', '42.00'), ('fulfillment_cny', '履约 CNY', '325.52'),
                               ('loss_cny', '货损 CNY', '46.80'), ('purchase_cny', '消耗采购 CNY', '0.00')]:
        assert summary[field] == value and same_money(value, totals[name])
        assert sum(D(s[field]) for s in data['skus'] if s[field]) == D(value)
    assert {r['order_id'] for r in data['orders']} == {str(31000 + n) for n in range(1, 7)}
    for row, csv, xls in zip(data['orders'], records, details, strict=True):
        assert row['order_id'] == csv['系统订单'] == xls['系统订单']
        n = int(row['order_id']) - 31000
        returned = n in (4, 5)
        assert row['incomplete'] and row['reship_only'] and row['quantity'] is row['profit_cny'] is None
        assert row['confirmed_parcel_count'] == len(row['parcels']) == int(n == 6)
        p, = row['parcels'] + row['pending_parcels']
        assert p['tracking'] == str(30000 + n).zfill(24) and p['quantity'] is None
        assert (p['operation_eur'], p['packaging_eur'], p['delivery_eur'], p['cod_eur']) == (
            '4.50', '0.60', '3.90', '1.50')
        assert p['time_confirmed'] == (n == 6)
        if n != 6:
            assert p['candidate_dates'] == ['2027-03-03', '2027-03-08'] and p['shipped_at'] is None
            assert '原始商品 — 支' in csv['未定日票说明'] == xls['未定日票说明']
        if returned:
            assert p['unpacking_eur'] is None and '13.37 PLN' in row['loss_source']
        assert (row['known_fulfillment_eur'], row['known_fulfillment_cny'], row['loss_cny']) == (
            (None, None, '23.40') if returned else ('10.50', '81.38', '0.00'))
        for field, name in [('known_fulfillment_eur', '已知履约 EUR'), ('known_fulfillment_cny', '已知履约 CNY'),
                            ('loss_cny', '货损 CNY')]:
            assert csv[name] == (row[field] or '') and same_money(row[field], xls[name])
        for field, name in [('items', '商品与采购依据'), ('pending_parcels', '待核逐票费用、重量与依据')]:
            assert json.loads(csv[name]) == json.loads(xls[name]) == row[field]
        for line in row['items']:
            assert line['dispatched_units'] is line['profit_cny'] is None
            assert (line['fulfillment_eur'], line['fulfillment_cny']) == (
                (None, None) if returned or n == 3 else ('5.25', '40.69'))
            assert line['loss_cny'] == (None if n == 5 else '11.70' if returned else '0.00')
    assert len(skus) == len(data['skus']) == 12
    for sku, xls in zip(data['skus'], skus, strict=True):
        assert sku['sku'] == xls['SKU'] and sku['quantity'] is xls['出库支数'] is None
        assert sku['incomplete'] == xls['待补'] == 1
        returned = sku['sku'][1:] in ('4', '5')
        assert (sku['fulfillment_eur'], sku['fulfillment_cny'], sku['loss_cny']) == (
            (None, None, '11.70') if returned else ('5.25', '40.69', '0.00'))
        for field, name in [('fulfillment_eur', '履约 EUR'), ('fulfillment_cny', '履约 CNY'), ('loss_cny', '货损 CNY')]:
            assert same_money(sku[field], xls[name])
    original = query(client, FEB, site=501)
    assert original['summary']['parcels'] == 6 and original['summary']['fulfillment_eur'] == '67.50'
    assert all((row['quantity'], row['purchase_cny'], row['loss_cny']) == (10, '100.00', '0.00')
               for row in original['orders'])
    return data, original


def test_round2_march_versions(round2_lab):
    """同价版本不改变月账。真正变价、成本冲突或跨月不能单独据此结算补票。"""
    import json

    db, client = round2_lab
    march_orders(db)
    baseline = march_ledger(client)
    march_rule(client, '2027-03-06')
    assert march_ledger(client) == baseline

    def only_control():
        data = query(client, '2027-03', site=501)
        assert [row['order_id'] for row in data['orders']] == ['31006']
        assert [s['sku'] for s in data['skus']] == ['A6', 'B6']
        assert (data['summary']['fulfillment_eur'], data['summary']['loss_cny']) == ('10.50', '0.00')

    for revision, operation, pack in [(1, '5.00', '0.60'), (2, '4.80', '0.30'), (3, '4.50', '0.60')]:
        rule = dict(DEFAULT, effective_date='2027-03-06', revision=revision, operation_eur=operation, packaging_eur=pack)
        assert client.put(API + '/rules', json=rule, headers=csrf(client)).status_code == 200
        if revision < 3:
            only_control()
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(550,501,'CNY',10,11,'2027-03-06')""")
    db.commit()
    # 同币同价的成本记录没有改变补票固定费。真正变成本再撤回本月单独入账。
    same = query(client, '2027-03', site=501)
    assert same['summary'] == baseline[0]['summary'] and same['skus'] == baseline[0]['skus']
    db.execute('UPDATE product_costs SET cost_price=12 WHERE id=550')
    db.commit()
    only_control()
    db.execute('DELETE FROM product_costs WHERE id=550')
    db.execute('ALTER TABLE shipping_logs ADD COLUMN weight_kg NUMERIC')
    db.execute("UPDATE shipping_logs SET weight_kg=CASE WHEN shipped_at='2027-03-08 01:00:00' THEN 3.001 ELSE 1 END "
               "WHERE is_reship AND order_id<>'31006'")
    db.commit()
    only_control()
    db.execute('UPDATE shipping_logs SET weight_kg=NULL')
    db.execute("UPDATE shipping_logs SET shipped_at='2027-04-08' WHERE shipped_at='2027-03-08 01:00:00'")
    db.commit()
    only_control()
    assert not query(client, '2027-04', site=501)['orders']
    db.execute("UPDATE shipping_logs SET shipped_at='2027-03-08 01:00:00' WHERE shipped_at='2027-04-08'")
    db.commit()
    assert march_ledger(client) == baseline

    # 同一订单另有定日补发时，只计那一票的支数。争议补票仍分摊固定费，整单统一换汇。
    dated = '31007'.zfill(24)
    log(db, 501, '31001', dated, '2027-03-11', True, 'delivered')
    db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?',
               (json.dumps([dict(item_id=1, product=51, qty=1), dict(item_id=2, product=61, qty=1)]), dated))
    db.commit()
    data = query(client, '2027-03', site=501)
    row, = [r for r in data['orders'] if r['order_id'] == '31001']
    assert (row['confirmed_parcel_count'], row['quantity'], row['known_fulfillment_eur'],
            row['known_fulfillment_cny']) == (1, 2, '21.00', '162.75')
    assert [i['fulfillment_cny'] for i in row['items']] == ['81.38', '81.37']
    assert (data['summary']['fulfillment_eur'], data['summary']['fulfillment_cny']) == ('52.50', '406.89')
    assert row['incomplete'] and row['pending_parcels'][0]['quantity'] is None
    db.execute("UPDATE shipping_logs SET shipped_at='2027-03-03',items_json=? WHERE tracking_number=?",
               (json.dumps([dict(item_id=1, product=51, qty=1), dict(item_id=2, product=61, qty=1)]),
                '30001'.zfill(24)))
    db.commit()
    row, = [r for r in query(client, '2027-03', site=501)['orders'] if r['order_id'] == '31001']
    assert not row['incomplete'] and not row['pending_parcels']
    assert (row['confirmed_parcel_count'], row['quantity'], row['profit_cny']) == (2, 4, '-162.75')


def test_round2_only_location(round2_lab):
    """OMS 末段和订单创建日都只能定位，不能从整单或另一个运单推出原票支数。"""
    import json

    db, client = round2_lab
    oid, way = located_original(db, 30200)
    located_original(db, 30201, count=1)
    located_original(db, 30202, created=True)
    located_original(db, 30203, count=1, created=True)

    def check(expected=None):
        data, records, details, totals, skus = ledger(client, FEB, site=502)
        assert len(data['orders']) == data['summary']['incomplete'] == 4
        assert data['summary']['parcels'] == totals['票数'] == 0
        assert data['summary']['purchase_cny'] is data['summary']['loss_cny'] is None
        assert all(s['出库支数'] is s['消耗采购 CNY'] is s['货损 CNY'] is None for s in skus)
        for row, csv, xls in zip(data['orders'], records, details, strict=True):
            number = row['order_id']
            assert number == csv['系统订单'] == xls['系统订单']
            assert not row['rates'] and row['incomplete'] and '12.00 PLN' in row['loss_source']
            assert row['quantity'] is row['purchase_cny'] is row['loss_cny'] is row['profit_cny'] is None
            assert row['confirmed_parcel_count'] == 0 and row['known_fulfillment_eur'] is None
            assert row['items'][0]['dispatched_units'] is None and not row['shipped_at']
            for field, name in [('parcels', '逐票费用、重量与依据'), ('pending_parcels', '待核逐票费用、重量与依据')]:
                assert row[field] == json.loads(csv[name]) == json.loads(xls[name])
            ticket, = [p for p in row['parcels'] + row['pending_parcels'] if p['tracking'] == number.zfill(24)]
            qty = expected if number in (oid, '30202') else None
            assert not ticket['time_confirmed'] and ticket['quantity'] == qty
            assert csv['未定日票说明'] == xls['未定日票说明']
            note, = [s for s in csv['未定日票说明'].split(' / ') if ticket['tracking'] in s]
            assert f"原始商品 {qty or '—'} 支" in note and '不计出库票数和支数' in note
            if number == oid:
                assert ticket['time_source'] == 'oms_shipments.updated_at（替代）' and ticket['weight_kg'] == '3.001'
            if number == '30203':
                assert ticket['time_source'] == 'orders.date_created（替代）'
            if number == '30202' and expected:
                assert [ticket] == row['pending_parcels'] and not row['parcels']

    def parts(qty, product=51):
        return json.dumps([dict(item_id=1, product=product, qty=qty)])

    check()
    location_log(db, oid, '120202'.zfill(24), parts(2))
    location_log(db, oid, '120203'.zfill(24), parts(3), reship=True)
    check()
    for number in (oid, '30202'):
        location_log(db, number, number.zfill(24), parts(1))
        location_log(db, number, number.zfill(24), parts(1))
    check(1)
    # 错误与有效明细并存也不能丢掉坏记录后假定一致。
    for raw in (None, '', '{', '[]', '[{"item_id":1,"product":51}]', parts(1, 50), parts(2), parts(5)):
        for number in (oid, '30202'):
            db.execute('UPDATE shipping_logs SET items_json=? WHERE id=(SELECT MAX(id) FROM shipping_logs '
                       'WHERE tracking_number=?)', (raw, number.zfill(24)))
        db.commit()
        check()
    db.execute('UPDATE shipping_logs SET items_json=?,shipped_at=? WHERE tracking_number=?', (parts(4), START, way))
    db.commit()
    dated, = query(client, JAN, site=502)['orders']
    assert (dated['confirmed_parcel_count'], dated['quantity'], dated['loss_cny']) == (1, 4, '21.00')
    assert dated['parcels'][0]['time_confirmed'] and dated['parcels'][0]['tracking'] == way


@pytest.mark.parametrize('extra,terminal', [(False, False), (True, False), (False, True), (True, True)])
def test_round2_no_single_receipt(round2_lab, extra, terminal):
    """复刻旧定位正例未补同号证据的状态，即使整单恰好一支也必须留空。"""
    db, client = round2_lab
    oid = str(30300 + 2 * extra + terminal)
    pending_return(db, 503, oid, terminal)
    if extra:
        log(db, 503, oid, ('9' + oid).zfill(24), '2027-02-10 01:00:00', True, 'delivered')
    db.commit()
    data, records, details, _, _ = ledger(client, FEB, site=503)
    row, csv, xls = next(group for group in zip(data['orders'], records, details, strict=True)
                         if group[0]['order_id'] == oid)
    original = row['parcels'][0]
    assert original['tracking'] == oid.zfill(24) and not original['time_confirmed']
    assert original['quantity'] is None and row['items'][0]['quantity'] == 1
    assert '原始商品 — 支' in csv['未定日票说明'] == xls['未定日票说明']
    assert row['confirmed_parcel_count'] == int(extra) and row['quantity'] == (1 if extra else None)
    assert row['purchase_cny'] is row['loss_cny'] is None and row['incomplete']


MARCH = '2027-03'
MAR3 = '2027-03-03 01:00:00'
MAR3_LOCAL = '2027-03-03T09:00:00+08:00'
MAR8 = '2027-03-08 01:00:00'
FIRST_A = '{"item_id":1,"product":51,"qty":1}'
FIRST_B = '{"item_id":2,"product":61,"qty":1}'
PAIR = '[' + FIRST_A + ',' + FIRST_B + ']'
BAD_A = (
    '{"item_id":1,"qty":1,"product":51,"unit_cost":NaN}',
    '{"item_id":1,"qty":1,"product":50,"product":51}',
    '{"item_id":1,"qty":NaN,"qty":1,"product":51}',
)


def march_case(db, site, number, returned):
    """原票与补票分月，用真实订单行、变体和固定原币登记。"""
    import json

    oid, way = str(number), str(number + 190000).zfill(24)
    order(db, site, oid, reship=way if returned else None)
    lines = [dict(id=1, name='三月甲', sku='A' + oid, product_id=50, variation_id=51, quantity=4),
             dict(id=2, name='三月乙', sku='B' + oid, product_id=60, variation_id=61, quantity=6)]
    db.execute("UPDATE orders SET total=91.45,date_created='2027-02-20',line_items=?,product_loss_amount=? WHERE id=?",
               (json.dumps(lines), '13.37' if returned else None, oid))
    log(db, site, oid, oid.zfill(24), '2027-02-22', status='delivered')
    db.execute('UPDATE shipping_logs SET items_json=? WHERE order_id=?',
               ('[{"item_id":1,"product":51,"qty":4},{"item_id":2,"product":61,"qty":6}]', oid))
    return way


def march_receipt(db, site, number, way, when, raw, returned=False):
    db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,
                  is_reship,status,items_json) VALUES(?,?,?,?,?,?,?,?)""",
               (str(number), number, f'https://r{site}.invalid', way, when, True,
                'returned' if returned else 'delivered', raw))


def conflicting_receipts(db, reverse=False):
    """不经字典序列化，保留常量、重名字段及其位置。"""
    for i in range(6):
        number, returned = 64000 + i, bool(i % 2)
        way = march_case(db, 501, number, returned)
        bad = '[' + BAD_A[i // 2] + ',' + FIRST_B + ']'
        receipts = [(MAR3, PAIR), (MAR3_LOCAL, bad)]
        for when, raw in reversed(receipts) if reverse else receipts:
            march_receipt(db, 501, number, way, when, raw, returned)
    db.commit()


def contested_skus(db):
    for number in range(61001, 61005):
        returned = number >= 61003
        way = march_case(db, 503, number, returned)
        receipts = [(MAR3, PAIR), (MAR8, PAIR.replace('"qty":1', '"qty":2', 1)), (MAR3_LOCAL, PAIR)]
        for when, raw in receipts if number % 2 else reversed(receipts):
            march_receipt(db, 503, number, way, when, raw, returned)
    db.commit()


def separate_b_tickets(db):
    for number in range(61001, 61005):
        march_receipt(db, 503, number, str(number + 200000).zfill(24), '2027-03-16', '[' + FIRST_B + ']')
    db.commit()


def other_ways(db, reship):
    for number, qty in ((30200, 3 if reship else 2), (30201, 1)):
        way = str(number + (120000 if reship else 110000)).zfill(24)
        location_log(db, str(number), way, f'[{{"item_id":1,"product":51,"qty":{qty}}}]', reship)


@pytest.fixture(params=['sqlite', 'postgres'])
def round3_lab(request):
    """每例新建独立账本，便于反转原始回执顺序并核对补证前后的变化。"""
    yield from round2_lab.__wrapped__(request)


def dispute_ledger(client, site, month=MARCH):
    """回读原始票面、商品、逐单金额、待核说明和 SKU 汇总，不以页面行数代替金额核对。"""
    import json
    from phase1c.test_time_and_currency import same_money

    data, records, details, totals, skus = ledger(client, month, site=site)
    summary = data['summary']
    assert (summary['orders'], summary['parcels'], summary['incomplete']) == (
        totals['订单'], totals['票数'], totals['待补'])
    for row, csv, xls in zip(data['orders'], records, details, strict=True):
        assert row['order_id'] == csv['系统订单'] == xls['系统订单']
        for key, name in [('items', '商品与采购依据'), ('parcels', '逐票费用、重量与依据'),
                          ('pending_parcels', '待核逐票费用、重量与依据'), ('rates', '汇率与来源')]:
            assert json.loads(csv[name]) == json.loads(xls[name]) == row[key]
        assert csv['货损依据'] == (xls['货损依据'] or '') == row['loss_source']
        for field, name in [('known_fulfillment_eur', '已知履约 EUR'), ('known_fulfillment_cny', '已知履约 CNY'),
                            ('loss_cny', '货损 CNY'), ('profit_cny', '净毛利 CNY')]:
            assert (row[field] or '') == csv[name] and same_money(row[field], xls[name])
        assert csv['未定日票说明'] == (xls['未定日票说明'] or '')
        for p in row['parcels'] + row['pending_parcels']:
            if not p['time_confirmed']:
                note, = [s for s in csv['未定日票说明'].split(' / ') if p['tracking'] in s]
                assert f"原始商品 {p['quantity'] or '—'} 支" in note and '不计出库票数和支数' in note
    for sku, xls in zip(data['skus'], skus, strict=True):
        assert (sku['sku'], sku['quantity'], sku['incomplete']) == (xls['SKU'], xls['出库支数'], xls['待补'])
        for field, name in [('fulfillment_eur', '履约 EUR'), ('fulfillment_cny', '履约 CNY'),
                            ('loss_cny', '货损 CNY'), ('profit_cny', '已核实毛利 CNY')]:
            assert same_money(sku[field], xls[name]) and same_money(summary[field], totals[name])
    return data


@pytest.mark.parametrize('reverse', [False, True])
def test_round3_bad_receipts(round3_lab, reverse):
    db, client = round3_lab
    conflicting_receipts(db, reverse)

    def check_bad(dated):
        data = dispute_ledger(client, 501)
        s = data['summary']
        assert (s['verified'], s['incomplete'], s['parcels'], s['loss_cny']) == (0, 6, 6 if dated else 0, '70.20')
        assert s['profit_cny'] is s['fulfillment_eur'] is s['fulfillment_cny'] is None
        assert len(data['skus']) == 12
        for row in data['orders']:
            number = int(row['order_id'])
            ticket, = row['parcels'] + row['pending_parcels']
            assert ticket['tracking'] == str(number + 190000).zfill(24) and ticket['time_confirmed'] == dated
            assert row['incomplete'] and row['quantity'] is ticket['quantity'] is row['profit_cny'] is None
            if number % 2:
                assert row['loss_cny'] == '23.40' and '13.37 PLN' in row['loss_source']
            for line in row['items']:
                assert line['dispatched_units'] is line['fulfillment_eur'] is line['fulfillment_cny'] is None
                assert line['profit_cny'] is None and line['loss_cny'] == (None if number % 2 else '0.00')
        for sku in data['skus']:
            assert sku['incomplete'] == 1 and sku['quantity'] is sku['profit_cny'] is None
            assert sku['fulfillment_eur'] is sku['fulfillment_cny'] is None
            assert sku['loss_cny'] == (None if int(sku['sku'][1:]) % 2 else '0.00')

    check_bad(True)
    for n in range(64000, 64006):
        march_receipt(db, 501, n, str(n + 190000).zfill(24), MAR8, PAIR.replace('"qty":1', '"qty":2'), bool(n % 2))
    db.commit()
    check_bad(False)
    db.execute('DELETE FROM shipping_logs WHERE source=? AND shipped_at=?', ('https://r501.invalid', MAR8))
    for bad in (PAIR[:-1], PAIR.replace('"qty":1', '"qty":1,"extra":[Infinity,-Infinity]', 1)):
        db.execute('UPDATE shipping_logs SET items_json=? WHERE source=? AND shipped_at=?',
                   (bad, 'https://r501.invalid', MAR3_LOCAL))
        db.commit()
        check_bad(True)
    db.execute('UPDATE shipping_logs SET items_json=? WHERE source=? AND shipped_at=?',
               (PAIR, 'https://r501.invalid', MAR3_LOCAL))
    db.commit()
    fixed = dispute_ledger(client, 501)
    s = fixed['summary']
    assert (s['verified'], s['incomplete'], s['parcels'], s['profit_cny']) == (6, 0, 6, '-677.04')
    assert (s['fulfillment_eur'], s['fulfillment_cny'], s['loss_cny']) == ('78.30', '606.84', '70.20')
    for row in fixed['orders']:
        assert row['quantity'] == 2 and row['profit_cny'] == ('-144.30' if row['returned'] else '-81.38')
        assert [line['dispatched_units'] for line in row['items']] == [1, 1]


def test_round3_located_raw_conflict(round3_lab):
    db, client = round3_lab
    oid, way = located_original(db, 30202)
    location_log(db, oid, way, '[' + FIRST_A + ']')
    location_log(db, oid, way, '[' + FIRST_A + ']')
    for raw in (*BAD_A, FIRST_A):
        db.execute('UPDATE shipping_logs SET items_json=? WHERE id=(SELECT MAX(id) FROM shipping_logs '
                   'WHERE tracking_number=?)', ('[' + raw + ']', way))
        db.commit()
        row, = dispute_ledger(client, 502, FEB)['orders']
        ticket, = row['parcels']
        assert ticket['quantity'] == (1 if raw == FIRST_A else None) and ticket['weight_kg'] == '3.001'
        assert not ticket['time_confirmed'] and ticket['tracking'] == way and not row['rates']
        assert row['confirmed_parcel_count'] == 0 and row['quantity'] is row['purchase_cny'] is row['loss_cny'] is None
        assert '12.00 PLN' in row['loss_source'] and row['incomplete'] and row['profit_cny'] is None


@pytest.mark.parametrize('reship_first', [True, False])
def test_round3_keep_order_way(round3_lab, reship_first):
    db, client = round3_lab
    for n, qty in [(30200, 4), (30201, 1)]:
        located_original(db, n, count=qty, created=True)

    def check(others, original=None):
        data = dispute_ledger(client, 502, FEB)
        assert data['summary']['parcels'] == 0 and data['summary']['incomplete'] == 2
        for row in data['orders']:
            n = int(row['order_id'])
            tickets = row['parcels'] + row['pending_parcels']
            expected = {str(n).zfill(24): (False, original)}
            for reship in others:
                tag = n + (120000 if reship else 110000)
                expected[str(tag).zfill(24)] = (reship, (3 if reship else 2) if n == 30200 else 1)
            assert len(tickets) == len(expected) and not row['reship_only']
            assert {p['tracking']: (p['is_reship'], p['quantity']) for p in tickets} == expected
            assert all(not p['time_confirmed'] and p.get('fulfillment_eur') is None for p in tickets)
            assert not row['rates'] and row['quantity'] is row['purchase_cny'] is row['profit_cny'] is None
            assert row['known_fulfillment_eur'] is row['loss_cny'] is None and row['incomplete']
            if original is None:
                assert row['loss_source'] == '登记金额 12.00 PLN（出库月待核实）'
                p, = row['parcels']
                assert p['tracking'] == str(n).zfill(24) and p['time_source'] == 'orders.date_created（替代）'
                assert p['weight_kg'] == '3.001' and p['is_problem_return']
            else:
                assert '12.00 PLN' in row['loss_source'] and not row['parcels']

    check([])
    other_ways(db, reship_first)
    check([reship_first])
    other_ways(db, not reship_first)
    check([True, False])
    db.execute('DELETE FROM shipping_logs WHERE source=? AND is_reship=?', ('https://r502.invalid', reship_first))
    db.commit()
    check([not reship_first])
    db.execute('DELETE FROM shipping_logs WHERE source=?', ('https://r502.invalid',))
    db.commit()
    check([])
    for n in (30200, 30201):
        location_log(db, str(n), str(n).zfill(24), '[' + FIRST_A + ']')
    check([], original=1)
    other_ways(db, True)
    check([True], original=1)
    # 只有补票且订单号栏也引用该补票时，不能据创建日再推一张原票。
    db.execute('DELETE FROM shipping_logs WHERE source=?', ('https://r502.invalid',))
    for n in (30200, 30201):
        db.execute('UPDATE orders SET tracking_number=? WHERE id=?',
                   (str(n + 120000).zfill(24) if n == 30200 else None, str(n)))
    other_ways(db, True)
    data = dispute_ledger(client, 502, FEB)
    assert len(data['orders']) == 2
    for row in data['orders']:
        p, = row['pending_parcels']
        assert row['reship_only'] and not row['parcels'] and p['is_reship']
        assert p['tracking'] == str(int(row['order_id']) + 120000).zfill(24)


def test_round3_keep_disputed_sku(round3_lab):
    import json

    db, client = round3_lab
    contested_skus(db)
    before = dispute_ledger(client, 503)
    assert len(before['skus']) == 8 and before['summary']['parcels'] == 0
    assert all(s['quantity'] is s['fulfillment_eur'] is s['profit_cny'] is None for s in before['skus'])
    separate_b_tickets(db)
    data = dispute_ledger(client, 503)
    s = data['summary']
    assert (s['parcels'], s['incomplete'], s['fulfillment_eur'], s['fulfillment_cny'], s['loss_cny']) == (
        4, 4, '42.00', '325.52', '46.80')
    skus = {sku['sku']: sku for sku in data['skus']}
    assert set(skus) == {sku['sku'] for sku in before['skus']}
    for row in data['orders']:
        a, b = row['items']
        assert row['incomplete'] and row['profit_cny'] is None
        assert (row['quantity'], row['confirmed_parcel_count'], row['known_fulfillment_eur'],
                row['known_fulfillment_cny']) == (1, 1, '10.50', '81.38')
        assert row['pending_parcels'][0]['candidate_dates'] == [MAR3[:10], MAR8[:10]]
        assert a['dispatched_units'] is skus[a['sku']]['quantity'] is None
        assert b['dispatched_units'] == skus[b['sku']]['quantity'] == 1
        assert skus[a['sku']]['incomplete'] == skus[b['sku']]['incomplete'] == 1
        for item in (a, skus[a['sku']]):
            assert item['fulfillment_eur'] is item['fulfillment_cny'] is item['profit_cny'] is None
        for item in (b, skus[b['sku']]):
            assert (item['fulfillment_eur'], item['fulfillment_cny'], item['profit_cny']) == ('10.50', '81.38', None)
        if row['returned']:
            assert row['loss_cny'] == '23.40' and '13.37 PLN' in row['loss_source']
            assert all(i['loss_cny'] is None for i in (a, b, skus[a['sku']], skus[b['sku']]))
    lines = json.loads(db.execute("SELECT line_items FROM orders WHERE id='61001'").fetchone()[0])
    lines.append(dict(id=3, name='三月甲', sku='未涉及', product_id=70, variation_id=71, quantity=4))
    db.execute("UPDATE orders SET line_items=? WHERE id='61001'", (json.dumps(lines),))
    db.commit()
    assert {s['sku'] for s in query(client, MARCH, site=503)['skus']} == set(skus)
    db.execute("UPDATE orders SET line_items=? WHERE id='61001'", (json.dumps(lines[:2]),))
    db.execute('UPDATE shipping_logs SET items_json=? WHERE source=? AND shipped_at=?',
               (PAIR.replace('"qty":1', '"qty":2'), 'https://r503.invalid', MAR8))
    db.commit()
    fixed = dispute_ledger(client, 503)
    assert len(fixed['skus']) == 8 and fixed['summary']['parcels'] == 4
    for row in fixed['orders']:
        a, b = row['items']
        assert a['dispatched_units'] is None and b['dispatched_units'] == 1 and row['incomplete']
        if row['returned']:
            assert a['loss_cny'] == b['loss_cny'] == '11.70'
            assert a['fulfillment_cny'] is None and b['fulfillment_cny'] == '81.38'
        else:
            assert (a['fulfillment_eur'], b['fulfillment_eur']) == ('5.25', '15.75')
            assert (a['fulfillment_cny'], b['fulfillment_cny']) == ('40.69', '122.06')
            assert row['known_fulfillment_cny'] == '162.75'


FOURTH_C = '{"item_id":4,"product":71,"qty":1}'


def fourth_setup(db, client):
    """补票与原票使用同一合成站点，按月分别登记费率和汇率。"""
    db.execute("INSERT INTO exchange_rates(id,year_month,currency,rate_to_cny) VALUES"
               "(41,'2027-02','PLN',1.75),(42,'2027-02','EUR',7.75)")
    for key in (78, 84):
        url = f'https://r{key}.invalid'
        db.execute("INSERT INTO sites(id,url,country,manager,consumer_key,consumer_secret) VALUES(?,?,'PL','甲','','')",
                   (key, url))
        for name in ('三月甲', '三月乙', '三月丙'):
            db.execute('INSERT INTO product_mappings(raw_name,source,brand_id) VALUES(?,?,?)', (name, url, key))
        db.execute("INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)"
                   " VALUES(?,?,'CNY',10,11,'2026-12-01')", (key, key))
    db.commit()
    march_rule(client, '2027-02-01')
    round2_setup(db, client)


def fourth_originals(db):
    """订单号栏的独立原号没有实发时间，另号补票可单独定日。"""
    import json

    for n, qty, extra in ((30200, 4, 3), (30201, 1, 1)):
        oid = str(n)
        order(db, 84, oid, status='shipped')
        lines = [dict(id=1, sku='原' + oid, name='三月甲', product_id=50, variation_id=51, quantity=qty)]
        db.execute("""UPDATE orders SET total=91.45,date_created='2027-02-18',tracking_number=?,weight_kg=3.001,
                      line_items=?,is_undelivered=1,is_problem_return=1,product_loss_amount=12 WHERE id=?""",
                   (oid.zfill(24), json.dumps(lines), oid))
        way = str(n + 120000).zfill(24)
        log(db, 84, oid, way, None, True)
        db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?',
                   (json.dumps([dict(item_id=1, product=51, qty=extra)]), way))
    db.commit()


def fourth_extra_date(db, when):
    db.execute("UPDATE shipping_logs SET shipped_at=? WHERE source='https://r84.invalid' AND is_reship", (when,))
    db.commit()


def fourth_pair(db, first=62001):
    """正反序各一单，等价时刻重复回执不改变当天的商品身份。"""
    for n in (first, first + 1):
        returned = n == first + 1
        way = march_case(db, 78, n, returned)
        receipts = [(MAR3, PAIR), (MAR3_LOCAL, PAIR), (MAR8, PAIR.replace('"qty":1', '"qty":2', 1))]
        for when, raw in reversed(receipts) if returned else receipts:
            march_receipt(db, 78, n, way, when, raw, returned)
    db.commit()


def fourth_side(db, first, part=FIRST_B):
    for n in (first, first + 1):
        march_receipt(db, 78, n, str(n + 200000).zfill(24), '2027-03-16', '[' + part + ']')
    db.commit()


def fourth_add_c(db, first, complete):
    """丙仅在原单，或同时有上月原票的同号明细。"""
    import json

    for n in (first, first + 1):
        oid = str(n)
        lines = json.loads(db.execute('SELECT line_items FROM orders WHERE id=?', (oid,)).fetchone()[0])
        lines.append(dict(id=4, name='三月丙', sku='C' + oid, product_id=70, variation_id=71, quantity=2))
        db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(lines), oid))
        if complete:
            raw = [dict(item_id=i['id'], product=i['variation_id'], qty=i['quantity']) for i in lines]
            db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?', (json.dumps(raw), oid.zfill(24)))
    db.commit()


def fourth_conflict(db, action):
    """逐次只改坏回执或其余三份有效回执的日期，旁票和其他商品不动。"""
    bad = '[' + BAD_A[0] + ',' + FIRST_B + ']'
    for n in (62001, 62002):
        way = str(n + 190000).zfill(24)
        if action == '混入':
            march_receipt(db, 78, n, way, MAR3, bad, n == 62002)
        elif action == '撤坏':
            db.execute('DELETE FROM shipping_logs WHERE tracking_number=? AND items_json=?', (way, bad))
        elif action == '清空':
            db.execute('UPDATE shipping_logs SET shipped_at=NULL WHERE tracking_number=?', (way,))
        else:
            assert action == '恢复'
            ids = db.execute('SELECT id FROM shipping_logs WHERE tracking_number=? ORDER BY id', (way,)).fetchall()
            for row, when in zip(ids, [MAR3, MAR3_LOCAL, MAR8][::1 if n == 62001 else -1], strict=True):
                db.execute('UPDATE shipping_logs SET shipped_at=? WHERE id=?', (when, row[0]))
    db.commit()


def fourth_ratio(db, equal):
    raw = PAIR.replace('"qty":1', '"qty":2', 2 if equal else 1)
    db.execute("UPDATE shipping_logs SET items_json=? WHERE source='https://r78.invalid' AND shipped_at=?", (raw, MAR8))
    db.commit()


@pytest.fixture(params=['sqlite', 'postgres'])
def fourth_lab(request):
    from contextlib import contextmanager

    with contextmanager(audit.__wrapped__)(request) as (db, client, _, _):
        fourth_setup(db, client)
        yield db, client


@pytest.mark.parametrize('registered', [True, False])
def test_round4_side_date_does_not_decide_original(fourth_lab, registered):
    db, client = fourth_lab
    fourth_originals(db)
    if not registered:
        db.execute('UPDATE orders SET is_undelivered=0,is_problem_return=0,product_loss_amount=NULL WHERE id IN (?,?)',
                   ('30200', '30201'))
    for when in (None, '2027-02-20', None):
        fourth_extra_date(db, when)
        data = dispute_ledger(client, 84, FEB)
        s = data['summary']
        assert (s['orders'], s['incomplete'], s['verified'], s['profit_cny']) == (2, 2, 0, None)
        assert s['parcels'] == (2 if when else 0) and s['returned'] == (2 if registered else 0)
        assert (s['fulfillment_eur'], s['fulfillment_cny']) == (('21.00', '162.76') if when else (None, None))
        for row in data['orders']:
            oid = row['order_id']
            qty = 3 if oid == '30200' else 1
            original, extra = row['parcels'] + row['pending_parcels']
            assert not row['reship_only'] and not row['shipped_at'] and row['incomplete']
            assert row['purchase_cny'] is row['revenue_cny'] is row['profit_cny'] is None
            assert original['tracking'] == oid.zfill(24) and original['time_source'] == 'orders.date_created（替代）'
            assert not original['time_confirmed'] and not original['is_reship'] and original['weight_kg'] == '3.001'
            assert original['quantity'] is original['fulfillment_eur'] is original['effective_date'] is None
            assert row['loss_source'] == ('登记金额 12.00 PLN（出库月待核实）' if registered else '')
            assert row['loss_cny'] == (None if registered else '0.00')
            assert extra['tracking'] == str(int(oid) + 120000).zfill(24) and extra['is_reship']
            assert extra['quantity'] == qty and extra['time_confirmed'] == bool(when)
            assert row['confirmed_parcel_count'] == int(bool(when)) and row['quantity'] == (qty if when else None)
            if when:
                assert (extra['fulfillment_eur'], row['known_fulfillment_cny']) == ('10.50', '81.38')
                assert row['items'][0]['dispatched_units'] == qty and row['items'][0]['purchase_cny'] is None
            else:
                assert not row['rates'] and row['known_fulfillment_eur'] is row['items'][0]['dispatched_units'] is None


def test_round4_original_controls(fourth_lab):
    """同号明细不重复建票。真正定日后沿用原单计支规则，单独补票不补造原票。"""
    import json

    db, client = fourth_lab
    fourth_originals(db)
    fourth_extra_date(db, '2027-02-20')
    for oid in ('30200', '30201'):
        other = str(int(oid) + 120000).zfill(24)
        meta = [dict(key='_wc_shipment_tracking_items', value=[dict(tracking_number=other)])]
        db.execute('UPDATE orders SET meta_data=? WHERE id=?', (json.dumps(meta), oid))
    db.commit()
    for row in dispute_ledger(client, 84, FEB)['orders']:
        assert row['return_pending'] and row['incomplete'] and len(row['parcels']) == 2
        assert row['loss_cny'] is row['profit_cny'] is row['known_fulfillment_cny'] is None
        assert all(p['return_pending'] for p in row['parcels'])
    db.execute("UPDATE orders SET meta_data='[]' WHERE source='https://r84.invalid'")
    for oid in ('30200', '30201'):
        for _ in range(2):
            log(db, 84, oid, oid.zfill(24), None)
        db.execute('UPDATE shipping_logs SET items_json=? WHERE order_id=? AND NOT is_reship', ('[' + FIRST_A + ']', oid))
    db.commit()
    for row in dispute_ledger(client, 84, FEB)['orders']:
        p, = row['pending_parcels']
        assert not row['reship_only'] and not p['is_reship'] and p['tracking'] == row['order_id'].zfill(24)
        assert p['quantity'] == 1 and not p['time_confirmed'] and row['confirmed_parcel_count'] == 1
        assert row['quantity'] == (3 if row['order_id'] == '30200' else 1)
        assert row['purchase_cny'] is row['profit_cny'] is row['loss_cny'] is None and row['returned']
        assert row['loss_source'] == '登记金额 12.00 PLN（出库月待核实）'
    fourth_extra_date(db, '2027-02-28 16:00:00')
    pending = dispute_ledger(client, 84, FEB)
    assert pending['summary']['orders'] == pending['summary']['returned'] == 2 and not pending['summary']['parcels']
    for row in pending['orders']:
        p, = row['pending_parcels']
        assert p['quantity'] == 1 and p['tracking'] == row['order_id'].zfill(24) and not p['time_confirmed']
        assert row['quantity'] is row['loss_cny'] is row['profit_cny'] is None and not row['rates']
    fourth_extra_date(db, '2027-02-20')
    db.execute('UPDATE orders SET is_undelivered=0,is_problem_return=0,product_loss_amount=NULL WHERE id IN (?,?)',
               ('30200', '30201'))
    db.execute("UPDATE shipping_logs SET shipped_at='2027-02-18' WHERE NOT is_reship")
    db.commit()
    for row in dispute_ledger(client, 84, FEB)['orders']:
        original, side = row['parcels']
        assert original['time_confirmed'] and side['time_confirmed'] and not row['pending_parcels']
        assert original['quantity'] == (4 if row['order_id'] == '30200' else 1)
        assert row['quantity'] == original['quantity'] + side['quantity'] and row['confirmed_parcel_count'] == 2
        assert row['purchase_cny'] == ('40.00' if row['order_id'] == '30200' else '10.00')
    fourth_extra_date(db, '2027-02-28 16:00:00')
    for month, only in ((FEB, False), (MARCH, True)):
        for row in dispute_ledger(client, 84, month)['orders']:
            ticket, = row['parcels']
            assert row['reship_only'] == ticket['is_reship'] == only and ticket['time_confirmed']
            assert row['quantity'] == ticket['quantity'] and row['confirmed_parcel_count'] == 1
    db.execute('DELETE FROM shipping_logs WHERE NOT is_reship')
    db.execute("UPDATE orders SET tracking_number=NULL WHERE id='30200'")
    db.execute("UPDATE orders SET tracking_number=? WHERE id='30201'", ('150201'.zfill(24),))
    fourth_extra_date(db, '2027-02-20')
    data = dispute_ledger(client, 84, FEB)
    assert data['summary']['verified'] == 2 and data['summary']['profit_cny'] == '-162.76'
    for row in data['orders']:
        p, = row['parcels']
        assert row['reship_only'] and p['is_reship'] and not row['pending_parcels']
        assert row['confirmed_parcel_count'] == 1 and row['profit_cny'] == '-81.38'


def test_round4_keep_identity_without_quantity(fourth_lab):
    """无效回执和清空候选日均不抹掉有效回执中的甲乙，只有独立乙票参与计支。"""
    db, client = fourth_lab
    fourth_pair(db)
    fourth_side(db, 62001)
    for action in ('基线', '混入', '撤坏', '清空', '恢复'):
        if action != '基线':
            fourth_conflict(db, action)
        data = dispute_ledger(client, 78)
        summary = data['summary']
        dated = action != '清空'
        assert (summary['incomplete'], summary['verified'], summary['parcels'], summary['profit_cny']) == (2, 0, 2, None)
        assert (summary['fulfillment_eur'], summary['fulfillment_cny']) == ('21.00', '162.76')
        assert summary['loss_cny'] == ('23.40' if dated else '0.00')
        skus = {s['sku']: s for s in data['skus']}
        assert set(skus) == {'A62001', 'A62002', 'B62001', 'B62002'}
        for row in data['orders']:
            a, b = row['items']
            p, = row['pending_parcels']
            assert p['candidate_dates'] == ([MAR3[:10], MAR8[:10]] if dated else [])
            assert not p['time_confirmed'] and p['quantity'] is p.get('fulfillment_eur') is None
            assert row['confirmed_parcel_count'] == row['quantity'] == 1 and row['incomplete']
            assert a['dispatched_units'] is skus[a['sku']]['quantity'] is None
            assert b['dispatched_units'] == skus[b['sku']]['quantity'] == 1
            assert skus[a['sku']]['incomplete'] == skus[b['sku']]['incomplete'] == 1
            for item in (a, skus[a['sku']]):
                assert item['fulfillment_eur'] is item['fulfillment_cny'] is item['profit_cny'] is None
            for item in (b, skus[b['sku']], row['parcels'][0]):
                assert item['fulfillment_eur'] == '10.50'
            assert b['fulfillment_cny'] == skus[b['sku']]['fulfillment_cny'] == row['known_fulfillment_cny'] == '81.38'
            assert b['profit_cny'] is skus[b['sku']]['profit_cny'] is row['profit_cny'] is None
            if row['order_id'] == '62002':
                assert row['loss_cny'] == ('23.40' if dated else '0.00') and '13.37 PLN' in row['loss_source']
                assert ('未计入本月' in row['loss_source']) == (not dated)
                assert all(i['loss_cny'] == (None if dated else '0.00') for i in (a, b, skus[a['sku']], skus[b['sku']]))
        if action == '基线':
            baseline = data
        elif action in ('撤坏', '恢复'):
            assert data == baseline


@pytest.mark.parametrize('first,complete', [(62001, False), (65101, True)])
def test_round4_only_active_month_skus(fourth_lab, first, complete):
    db, client = fourth_lab
    fourth_pair(db, first)
    if not complete:
        fourth_side(db, first)
        fourth_conflict(db, '混入')
        fourth_conflict(db, '撤坏')
        db.execute("DELETE FROM shipping_logs WHERE shipped_at='2027-03-16'")
    fourth_add_c(db, first, complete)
    names = {letter + str(n) for n in (first, first + 1) for letter in 'AB'}
    third = {'C' + str(first), 'C' + str(first + 1)}
    if complete:
        feb = dispute_ledger(client, 78, FEB)
        assert {s['sku'] for s in feb['skus']} == names | third
        assert all(row['quantity'] == 12 and row['confirmed_parcel_count'] == 1 for row in feb['orders'])
        assert [s['quantity'] for s in feb['skus'] if s['sku'] in third] == [2, 2]
    for equal in (False, True):
        fourth_ratio(db, equal)
        for side in ('', 'B', 'C'):
            if side:
                fourth_side(db, first, FIRST_B if side == 'B' else FOURTH_C)
            data = dispute_ledger(client, 78)
            s = data['summary']
            skus = {sku['sku']: sku for sku in data['skus']}
            assert set(skus) == (names | third if side == 'C' else names)
            assert (s['incomplete'], s['verified'], s['parcels'], s['loss_cny'], s['profit_cny']) == (
                2, 0, 2 if side else 0, '23.40', None)
            assert all(x['incomplete'] == 1 and x['profit_cny'] is None for x in skus.values())
            for row in data['orders']:
                a, b, c = row['items']
                assert c['sku'] in third and c['quantity'] == 2 and row['reship_only']
                assert row['quantity'] == (1 if side else None) and row['confirmed_parcel_count'] == int(bool(side))
                assert row['incomplete'] and row['profit_cny'] is None
                assert a['dispatched_units'] is skus[a['sku']]['quantity'] is None
                assert b['dispatched_units'] == skus[b['sku']]['quantity'] == (1 if side == 'B' else None)
                if side == 'C':
                    assert c['dispatched_units'] == skus[c['sku']]['quantity'] == 1
                    assert c['fulfillment_eur'] == skus[c['sku']]['fulfillment_eur'] == '10.50'
                else:
                    assert c['fulfillment_eur'] is c['fulfillment_cny'] is None
                if row['returned']:
                    assert row['loss_cny'] == '23.40' and '13.37 PLN' in row['loss_source']
                    assert all(i['loss_cny'] == ('11.70' if equal else None)
                               for i in (a, b, skus[a['sku']], skus[b['sku']]))
                if not equal or row['returned']:
                    assert a['fulfillment_cny'] is skus[a['sku']]['fulfillment_cny'] is None
                    assert b['fulfillment_cny'] == skus[b['sku']]['fulfillment_cny'] == ('81.38' if side == 'B' else None)
                    assert row['known_fulfillment_cny'] == ('81.38' if side else None)
                else:
                    assert a['fulfillment_eur'] == skus[a['sku']]['fulfillment_eur'] == '5.25'
                    assert a['fulfillment_cny'] == skus[a['sku']]['fulfillment_cny'] == '40.69'
                    assert b['fulfillment_eur'] == skus[b['sku']]['fulfillment_eur'] == ('15.75' if side == 'B' else '5.25')
                    assert b['fulfillment_cny'] == skus[b['sku']]['fulfillment_cny'] == ('122.06' if side == 'B' else '40.69')
                    assert row['known_fulfillment_cny'] == ('162.75' if side else '81.38')
                    assert sum(D(i['fulfillment_cny']) for i in (a, b, c) if i['fulfillment_cny']) == D(row['known_fulfillment_cny'])
            db.execute("DELETE FROM shipping_logs WHERE shipped_at='2027-03-16'")
            db.commit()


def test_round4_grouped_and_unknown_lines(fourth_lab):
    """相同变体按 SKU 归并，只保留参与当月补票的行。无任何可信身份时不能推定无关。"""
    import json

    db, client = fourth_lab
    fourth_pair(db)
    fourth_add_c(db, 62001, True)
    for n in (62001, 62002):
        oid = str(n)
        lines = json.loads(db.execute('SELECT line_items FROM orders WHERE id=?', (oid,)).fetchone()[0])
        lines[0]['quantity'] = 2
        lines.append(dict(lines[0], id=3))
        db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(lines), oid))
    split = PAIR.replace('"qty":1', '"qty":2').replace('"item_id":1', '"item_id":3')
    db.execute('UPDATE shipping_logs SET items_json=? WHERE shipped_at=?', (split, MAR8))
    db.commit()
    grouped = dispute_ledger(client, 78)
    assert {s['sku'] for s in grouped['skus']} == {'A62001', 'A62002', 'B62001', 'B62002'}
    for row in grouped['orders']:
        field = 'loss_cny' if row['returned'] else 'fulfillment_cny'
        assert len(row['items']) == 4 and all(i[field] is None for i in row['items'])
        assert row['quantity'] is row['profit_cny'] is None
    for sku in grouped['skus']:
        assert sku['quantity'] is None and sku['incomplete'] == 1
        if sku['sku'].endswith('62001'):
            assert (sku['fulfillment_eur'], sku['fulfillment_cny']) == ('5.25', '40.69')
        else:
            assert sku['loss_cny'] == '11.70'
    fourth_conflict(db, '混入')
    invalid = dispute_ledger(client, 78)
    assert [s['sku'] for s in invalid['skus']] == [s['sku'] for s in grouped['skus']]
    assert all(s['fulfillment_cny'] is s['quantity'] is None for s in invalid['skus'])
    db.execute('UPDATE shipping_logs SET items_json=NULL,shipped_at=NULL WHERE is_reship')
    fourth_side(db, 62001)
    unknown = dispute_ledger(client, 78)
    for row in unknown['orders']:
        assert row['incomplete'] and row['quantity'] == 1 and row['profit_cny'] is None
        assert row['pending_parcels'][0]['quantity'] is None
        assert all(i['dispatched_units'] is None for i in row['items'] if not i['sku'].startswith('B'))


# 第五轮只切换被核对的那一处证据。以下两个 UTC 时刻在北京时间分属两月。
FEB_END = '2027-02-28 15:59:59'
MAR_START = '2027-02-28 16:00:00'


def fifth_origin(db, registered, oms=False):
    fourth_originals(db)
    if not registered:
        db.execute("""UPDATE orders SET is_problem_return=0,is_undelivered=0,product_loss_amount=NULL
                      WHERE source='https://r84.invalid'""")
    if oms:
        for oid in ('30200', '30201'):
            db.execute("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
                          VALUES(?,?,11,'packed',?)""", (oid, oid, oid))
            db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,weight_kg)
                          VALUES(?,?,?,'label_ready',3.001)""", (oid, oid, oid.zfill(24)))
            advance(db, oid, '2026-12-29 01:00:00', 'exception')
            advance(db, oid, START, 'in_transit')
            advance(db, oid, '2027-02-18 01:00:00', 'returned' if registered else 'delivered')
            assert tuple(db.execute('SELECT status,shipped_at FROM oms_fulfillments WHERE id=?', (oid,)).fetchone()) == (
                'packed', None)
    db.commit()


def fifth_pair(db):
    """三种商品各自核对采购成本。二月原票含丙，三月的两种顺序均只发甲乙。"""
    for brand, name in ((7802, '三月乙'), (7803, '三月丙')):
        db.execute("UPDATE product_mappings SET brand_id=? WHERE source='https://r78.invalid' AND raw_name=?",
                   (brand, name))
        db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                      VALUES(?,?,'CNY',10,11,'2026-12-01')""", (brand, brand))
    fourth_pair(db, 65101)
    fourth_add_c(db, 65101, True)
    fourth_ratio(db, True)


def fifth_cost(db, brand, price=17):
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(7804,?,'CNY',?,11,'2027-03-06')""", (brand, price))
    db.commit()


def fifth_side(db, qty):
    for n in (65101, 65102):
        part = FIRST_B.replace('"qty":1', f'"qty":{qty}')
        march_receipt(db, 78, n, str(n + 200000).zfill(24), '2027-03-16', '[' + part + ']')
    db.commit()


def fifth_split(db):
    """同一确定变体分列两行，候选日之间仅 SKU 比例可证。"""
    import json

    for oid in ('65101', '65102'):
        lines = json.loads(db.execute('SELECT line_items FROM orders WHERE id=?', (oid,)).fetchone()[0])
        lines[0]['quantity'] = 2
        lines.append(dict(lines[0], id=3))
        db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(lines), oid))
        original = [dict(item_id=i['id'], product=i['variation_id'], qty=i['quantity']) for i in lines]
        db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?', (json.dumps(original), oid.zfill(24)))
    raw = PAIR.replace('"qty":1', '"qty":2').replace('"item_id":1', '"item_id":3')
    db.execute("UPDATE shipping_logs SET items_json=? WHERE source='https://r78.invalid' AND shipped_at=?", (raw, MAR8))
    db.commit()


@pytest.mark.parametrize('registered', [False, True])
@pytest.mark.parametrize('oms', [False, True])
def test_round5_located_original_across_months(fourth_lab, registered, oms):
    """只改补票一秒，不把另月的定位时间当作原单定日，也不向空月添加订单。"""
    db, client = fourth_lab
    fifth_origin(db, registered, oms)

    def check(month, count, raw=None):
        data = dispute_ledger(client, 84, month)
        s = data['summary']
        assert (s['orders'], s['incomplete'], s['verified'], s['profit_cny']) == (2, 2, 0, None)
        assert (s['parcels'], s['returned']) == (2 * count, 2 if registered else 0)
        assert (s['fulfillment_eur'], s['fulfillment_cny']) == (('21.00', '162.76') if count else (None, None))
        assert len(data['skus']) == 2
        for row in data['orders']:
            oid = row['order_id']
            qty = 3 if oid == '30200' else 1
            tickets = row['parcels'] + row['pending_parcels']
            original, = [p for p in tickets if not p['is_reship']]
            assert not row['reship_only'] and row['incomplete'] and not original['time_confirmed']
            assert original['tracking'] == oid.zfill(24) and original['quantity'] == raw
            assert original['weight_kg'] == '3.001' and original.get('fulfillment_eur') is None
            if original['shipped_at']:
                assert original['shipped_at'].startswith('2027-02-18')
                assert original['time_source'].startswith('oms_shipments.updated_at' if oms else 'orders.date_created')
            assert row['purchase_cny'] is row['revenue_cny'] is row['profit_cny'] is None
            assert row['loss_source'] == ('登记金额 12.00 PLN（出库月待核实）' if registered else '')
            assert row['loss_cny'] == (None if registered else '0.00')
            assert row['confirmed_parcel_count'] == count and row['quantity'] == (qty if count else None)
            assert not row['shipped_at'] and row['items'][0]['purchase_cny'] is row['items'][0]['unit_price'] is None
            sku, = [v for v in data['skus'] if v['sku'] == '原' + oid]
            assert sku['quantity'] == row['items'][0]['dispatched_units'] == row['quantity']
            assert sku['incomplete'] == 1 and sku['profit_cny'] is None
            if count:
                extra, = [p for p in tickets if p['is_reship']]
                assert extra['tracking'] == str(int(oid) + 120000).zfill(24) and extra['quantity'] == qty
                assert extra['time_confirmed'] and extra['shipped_at'].startswith(month)
                assert extra['fulfillment_eur'] == sku['fulfillment_eur'] == '10.50'
                assert row['known_fulfillment_cny'] == sku['fulfillment_cny'] == '81.38'
            else:
                assert len(tickets) == 1 and not row['rates']
        return data

    fourth_extra_date(db, FEB_END)
    before = check(FEB, 1)
    assert not query(client, MARCH, site=84)['orders']
    fourth_extra_date(db, MAR_START)
    check(FEB, 0)
    after = check(MARCH, 1)
    assert not query(client, '2027-04', site=84)['orders']
    for oid in ('30200', '30201'):
        log(db, 84, oid, oid.zfill(24), None)
    db.execute("UPDATE shipping_logs SET items_json=NULL WHERE source='https://r84.invalid' AND NOT is_reship")
    db.commit()
    check(MARCH, 1)
    db.execute("UPDATE shipping_logs SET items_json=? WHERE source='https://r84.invalid' AND NOT is_reship",
               ('[' + FIRST_A + ']',))
    db.commit()
    check(MARCH, 1, 1)
    db.execute("DELETE FROM shipping_logs WHERE source='https://r84.invalid' AND NOT is_reship")
    db.commit()
    assert check(MARCH, 1) == after
    fourth_extra_date(db, FEB_END)
    assert check(FEB, 1) == before
    assert not query(client, MARCH, site=84)['orders']


def test_round5_real_original_and_pure_reship(fourth_lab):
    db, client = fourth_lab
    fifth_origin(db, False)
    fourth_extra_date(db, MAR_START)
    for oid in ('30200', '30201'):
        log(db, 84, oid, oid.zfill(24), '2027-02-18')
    db.commit()
    feb = dispute_ledger(client, 84, FEB)
    assert feb['summary']['parcels'] == 2 and feb['summary']['purchase_cny'] == '50.00'
    assert sorted(r['quantity'] for r in feb['orders']) == [1, 4]
    for dated in (True, False):
        if not dated:
            db.execute("DELETE FROM shipping_logs WHERE source='https://r84.invalid' AND NOT is_reship")
            db.execute("UPDATE orders SET tracking_number=NULL WHERE id='30200'")
            db.execute("UPDATE orders SET tracking_number=? WHERE id='30201'", ('150201'.zfill(24),))
            db.commit()
            assert not query(client, FEB, site=84)['orders']
        march = dispute_ledger(client, 84)
        assert march['summary']['verified'] == march['summary']['parcels'] == 2
        assert march['summary']['profit_cny'] == '-162.76'
        for row in march['orders']:
            extra, = row['parcels']
            assert extra['is_reship'] and row['reship_only'] and not row['pending_parcels']
            assert row['quantity'] == (3 if row['order_id'] == '30200' else 1)
            assert row['purchase_cny'] == '0.00' and row['profit_cny'] == '-81.38'


def fifth_ledger(client, *, equal=True, side=False, grouped=False):
    """原单行保持完整。按补票证据复核月度 SKU、每笔固定金额和舍入尾差。"""
    data = dispute_ledger(client, 78)
    s = data['summary']
    assert (s['orders'], s['parcels'], s['verified'], s['incomplete'], s['profit_cny']) == (2, 2 if side else 0, 0, 2, None)
    assert s['loss_cny'] == '23.40'
    if side:
        assert (s['fulfillment_eur'], s['fulfillment_cny']) == (('31.50', '244.13') if equal else ('21.00', '162.76'))
    else:
        assert (s['fulfillment_eur'], s['fulfillment_cny']) == (('10.50', '81.38') if equal else (None, None))
    skus = {sku['sku']: sku for sku in data['skus']}
    assert set(skus) == {'A65101', 'B65101', 'A65102', 'B65102'}
    assert all(v['incomplete'] == 1 and v['quantity'] is v['profit_cny'] is None for v in skus.values())
    for row in data['orders']:
        a, b, c, *others = row['items']
        assert c['quantity'] == 2 and c['sku'] == 'C' + row['order_id'] and len(others) == int(grouped)
        assert row['quantity'] is row['profit_cny'] is None and row['incomplete'] and row['reship_only']
        assert row['confirmed_parcel_count'] == int(side)
        assert all(item['dispatched_units'] is None for item in row['items'])
        pending, = row['pending_parcels']
        assert pending['candidate_dates'] == [MAR3[:10], MAR8[:10]] and pending['quantity'] is None
        if side:
            dated, = row['parcels']
            assert dated['time_confirmed'] and dated['quantity'] is None and dated['fulfillment_eur'] == '10.50'
        x, y = skus[a['sku']], skus[b['sku']]
        if row['returned']:
            assert row['loss_cny'] == '23.40' and '13.37 PLN' in row['loss_source']
            assert pending['unpacking_eur'] is None
            assert x['loss_cny'] == y['loss_cny'] == ('11.70' if equal else None)
            assert a['loss_cny'] == b['loss_cny'] == ('11.70' if equal and not grouped else None)
        if row['returned'] or not equal:
            assert x['fulfillment_cny'] is a['fulfillment_cny'] is None
            assert y['fulfillment_cny'] == b['fulfillment_cny'] == row['known_fulfillment_cny'] == ('81.38' if side else None)
        else:
            assert (x['fulfillment_eur'], x['fulfillment_cny']) == ('5.25', '40.69')
            assert (y['fulfillment_eur'], y['fulfillment_cny']) == (('15.75', '122.06') if side else ('5.25', '40.69'))
            assert (row['known_fulfillment_eur'], row['known_fulfillment_cny']) == (('21.00', '162.75') if side else ('10.50', '81.38'))
            assert D(x['fulfillment_cny']) + D(y['fulfillment_cny']) == D(row['known_fulfillment_cny'])
            if not grouped:
                assert (a['fulfillment_cny'], b['fulfillment_cny']) == (x['fulfillment_cny'], y['fulfillment_cny'])
            else:
                assert a['fulfillment_cny'] is others[0]['fulfillment_cny'] is None
                assert b['fulfillment_cny'] == ('81.38' if side else None)
    return data


@pytest.mark.parametrize('grouped', [False, True])
def test_round5_only_involved_costs(fourth_lab, grouped):
    db, client = fourth_lab
    fifth_pair(db)
    if grouped:
        fifth_split(db)
    baseline = fifth_ledger(client, grouped=grouped)
    march_rule(client, '2027-03-06')
    assert fifth_ledger(client, grouped=grouped) == baseline
    fifth_cost(db, 7803, 10)
    fifth_ledger(client, grouped=grouped)
    db.execute('UPDATE product_costs SET cost_price=17 WHERE id=7804')
    db.commit()
    fifth_ledger(client, grouped=grouped)
    if not grouped:
        fourth_ratio(db, False)
        fifth_ledger(client, equal=False)
        fourth_ratio(db, True)
    db.execute('DELETE FROM product_costs WHERE id=7804')
    db.commit()
    assert fifth_ledger(client, grouped=grouped) == baseline
    for brand in (78, 7802):
        fifth_cost(db, brand)
        assert not query(client, MARCH, site=78)['orders']
        db.execute('DELETE FROM product_costs WHERE id=7804')
        db.commit()
        assert query(client, MARCH, site=78) == baseline
    feb = dispute_ledger(client, 78, FEB)
    assert feb['summary']['parcels'] == 2 and len(feb['skus']) == 6
    assert all(row['quantity'] == 12 for row in feb['orders'])


def test_round5_cost_scope_requires_complete_evidence(fourth_lab):
    """只有全部回执能核对商品身份时才排除未参与商品的变价。"""
    db, client = fourth_lab
    fifth_pair(db)
    march_rule(client, '2027-03-06')
    fifth_cost(db, 7803)
    baseline = fifth_ledger(client)
    for raw in (None, PAIR[:-1], '[' + BAD_A[0] + ',' + FIRST_B + ']', PAIR.replace('51', '50'),
                PAIR.replace('"qty":1', '"qty":9'), PAIR.replace('"product":51,', '')):
        db.execute('UPDATE shipping_logs SET items_json=? WHERE shipped_at=?', (raw, MAR8))
        db.commit()
        assert not query(client, MARCH, site=78)['orders']
        fourth_ratio(db, True)
        assert query(client, MARCH, site=78) == baseline
    db.execute('ALTER TABLE shipping_logs ADD COLUMN weight_kg NUMERIC')
    db.execute('UPDATE shipping_logs SET weight_kg=CASE WHEN shipped_at=? THEN 3.001 ELSE 1 END WHERE is_reship', (MAR8,))
    db.commit()
    assert not query(client, MARCH, site=78)['orders']
    db.execute('UPDATE shipping_logs SET weight_kg=NULL')
    db.commit()
    assert fifth_ledger(client) == baseline
    rule = dict(DEFAULT, effective_date='2027-03-06', revision=1, operation_eur='5.00')
    assert client.put(API + '/rules', json=rule, headers=csrf(client)).status_code == 200
    assert not query(client, MARCH, site=78)['orders']


@pytest.mark.parametrize('reverse', [False, True])
def test_round5_disputed_side_keeps_month_scope(fourth_lab, reverse):
    db, client = fourth_lab
    fifth_pair(db)
    march_rule(client, '2027-03-06')
    first, other = (2, 1) if reverse else (1, 2)
    fifth_side(db, first)
    before = dispute_ledger(client, 78)
    assert len(before['skus']) == 4 and all(r['quantity'] == first for r in before['orders'])
    fifth_side(db, other)
    disputed = fifth_ledger(client, side=True)
    fifth_side(db, first)
    assert fifth_ledger(client, side=True) == disputed
    fourth_ratio(db, False)
    fifth_ledger(client, side=True, equal=False)
    fourth_ratio(db, True)
    for n in (65101, 65102):
        march_receipt(db, 78, n, str(n + 210000).zfill(24), '2027-03-17', '[' + FOURTH_C + ']')
    db.commit()
    with_c = dispute_ledger(client, 78)
    assert len(with_c['skus']) == 6 and with_c['summary']['parcels'] == 4
    assert with_c['summary']['fulfillment_cny'] == '406.88'
    for row in with_c['orders']:
        a, b, c = row['items']
        assert row['quantity'] is a['dispatched_units'] is b['dispatched_units'] is row['profit_cny'] is None
        sku, = [s for s in with_c['skus'] if s['sku'] == c['sku']]
        assert sku['quantity'] == c['dispatched_units'] == 1
        assert sku['fulfillment_eur'] == c['fulfillment_eur'] == '10.50'
        assert sum(D(i['fulfillment_cny']) for i in (a, b, c) if i['fulfillment_cny']) == D(row['known_fulfillment_cny'])
    db.execute("DELETE FROM shipping_logs WHERE shipped_at='2027-03-17'")
    db.commit()
    assert fifth_ledger(client, side=True) == disputed
    raw = '[' + FIRST_B.replace('"qty":1', f'"qty":{other}') + ']'
    db.execute("DELETE FROM shipping_logs WHERE shipped_at='2027-03-16' AND items_json=?", (raw,))
    db.commit()
    assert dispute_ledger(client, 78) == before
    fifth_cost(db, 7803)
    assert len(dispute_ledger(client, 78)['skus']) == 4
    fifth_side(db, other)
    fifth_ledger(client, side=True)
    fifth_split(db)
    fifth_ledger(client, grouped=True, side=True)


@pytest.mark.parametrize('reverse', [False, True])
def test_parent_code_never_confirms_missing_variant(fourth_lab, reverse):
    """只改甲的变体。同父另一行足以排除简单商品，SKU 名称不能补足缺证。"""
    import json
    from cz02_reconciliation import receipt_versions

    db, client = fourth_lab
    fifth_pair(db)
    originals = {oid: json.loads(db.execute('SELECT line_items FROM orders WHERE id=?', (oid,)).fetchone()[0])
                 for oid in ('65101', '65102')}

    def change(variant, *, simple=False):
        for oid, (a, b, c) in originals.items():
            lines = [dict(a), b, dict(c)]
            if not simple:
                lines[2].update(product_id=50, variation_id=52, sku=a['sku'] if oid == '65101' else c['sku'])
            if variant is None:
                lines[0].pop('variation_id')
            else:
                lines[0]['variation_id'] = variant
            db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(lines), oid))
        db.commit()

    def receipts(product, later=False, split=False):
        db.execute("DELETE FROM shipping_logs WHERE source='https://r78.invalid' AND is_reship")
        first = PAIR.replace('51', str(product))
        last = first.replace('"qty":1', '"qty":2') if later else first
        if split:
            last = last.replace('"item_id":1', '"item_id":4').replace('"product":50', '"product":52')
        parts = [(MAR3, first), (MAR3_LOCAL, first), (MAR8 if later else MAR3, last)]
        for oid in originals:
            for when, raw in reversed(parts) if reverse else parts:
                march_receipt(db, 78, int(oid), str(int(oid) + 190000).zfill(24), when, raw, oid == '65102')
        db.commit()

    def unresolved(later):
        data = dispute_ledger(client, 78)
        s = data['summary']
        assert (s['verified'], s['incomplete'], s['profit_cny'], s['loss_cny']) == (0, 2, None, '23.40')
        assert s['parcels'] == (0 if later else 2)
        for row in data['orders']:
            assert row['incomplete'] and row['profit_cny'] is None
            assert row['quantity'] == (None if later else 2)  # 同票合计可证，商品归属不可证。
            if row['returned']:
                assert row['loss_cny'] == '23.40'
            for item in row['items']:
                assert item['fulfillment_cny'] is item['dispatched_units'] is item['profit_cny'] is None
                assert item['loss_cny'] == (None if row['returned'] else '0.00')
        for sku in data['skus']:
            assert sku['incomplete'] == 1 and sku['quantity'] is sku['fulfillment_eur'] is sku['profit_cny'] is None
            assert sku['loss_cny'] == (None if sku['sku'].endswith('65102') else '0.00')
        return data

    receipts(50)
    change(51)
    baseline = unresolved(False)
    change(None)
    assert unresolved(False) == baseline
    change(51)
    assert unresolved(False) == baseline
    receipts(51)
    fixed = dispute_ledger(client, 78)
    assert fixed['summary']['verified'] == 2 and fixed['summary']['profit_cny'] == '-225.68'
    assert {r['order_id']: r['profit_cny'] for r in fixed['orders']} == {'65101': '-81.38', '65102': '-144.30'}
    receipts(50)
    change(None, simple=True)
    assert dispute_ledger(client, 78)['summary'] == fixed['summary']
    change(None)
    receipts(50, later=True, split=True)
    unresolved(True)
    receipts(50, later=True)
    unresolved(True)
    # 甲没有确证变体时不能在跨期筛选中排除丙。修复后丙变价不影响甲乙。
    fifth_cost(db, 7803)
    assert not query(client, MARCH, site=78)['orders']
    change(51)
    receipts(51, later=True)
    restored = dispute_ledger(client, 78)
    assert len(restored['skus']) == 4 and restored['summary']['incomplete'] == 2
    for row in restored['orders']:
        field, amount = ('loss_cny', '11.70') if row['returned'] else ('fulfillment_cny', '40.69')
        assert [item[field] for item in row['items'][:2]] == [amount, amount]
    a, b, c = originals['65101']
    for invalid in (None, 0, '0', -1, True, 'x'):
        lines = [dict(a, variation_id=invalid), b, dict(c, product_id='50', variation_id='52')]
        for code in (50, 51):
            versions, consistent = receipt_versions([PAIR.replace('51', str(code))], lines)
            assert versions == {(1, 1, 0)} and not consistent
        assert receipt_versions(['[' + FIRST_B + ']'], lines) == ({(0, 1, 0)}, True)


def test_parent_code_pending_original(fourth_lab):
    """仅定位原票的两份同号回执不能靠父号、整单或次月另号补齐原始量。"""
    import json

    db, client = fourth_lab
    fifth_origin(db, True, oms=True)
    fourth_extra_date(db, MAR_START)
    for oid in ('30200', '30201'):
        a, = json.loads(db.execute('SELECT line_items FROM orders WHERE id=?', (oid,)).fetchone()[0])
        sibling = dict(a, id=4, variation_id=52, quantity=2)
        a.pop('variation_id')
        lines = [a, sibling] if oid == '30200' else [sibling, a]
        db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(lines), oid))
        for _ in range(2):
            log(db, 84, oid, oid.zfill(24), None)
    for product, variant, expected in ((50, None, None), (51, None, None), (51, 51, 1), (50, 51, None)):
        db.execute('UPDATE shipping_logs SET items_json=? WHERE NOT is_reship',
                   ('[' + FIRST_A.replace('51', str(product)) + ']',))
        if variant:
            for oid in ('30200', '30201'):
                lines = json.loads(db.execute('SELECT line_items FROM orders WHERE id=?', (oid,)).fetchone()[0])
                next(item for item in lines if item['id'] == 1)['variation_id'] = variant
                db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(lines), oid))
        db.commit()
        for month in (FEB, MARCH):
            data = dispute_ledger(client, 84, month)
            assert data['summary']['incomplete'] == 2
            for row in data['orders']:
                original, = [p for p in row['parcels'] + row['pending_parcels'] if not p['is_reship']]
                assert original['quantity'] == expected and not original['time_confirmed']
                assert row['confirmed_parcel_count'] == int(month == MARCH)
                assert row['profit_cny'] is row['purchase_cny'] is None


@pytest.mark.parametrize('registered', [False, True])
@pytest.mark.parametrize('reverse', [False, True])
def test_multiple_location_dates_keep_original(fourth_lab, registered, reverse):
    """两个预分配包裹共用原号，末段时间只供查找。补发不替原单定日、核价或换汇。"""
    from cz02_reconciliation import billing_days

    db, client = fourth_lab
    fifth_origin(db, registered)
    fourth_extra_date(db, MAR_START)
    second_day = '2027-02-17 01:00:00'
    for oid in ('30200', '30201'):
        db.execute("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
                      VALUES(?,?,11,'packed',?)""", (oid, oid, oid))
        for ident in ((oid + 'b', oid) if reverse else (oid, oid + 'b')):
            db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,weight_kg)
                          VALUES(?,?,?,'label_ready',3.001)""", (ident, oid, oid.zfill(24)))
            advance(db, ident, '2026-12-29 01:00:00', 'exception')
            advance(db, ident, START if ident == oid else second_day, 'in_transit')
            if ident == oid:
                advance(db, ident, '2027-02-18 01:00:00', 'returned' if registered else 'delivered')
        assert tuple(db.execute('SELECT status,shipped_at FROM oms_fulfillments WHERE id=?', (oid,)).fetchone()) == (
            'packed', None)

    def check(when, raw=None, dated=True):
        db.execute("UPDATE oms_shipments SET updated_at=? WHERE id IN ('30200b','30201b')", (when,))
        db.commit()
        data = dispute_ledger(client, 84)
        s = data['summary']
        assert (s['orders'], s['incomplete'], s['verified'], s['returned']) == (2, 2, 0, 2 if registered else 0)
        assert (s['parcels'], s['fulfillment_eur'], s['fulfillment_cny']) == (2 if dated else 0, '21.00', '162.76')
        assert query(client, MARCH, site=84, status='returned')['orders'] == (data['orders'] if registered else [])
        for row in data['orders']:
            original, = [p for p in row['pending_parcels'] if not p['is_reship']]
            assert not billing_days(original) and not original['reliable_candidates']
            assert original['candidate_dates'] == ([START[:10], '2027-02-18'] if when == START else [])
            assert original['weight_kg'] == '3.001' and original['quantity'] == raw
            assert not row['reship_only'] and row['returned'] == registered and not row['shipped_at']
            assert row['purchase_cny'] is row['known_purchase_cny'] is row['revenue_cny'] is row['profit_cny'] is None
            assert row['loss_source'] == ('登记金额 12.00 PLN（出库月待核实）' if registered else '')
            assert row['loss_cny'] == (None if registered else '0.00')
            item, = row['items']
            assert item['unit_price'] is item['cost_date'] is item['goods_cny'] is item['purchase_cny'] is None
            assert row['quantity'] == ((3 if row['order_id'] == '30200' else 1) if dated else None)
            assert (row['known_fulfillment_eur'], row['known_fulfillment_cny']) == ('10.50', '81.38')
        return data

    before = check(second_day)
    check(START)
    assert check(second_day) == before
    for oid in ('30200', '30201'):
        log(db, 84, oid, oid.zfill(24), None)
    db.execute('UPDATE shipping_logs SET items_json=? WHERE NOT is_reship', ('[' + FIRST_A + ']',))
    check(START, 1)
    # 补票两个可靠候选都在三月时可核同额费用。撤到只剩原号定位时不得出现三月记录。
    for n, qty in ((30200, 3), (30201, 1)):
        march_receipt(db, 84, n, str(n + 120000).zfill(24), MAR8, '[' + FIRST_A.replace('"qty":1', f'"qty":{qty}') + ']')
    check(START, 1, dated=False)
    fourth_extra_date(db, None)
    assert not query(client, MARCH, site=84)['orders']
    assert not query(client, '2027-04', site=84)['orders']
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE NOT is_reship', ('2027-02-18',))
    fourth_extra_date(db, MAR_START)
    resolved = dispute_ledger(client, 84)
    assert resolved['summary']['verified'] == 2 and resolved['summary']['profit_cny'] == '-162.76'
    assert all(r['reship_only'] and not r['pending_parcels'] and r['profit_cny'] == '-81.38' for r in resolved['orders'])
    # 真正的原号出库时间冲突仍保留候选月份，不能按替代时间处理。
    for oid in ('30200', '30201'):
        log(db, 84, oid, oid.zfill(24), START)
    db.execute('UPDATE shipping_logs SET items_json=? WHERE NOT is_reship', ('[' + FIRST_A + ']',))
    db.commit()
    for month in (JAN, FEB):
        data = query(client, month, site=84)
        assert data['summary']['incomplete'] == 2
        for row in data['orders']:
            pending, = row['pending_parcels']
            assert billing_days(pending) == [START[:10], '2027-02-18']
            assert pending['quantity'] == 1 and not row['rates'] and row['profit_cny'] is None


@pytest.mark.parametrize('equal', [True, False])
def test_invalid_receipts_do_not_expand_sku_scope(fourth_lab, equal):
    """残缺回执整份否决分摊。只交换坏项位置，不改变甲乙、旁票和订单级货损。"""
    import json
    from collections import defaultdict
    from cz02_reconciliation import receipt_quantities, receipt_versions

    db, client = fourth_lab
    fifth_pair(db)  # 两单分别正序、逆序入库。
    fourth_ratio(db, equal)
    fourth_side(db, 65101)
    baseline = dispute_ledger(client, 78)
    items = json.loads(db.execute("SELECT line_items FROM orders WHERE id='65101'").fetchone()[0])
    lines = [dict(item_id=str(i['id']), quantity=i['quantity']) for i in items]
    incomplete = dict(item_id=2, product=61)
    missing = dict(item_id=1, qty=1)
    parent = dict(missing, product=50)
    valid = [PAIR, PAIR.replace('"qty":1', '"qty":2', 2 if equal else 1)]
    conflict = None
    for parts in ([missing, incomplete], [incomplete, missing], [missing, incomplete], [parent, incomplete],
                  [incomplete, parent], [dict(parent, qty=5)], [dict(parent, qty=3)] * 2, [parent, dict(item_id=9, qty=1)]):
        raw = json.dumps(parts)
        for value in (raw, parts):
            codes = defaultdict(set, {'1': {'51'}, '2': {'61'}})
            assert receipt_quantities(value, lines, codes) == () and codes == {'1': {'51'}, '2': {'61'}}
            for raws in ([*valid, value], [value, *reversed(valid)]):
                versions, consistent = receipt_versions(raws, items)
                assert consistent and versions == {(), (1, 1, 0), (2, 2 if equal else 1, 0)}
        for n in (65101, 65102):
            march_receipt(db, 78, n, str(n + 190000).zfill(24), MAR3, raw, n == 65102)
        db.commit()
        data = dispute_ledger(client, 78)
        s = data['summary']
        assert (s['verified'], s['incomplete'], s['parcels'], s['loss_cny']) == (0, 2, 2, '23.40')
        assert (s['fulfillment_eur'], s['fulfillment_cny'], s['profit_cny']) == ('21.00', '162.76', None)
        skus = {v['sku']: v for v in data['skus']}
        assert set(skus) == {'A65101', 'A65102', 'B65101', 'B65102'}
        for row in data['orders']:
            a, b, c = row['items']
            assert c['sku'] not in skus and c['quantity'] == 2
            assert row['quantity'] == row['confirmed_parcel_count'] == 1 and row['incomplete']
            assert row['pending_parcels'][0]['quantity'] is row['profit_cny'] is None
            assert skus[a['sku']]['quantity'] is a['dispatched_units'] is None
            assert skus[b['sku']]['quantity'] == b['dispatched_units'] == 1
            assert skus[a['sku']]['fulfillment_cny'] is a['fulfillment_cny'] is None
            for entry in (b, skus[b['sku']]):
                assert (entry['fulfillment_eur'], entry['fulfillment_cny']) == ('10.50', '81.38')
            if row['returned']:
                assert row['loss_cny'] == '23.40' and all(i['loss_cny'] is None for i in (a, b, skus[a['sku']], skus[b['sku']]))
        if conflict is not None:
            assert data == conflict
        conflict = data
        db.execute('DELETE FROM shipping_logs WHERE items_json=?', (raw,))
    db.commit()
    assert dispute_ledger(client, 78) == baseline
    for row in baseline['orders']:
        a, b, _ = row['items']
        if row['returned']:
            assert a['loss_cny'] == b['loss_cny'] == ('11.70' if equal else None)
        else:
            assert row['known_fulfillment_cny'] == ('162.75' if equal else '81.38')
            assert (a['fulfillment_cny'], b['fulfillment_cny']) == (('40.69', '122.06') if equal else (None, '81.38'))
    for n in (65101, 65102):
        march_receipt(db, 78, n, str(n + 210000).zfill(24), '2027-03-17', '[' + FOURTH_C + ']')
    db.commit()
    actual = dispute_ledger(client, 78)
    assert len(actual['skus']) == 6 and actual['summary']['parcels'] == 4
    assert all(v['quantity'] == 1 for v in actual['skus'] if v['sku'].startswith('C'))


@pytest.mark.parametrize('reverse', [False, True])
def test_simple_reship_scope(fourth_lab, reverse):
    """二月同单丙的三月成本版本不能决定仅发简单甲的待核补票能否入月。"""
    import json

    db, client = fourth_lab
    fifth_pair(db)
    db.execute("DELETE FROM shipping_logs WHERE source='https://r78.invalid' AND is_reship")
    for n in (65101, 65102):
        oid = str(n)
        a, _, c = json.loads(db.execute('SELECT line_items FROM orders WHERE id=?', (oid,)).fetchone()[0])
        a['variation_id'] = 0
        lines = [a, c] if (n == 65101) != reverse else [c, a]
        db.execute('UPDATE orders SET line_items=? WHERE id=?', (json.dumps(lines), oid))
        raw = [dict(item_id=i['id'], product=i['variation_id'] or i['product_id'], qty=i['quantity']) for i in lines]
        db.execute('UPDATE shipping_logs SET items_json=? WHERE order_id=?', (json.dumps(raw), oid))
        receipt = '[' + FIRST_A.replace('51', '50') + ']'
        for when in ((MAR8, MAR3) if reverse else (MAR3, MAR8)):
            march_receipt(db, 78, n, str(n + 190000).zfill(24), when, receipt, n == 65102)

    def pending():
        db.commit()
        data = dispute_ledger(client, 78)
        s = data['summary']
        assert (s['orders'], s['incomplete'], s['parcels'], s['returned'], s['verified']) == (2, 2, 0, 1, 0)
        assert (s['fulfillment_eur'], s['fulfillment_cny'], s['loss_cny'], s['profit_cny']) == (
            '25.60', '198.41', '23.40', None)
        assert {v['sku'] for v in data['skus']} == {'A65101', 'A65102'}
        assert query(client, MARCH, site=78, status='returned')['orders'] == [r for r in data['orders'] if r['returned']]
        for row in data['orders']:
            ticket, = row['pending_parcels']
            assert ticket['quantity'] == 1 and ticket['candidate_dates'] == [MAR3[:10], MAR8[:10]]
            assert row['quantity'] is row['profit_cny'] is None and row['reship_only']
            assert row['known_fulfillment_cny'] == ('117.03' if row['returned'] else '81.38')
        return data

    baseline = pending()
    fifth_cost(db, 7803, 10)
    pending()
    db.execute('UPDATE product_costs SET cost_price=17 WHERE id=7804')
    pending()
    db.execute('DELETE FROM product_costs WHERE id=7804')
    assert pending() == baseline
    fifth_cost(db, 78)
    assert not query(client, MARCH, site=78)['orders']
    db.execute('UPDATE product_costs SET brand_id=7803 WHERE id=7804')
    db.execute("UPDATE shipping_logs SET shipped_at=? WHERE source='https://r78.invalid' AND is_reship", (MAR3,))
    db.commit()
    s = dispute_ledger(client, 78)['summary']
    assert (s['verified'], s['parcels'], s['profit_cny']) == (2, 2, '-221.81')


@pytest.mark.parametrize('reverse', [False, True])
def test_malformed_dated_scope(fourth_lab, reverse):
    """同日坏回执否决计量却不能带入上月的丙。全有效的支数冲突仍按原规则待核。"""
    import json

    db, client = fourth_lab
    fifth_pair(db)
    db.execute("DELETE FROM shipping_logs WHERE source='https://r78.invalid' AND is_reship")
    for n in (65101, 65102):
        march_receipt(db, 78, n, str(n + 190000).zfill(24), MAR3, PAIR, n == 65102)
    db.commit()
    parts = [dict(item_id=1, qty=1), dict(item_id=2, product=61)]
    if reverse:
        parts.reverse()
    expected = {'A65101', 'B65101', 'A65102', 'B65102'}
    for side in (False, True):
        if side:
            fifth_side(db, 1)
        baseline = dispute_ledger(client, 78)
        assert {v['sku'] for v in baseline['skus']} == expected and baseline['summary']['verified'] == 2
        for raw in (json.dumps(parts), json.dumps(parts[::-1])):
            for n in (65101, 65102):
                march_receipt(db, 78, n, str(n + 190000).zfill(24), MAR3, raw, n == 65102)
            db.commit()
            data = dispute_ledger(client, 78)
            skus = {v['sku']: v for v in data['skus']}
            assert set(skus) == expected and data['summary']['incomplete'] == 2
            for row in data['orders']:
                a, b, c = row['items']
                assert row['quantity'] is row['profit_cny'] is None and not row['pending_parcels']
                assert row['confirmed_parcel_count'] == (2 if side else 1)
                assert c['quantity'] == 2 and c['sku'] not in skus
                assert a['dispatched_units'] is skus[a['sku']]['quantity'] is a['fulfillment_cny'] is None
                assert b['dispatched_units'] == skus[b['sku']]['quantity'] == (1 if side else None)
                assert b['fulfillment_cny'] == skus[b['sku']]['fulfillment_cny'] == ('81.38' if side else None)
                if row['returned']:
                    assert row['loss_cny'] == '23.40'
                    assert all(v['loss_cny'] is None for v in (a, b, skus[a['sku']], skus[b['sku']]))
            db.execute('DELETE FROM shipping_logs WHERE items_json=?', (raw,))
        db.commit()
        assert dispute_ledger(client, 78) == baseline
    for n in (65101, 65102):
        march_receipt(db, 78, n, str(n + 190000).zfill(24), MAR3, PAIR.replace('"qty":1', '"qty":2'), n == 65102)
    db.commit()
    conflict = dispute_ledger(client, 78)
    assert len(conflict['skus']) == 6 and conflict['summary']['incomplete'] == 2


@pytest.mark.parametrize('reverse', [False, True])
def test_cross_month_oms_locators(fourth_lab, reverse):
    """无实发的 OMS 原号仅定位创建月，跨月末段时间不增加退件或 SKU。"""
    from cz02_reconciliation import billing_days

    db, client = fourth_lab
    fourth_originals(db)
    db.execute("DELETE FROM shipping_logs WHERE source='https://r84.invalid'")
    feb = '2027-02-17 01:00:00'
    for oid in ('30200', '30201'):
        db.execute("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
                      VALUES(?,?,11,'packed',?)""", (oid, oid, oid))
        for ident in ((oid + 'b', oid) if reverse else (oid, oid + 'b')):
            db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,weight_kg)
                          VALUES(?,?,?,'label_ready',3.001)""", (ident, oid, oid.zfill(24)))
            advance(db, ident, '2026-12-29 01:00:00', 'exception')
            advance(db, ident, START if ident == oid else feb, 'in_transit')
            if ident == oid:
                advance(db, ident, '2027-02-18 01:00:00', 'returned')

    def locate(when):
        db.execute("UPDATE oms_shipments SET updated_at=? WHERE id IN ('30200b','30201b')", (when,))
        db.commit()
        data = dispute_ledger(client, 84, FEB)
        assert data['summary']['returned'] == data['summary']['incomplete'] == 2
        for row in data['orders']:
            ticket, = row['pending_parcels'] + row['parcels']
            assert not billing_days(ticket) and not row['rates'] and row['profit_cny'] is None
            if when != feb:
                assert ticket['candidate_dates'] == ['2027-02-18', when[:10]] and not ticket['reliable_candidates']
        for month in (MARCH, '2027-04'):
            empty = query(client, month, site=84)
            assert not empty['orders'] and not empty['skus'] and not empty['summary']['incomplete']
            assert not query(client, month, site=84, status='returned')['orders']
        return data

    baseline = locate(feb)
    for when in (MAR3, '2027-04-03 01:00:00'):
        locate(when)
        assert locate(feb) == baseline
    locate(MAR3)
    for day, count in ((MAR_START, 1), (MAR8, 0)):
        march_receipt(db, 84, 30200, '150200'.zfill(24), day, '[' + FIRST_A + ']')
        db.commit()
        row, = dispute_ledger(client, 84)['orders']
        assert row['order_id'] == '30200' and not row['reship_only'] and row['returned']
        assert row['confirmed_parcel_count'] == count and row['known_fulfillment_cny'] == '81.38'
        assert row['loss_source'] == '登记金额 12.00 PLN（出库月待核实）'
        assert not row['shipped_at'] and row['profit_cny'] is row['items'][0]['unit_price'] is None
        original, = [p for p in row['pending_parcels'] if not p['is_reship']]
        assert not billing_days(original) and original['candidate_dates'] == ['2027-02-18', MAR3[:10]]


def original_price_order(db, reverse):
    """原号两条实发跨北京时间月界。补票只发乙，倒序时先录入补票。"""
    import json

    oid, side = '30200', '150200'.zfill(24)
    order(db, 84, oid, status='shipped')
    lines = [dict(id=1, name='三月甲', sku='X-A', product_id=50, variation_id=51, quantity=4),
             dict(id=2, name='三月乙', sku='X-B', product_id=60, variation_id=61, quantity=1)]
    db.execute("""UPDATE orders SET total=91.45,date_created='2027-02-18',tracking_number=?,weight_kg=3.001,
                  line_items=?,is_undelivered=1,is_problem_return=1,product_loss_amount=12 WHERE id=?""",
               (oid.zfill(24), json.dumps(lines), oid))
    db.execute("UPDATE product_mappings SET brand_id=8402 WHERE raw_name='三月乙' AND source='https://r84.invalid'")
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(8402,8402,'CNY',10,11,'2026-12-01'),(8403,84,'CNY',13,11,'2027-03-01'),
                        (8404,84,'CNY',17,11,'2027-03-06')""")
    for when in ((MAR3, MAR_START, FEB_END) if reverse else (FEB_END, MAR_START, MAR3)):
        if when == MAR3:
            march_receipt(db, 84, 30200, side, when, '[' + FIRST_B + ']')
        else:
            log(db, 84, oid, oid.zfill(24), when, status='returned')
    db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?',
               (PAIR.replace('"qty":1', '"qty":4', 1), oid.zfill(24)))
    db.commit()
    return oid.zfill(24), side


@pytest.mark.parametrize('reverse', [False, True])
def test_original_price_days(fourth_lab, reverse):
    """移动另号补票只改变补票事实，不选定跨月原票的日期、价格或原单货本。"""
    from cz02_reconciliation import billing_days

    db, client = fourth_lab
    original, side = original_price_order(db, reverse)

    def pending(month, when=None):
        data = dispute_ledger(client, 84, month)
        row, = data['orders']
        assert query(client, month, site=84, status='returned')['orders'] == [row]
        assert row['incomplete'] and row['returned'] and not row['reship_only'] and not row['shipped_at']
        assert row['purchase_cny'] is row['known_purchase_cny'] is row['loss_cny'] is row['profit_cny'] is None
        assert row['loss_source'] == '登记金额 12.00 PLN（待核实，未计入本月）'
        p, = row['pending_parcels']
        assert p['tracking'] == original and p['reliable_candidates'] and not p['time_confirmed']
        assert p['quantity'] == 5 and billing_days(p) == ['2027-02-28', '2027-03-01']
        a, b = row['items']
        assert a['unit_price'] is a['cost_date'] is a['goods_cny'] is a['dispatched_units'] is None
        assert a['purchase_cny'] is b['purchase_cny'] is None
        assert data['summary']['parcels'] == row['confirmed_parcel_count'] == int(bool(when))
        if when:
            ticket, = row['parcels']
            assert ticket['tracking'] == side and ticket['shipped_at'] == when[:10] + 'T09:00:00+08:00'
            assert ticket['quantity'] == row['quantity'] == b['dispatched_units'] == 1
            assert (ticket['fulfillment_eur'], row['known_fulfillment_cny']) == ('10.50', '81.38')
            assert D(b['unit_price']) == 10 and b['cost_date'] == '2026-12-01' and b['goods_cny'] == '10.00'
            assert [(s['sku'], s['quantity'], s['fulfillment_cny']) for s in data['skus']] == [
                ('X-A', None, None), ('X-B', 1, '81.38')]
        else:
            assert not row['rates'] and not row['parcels'] and row['quantity'] is row['known_fulfillment_cny'] is None
        return data

    feb = pending(FEB)
    before = pending(MARCH, MAR3)
    for day in (MAR8, MAR3):
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (day, side))
        db.commit()
        march = pending(MARCH, day)
        assert pending(FEB) == feb
    assert march == before
    db.execute('DELETE FROM shipping_logs WHERE tracking_number=?', (side,))
    db.commit()
    pending(MARCH)
    assert pending(FEB) == feb


@pytest.mark.parametrize('reverse', [False, True])
def test_original_candidate_cost(fourth_lab, reverse):
    """只比较原号候选日的采购版本。改动补票日期、商品或先后，都不应改写原号依据。"""
    db, client = fourth_lab
    _, side = original_price_order(db, reverse)

    def current():
        db.commit()
        row, = query(client, MARCH, site=84)['orders']
        assert row['incomplete'] and not row['shipped_at'] and row['purchase_cny'] is row['profit_cny'] is None
        return row

    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (MAR8, side))
    db.execute("UPDATE product_costs SET effective_date='2027-02-24' WHERE id=8403")
    a, _ = current()['items']
    assert D(a['unit_price']) == 13 and a['cost_date'] == '2027-02-24' and a['goods_cny'] == '52.00'
    # 数值相同但版本不同，不给出唯一生效日。另号当日已经涨价也不能选用该版本。
    db.execute("UPDATE product_costs SET effective_date='2027-03-01',cost_price=10 WHERE id=8403")
    a, _ = current()['items']
    assert a['cost_date'] is a['unit_price'] is a['goods_cny'] is None
    db.execute('UPDATE product_costs SET cost_price=13 WHERE id=8403')
    db.execute("UPDATE product_costs SET effective_date='2027-03-10' WHERE id=8404")
    assert current()['items'][0]['goods_cny'] is None
    db.execute("UPDATE product_costs SET effective_date='2027-03-06' WHERE id=8404")
    db.execute("UPDATE product_costs SET cost_currency='EUR' WHERE id=8402")
    _, b = current()['items']
    assert D(b['unit_price']) == 10 and b['cost_currency'] == 'EUR' and b['goods_cny'] is None
    db.execute("UPDATE product_costs SET cost_currency='CNY' WHERE id=8402")
    other = '160200'.zfill(24)
    march_receipt(db, 84, 30200, other, MAR3, '[' + FIRST_A + ']')
    for early, late in ((side, other), (other, side)):
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (MAR3, early))
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (MAR8, late))
        row = current()
        assert row['confirmed_parcel_count'] == row['quantity'] == 2 and row['known_fulfillment_cny'] == '162.75'
        assert row['items'][0]['unit_price'] is row['items'][0]['goods_cny'] is None
        assert [i['dispatched_units'] for i in row['items']] == [1, 1]


@pytest.mark.parametrize('reverse', [False, True])
def test_original_before_reships(fourth_lab, reverse):
    """原号定日后恢复原单价，补票独立计费。原票在二月时三月仍为纯补发。"""
    db, client = fourth_lab
    original, side = original_price_order(db, reverse)
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (MAR8, side))
    for when, month, price, goods, fee, profit in (
            (MAR_START, MARCH, 13, '52.00', '223.20', '-244.20'),
            (FEB_END, FEB, 10, '40.00', '141.83', '-162.83')):
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (when, original))
        db.commit()
        row, = dispute_ledger(client, 84, month)['orders']
        assert row['shipped_at'] == ('2027-03-01T00:00:00+08:00' if month == MARCH else '2027-02-28T23:59:59+08:00')
        assert not row['incomplete'] and not row['pending_parcels'] and row['returned']
        a, _ = row['items']
        assert D(a['unit_price']) == price and a['goods_cny'] == goods and a['purchase_cny'] == '0.00'
        assert [p['fulfillment_eur'] for p in row['parcels']] == (['18.30', '10.50'] if month == MARCH else ['18.30'])
        assert (row['fulfillment_cny'], row['loss_cny'], row['profit_cny']) == (fee, '21.00', profit)
    pure, = dispute_ledger(client, 84)['orders']
    assert pure['reship_only'] and not pure['returned'] and pure['shipped_at'] == '2027-03-08T09:00:00+08:00'
    assert (pure['quantity'], pure['fulfillment_eur'], pure['profit_cny']) == (1, '10.50', '-81.38')
    assert not query(client, MARCH, site=84, status='returned')['orders']


def reship_cost_order(db, reverse, *, single=False):
    """二月签收甲乙，三月只补乙，或另有退回的甲。订单行和回执可同时倒序。"""
    import json

    source = 'https://r99.invalid'
    db.execute("INSERT INTO sites(id,url,country,manager,consumer_key,consumer_secret) VALUES(99,?,'PL','甲','','')",
               (source,))
    for name, brand in [('三月甲', 9901), ('三月乙', 9902), ('三月丙', 9903)]:
        db.execute('INSERT INTO product_mappings(raw_name,source,brand_id) VALUES(?,?,?)', (name, source, brand))
        db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                      VALUES(?,?,'CNY',10,11,'2026-12-01')""", (brand, brand))
    number = 47362 if single else 49317
    oid = str(number)
    a, b = '384019'.zfill(24), ('378142' if single else '183256').zfill(24)
    order(db, 99, oid, status='shipped')
    lines = [dict(id=1, name='三月甲', sku='甲', product_id=50, variation_id=51, quantity=1),
             dict(id=2, name='三月乙', sku='乙', product_id=60, variation_id=61, quantity=1)]
    db.execute("""UPDATE orders SET total=91.45,date_created='2027-02-18',tracking_number=?,line_items=?,
                  is_undelivered=?,is_problem_return=?,product_loss_amount=NULL WHERE id=?""",
               (b if single else a, json.dumps(lines[::-1] if reverse else lines), int(not single), int(not single), oid))
    receipts = [(oid.zfill(24), '2027-02-22', PAIR), (b, MAR3, '[' + FIRST_B + ']')]
    if not single:
        receipts.append((a, MAR8, '[' + FIRST_A + ']'))
        db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                      VALUES(9904,9901,'USD',2.25,11,'2027-03-01'),(9905,9901,'CNY',17,11,'2027-03-06')""")
    for way, when, raw in (reversed(receipts) if reverse else receipts):
        if way == oid.zfill(24):
            log(db, 99, oid, way, when, status='delivered')
            db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?', (raw, way))
        else:
            march_receipt(db, 99, number, way, when, raw, way == a)
    db.commit()
    return a, b


def reship_profit_control(db):
    """同月另一单正常签收，盈利应与补发订单逐单相加。"""
    import json

    order(db, 99, '49428', status='shipped')
    lines = [dict(id=4, name='三月丙', sku='丙', product_id=70, variation_id=71, quantity=2)]
    db.execute("UPDATE orders SET total=91.45,date_created='2027-03-11',line_items=? WHERE id='49428'",
               (json.dumps(lines),))
    log(db, 99, '49428', '49428'.zfill(24), '2027-03-11 01:00:00', status='delivered')
    db.execute("""UPDATE shipping_logs SET items_json='[{"item_id":4,"product":71,"qty":2}]'
                  WHERE order_id='49428'""")
    db.commit()


@pytest.mark.parametrize('reverse', [False, True])
@pytest.mark.parametrize('combined', [False, True])
def test_reship_ticket_price_and_profit(fourth_lab, reverse, combined):
    """只改乙的运单号或日期。甲始终按自身退件日定价，另单盈利也不应掩盖这笔亏损。"""
    db, client = fourth_lab
    a, b = reship_cost_order(db, reverse)
    if combined:
        reship_profit_control(db)
    feb = dispute_ledger(client, 99, FEB)
    assert feb['summary']['profit_cny'] == '58.66' and feb['summary']['orders'] == 1

    def check(way, when):
        db.commit()
        data = dispute_ledger(client, 99)
        s = data['summary']
        assert (s['orders'], s['verified'], s['parcels'], s['returned']) == (1 + combined, 1 + combined, 2 + combined, 1)
        assert s['missing_rate'] == s['missing_cost'] == s['incomplete'] == 0
        assert not query(client, MARCH, site=99, status='incomplete')['orders']
        row, = query(client, MARCH, site=99, status='returned')['orders']
        assert row in data['orders'] and row['order_id'] == '49317' and row['reship_only']
        assert row['quantity'] == row['confirmed_parcel_count'] == 2
        assert 'USD' not in row['rates'] and not row['reasons'] and not row['missing']
        assert row['purchase_cny'] == row['known_purchase_cny'] == row['revenue_cny'] == '0.00'
        assert (row['fulfillment_eur'], row['fulfillment_cny'], row['loss_cny'], row['profit_cny']) == (
            '25.60', '198.40', '17.00', '-215.40')
        assert {p['tracking']: (p['shipped_at'][:10], p['quantity'], p['fulfillment_eur']) for p in row['parcels']} == {
            a: (MAR8[:10], 1, '15.10'), way: (when[:10], 1, '10.50')}
        items = {v['sku']: v for v in row['items']}
        skus = {v['sku']: v for v in data['skus']}
        for sku, unit, date, fee, loss, profit in [('甲', 17, '2027-03-06', '117.03', '17.00', '-134.03'),
                                                   ('乙', 10, '2026-12-01', '81.37', '0.00', '-81.37')]:
            line = items[sku]
            assert (D(line['unit_price']), line['cost_currency'], line['cost_date'], D(line['goods_cny'])) == (
                unit, 'CNY', date, unit)
            for part in (line, skus[sku]):
                assert (part['purchase_cny'], part['fulfillment_cny'], part['loss_cny'], part['profit_cny']) == (
                    '0.00', fee, loss, profit)
        if combined:
            assert (s['revenue_cny'], s['known_purchase_cny'], s['fulfillment_cny'], s['loss_cny'],
                    s['profit_cny'], s['margin_pct']) == ('160.04', '20.00', '279.78', '17.00', '-156.74', '-97.94')
            assert skus['丙']['profit_cny'] == '58.66'
        else:
            assert s['profit_cny'] == '-215.40'
        return data

    baseline = check(b, MAR3)
    other = '490877'.zfill(24)
    db.execute('UPDATE shipping_logs SET tracking_number=? WHERE tracking_number=?', (other, b))
    check(other, MAR3)
    db.execute('UPDATE shipping_logs SET tracking_number=? WHERE tracking_number=?', (b, other))
    assert check(b, MAR3) == baseline
    if not combined:
        for currency in ('USD', 'CNY'):
            if currency == 'CNY':
                db.execute("UPDATE product_costs SET cost_price=13,cost_currency='CNY' WHERE id=9904")
            for when in ('2027-03-07 01:00:00', MAR3):
                db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (when, b))
                actual = check(b, when)
            assert actual == baseline
    assert dispute_ledger(client, 99, FEB) == feb


@pytest.mark.parametrize('reverse', [False, True])
def test_reship_ticket_unused_product(fourth_lab, reverse):
    """只有乙参与的补票不查甲的汇率、成本或映射。实际参与的乙仍须核验。"""
    db, client = fourth_lab
    reship_cost_order(db, reverse, single=True)

    def current():
        db.commit()
        return dispute_ledger(client, 99)

    baseline = current()
    row, = baseline['orders']
    sku, = baseline['skus']
    assert row['reship_only'] and row['quantity'] == row['confirmed_parcel_count'] == 1
    assert row['purchase_cny'] == row['loss_cny'] == '0.00'
    assert (sku['sku'], sku['fulfillment_cny'], sku['profit_cny'], row['profit_cny']) == (
        '乙', '81.38', '-81.38', '-81.38')
    a, = (v for v in row['items'] if v['sku'] == '甲')
    assert a['unit_price'] is a['cost_date'] is a['goods_cny'] is None and not a['cost_currency']
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(9904,9901,'USD',2.25,11,'2027-03-01')""")
    assert current() == baseline and 'USD' not in row['rates']
    assert not query(client, MARCH, site=99, status='incomplete')['orders']
    db.execute('DELETE FROM product_costs WHERE id IN (9904,9901)')
    assert current() == baseline
    db.execute('DELETE FROM product_mappings WHERE brand_id=9901')
    assert current() == baseline
    db.execute("UPDATE product_costs SET cost_currency='USD',cost_price=2.25 WHERE id=9902")
    pending, = current()['orders']
    assert pending['profit_cny'] is None and pending['missing'] == ['rate'] and pending['incomplete']
    assert pending['rates']['USD']['rate'] is None and pending['fulfillment_cny'] == '81.38'
    db.execute('DELETE FROM product_costs WHERE id=9902')
    missing, = current()['orders']
    assert missing['profit_cny'] is None and missing['missing'] == ['cost'] and missing['incomplete']


@pytest.mark.parametrize('reverse', [False, True])
def test_reship_ticket_candidates_and_fx(fourth_lab, reverse):
    """甲候选日只比较本票的成本版本。真实使用外币时验证缺率、补率与撤销。"""
    db, client = fourth_lab
    a, b = reship_cost_order(db, reverse)

    def current():
        db.commit()
        data = dispute_ledger(client, 99)
        row, = data['orders']
        item, = (v for v in row['items'] if v['sku'] == '甲')
        assert row['known_fulfillment_cny'] == '198.40' and row['known_fulfillment_eur'] == '25.60'
        assert row['known_purchase_cny'] == '0.00' and row['loss_source'] == '采购货本'
        return row, item

    later = '2027-03-12 01:00:00'
    march_receipt(db, 99, 49317, a, later, '[' + FIRST_A + ']', True)
    same, item = current()
    p, = same['pending_parcels']
    assert p['tracking'] == a and p['candidate_dates'] == [MAR8[:10], later[:10]] and p['quantity'] == 1
    assert same['confirmed_parcel_count'] == same['quantity'] == 1 and same['parcels'][0]['tracking'] == b
    assert same['incomplete'] and same['profit_cny'] is None and 'USD' not in same['rates']
    assert (D(item['unit_price']), item['cost_date'], item['goods_cny'], same['loss_cny']) == (
        17, '2027-03-06', '17.00', '17.00')
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(9906,9901,'CNY',23,11,'2027-03-10')""")
    changed, line = current()
    assert line['unit_price'] is line['cost_date'] is line['goods_cny'] is line['loss_cny'] is None
    assert changed['incomplete'] and changed['loss_cny'] is changed['profit_cny'] is None
    assert 'USD' not in changed['rates'] and changed['pending_parcels'][0]['loss_cny'] is None
    db.execute('DELETE FROM product_costs WHERE id=9906')
    assert current() == (same, item)
    db.execute('DELETE FROM shipping_logs WHERE tracking_number=? AND shipped_at=?', (a, later))
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (MAR3, a))
    pending, usd = current()
    assert pending['profit_cny'] is pending['loss_cny'] is usd['goods_cny'] is None
    assert pending['incomplete'] and pending['missing'] == ['rate'] and pending['rates']['USD']['rate'] is None
    assert (usd['cost_currency'], D(usd['unit_price']), usd['cost_date']) == ('USD', D('2.25'), '2027-03-01')
    db.execute("INSERT INTO exchange_rates(id,year_month,currency,rate_to_cny) VALUES(9907,'2027-03','USD',7.10)")
    fixed, line = current()
    assert not fixed['incomplete'] and D(fixed['rates']['USD']['rate']) == D('7.10')
    assert line['goods_cny'] == line['loss_cny'] == fixed['loss_cny'] == '15.98' and fixed['profit_cny'] == '-214.38'
    db.execute('DELETE FROM exchange_rates WHERE id=9907')
    assert current() == (pending, usd)
    db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (MAR8, a))
    db.execute('DELETE FROM shipping_logs WHERE tracking_number=?', (b,))
    db.commit()
    only, = dispute_ledger(client, 99)['orders']
    assert (only['quantity'], only['loss_cny'], only['fulfillment_cny'], only['profit_cny']) == (
        1, '17.00', '117.03', '-134.03')


@pytest.mark.parametrize('reverse', [False, True])
def test_reship_ticket_shared_line(fourth_lab, reverse):
    """两张补票都发甲。明细版本冲突时不选价，已明确的退件货损仍用本票采购依据。"""
    db, client = fourth_lab
    a, b = reship_cost_order(db, reverse)
    db.execute("UPDATE product_costs SET cost_price=13,cost_currency='CNY' WHERE id=9904")
    db.execute('UPDATE shipping_logs SET items_json=? WHERE tracking_number=?', ('[' + FIRST_A + ']', b))
    for day in (MAR3, MAR8, '2027-03-07 01:00:00', MAR3):
        db.execute('UPDATE shipping_logs SET shipped_at=? WHERE tracking_number=?', (day, b))
        db.commit()
        data = dispute_ledger(client, 99)
        row, = data['orders']
        sku, = data['skus']
        line, = (v for v in row['items'] if v['sku'] == '甲')
        assert sku['sku'] == '甲' and sku['quantity'] == row['quantity'] == 2
        assert sku['fulfillment_cny'] == row['fulfillment_cny'] == '198.40'
        assert sku['loss_cny'] == row['loss_cny'] == '17.00' and row['purchase_cny'] == '0.00'
        if day == MAR3:
            assert line['unit_price'] is line['cost_date'] is line['goods_cny'] is None
            assert row['incomplete'] and sku['incomplete'] == 1 and row['profit_cny'] is sku['profit_cny'] is None
        else:
            assert D(line['unit_price']) == 17 and line['cost_date'] == '2027-03-06' and line['goods_cny'] == '17.00'
            assert not row['incomplete'] and row['profit_cny'] == sku['profit_cny'] == '-215.40'
