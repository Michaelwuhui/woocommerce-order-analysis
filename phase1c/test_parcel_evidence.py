"""用同一组真实查询和双导出检查两种数据库的运单证据归属。"""
from contextlib import ExitStack
from decimal import Decimal
from itertools import count
import json
from unittest.mock import patch

import pytest

import db_backend
from phase1c.lab import MONTH, ledger, login, query, sqlite_lab, use_order_meta
from phase1c.test_postgres import cluster, install, offline_postgres

ORIGINAL = '0' * 22 + '51'
RESHIP = '0' * 22 + '52'
JAN = '2027-01'


@pytest.fixture(scope='module', params=['sqlite', 'postgres'])
def database(request):
    with ExitStack() as stack:
        pg = request.param == 'postgres'
        if pg:
            env, raw = stack.enter_context(cluster())
            install(env, raw)
            raw.execute('ALTER TABLE shipping_logs ADD COLUMN woo_order_id INTEGER')
            website = offline_postgres(env, stack)
            # 仅建夹具和运行状态机时使用本轮实例的建库连接，查询始终走应用角色。
            raw.row_factory = db_backend._compat_row_factory
            db = db_backend.PgCompatConnection(None, raw)
            for field in ('event_type', 'actor_type', 'actor_id', 'actor_name', 'correlation_id', 'reason', 'payload_json'):
                raw.execute(f'ALTER TABLE oms_domain_events ADD COLUMN {field} TEXT')
        else:
            website, raw = stack.enter_context(sqlite_lab())
            db = raw
            db.execute("""CREATE TABLE IF NOT EXISTS oms_domain_events(
                id INTEGER PRIMARY KEY,aggregate_type TEXT,aggregate_id TEXT,event_type TEXT,from_status TEXT,
                to_status TEXT,actor_type TEXT,actor_id TEXT,actor_name TEXT,correlation_id TEXT,reason TEXT,payload_json TEXT)""")
        use_order_meta(raw)
        for ddl in ('oms_shipments ADD COLUMN delivered_at TEXT', 'oms_shipments ADD COLUMN updated_at TEXT',
                    'oms_fulfillments ADD COLUMN updated_at TEXT', 'oms_fulfillments ADD COLUMN row_version INTEGER DEFAULT 1',
                    'shipping_logs ADD COLUMN weight_kg NUMERIC'):
            raw.execute('ALTER TABLE ' + ddl)
        db.execute("UPDATE exchange_rates SET rate_to_cny=7.75 WHERE currency='EUR'")
        db.execute("UPDATE exchange_rates SET rate_to_cny=1.75 WHERE currency='PLN'")
        db.execute("UPDATE product_costs SET cost_price=9.25")
        db.commit()
        yield db, login(website), count(20), pg


@pytest.fixture
def sample(database):
    db, client, sites, pg = database
    site = next(sites)
    oid, url = f'{site}-1', f'https://s{site}.invalid'
    db.execute("INSERT INTO sites(id,url,country,manager,consumer_key,consumer_secret) VALUES(?,?,'PL','甲','','')",
               (site, url))

    def order(ways=(), qty=1, problem=False, loss=None, status='processing', lines=None):
        meta = [dict(key='_wc_shipment_tracking_items', value=[dict(tracking_number=w) for w in ways])]
        lines = lines or [dict(id=1, sku='A', name='测试甲', quantity=qty)]
        db.execute("""INSERT INTO orders(id,woo_id,number,source,status,currency,total,payment_method,line_items,
            warehouse_id,date_created,meta_data,is_undelivered,is_problem_return,product_loss_amount)
            VALUES(?,1,?,?,?,'PLN',80,'cod',?,11,'2026-12-18',?,?,?,?)""",
                   (oid, oid, url, status, json.dumps(lines), json.dumps(meta), int(bool(ways)), int(problem), loss))
        db.commit()

    def log(way=ORIGINAL, at='2026-12-19', reship=False, status='delivered', parts=None, kg=None):
        db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,
            is_reship,status,items_json,weight_kg) VALUES(?,1,?,?,?,?,?,?,?)""",
                   (oid, url, way, at, reship, status, json.dumps(parts) if parts is not None else None, kg))
        db.commit()

    def read(month=MONTH):
        data, (record,), (excel,), totals, skus = ledger(client, month, site=site)
        row, = data['orders']
        for key, label in [('profit_cny', '净毛利 CNY'), ('loss_cny', '货损 CNY'), ('delivery_eur', '派送 EUR'),
                           ('operation_eur', '操作 EUR'), ('packaging_eur', '包材 EUR'), ('cod_eur', 'COD EUR'),
                           ('return_eur', '退件 EUR'), ('shelving_eur', '上架 EUR'),
                           ('unpacking_eur', '拆包 EUR'), ('purchase_cny', '消耗采购 CNY'), ('revenue_cny', '有效收入 CNY')]:
            expected = row[key]
            assert data['summary'][key] == expected
            assert record[label] == (expected or '')
            combined = totals['已核实毛利 CNY' if key == 'profit_cny' else label]
            if expected is None:
                assert excel[label] is combined is None
            else:
                assert Decimal(str(excel[label])) == Decimal(str(combined)) == Decimal(expected)
        for exported in (record, excel):
            assert json.loads(exported['逐票费用、重量与依据']) == row['parcels']
        assert record['已知履约 EUR'] == (row['known_fulfillment_eur'] or '')
        assert row['known_fulfillment_eur'] == data['summary']['fulfillment_eur']
        assert excel['已知履约 EUR'] == totals['履约 EUR']
        if row['incomplete']:
            assert data['summary']['verified'] == 0 and row['profit_cny'] is None
            assert all(r['profit_cny'] is None for r in data['skus'])
            assert all(r['已核实毛利 CNY'] is None for r in skus)
            assert record['待补原因'] == excel['待补原因'] == ' / '.join(row['reasons'])
            assert query(client, month, site=site, status='incomplete')['orders'] == [row]
        else:
            assert data['summary']['verified'] == 1
        return row

    return db, client, pg, site, oid, order, log, read


@pytest.mark.parametrize('status,problem', [('returned', True), ('returned', False), ('shipped', True), ('shipped', False)])
def test_undated_reship(sample, status, problem):
    db, client, _, site, oid, order, log, read = sample
    order([RESHIP, RESHIP], problem=problem, loss='12' if problem else None)
    for _ in range(2):
        log()
        log(RESHIP, None, True, status)
    row = read()
    assert (row['revenue_cny'], row['purchase_cny'], row['loss_cny'], row['profit_cny']) == (
        '140.00', '9.25', '0.00', None), (row['profit_cny'], row['reasons'])
    assert row['return_eur'] == row['unpacking_eur'] == '0.00' and not row['returned']
    assert row['known_fulfillment_eur'] == '8.50' and len(row['parcels']) == 1
    assert row['fulfillment_eur'] is row['fulfillment_cny'] is None
    assert row['incomplete'] and '出库时间' in ' '.join(row['reasons']) and RESHIP in ' '.join(row['reasons'])
    assert not query(client, JAN, site=site)['orders']
    # 同票只补齐一份回执，另一份仍无日期，不应重复计费或继续待核。
    db.execute("""UPDATE shipping_logs SET shipped_at='2027-01-03'
                  WHERE id=(SELECT min(id) FROM shipping_logs WHERE order_id=? AND is_reship)""", (oid,))
    db.commit()
    assert read()['profit_cny'] == '64.87'
    jan = read(JAN)
    assert (jan['profit_cny'], jan['loss_cny']) == (('-122.53', '21.00') if problem else ('-101.53', '0.00'))
    assert jan['return_eur'] == '4.10' and jan['unpacking_eur'] == '0.50'
    assert len(jan['parcels']) == 1 and jan['parcels'][0]['tracking'] == RESHIP


@pytest.mark.parametrize('ways,track', [([], ''), ([RESHIP], ''), ([ORIGINAL], ''), ([ORIGINAL, RESHIP], RESHIP)])
def test_unresolved_reship(sample, ways, track):
    _, _, _, _, _, order, log, read = sample
    order(ways, problem=True, loss='12')
    log()
    log(track, None, True, 'returned')
    row = read()
    assert row['incomplete'] and row['profit_cny'] is None and '待核' in ' '.join(row['reasons'])
    assert row['loss_cny'] is None and row['return_eur'] is None
    assert row['known_fulfillment_eur'] is None and row['packaging_eur'] == '0.60'


def test_only_order_hint_is_another_way(sample):
    _, _, _, _, _, order, log, read = sample
    order([RESHIP], problem=True, loss='12')
    log()
    row = read()
    assert row['incomplete'] and row['return_pending'] and row['profit_cny'] is None
    assert row['loss_cny'] is row['return_eur'] is None


def test_single_confirmed_way_and_unnumbered_fulfillment(sample):
    db, _, _, _, oid, order, log, read = sample
    order([ORIGINAL], problem=True, loss='12')
    log(status='shipped')
    db.execute("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,shipped_at)
                  VALUES(?,?,11,'returned','2026-12-19')""", (oid, oid))
    db.commit()
    row = read()
    assert row['profit_cny'] == '-122.53' and row['loss_cny'] == '21.00' and len(row['parcels']) == 1


@pytest.mark.parametrize('quantities', [(1, 12), (12, 1)])
def test_reship_conflict_and_repair(sample, quantities):
    db, _, _, _, oid, order, log, read = sample
    order([RESHIP], qty=12, problem=True)
    log()
    for n in quantities:
        log(RESHIP, '2027-01-03', True, 'returned', [dict(item_id=1, qty=n)])
    jan = read(JAN)
    assert (jan['unpacking_eur'], jan['loss_cny'], jan['profit_cny']) == (None, None, None)
    assert jan['incomplete'] and '冲突' in ' '.join(jan['reasons'])
    assert jan['quantity'] is jan['operation_eur'] is jan['fulfillment_eur'] is None
    assert [jan[k] for k in ('packaging_eur', 'delivery_eur', 'cod_eur', 'return_eur')] == [
        '0.60', '3.90', '1.50', '4.10']
    assert not read()['incomplete']
    for n, unpacking, loss, profit in ((1, '0.50', '9.25', '-110.78'), (12, '6.00', '111.00', '-259.80')):
        db.execute('UPDATE shipping_logs SET items_json=? WHERE order_id=? AND is_reship',
                   (json.dumps([dict(item_id=1, qty=n)]), oid))
        db.commit()
        row = read(JAN)
        assert len(row['parcels']) == 1 and row['quantity'] == n
        assert (row['unpacking_eur'], row['loss_cny'], row['profit_cny']) == (unpacking, loss, profit)


def test_reship_item_identity_and_equivalent_receipts(sample):
    _, _, _, _, _, order, log, read = sample
    order([RESHIP], problem=True, lines=[dict(id=1, sku='A', name='测试甲', quantity=3),
                                        dict(id=2, sku='B', name='测试甲', quantity=3)])
    log()
    log(RESHIP, '2027-01-03', True, 'returned', [dict(item_id=1, qty=2), dict(item_id=2, qty=1)])
    log(RESHIP, '2027-01-03', True, 'returned', [dict(item_id='2', quantity='1'), dict(item_id=1, qty='1'),
                                               dict(item_id='1', qty=1)])
    row = read(JAN)
    assert row['quantity'] == 3 and row['loss_cny'] == '27.75' and not row['incomplete']
    log(RESHIP, '2027-01-03', True, 'returned', [dict(item_id=1, qty=1), dict(item_id=2, qty=2)])
    row = read(JAN)
    assert row['incomplete'] and row['loss_cny'] is None and '冲突' in ' '.join(row['reasons'])
    assert row['quantity'] == 3 and row['unpacking_eur'] == '1.50'
    assert all(line['dispatched_units'] is line['fulfillment_eur'] is None for line in row['items'])


def test_same_month_partial_evidence(sample):
    _, _, _, _, _, order, log, read = sample
    order([RESHIP], problem=True, lines=[dict(id=1, sku='A', name='测试甲', quantity=2),
                                        dict(id=2, sku='B', name='测试甲', quantity=2)])
    log()
    for item in (1, 2):
        log(RESHIP, '2026-12-20', True, 'returned', [dict(item_id=item, qty=1)])
    row = read()
    assert row['incomplete'] and row['loss_cny'] is row['profit_cny'] is None
    assert row['known_fulfillment_eur'] == '21.60'
    # 只分摊商品归属清楚的原票，补发的 13.10 不能转嫁给原单任一行。
    assert [line['fulfillment_eur'] for line in row['items']] == ['4.25', '4.25']


def test_shared_fee_survives_conflicting_counts(sample):
    _, _, _, _, _, order, log, read = sample
    order([RESHIP], qty=2, problem=True, loss='12')
    log()
    for n in (1, 2):
        log(RESHIP, '2027-01-03', True, 'returned', [dict(item_id=1, qty=n)])
    row = read(JAN)
    assert row['quantity'] is row['unpacking_eur'] is row['profit_cny'] is None
    assert row['operation_eur'] == '2.50' and row['loss_cny'] == '21.00'


def test_reship_product_and_variation(sample):
    _, _, _, _, _, order, log, read = sample
    order([RESHIP], problem=True, lines=[dict(id=1, product_id=40, variation_id=41, sku='A', name='测试甲', quantity=1)])
    log()
    for product in ('41', 41):
        log(RESHIP, '2027-01-03', True, 'returned', [dict(item_id=1, product=product, qty=1)])
    assert read(JAN)['profit_cny'] == '-110.78'
    log(RESHIP, '2027-01-03', True, 'returned', [dict(item_id=1, product=40, qty=1)])
    row = read(JAN)
    assert '冲突' in ' '.join(row['reasons']) and row['loss_cny'] is row['profit_cny'] is None
    assert row['unpacking_eur'] == '0.50' and row['quantity'] == 1


def cancel(db, oid, dispatched, way=ORIGINAL):
    import fulfillment_service as service

    db.execute("INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status) VALUES(?,?,11,'packed')", (oid, oid))
    db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,weight_kg)
                  VALUES(?,?,?,'label_ready',3.001)""", (oid, oid, way))
    with patch.object(service, 'utcnow', return_value='2026-12-19 02:00:00'):
        if dispatched:
            assert service.transition_fulfillment(db, oid, 'shipped')['status'] == 'shipped'
            assert service.transition_shipment(db, oid, 'shipped')['status'] == 'shipped'
        assert service.transition_shipment(db, oid, 'cancelled')['status'] == 'cancelled'
    db.commit()


def test_cancelled_after_dispatch(sample):
    db, _, pg, site, oid, order, log, read = sample
    order(status='cancelled')
    cancel(db, oid, True)
    log(status='shipped')
    if pg:
        db.execute("""INSERT INTO phase1a.receipts(order_id,tracking,reference,source,woo_id,log_id,log_image)
            SELECT order_id,tracking_number,'CZ051',source,1,id,to_jsonb(l) FROM shipping_logs l WHERE order_id=?""", (oid,))
        db.execute("""INSERT INTO phase1b.submissions VALUES(?,?,1,'CZ051','CZ051',?,'outbound','2026-12-20',NULL)""",
                   (oid, site, ORIGINAL))
        db.commit()
    row = read()
    ticket, = row['parcels']
    assert (row['delivery_eur'], row['profit_cny'], ticket['weight_kg']) == ('5.10', '-84.43', '3.001')
    assert ticket['weight_source'] == 'oms_shipments.weight_kg'
    assert not pg or ticket['time_source'] == 'phase1b.receipts.shipped_at'
    assert row['revenue_cny'] == '0.00' and row['purchase_cny'] == '9.25'


@pytest.mark.parametrize('status', ['cancelled', 'failed'])
def test_cancelled_before_dispatch(sample, status):
    db, client, _, site, oid, order, log, read = sample
    order(status=status)
    cancel(db, oid, False, RESHIP)
    assert not query(client, site=site)['orders']
    log(status='shipped')
    row = read()
    assert row['delivery_eur'] == '3.90' and row['profit_cny'] == '-75.13'
    assert row['parcels'][0]['weight_source'] == '无实重，按首重'


@pytest.mark.parametrize('weights', [('2.4', '3.001'), ('3.001', '2.4')])
def test_weight_conflict_and_repair(sample, weights):
    db, _, _, _, oid, order, log, read = sample
    order(status='cancelled')
    cancel(db, oid, True)
    for kg in weights:
        log(status='shipped', kg=kg)
    row = read()
    assert row['incomplete'] and row['delivery_eur'] is row['profit_cny'] is None
    assert '实重冲突' in ' '.join(row['reasons']) and row['operation_eur'] == '2.50'
    assert row['parcels'][0]['weight_kg'] is None
    db.execute('UPDATE shipping_logs SET weight_kg=3.001 WHERE order_id=?', (oid,))
    db.commit()
    assert read()['profit_cny'] == '-84.43'
