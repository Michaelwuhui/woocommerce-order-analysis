"""仅供合成测试，显式指定一次性库后才导入应用。"""
from contextlib import contextmanager
import csv
from decimal import Decimal
import importlib
from io import BytesIO, StringIO
import json
import os
from pathlib import Path
import secrets
import socket
import sqlite3
import sys
import tempfile
from unittest.mock import patch

from openpyxl import load_workbook

from phase1c.migration import migrate

API = '/api/cz02-reconciliation'
PAGE = '/cz02-reconciliation'
MONTH = '2026-12'
WAY = '000012345678901234567890'
ORDER_SCHEMA = """CREATE TABLE orders(
    id TEXT PRIMARY KEY,woo_id INTEGER,number TEXT,source TEXT,status TEXT,currency TEXT,total NUMERIC,
    payment_method TEXT,line_items TEXT,warehouse_id INTEGER,date_created TEXT,shipped_at TEXT,
    date_completed TEXT,tracking_number TEXT,shipping TEXT,billing TEXT,weight_kg NUMERIC,
    is_undelivered INTEGER DEFAULT 0,is_problem_return INTEGER DEFAULT 0,product_loss_amount NUMERIC,
    partner_id INTEGER,carrier_status TEXT)"""
COMMON = """
    CREATE TABLE exchange_rates(id INTEGER PRIMARY KEY,year_month TEXT,currency TEXT,rate_to_cny NUMERIC,
        updated_at TEXT, UNIQUE(year_month,currency));
    CREATE TABLE rec_user_parties(user_id INTEGER,party_id TEXT);
    CREATE TABLE oms_warehouse_user_permissions(user_id INTEGER, warehouse_id INTEGER,can_view INTEGER);
    CREATE TABLE oms_fulfillments(id TEXT PRIMARY KEY,order_id TEXT, warehouse_id INTEGER, status TEXT,shipped_at TEXT);
    CREATE TABLE oms_shipments(id TEXT PRIMARY KEY,fulfillment_id TEXT,tracking_number TEXT,
        status TEXT,shipped_at TEXT,weight_kg NUMERIC);
    CREATE TABLE oms_shipment_fulfillments(shipment_id TEXT,fulfillment_id TEXT,PRIMARY KEY(shipment_id,fulfillment_id));
    CREATE TABLE inv_market_warehouses(market_code TEXT,warehouse_id INTEGER,priority INTEGER,is_active BOOLEAN);
    INSERT INTO warehouses(id,code,country,name) VALUES (11,'CZ02','CZ','捷克02仓');
    INSERT INTO sites(id,url,manager,country,consumer_key,consumer_secret)
        VALUES (2,'https://a.invalid','甲','PL','',''),(3,'https://b.invalid','乙','PL','','');
    INSERT INTO exchange_rates(id,year_month,currency,rate_to_cny)
        VALUES(1,'2026-12','EUR',8),(2,'2026-12','PLN',2);
    INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('测试甲','',1),('测试乙','https://a.invalid',1);
    INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
        VALUES(1,1,'CNY',10,11,'2026-01-01');
    INSERT INTO users(id,username,name,password_hash,role,can_view_costs,can_view_reconciliation) VALUES
        (2,'finance','财务','停用','user',1,1),(3,'staff','员工','停用','user',0,0),
        (4,'outside','外部','停用','viewer',1,1),(5,'bound','受限管理员','停用','admin',1,1),
        (6,'party','外部对账','停用','user',1,1),(7,'limited','仓库受限','停用','user',1,1),
        (8,'cost','仅成本','停用','user',1,0),(9,'recon','仅对账','停用','user',0,1),
        (10,'a10','冻结甲','停用','admin',1,1),(11,'a11','冻结乙','停用','admin',1,1),
        (18,'a18','冻结丙','停用','admin',1,1);
    INSERT INTO partner_users(user_id,partner_id) VALUES(4,1),(5,2);
    INSERT INTO rec_user_parties VALUES(6,'外部');
    INSERT INTO user_country_permissions(user_id,country) VALUES(2,'PL');
    INSERT INTO user_site_exclusions(user_id,site_id) VALUES(2,3);
    INSERT INTO user_site_permissions(user_id,site_id) VALUES(3,2),(4,2),(5,2),(6,2),(7,2),(8,2),(9,2);
    INSERT INTO oms_warehouse_user_permissions VALUES(7,1,1);
"""


def clean_env(root):
    env = {k: v for k, v in os.environ.items() if k.upper() in {
        'PATH', 'SYSTEMROOT', 'WINDIR', 'TEMP', 'TMP', 'COMSPEC', 'SYSTEMDRIVE',
        'USERPROFILE', 'APPDATA', 'LOCALAPPDATA', 'PROGRAMFILES', 'PROGRAMFILES(X86)', 'LANG'}}
    path = str(root / 'synthetic.sqlite')
    env.update(FLASK_SECRET_KEY=secrets.token_hex(), WOO_DB_BACKEND='sqlite', WOO_SQLITE_PATH=path,
               INV_DB_FILE=path, WOO_SYNC_POST_COMMIT_ACTIONS_ENABLED='0', CZ02_TEST_DB='synthetic',
               PYTHONDONTWRITEBYTECODE='1', PYTEST_DISABLE_PLUGIN_AUTOLOAD='1', PYTHONUTF8='1',
               PGPASSFILE=str(root / 'none'), PGSERVICEFILE=str(root / 'none'))
    return env


@contextmanager
def offline_app(env):
    import requests

    def reject(*args, **kwargs):
        raise AssertionError('离线场景禁止向外发请求')

    original = socket.socket.connect

    def loopback(sock, address):
        if isinstance(address, tuple) and address[0] not in ('127.0.0.1', '::1'):
            reject()
        return original(sock, address)

    with patch.dict(os.environ, env, clear=True), patch.object(socket.socket, 'connect', loopback), \
            patch.object(requests.Session, 'request', reject):
        previous = sys.modules.pop('app', None)
        try:
            website = importlib.import_module('app')
            import inv_common
            with patch.object(inv_common, 'DB_FILE', env['INV_DB_FILE']):
                website.app.config.update(TESTING=True)
                assert website.DB_FILE == env['WOO_SQLITE_PATH']
                yield website
        finally:
            sys.modules.pop('app', None)
            if previous:
                sys.modules['app'] = previous


@contextmanager
def sqlite_lab():
    with tempfile.TemporaryDirectory(prefix='woo-1c-sqlite-') as folder:
        env = clean_env(Path(folder))
        db = sqlite3.connect(env['WOO_SQLITE_PATH'])
        try:
            db.row_factory = sqlite3.Row
            db.execute(ORDER_SCHEMA)
            db.commit()
            with offline_app(env) as website:
                db.executescript(COMMON)
                assert db.execute("SELECT value FROM settings WHERE key='autosync_enabled'").fetchone()[0] == 'false'
                migrate(db)
                migrate(db)
                yield website, db
        finally:
            db.close()


def login(website, uid=1):
    client = website.app.test_client()
    if uid:
        with client.session_transaction() as session:
            session['_user_id'] = str(uid)
            session['_fresh'] = True
    return client


def csrf(client):
    assert client.get(PAGE).status_code == 200
    with client.session_transaction() as session:
        return {'X-Rec-CSRF': session['rec_csrf']}


def seed(db, oid='2-1', *, site='a', lines=None, **changes):
    if lines is None:
        lines = [dict(id=1, name='测试甲', sku='A', quantity=1, total='100')]
    values = dict(id=oid, woo_id=1, number=oid, source=f'https://{site}.invalid',
                  status='shipped', currency='PLN', total='100', payment_method='cod',
                  line_items=json.dumps(lines, ensure_ascii=False), warehouse_id=11,
                  date_created='2026-12-18 07:00:00', shipped_at='2026-12-19 02:00:00',
                  tracking_number=WAY)
    values.update(changes)
    mark = '?' if isinstance(db, sqlite3.Connection) else '%s'
    db.execute(f"INSERT INTO orders({','.join(values)}) VALUES({','.join([mark] * len(values))})",
               tuple(values.values()))
    db.commit()


def query(client, month=MONTH, **kwargs):
    response = client.get(API, query_string=dict(month=month, **kwargs))
    assert response.status_code == 200, response.get_data(as_text=True)[:240]
    return response.get_json()


RESHIP = '9' * 24


def two_tickets(db, *, problem=False, loss=None, flag=True):
    """跨月回执重复两次，原票已签收，当前运单是唯一补发。"""
    seed(db, total='80', status='processing', shipped_at=None, tracking_number=RESHIP,
         is_undelivered=int(flag), is_problem_return=int(problem), product_loss_amount=loss)
    for _ in range(2):
        db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,is_reship,status)
            VALUES('2-1',1,'https://a.invalid','000012345678901234567890','2026-12-19',false,'delivered'),
                  ('2-1',1,'https://a.invalid','999999999999999999999999','2027-01-03',true,'returned')""")
    db.commit()


def use_order_meta(db, *ways):
    """临时库切换到原始订单表的字段形式，确保查询不能依赖直接运单列。"""
    db.execute('ALTER TABLE orders RENAME COLUMN tracking_number TO meta_data')
    db.execute('ALTER TABLE orders ADD COLUMN shipping_lines TEXT')
    db.execute('ALTER TABLE orders RENAME COLUMN shipped_at TO legacy_time')
    mark = '?' if isinstance(db, sqlite3.Connection) else '%s'
    meta = [dict(key='_wc_shipment_tracking_items', value=[dict(tracking_number=w) for w in ways])]
    db.execute(f"UPDATE orders SET meta_data={mark} WHERE id='2-1'", (json.dumps(meta),))
    db.commit()
    assert 'tracking_number' not in {col[0] for col in db.execute('SELECT * FROM orders LIMIT 0').description}


def ledger(client, month=MONTH, **filters):
    """同一筛选条件分别取真实查询、CSV、Excel 明细与指标。"""
    params = dict(month=month, **filters)
    data = query(client, **params)
    csv_response = client.get(API + '/export.csv', query_string=params)
    xlsx_response = client.get(API + '/export.xlsx', query_string=params)
    assert csv_response.status_code == xlsx_response.status_code == 200
    records = list(csv.DictReader(StringIO(csv_response.data.decode('utf-8-sig'))))
    book = load_workbook(BytesIO(xlsx_response.data))

    def table(name):
        header, *values = book[name].values
        return [dict(zip(header, row)) for row in values]

    details = table('逐单对账')
    assert len(data['orders']) == len(records) == len(details)
    totals, = table('指标与已知小计')
    return data, records, details, totals, table('SKU 汇总') if data['skus'] else []


def check_cross_month(client, profit, loss):
    actual = []
    for month in (MONTH, '2027-01'):
        data, (csv_row,), (excel,), totals, (sku,) = ledger(client, month, site=2)
        row, = data['orders']
        assert len(row['parcels']) == data['summary']['parcels'] == 1
        assert row['profit_cny'] == csv_row['净毛利 CNY'] == data['summary']['profit_cny']
        assert Decimal(row['profit_cny']) == Decimal(str(excel['净毛利 CNY'])) == Decimal(
            str(totals['已核实毛利 CNY'])) == Decimal(str(sku['已核实毛利 CNY']))
        assert row['loss_cny'] == csv_row['货损 CNY'] == data['summary']['loss_cny']
        assert Decimal(row['loss_cny']) == Decimal(str(excel['货损 CNY'])) == Decimal(str(totals['货损 CNY']))
        actual.append((row['profit_cny'], row['loss_cny'], row['revenue_cny'], row['purchase_cny']))
    assert actual == [('64.87', '0.00', '140.00', '9.25'), (profit, loss, '0.00', '0.00')], actual


def partial_cost_order(db):
    db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('小额','',2)")
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(2,2,'PLN',1.10,11,'2026-01-01')""")
    lines = [dict(id=n, name='小额' if n < 3 else '待补', sku='SKU' + str(n), quantity=1) for n in (1, 2, 3)]
    seed(db, 'partial', site='b', lines=lines, total='80')


def check_partial_cost(db, client):
    data, (record,), (detail,), totals, skus = ledger(client, site=3, status='incomplete')
    row, = data['orders']
    assert row['incomplete'] and row['purchase_cny'] is row['profit_cny'] is data['summary']['profit_cny'] is None
    assert detail['净毛利 CNY'] is totals['已核实毛利 CNY'] is None and record['净毛利 CNY'] == ''
    amounts = [item['purchase_cny'] for item in row['items']]
    assert (data['summary']['known_purchase_cny'], str(totals['已知采购 CNY']), amounts) == (
        '3.85', '3.85', ['1.93', '1.92', None]), (data['summary']['known_purchase_cny'], totals['已知采购 CNY'], amounts)
    assert row['known_purchase_cny'] == record['已知采购 CNY'] == '3.85'
    assert Decimal(str(detail['已知采购 CNY'])) == Decimal('3.85')
    assert [item['purchase_cny'] for item in json.loads(record['商品与采购依据'])] == amounts
    assert [item['purchase_cny'] for item in data['skus']] == amounts
    assert [str(item['消耗采购 CNY']) if item['消耗采购 CNY'] is not None else None for item in skus] == amounts
    db.execute("INSERT INTO product_mappings(raw_name,source,brand_id) VALUES('待补','',3)")
    db.execute("""INSERT INTO product_costs(id,brand_id,cost_currency,cost_price,warehouse_id,effective_date)
                  VALUES(3,3,'CNY',33,11,'2026-01-01')""")
    db.commit()
    assert not query(client, site=3, status='incomplete')['orders']
    data, (record,), (detail,), totals, _ = ledger(client, site=3, status='normal')
    row, = data['orders']
    assert row['purchase_cny'] == record['消耗采购 CNY'] == data['summary']['known_purchase_cny'] == '36.85'
    assert Decimal(str(detail['消耗采购 CNY'])) == Decimal(str(totals['已知采购 CNY'])) == Decimal('36.85')
    assert row['profit_cny'] == '37.27' and data['summary']['verified'] == 1
