"""测试只允许一次性回环库及内存适配器。"""

from datetime import datetime, timedelta, timezone
import json
import os
import sys
from unittest.mock import Mock

import psycopg
from psycopg.rows import dict_row
import pytest

from phase1b import api, store
from phase1b.transport import Provider


def offline(event, args):
    if event == 'socket.connect' and isinstance(args[1], tuple) and args[1][0] not in ('127.0.0.1', '::1'):
        raise RuntimeError('隔离用例禁止外部连接')


if os.environ.get('CZ02_TEST_DB') == 'synthetic':
    sys.addaudithook(offline)


@pytest.fixture(scope='session')
def db():
    if os.environ.get('CZ02_TEST_DB') != 'synthetic':
        pytest.skip('集成用例请通过 phase1b.verify_lab 建立一次性隔离库运行')
    assert os.environ.get('CZ02_TEST_DB') == 'synthetic' and os.environ['PGHOST'] == '127.0.0.1'
    assert os.environ['PGPORT'] == os.environ['WOO_DB_PORT'] and os.environ['WOO_DB_HOST'] == '127.0.0.1'
    with psycopg.connect(autocommit=True, row_factory=dict_row) as db:
        assert db.execute('show fsync').fetchone()['fsync'] == 'off' and db.info.dbname == 'postgres'
        db.execute(
            """INSERT INTO public.users(id,username,password_hash,name,role,can_ship,can_view_shipping)
            SELECT n,'测试'||n,'禁用','负责人'||n,CASE WHEN n=42 OR n IN (10,11,18) THEN 'admin' ELSE 'user' END,
            n<>63,true FROM unnest(ARRAY[2,10,11,18,16,42,63,64,65,66]) n;
            INSERT INTO user_site_permissions(user_id,site_id) VALUES(63,2),(64,2),(65,2),(66,2);
            INSERT INTO user_site_exclusions(user_id,site_id) VALUES(64,2);
            INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view,can_ship) VALUES(65,11,true,false);
            INSERT INTO public.oms_external_stock(warehouse_id,sku_barcode,available_quantity,quantity)
              VALUES(11,'40K-BOI',10000,10000),(11,'40K-BR',3,3)"""
        )
        yield db


@pytest.fixture
def seed(db):
    def add(
        number,
        site=2,
        *,
        minutes=180,
        locker='',
        sku='40K-BOI',
        qty=1,
        display=None,
        buyer=None,
        status='processing',
        amount='55.25',
        method='cod',
        wh=11,
    ):
        oid = f'{site}-{number}'
        buyer = buyer or number
        address = dict(
            first_name='测试',
            last_name='收件人',
            address_1='Powroźnik 67c',
            postcode='32-020',
            city='Powroźnik',
            country='PL',
            phone=f'5{buyer:08}',
            email=f'{buyer}@test.example',
        )
        stamp = (datetime.now(timezone.utc) - timedelta(minutes=minutes)).isoformat(timespec='seconds')
        meta = [{'key': '_paczkomat_id', 'value': locker}] if locker else []
        lines = [dict(id=1, name='测试商品', quantity=qty, sku=sku, total='30.00')]
        db.execute(
            """INSERT INTO public.orders(id,woo_id,number,source,status,total,payment_method,warehouse_id,
                     date_created,date_created_gmt,date_modified,shipping,billing,meta_data,shipping_lines,
                     line_items,refunds,currency,shipping_total,coupon_lines)
                     SELECT %s,%s,%s,url,%s,%s,%s,%s,%s,%s,%s,'{}',%s,%s,'[]',%s,'[]','PLN',25,'[]'
                     FROM public.sites WHERE id=%s""",
            (
                oid,
                number,
                str(display or number),
                status,
                amount,
                method,
                wh,
                stamp,
                stamp,
                stamp,
                json.dumps(address),
                json.dumps(meta),
                json.dumps(lines),
                site,
            ),
        )
        return oid

    return add


@pytest.fixture
def record(db):
    def save(oid, way, status='60', confirmed=None, raw='2026-12-19 12:00:00'):
        site, woo = map(int, oid.split('-'))
        prefix = db.execute('SELECT prefix FROM phase1a.prefixes WHERE site_id=%s', (site,)).fetchone()['prefix']
        with db.transaction():
            db.execute('SET LOCAL ROLE woo_cz02_sync')
            result = db.execute(
                """SELECT phase1a.record(%s,%s,%s,%s,'2026-12-19 12:00:00+08'::timestamptz,
                       %s,'已发货',%s,%s,%s) AS result""",
                (site, oid, prefix + str(woo), way, status, raw, confirmed or way, woo),
            ).fetchone()['result']
            db.execute('RESET ROLE')
            return result

    return save


@pytest.fixture
def client(db):
    import app

    app.app.config.update(TESTING=True)

    def login(uid=2):
        test = app.app.test_client()
        with test.session_transaction() as session:
            session['_user_id'] = str(uid)
            session['_fresh'] = True
        return test

    return login


class Warehouse:
    def __init__(self):
        self.rows = {}
        self.reads = []
        self.creates = []
        self.clock = []
        self.timeout = False

    def lookup(self, refs, deadline=None):
        import time

        self.reads.append(set(refs))
        self.clock.append(('查重', time.monotonic()))
        return {r: self.rows[r] for r in refs if r in self.rows}

    def insert(self, ref, tracking, **extra):
        self.rows[ref] = (
            dict(invoiceCode=ref, pickCode=tracking, status=5, tenantCode='907-2', storehouseCode='CZ02') | extra
        )

    def create(self, payload):
        import time

        self.clock.append(('建单', time.monotonic()))
        self.creates.append(payload)
        ref = payload['invoiceCode']
        self.insert(ref, ref.removeprefix('strefa').zfill(24))
        if self.timeout:
            raise TimeoutError()


@pytest.fixture
def provider(monkeypatch):
    adapter = Warehouse()
    monkeypatch.setattr(api, 'Provider', lambda: adapter)
    return adapter


@pytest.fixture
def stock_http(db, monkeypatch):
    """保留真实签名、校验、事务与履约逻辑，仅替换跨速达网络传输。"""
    session = Mock()
    reply = session.post.return_value
    reply.status_code = 200
    reply.content = b'{}'
    reply.json.return_value = dict(code='1', datas=[
        dict(product_sku_barcode='9K-SW', quantity=5995, lock_quantity=5, available_quantity=5990),
    ])
    monkeypatch.setattr(api, 'Provider', lambda: Provider('本机模拟盐', session))
    db.execute("""
        CREATE TEMP TABLE original_stock AS SELECT * FROM oms_external_stock WHERE warehouse_id=11;
        INSERT INTO settings(key,value) VALUES('oms_fulfillment_enabled','1')
          ON CONFLICT(key) DO UPDATE SET value='1';
        INSERT INTO inv_skus(sku_code,name,barcode) VALUES('9K-SW','补货商品','9K-SW')
          ON CONFLICT(sku_code) DO NOTHING;
        INSERT INTO oms_external_stock(warehouse_id,sku_barcode,sku_id)
          SELECT 11,sku_code,id FROM inv_skus WHERE sku_code='9K-SW';
        INSERT INTO oms_external_stock(warehouse_id,sku_barcode) VALUES(11,'ZERO-OLD');
        UPDATE oms_external_stock SET synced_at=to_char(clock_timestamp() AT TIME ZONE 'UTC'
            - interval '46 minutes','YYYY-MM-DD HH24:MI:SS') WHERE warehouse_id=11;
    """)
    try:
        yield session.post
    finally:
        db.execute("""
            DELETE FROM oms_external_stock WHERE warehouse_id=11;
            INSERT INTO oms_external_stock SELECT * FROM original_stock;
            DROP TABLE original_stock;
        """)


@pytest.fixture
def queue(client, provider):
    def submit(ids, *, uid=2, replacements=None, acknowledge=True, post=True):
        c = client(uid)
        data = dict(order_ids=ids, replacements=replacements or {})
        preview = c.post('/api/shipping/cz02/preview', json=data)
        assert preview.status_code == 200, preview.get_json()
        result = preview.get_json()
        data.update(
            payload_hash=result['payload_hash'],
            selected=ids,
            reviewed=True,
            confirmed_warnings=ids if acknowledge else [],
        )
        if not post:
            return data, result
        return c.post('/api/shipping/cz02/submit', json=data)

    return submit


@pytest.fixture
def run_worker(provider):
    from phase1b.worker import tick

    def run(factory=None):
        with store.connect() as db:
            return tick(db, provider, *([factory] if factory else []))

    return run
