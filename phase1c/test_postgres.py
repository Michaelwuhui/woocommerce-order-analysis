"""一次性本地 PostgreSQL 17 集成测试。只接入本进程新建的随机端口和合成角色。"""
from contextlib import contextmanager, ExitStack
import csv
from io import BytesIO, StringIO
import os
from pathlib import Path
import secrets
import socket
import subprocess
import tempfile
from unittest.mock import patch

from openpyxl import load_workbook
import psutil
import psycopg
from psycopg import sql

import db_backend
from phase1c.lab import API, COMMON, MONTH, ORDER_SCHEMA, PAGE, WAY, clean_env, csrf, login, offline_app, query, seed
from phase1c.lab import RESHIP, check_cross_month, check_partial_cost, ledger, partial_cost_order, two_tickets, use_order_meta
from phase1c.migration import ARCHIVE, DEFAULT, TABLE, migrate, rollback

BIN = Path(r'C:\Program Files\PostgreSQL\17\bin')
HOST = '127.0.0.1'

# 复现应用真实可见列、一期只读边界和二期视图，不导入任何已有库或转储。
SCHEMA = """
CREATE ROLE woo_analysis_app LOGIN;
CREATE ROLE phase1a_reader NOLOGIN;
GRANT phase1a_reader TO woo_analysis_app WITH INHERIT FALSE, SET TRUE;
CREATE SCHEMA phase1a_history;
GRANT USAGE ON SCHEMA phase1a_history TO phase1a_reader;
CREATE TABLE sync_runs(id INT);
CREATE TABLE users(id INTEGER PRIMARY KEY,username TEXT,name TEXT,password_hash TEXT,role TEXT,
    can_view_costs INTEGER,can_view_reconciliation INTEGER,can_manage_users BOOLEAN,
    can_manage_products BOOLEAN,can_view_report BOOLEAN,can_view_sales_board BOOLEAN,
    can_view_own_sales_board BOOLEAN,can_ship BOOLEAN,can_view_shipping BOOLEAN,can_manage_blocklist BOOLEAN,
    can_manage_inventory BOOLEAN,can_view_inventory BOOLEAN,can_manage_own_site_sync BOOLEAN,can_use_openbot BOOLEAN);
INSERT INTO users(id,username,name,role) VALUES(1,'admin','内部管理员','admin');
CREATE TABLE user_preferences(user_id INTEGER,preference_key TEXT,preference_value TEXT);
CREATE TABLE sites(id INTEGER PRIMARY KEY,url TEXT,country TEXT,manager TEXT,consumer_key TEXT,consumer_secret TEXT);
CREATE TABLE warehouses(id INTEGER PRIMARY KEY,code TEXT,country TEXT,name TEXT,is_active BOOLEAN DEFAULT true);
CREATE TABLE user_site_permissions(user_id INTEGER,site_id INTEGER);
CREATE TABLE user_country_permissions(user_id INTEGER,country TEXT);
CREATE TABLE user_site_exclusions(user_id INTEGER,site_id INTEGER);
CREATE TABLE partner_users(user_id INTEGER,partner_id INTEGER);
CREATE TABLE product_mappings(raw_name TEXT,source TEXT,brand_id INTEGER,series_id INTEGER,puff_count INTEGER,flavor TEXT);
CREATE TABLE product_costs(id INT PRIMARY KEY,brand_id INTEGER,series_id INTEGER,puff_count INTEGER,flavor TEXT,
    warehouse_id INTEGER,cost_currency TEXT,cost_price NUMERIC,effective_date TEXT);
CREATE TABLE shipping_logs(id SERIAL PRIMARY KEY,order_id TEXT,source TEXT,tracking_number TEXT,
    shipped_at TEXT,status TEXT,is_reship BOOLEAN DEFAULT false,items_json TEXT);
CREATE TABLE oms_domain_events(id SERIAL PRIMARY KEY,aggregate_type TEXT,aggregate_id TEXT,from_status TEXT,to_status TEXT);
CREATE SCHEMA phase1a;
CREATE SCHEMA phase1b;
CREATE TABLE phase1a.receipts(order_id TEXT PRIMARY KEY,tracking TEXT UNIQUE,reference TEXT,source TEXT,woo_id BIGINT,
    log_id BIGINT,log_image JSONB,applied_at TIMESTAMPTZ DEFAULT now());
CREATE TABLE phase1b.submissions(order_id TEXT PRIMARY KEY,site_id BIGINT,woo_id BIGINT,invoice_code TEXT,
    remote_code TEXT,tracking_number TEXT,status TEXT,updated_at TIMESTAMPTZ,actual_weight_kg NUMERIC);
"""
VIEWS = """
CREATE VIEW phase1b.receipts AS
    SELECT r.order_id,r.tracking,r.reference,r.woo_id,r.source,
        l.shipped_at::timestamp AT TIME ZONE 'UTC' AS shipped_at
    FROM phase1a.receipts r JOIN public.shipping_logs l ON l.id=r.log_id
    WHERE r.order_id=l.order_id AND r.tracking=l.tracking_number AND l.status='shipped' AND r.log_image=to_jsonb(l);
CREATE VIEW public.phase1a_partner_orders WITH (security_barrier=true) AS
    SELECT o.* FROM orders o WHERE warehouse_id IS DISTINCT FROM 11
    AND NOT EXISTS (SELECT FROM phase1a.receipts r WHERE r.order_id=o.id)
    AND NOT EXISTS (SELECT FROM oms_fulfillments f WHERE f.order_id=o.id AND f.warehouse_id=11);
GRANT USAGE ON SCHEMA phase1b TO woo_analysis_app;
GRANT SELECT ON ALL TABLES IN SCHEMA public,phase1b TO woo_analysis_app;
GRANT SELECT ON public.users TO phase1a_reader;
"""


class DirectConnections:
    """本机缺少可选池包时，每次借还均使用真实 psycopg 连接，继续走原有 PgCompatConnection。"""
    def getconn(self, timeout):
        config = db_backend._postgres_kwargs()
        assert config['host'] == HOST and config['port'] == int(os.environ['WOO_DB_PORT'])
        return psycopg.connect(**config)

    def putconn(self, conn):
        conn.close()


@contextmanager
def cluster():
    with tempfile.TemporaryDirectory(prefix='woo-1c-pg17-') as folder:
        root = Path(folder)
        env = clean_env(root)
        owner = subprocess.check_output(['whoami'], text=True, env=env).strip()
        subprocess.run(['icacls', root, '/inheritance:r', '/grant:r', owner + ':(OI)(CI)F', '*S-1-5-18:(OI)(CI)F'],
                       check=True, stdout=subprocess.DEVNULL, env=env)
        with socket.socket() as sock:
            sock.bind((HOST, 0))
            port = str(sock.getsockname()[1])
        key = secrets.token_urlsafe(32)
        env.update(WOO_DB_BACKEND='postgres', WOO_DB_HOST=HOST, WOO_DB_PORT=port,
                   WOO_DB_NAME='postgres', WOO_DB_USER='woo_analysis_app', WOO_DB_PASSWORD=key,
                   PGCLIENTENCODING='UTF8', PGSSLMODE='disable', PGGSSENCMODE='disable')
        pg = root / 'data'
        password = root / 'pw'
        password.write_text(key, encoding='ascii')
        run = dict(env=env, cwd=root, check=True, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL)
        try:
            subprocess.run([BIN / 'initdb.exe', '-D', pg, '-E', 'UTF8', '--locale=C', '-U', 'postgres',
                            '--auth=scram-sha-256', '--pwfile=' + str(password)], **run)
        finally:
            password.unlink(missing_ok=True)
        ctl = [BIN / 'pg_ctl.exe', '-D', pg, '-w', '-t', '30']
        pid = pg / 'postmaster.pid'
        processes = []
        try:
            subprocess.run([*ctl, '-l', root / 'pg.log', '-o',
                            f'-h {HOST} -p {port} -c fsync=off -c shared_buffers=32MB', 'start'], **run)
            master = psutil.Process(int(pid.read_text().splitlines()[0]))
            processes = [master]
            with patch.dict(os.environ, env, clear=True), psycopg.connect(
                    host=HOST, port=port, user='postgres', password=key, dbname='postgres') as db:
                assert 170000 <= db.info.server_version < 180000
                assert Path(db.execute('SHOW data_directory').fetchone()[0]).resolve() == pg.resolve()
                assert db.execute('SHOW listen_addresses').fetchone() == (HOST,)
                print('临时 PostgreSQL', db.info.server_version, HOST, port)
                yield env, db
        finally:
            if pid.exists():
                try:
                    if processes:
                        processes.extend(processes[0].children(recursive=True))
                finally:
                    subprocess.run([*ctl, '-m', 'fast', 'stop'], **run)
            assert not pid.exists()
            assert not [proc.pid for proc in processes if proc.is_running()]
            assert subprocess.run([*ctl, 'status'], env=env, cwd=root, capture_output=True).returncode == 3
            with socket.socket() as sock:
                sock.settimeout(1)
                assert sock.connect_ex((HOST, int(port))) != 0
            print('核验完成，临时数据库已停止，残留进程 0，回环端口已关闭')
    assert not root.exists()
    print('临时目录已清除')


def snapshot(db):
    return [db.execute(f'SELECT * FROM {name} ORDER BY 1,2').fetchall() for name in (
        'users', 'orders', 'product_costs', 'exchange_rates', 'shipping_logs',
        'phase1a.receipts', 'phase1b.submissions', 'partner_users', 'user_site_exclusions')]


def install(env, db):
    db.execute(ORDER_SCHEMA)
    # 旧角色只授予合成表读权限，不授予修改成本、订单或一期回执的权限。
    db.execute(SCHEMA + COMMON + VIEWS)
    db.execute(sql.SQL('ALTER ROLE woo_analysis_app PASSWORD {}').format(sql.Literal(env['WOO_DB_PASSWORD'])))
    db.commit()
    migrate(db)
    migrate(db)


def offline_postgres(env, stack):
    if db_backend.ConnectionPool is None:
        stack.enter_context(patch.object(db_backend, '_pool', return_value=DirectConnections()))
        stack.enter_context(patch.object(db_backend, 'TransactionStatus', psycopg.pq.TransactionStatus))
        print('使用本机 psycopg 独立连接，项目原生 SQL 兼容层')
    stack.callback(db_backend.close_pools)
    return stack.enter_context(offline_app(env))


def test_postgres17():
    with cluster() as (env, db), ExitStack() as stack:
        install(env, db)
        assert db.execute(f'SELECT count(*) FROM {TABLE}').fetchone() == (1,)
        assert not db.execute(f"SELECT has_table_privilege('phase1a_reader','{TABLE}','SELECT')").fetchone()[0]
        assert not db.execute("SELECT has_schema_privilege('woo_analysis_app','phase1a','USAGE')").fetchone()[0]
        seed(db, '2-1', warehouse_id=None, shipped_at=None, status='processing', date_created='2026-09-05')
        seed(db, '3-1', site='b', total='400', weight_kg='2.4',
             lines=[dict(id=1, name='测试甲', sku='A', quantity=12)])
        seed(db, 'old', warehouse_id=1)
        seed(db, 'queued', status='processing', shipped_at=None)
        db.execute("""INSERT INTO shipping_logs(order_id,source,tracking_number,shipped_at,status)
            VALUES('2-1','https://a.invalid',%s,'2026-11-30 16:15:00','shipped')""", (WAY,))
        db.execute("""INSERT INTO phase1a.receipts(order_id,tracking,reference,source,woo_id,log_id,log_image)
            SELECT order_id,tracking_number,'CZ001',source,1,id,to_jsonb(l) FROM shipping_logs l""")
        db.execute("""INSERT INTO phase1b.submissions VALUES
            ('2-1',2,1,'CZ001','CZ001',%s,'outbound','2027-01-01',2.0),
            ('queued',2,1,'CZ002','CZ002',%s,'submitted','2026-12-01',3.0)""", (WAY, '2' * 24))
        db.commit()
        original = snapshot(db)
        website = offline_postgres(env, stack)
        client = login(website)
        data = query(client)
        assert data['summary']['orders'] == 2 and data['summary']['parcels'] == 2
        assert data['summary']['profit_cny'] == '720.40'
        first, second = data['orders']
        assert first['profit_cny'] == '598.40' and second['profit_cny'] == '122.00'
        ticket, = second['parcels']
        assert ticket['tracking'] == WAY and ticket['reference'] == 'CZ001'
        assert ticket['shipped_at'].startswith('2026-12-01T00:15')
        assert ticket['time_source'] == 'phase1b.receipts.shipped_at'
        assert ticket['weight_source'] == 'phase1b.submissions.actual_weight_kg'
        finance = login(website, 2)
        assert query(finance)['orders'] == [second]
        assert finance.get(PAGE).status_code == 200
        assert finance.get(API + '?site=3').status_code == 403
        csv_data = finance.get(API + '/export.csv?month=' + MONTH)
        record, = csv.DictReader(StringIO(csv_data.data.decode('utf-8-sig')))
        assert record['净毛利 CNY'] == '122.00' and WAY in record['运单号']
        xlsx = finance.get(API + '/export.xlsx?month=' + MONTH)
        book = load_workbook(BytesIO(xlsx.data))
        assert book.active.max_row == 2 and book.active['M2'].value == WAY
        rule = dict(DEFAULT, effective_date='2027-01-01', delivery_eur='5.00')
        for user in (None, 3, 4, 5, 6, 7, 8, 9, 10, 11, 18, 2):
            other = login(website, user)
            if user != 2:
                for path in (API, PAGE, API + '/rules', API + '/export.csv', API + '/export.xlsx'):
                    assert other.get(path).status_code == 403
            with other.session_transaction() as s:
                s['rec_csrf'] = 'synthetic'
            for verb in ('post', 'put'):
                assert getattr(other, verb)(API + '/rules', json=rule,
                                            headers={'X-Rec-CSRF': 'synthetic'}).status_code == 403
        assert db.execute(f'SELECT count(*) FROM {TABLE}').fetchone() == (1,)
        headers = csrf(client)
        assert client.post(API + '/rules', headers=headers, json=rule).status_code == 200
        rule.update(revision=1, delivery_eur='5.50')
        assert client.put(API + '/rules', headers=headers, json=rule).status_code == 200
        assert query(client) == data
        # 只有一期可用、仅二期可用、两期均缺失时，各自独立降级。
        db.execute('GRANT USAGE ON SCHEMA phase1a TO woo_analysis_app; GRANT SELECT ON phase1a.receipts TO woo_analysis_app')
        db.execute('REVOKE SELECT ON phase1b.receipts FROM woo_analysis_app')
        db.commit()
        assert query(finance)['orders'][0]['parcels'][0]['time_source'] == 'phase1a.receipts.shipped_at'
        db.execute('REVOKE USAGE ON SCHEMA phase1a FROM woo_analysis_app')
        db.execute('REVOKE SELECT ON phase1a.receipts, phase1b.submissions FROM woo_analysis_app')
        db.commit()
        # 一、二期均不可读，已有真实发货日志可作为证据，空仓订单还须有独立的仓库归属。
        assert not query(finance)['orders']
        db.execute("INSERT INTO oms_fulfillments VALUES('f','2-1',11,'shipped',NULL)")
        db.commit()
        fallback, = query(finance)['orders']
        assert fallback['profit_cny'] == '122.00'
        assert fallback['parcels'][0]['time_source'] == 'shipping_logs.shipped_at'
        db.execute("DELETE FROM oms_fulfillments WHERE id='f'")
        db.execute('GRANT SELECT ON phase1b.receipts, phase1b.submissions TO woo_analysis_app')
        db.commit()
        assert snapshot(db) == original
        versions = db.execute(f'SELECT * FROM {TABLE} ORDER BY effective_date').fetchall()
        assert len(versions) == 2
        rollback(db)
        rollback(db)
        assert client.get(API).status_code == 503
        assert db.execute(f'SELECT * FROM {ARCHIVE} ORDER BY effective_date').fetchall() == versions
        assert not db.execute(f"SELECT has_table_privilege('woo_analysis_app','{ARCHIVE}','SELECT')").fetchone()[0]
        migrate(db)
        migrate(db)
        assert db.execute(f'SELECT * FROM {TABLE} ORDER BY effective_date').fetchall() == versions
        assert snapshot(db) == original and query(client) == data
        assert not db.execute("SELECT has_table_privilege('woo_analysis_app','product_costs','UPDATE')").fetchone()[0]
        print('两轮正向、合成回执衔接、权限与拒写、API、双导出、两次封存和两次恢复核对通过')
        # 用 PostgreSQL 实跑状态证据查询，分辨已发异常和未发异常，并核对跨月退件归属。
        seed(db, 'oms', status='processing', shipped_at=None, total='80')
        db.execute("""INSERT INTO oms_fulfillments VALUES
            ('out','oms',11,'exception','2026-12-19'),('again','oms',11,'returned','2027-01-08'),
            ('label','queued',11,'packed',NULL);
            INSERT INTO oms_shipments VALUES
            ('s1','out','111111111111111111111111','exception','2026-12-19',3.001),
            ('s2','again','222222222222222222222222','returned','2027-01-08',1),
            ('s3','label','333333333333333333333333','exception','2026-12-17',1);
            INSERT INTO oms_domain_events(aggregate_type,aggregate_id,from_status,to_status) VALUES
            ('shipment','s1','shipped','exception'),('shipment','s3','label_ready','exception');
            INSERT INTO shipping_logs(order_id,source,tracking_number,shipped_at,status,is_reship)
            VALUES('oms','https://a.invalid','222222222222222222222222','2027-01-08','returned',true)""")
        db.commit()
        dec = {r['order_id']: r for r in query(finance)['orders']}
        assert set(dec) == {'2-1', 'oms'} and dec['oms']['profit_cny'] == '72.40'
        assert dec['oms']['delivery_eur'] == '5.10' and not dec['oms']['returned']
        jan, = query(finance, '2027-01')['orders']
        assert jan['order_id'] == 'oms' and jan['reship_only'] and jan['returned']
        assert jan['delivery_eur'] == '5.50' and jan['profit_cny'] == '-117.60'
        assert jan['revenue_cny'] == jan['purchase_cny'] == '0.00'
        print('已出库异常、预分配排除和跨月补发退件归属通过')


def test_round3_postgres():
    """独立的新实例使用另一组汇率和成本，在同一角色下核实两种订单结构。"""
    with cluster() as (env, db), ExitStack() as stack:
        install(env, db)
        db.execute("""
            ALTER TABLE shipping_logs ADD COLUMN woo_order_id INTEGER;
            UPDATE exchange_rates SET rate_to_cny=7.75 WHERE currency='EUR';
            UPDATE exchange_rates SET rate_to_cny=1.75 WHERE currency='PLN';
            UPDATE product_costs SET cost_price=9.25;
            INSERT INTO sites(id,url,country,manager) VALUES(4,'https://c.invalid','PL','丙');
        """)
        two_tickets(db, problem=True, loss='12')
        partial_cost_order(db)
        seed(db, 'later', site='c', shipped_at=None, status='processing', total='80')
        db.execute("""INSERT INTO oms_fulfillments VALUES('late','later',11,'shipped','2027-01-03');
            INSERT INTO oms_shipments VALUES('s','late','000012345678901234567890','in_transit','2026-12-27',3.001);
            INSERT INTO oms_domain_events(aggregate_type,aggregate_id,from_status,to_status)
            VALUES('shipment','s','label_ready','exception'),('shipment','s','exception','in_transit');
            INSERT INTO shipping_logs(order_id,source,tracking_number,shipped_at,status)
            VALUES('later','https://c.invalid','000012345678901234567890','2027-01-03','shipped')""")
        db.commit()
        website = offline_postgres(env, stack)
        client = login(website)
        check_cross_month(client, '-122.53', '21.00')
        db.execute("UPDATE orders SET product_loss_amount=NULL WHERE id='2-1'")
        db.commit()
        check_cross_month(client, '-110.78', '9.25')
        check_partial_cost(db, client)
        use_order_meta(db, RESHIP)
        check_cross_month(client, '-110.78', '9.25')
        db.execute("UPDATE orders SET is_problem_return=0 WHERE id='2-1'")
        db.commit()
        check_cross_month(client, '-101.53', '0.00')
        db.execute("UPDATE shipping_logs SET status='shipped' WHERE is_reship")
        db.commit()
        check_cross_month(client, '-101.53', '0.00')
        assert not query(client, site=4)['orders']
        data, (record,), (detail,), _, _ = ledger(client, '2027-01', site=4)
        assert data['orders'][0]['parcels'][0]['time_source'] == 'shipping_logs.shipped_at'
        assert data['summary']['profit_cny'] == record['净毛利 CNY'] == str(detail['净毛利 CNY']) == '55.57'
        original = snapshot(db)
        rollback(db)
        migrate(db)
        assert snapshot(db) == original
        check_cross_month(client, '-101.53', '0.00')
        db.execute("UPDATE orders SET meta_data='[]', is_problem_return=1, product_loss_amount=12 WHERE id='2-1'")
        db.commit()
        for month in (MONTH, '2027-01'):
            data, (record,), (detail,), totals, _ = ledger(client, month, site=2, status='incomplete')
            assert data['summary']['verified'] == 0 and data['orders'][0]['return_pending']
            assert '归属待核' in record['待补原因'] and record['净毛利 CNY'] == ''
            assert detail['货损 CNY'] is totals['已核实毛利 CNY'] is None
        print('两种订单结构的跨月退件、货损、出库时间、已知采购和双导出核对通过')
