"""Requires a disposable loopback-only PostgreSQL 17 cluster, never production.
The test runner must restore the accepted schema (without data), set up roles and
a synthetic #11 warehouse, then run migration.sql twice. See README.
"""
from concurrent.futures import ThreadPoolExecutor
import datetime as dt
import os
from pathlib import Path
import sys
import unittest

from flask import Flask, session
import psycopg
from psycopg.rows import dict_row
from psycopg import errors
import core as c
import sync
from test_core import REF, INV, TRACE, WAY, NOW

D = Path(__file__).parent
SQL = """
INSERT INTO public.sites(id,url,consumer_key,consumer_secret,country,api_status)
 VALUES (7,'https://example.invalid','dummy','dummy','PL','ok');
INSERT INTO public.users(id,username,password_hash,can_view_reconciliation)
 VALUES(10,'u10','dummy',true),(11,'u11','dummy',true),(18,'u18','dummy',false),(42,'inside','dummy',true);
INSERT INTO public.user_country_permissions(user_id,country) VALUES (10,'PL'),(11,'PL'),(18,'PL');
INSERT INTO public.partners(id,name) VALUES(1,'fixture');
INSERT INTO public.partner_users(partner_id,user_id) VALUES(1,10),(1,11);
INSERT INTO public.reconciliation_statements(id,partner_id,period_year,period_month)
 VALUES(71,1,2026,10),(72,1,2026,12);
INSERT INTO public.orders(id,woo_id,number,source,date_created,status)
 SELECT '7-'||n,n,(n+101)::text,'https://example.invalid','2026-12-16 08:00:00','processing'
 FROM generate_series(101,111) AS n;
INSERT INTO public.orders(id,woo_id,number,source,date_created,status)
 VALUES('7-99',99,'99','https://example.invalid','2026-10-10 01:00:00','completed'),
       ('7-88',88,'88','https://example.invalid','2026-12-16 12:00:00','completed');
INSERT INTO public.shipping_logs(order_id,woo_order_id,source,tracking_number,carrier_slug)
 VALUES('7-99',99,'https://example.invalid','old','dpd');
INSERT INTO public.reconciliation_statement_orders(statement_id,order_id) VALUES(71,'7-99');
INSERT INTO public.orders_archive(id,woo_id,number,source,date_created,status,warehouse_id)
 VALUES('7-75',75,'75','https://example.invalid','2026-10-02 08:00:00','completed',1);
INSERT INTO public.reconciliation_statement_orders(statement_id,order_id) VALUES(71,'7-75');
INSERT INTO public.orders(id,woo_id,number,source,date_created,status)
 VALUES('9-87',87,'87','https://retired.invalid','2026-10-03 08:00:00','completed');
INSERT INTO public.reconciliation_statement_orders(statement_id,order_id) VALUES(71,'9-87');
INSERT INTO phase1a.prefixes VALUES('example',7,'example.invalid');
"""
T = '2026-12-18 08:30:00+08:00'


def args(n, way=WAY, status='60'):
    return (7,'7-'+str(n),'example'+str(n),way,dt.datetime.fromisoformat(T),status,'已发货',T,way,n)


def connect():
    cfg = {k:os.getenv('PG'+k.upper()) for k in ['host','port','user','password']}
    if cfg['host']!='127.0.0.1' or not cfg['password'] or int(cfg['port'])<10000 or os.environ.get('CZ02_TEST_DB')!='synthetic':
        raise RuntimeError('isolated test harness only')
    db=psycopg.connect(**cfg,dbname='postgres',autocommit=True,row_factory=dict_row)
    if db.execute('show fsync').fetchone()['fsync']!='off':
        raise ValueError('not the synthetic cluster')
    return db


def issue(a):
    with connect() as db:
        db.execute('set role phase1a_ingest')
        return db.execute(sync.UPSERT,a).fetchone()['result']


@unittest.skipUnless(os.getenv('CZ02_TEST_DB')=='synthetic','requires a disposable PostgreSQL schema')
class DatabaseTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.db=connect()
        cls.db.execute(SQL)
        cls.rollback='\n'.join(l for l in (D/'rollback.sql').read_text('utf8').splitlines() if not l.startswith('\\'))

    @classmethod
    def tearDownClass(cls):
        cls.db.close()

    def test_01_gates(self):
        self.assertEqual(self.db.execute('select allow_status_name,enabled,app_verified from phase1a.settings').fetchone(),
                         dict(allow_status_name=True,enabled=False,app_verified=False))
        self.assertEqual(self.db.execute('select source_zone from phase1a.settings').fetchone()['source_zone'],
                         'Asia/Shanghai')
        self.assertEqual(issue(args(101)),'not_approved')
        self.db.execute("update phase1a.settings set enabled=true,app_verified=true")
        self.assertEqual(issue(args(101,status='5')),'unverified')
        self.assertEqual(issue(args(101,status='')),'unverified')
        self.assertEqual(issue(args(101,way='1'*23)),'unverified')
        with connect() as db:
            db.execute('set role phase1a_ingest')
            with self.assertRaises(errors.InsufficientPrivilege):
                db.execute("update orders set status='shipped'")
            with self.assertRaises(errors.InsufficientPrivilege):
                db.execute('select billing from orders')

    def test_02_worker(self):
        with connect() as db:
            db.execute('set role phase1a_ingest')
            keys={'example':7}
            window=(c.START,NOW.date())
            with db.transaction():
                db.execute('set transaction read only')
                self.assertTrue(db.execute(sync.SITES).fetchall())
                refs,orders=sync.scan(db,keys,window,[])
                raw=dict(INV,outboundTime='2026-12-18 08:30:00')
                del raw['status']
                before=sync.plan(db,keys,refs,orders,[raw],[TRACE],NOW,None,True,window,True)
                item=next(d for d in before if d['ref']==REF)
                self.assertEqual(item['reasons'],[])
            self.assertEqual(sync.save(db,item),'inserted')
            self.assertEqual(sync.save(db,item),'unchanged')
            refs,orders=sync.scan(db,keys,window,[])
            after=sync.plan(db,keys,refs,orders,[INV],[TRACE],NOW,None,False,window,True)
            self.assertEqual(next(d for d in after if d['ref']==REF)['reasons'],['unchanged'])
        log=self.db.execute("select * from shipping_logs where order_id='7-101'").fetchone()
        self.assertEqual((log['carrier_slug'],log['status'],log['shipped_at']),('inpost','shipped','2026-12-18 00:30:00'))
        row=self.db.execute("select * from orders where id='7-101'").fetchone()
        self.assertEqual((row['warehouse_id'],row['status']),(11,'processing'))

    def test_03_races(self):
        with ThreadPoolExecutor(2) as pool:
            self.assertCountEqual(pool.map(issue,[args(102,'2'*24)]*2), ['inserted','unchanged'])
            self.assertCountEqual(pool.map(issue,[args(103,'3'*24),args(104,'3'*24)]), ['inserted','conflict'])
        self.assertEqual(issue(args(101,'4'*24)),'conflict')
        self.assertEqual(issue(args(105,WAY)),'conflict')

    def test_04_exact_match(self):
        self.db.execute("update orders set number='105' where id='7-106'")
        self.assertEqual(issue(args(105,'5'*24)),'order_hold')
        self.db.execute("update orders set warehouse_id=1 where id='7-107'")
        self.assertEqual(issue(args(107,'6'*24)),'order_hold')
        self.db.execute("update orders set status='cancelled' where id='7-108'")
        self.assertEqual(issue(args(108,'7'*24)),'order_hold')
        self.db.execute("insert into oms_fulfillments(id,order_id,warehouse_id,idempotency_key) values('f','7-109',10,'f')")
        self.assertEqual(issue(args(109,'8'*24)),'order_hold')
        self.db.execute("insert into reconciliation_statement_orders(statement_id,order_id) values(72,'7-110')")
        self.assertEqual(issue(args(110,'9'*24)),'order_hold')
        a=list(args(111,'0'*24))
        a[2]='example212'
        self.assertEqual(issue(a),'inserted')

    def test_05_web_and_sql(self):
        import legacy_partner_scope as scope
        from db_backend import PgCompatConnection
        from types import SimpleNamespace
        app=Flask(__name__)
        app.secret_key='fixture'
        self.db.execute("grant select on all tables in schema public to woo_analysis_app")
        for uid in (10,11,18,42):
            with app.test_request_context('/orders'), connect() as db:
                session['_user_id']=str(uid)
                db.execute('set session authorization woo_analysis_app')
                db.row_factory=psycopg.rows.tuple_row
                db.autocommit=False
                pg=PgCompatConnection(None,db)
                visible=uid==42
                for q in ["SELECT count(*) FROM orders WHERE warehouse_id=11",
                          "SELECT count(*) FROM shipping_logs WHERE carrier_slug='inpost'",
                          "SELECT count(*) FROM phase1a_partner_orders WHERE warehouse_id=11",
                          "SELECT count(*) FROM orders o JOIN shipping_logs l ON l.order_id=o.id WHERE l.tracking_number=?"]:
                    result=pg.execute(q,(WAY,) if '?' in q else ()).fetchone()[0]
                    self.assertEqual(bool(result),visible and 'partner_orders' not in q)
                self.assertEqual(pg.execute("SELECT count(*) FROM shipping_logs WHERE tracking_number='old'").fetchone()[0],1)
                self.assertEqual(pg.execute("SELECT count(*) FROM orders WHERE id='7-88'").fetchone()[0],int(visible))
                self.assertEqual(pg.execute('SELECT count(*) FROM reconciliation_statements').fetchone()[0],
                                 {10:1,11:1,18:0,42:2}[uid])
                if not visible:
                    self.assertEqual(pg.execute('SELECT count(*) FROM reconciliation_statement_orders').fetchone()[0],
                                     0 if uid==18 else 2)
                    with self.assertRaises(errors.InsufficientPrivilege):
                        pg.execute('SELECT * FROM public.shipping_logs')
                    db.rollback()
                    self.assertFalse(scope.phase1a_read_path('/api/sales-board/exports',SimpleNamespace(id=uid)))
                    with self.assertRaises(PermissionError):
                        pg.execute("DELETE FROM orders")
                db.rollback()
                self.assertEqual(db.execute("select current_user").fetchone()[0],'woo_analysis_app')

    def test_06_rollback_preserves_manual(self):
        self.db.execute("update shipping_logs set completed_at='change' where order_id='7-101'")
        with self.assertRaises(errors.RaiseException):
            self.db.execute(self.rollback)
        self.db.execute('rollback')
        self.assertFalse(self.db.execute("select enabled from phase1a.settings").fetchone()['enabled'])
        self.assertEqual(self.db.execute("select count(*) n from phase1a.receipts").fetchone()['n'],4)
        self.db.execute("update shipping_logs set completed_at=NULL where order_id='7-101'")
        for _ in range(2):
            self.db.execute(self.rollback)
        self.assertEqual(self.db.execute("select tracking_number from shipping_logs").fetchall(),[{'tracking_number':'old'}])
        self.assertIsNone(self.db.execute("select warehouse_id from orders where id='7-101'").fetchone()['warehouse_id'])
        self.assertFalse(self.db.execute("select * from legacy_partner_visible_orders where id='7-101'").fetchall())
        for t in ['order_notification_jobs','external_operations','oms_shipments']:
            self.assertFalse(self.db.execute('select 1 from '+t).fetchall())

    def test_07_cli_dry_apply_rerun(self):
        from unittest.mock import patch
        import tempfile
        from io import StringIO
        from contextlib import redirect_stdout
        import json
        self.db.execute("insert into orders(id,source,number,woo_id,status,date_created) values"
                        "('7-600','https://example.invalid','600',600,'processing','2026-12-17')")
        self.db.execute("update phase1a.settings set enabled=true")
        self.db.execute("create role sandbox_runner login inherit")
        self.db.execute("grant phase1a_ingest to sandbox_runner with inherit true")
        self.db.execute(psycopg.sql.SQL("alter role sandbox_runner password {}").format(
            psycopg.sql.Literal(os.environ['PGPASSWORD'])))
        with tempfile.TemporaryDirectory() as tmp:
            base=Path(tmp)
            (base/'database').write_text("host=127.0.0.1 port="+os.environ['PGPORT']+
                                         " user=sandbox_runner dbname=postgres")
            (base/'salt').write_text('fixture')
            (base/'cfg.csv').write_text("site_id,domain,prefix,approved\n7,example.invalid,example,YES\n")
            cmd=['sync.py','--credentials',tmp,'--mapping',str(base/'cfg.csv'),'--day','2026-12-18']
            def call(path,refs,salt):
                self.assertIn('example600',refs)
                if path==c.STATUS:
                    return [dict(INV,invoiceCode='example600',pickCode='5'*24)]
                self.assertEqual(path,c.TRACKS)
                return [dict(TRACE,orderNo='example600',expressNo='5'*24)]
            real=c.dt.datetime
            class FixedClock(real):
                @classmethod
                def now(cls,tz=None):
                    return NOW.astimezone(tz)
            for args_,expected in (([], 'eligible'),(['--apply'],'inserted'),(['--apply'],'unchanged')):
                stream=StringIO()
                with patch.object(c,'request',side_effect=call), patch.object(sys,'argv',cmd+args_), \
                        patch.object(dt,'datetime',FixedClock),redirect_stdout(stream):
                    self.assertEqual(sync.main(),0)
                self.assertEqual(json.loads(stream.getvalue())['outcomes'][expected],1)
                if not args_:
                    self.assertEqual(self.db.execute('select count(*) n from phase1a.receipts').fetchone()['n'],0)
        self.db.execute(self.rollback)


if __name__=='__main__':
    unittest.main()
