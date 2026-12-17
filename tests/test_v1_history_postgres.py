"""Synthetic V1 fixture. Exercise the actual views, DB wrapper and Flask reader."""
import os
from pathlib import Path

import pytest

from test_legacy_partner_history import call, web


def install(conn):
    sql = (Path(__file__).resolve().parents[1] / 'sql' / 'legacy_partner_visible_orders.sql').read_text('utf-8')
    ddl = sql.split('BEGIN;', 1)[1].rsplit('COMMIT;', 1)[0]
    conn._raw.execute(ddl)
    conn._raw.execute(ddl)


def seed(conn, password='no-login'):
    raw = conn._raw
    for user_id in (10, 11, 18):
        raw.execute("""INSERT INTO users(id,username,name,password_hash,role,can_view_shipping,can_view_reconciliation)
                       VALUES(%s,%s,'demo',%s,'viewer',true,true)""",(user_id, 'history-'+str(user_id), password))
    raw.execute("""
        INSERT INTO sites(id,url,country,consumer_key,consumer_secret) VALUES
            (61,'https://demo-a.invalid','PL','disabled','disabled'),
            (62,'https://demo-b.invalid','CZ','disabled','disabled');
        INSERT INTO warehouses(id,code,name,country) VALUES
            (61,'PL','demo-legacy','PL'), (62,'CZ-02','demo-other','CZ');
        INSERT INTO partners(id,name,code,currency) VALUES (61,'demo partner','poland_jin','PLN');
        INSERT INTO partner_users(partner_id,user_id) VALUES (61,10),(61,11);
        INSERT INTO oms_warehouse_integrations(warehouse_id,inventory_authority,provider)
            VALUES (61,'manual_partner','internal');
        INSERT INTO user_country_permissions(user_id,country)
            VALUES (10,'PL'),(10,'CZ'),(11,'PL'),(11,'CZ'),(18,'CZ'),(18,'HU');
        INSERT INTO legacy_partner_site_grants VALUES
            (10,61,'https://demo-a.invalid',61,'A'), (10,62,'https://demo-b.invalid',61,'B'),
            (11,61,'https://demo-a.invalid',61,'A'), (18,62,'https://demo-b.invalid',61,'B');
        INSERT INTO orders(id,number,warehouse_id,source,date_created,date_created_gmt,created_at,
                           line_items,total,billing,status,currency)
        SELECT v,v,CASE WHEN v='other' THEN 62 WHEN v='b' THEN NULL ELSE 61 END,
           CASE WHEN v='b' THEN 'https://demo-b.invalid' ELSE 'https://demo-a.invalid' END,
           CASE WHEN v='noon' THEN '2026-12-16T12:00:00' ELSE '2026-12-16T11:59:59' END,
           CASE WHEN v='gmt' THEN '2026-12-16T11:00:00' ELSE '2026-12-16T10:59:59' END,
           CASE WHEN v='late' THEN '2026-12-16 11:00:00' ELSE '2026-12-16 10:59:59' END,
           CASE WHEN v='excluded' THEN '[{"sku":"W50K-demo"}]' WHEN v='empty' THEN '[]'
                WHEN v='bad' THEN 'invalid' ELSE '[{"sku":"sample","quantity":1}]' END,
           50,'private-demo','processing','PLN'
        FROM unnest(ARRAY['a','b','other','noon','gmt','late','excluded','empty','bad','mixed','missing','stale','modern']) v;
        INSERT INTO legacy_partner_order_evidence
        SELECT id,CASE WHEN id='b' THEN 62 ELSE 61 END,source,61,61,date_created,date_created_gmt,created_at,
               encode(sha256(convert_to(line_items,'UTF8')),'hex'),'partner_stock','synthetic confirmation'
        FROM orders WHERE source IN ('https://demo-a.invalid','https://demo-b.invalid') AND id<>'missing';
        UPDATE orders SET line_items='[{"sku":"changed"}]' WHERE id='stale';
        INSERT INTO oms_fulfillments(id,order_id,warehouse_id,idempotency_key) VALUES
           ('f1','mixed',61,'demo1'),('f2','mixed',62,'demo2');
        INSERT INTO rec_orders(order_id,data,created_at) VALUES ('modern','{}','2026-12-15');
        INSERT INTO reconciliation_statements(id,partner_id,period_year,period_month,created_at,updated_at,total_orders)
        VALUES (61,61,2026,11,'2026-12-16 10:59:59','2026-12-16 10:59:59',1),
               (62,61,2026,12,'2026-12-16 10:59:59','2026-12-16 10:59:59',2);
        INSERT INTO reconciliation_statement_orders(statement_id,order_id,date_created)
        VALUES (61,'a','2026-12-16T11:59:59'),(62,'a','2026-12-16T11:59:59'),(62,'b','2026-12-16T11:59:59');
    """)


@pytest.fixture
def v1pg():
    if os.getenv('REC_TEST_POSTGRES') != '1':
        pytest.skip('Requires empty isolated loopback test database')
    from scripts.reconciliation_dev import environment
    environment()
    import db_backend
    conn = db_backend.connect()
    try:
        assert conn.execute('SELECT current_database()').fetchone()[0] == 'woo_reconciliation_test_dev'
        assert not conn._raw.autocommit
        for table in ('users','orders','partners','sites'):
            assert not conn.execute('SELECT 1 FROM ' + table + ' LIMIT 1').fetchone()
        install(conn)
        seed(conn)
        yield conn
    finally:
        conn.rollback()
        conn.close()


def test_v1_scoped_access_and_statements(v1pg, web):
    conn = v1pg
    for uid, expected in [(10, ['a','b']), (11, ['a']), (18, ['b'])]:
        rows = conn.execute('SELECT order_id FROM legacy_partner_order_access WHERE user_id=? ORDER BY order_id',(uid,))
        assert [row[0] for row in rows] == expected
        r = call(web,conn,uid,'/api/shipping/pending')
        assert r.status_code == 200 and r.json['total'] == len(expected)
        assert b'private-demo' not in r.data
        assert call(web,conn,uid,'/api/order/other').status_code == 404
        assert call(web,conn,uid,'/api/order/missing').status_code == 404
        assert call(web,conn,uid,'/api/order/a','POST').status_code == 403
        r = call(web,conn,uid,'/api/reconciliation/orders?partner_id=61&year=2026&month=12')
        assert r.json['total'] == (0 if uid==18 else len(expected))
        assert call(web,conn,uid,'/api/reconciliation/orders?partner_id=99').json['total']==0
        assert call(web,conn,uid,'/api/reconciliation/statements/62').status_code == (200 if uid==10 else 404)
    assert call(web,conn,11,'/api/reconciliation/statements/61/snapshot-orders').json['count']==1
    conn.execute("INSERT INTO user_site_exclusions(user_id,site_id) VALUES(11,61)")
    assert call(web,conn,11,'/api/order/a').status_code == 404
    assert call(web,conn,11,'/api/reconciliation/statements/61').status_code == 404
    conn.execute("UPDATE users SET can_view_shipping=false WHERE id=10")
    assert call(web,conn,10,'/api/shipping/pending').json['total']==0
    conn.execute("DELETE FROM partner_users WHERE user_id=10")
    assert call(web,conn,10,'/api/order/a').status_code == 404
    assert call(web,conn,18,'/api/order/b').status_code == 200
    conn.execute("INSERT INTO inv_warehouse_ext(warehouse_id,ownership_type) VALUES(61,'self')")
    assert call(web,conn,18,'/api/order/b').status_code == 404


def test_reviewed_summary_never_grants_missing_or_other_site_rows(v1pg, web):
    conn = v1pg
    path = '/api/reconciliation/statements/62'
    conn.execute("UPDATE reconciliation_statements SET total_orders=1 WHERE id=62")
    assert call(web,conn,10,path).status_code == 404
    # Header has one successful order while there are two saved rows.
    for uid, details in ((10,True),(11,False)):
        conn._raw.execute("""INSERT INTO legacy_partner_statement_evidence
            SELECT %s,statement_id,partner_id,header_sha256,rows_sha256,snapshot_rows,%s,'reviewed'
            FROM legacy_partner_statement_manifest WHERE statement_id=62""",(uid,details))
    assert call(web,conn,10,path).json['total_orders']==1
    assert call(web,conn,10,path+'/snapshot-orders').json['count']==2
    assert call(web,conn,11,path).json['snapshot_count'] is None
    assert call(web,conn,11,path+'/snapshot-orders').status_code==404
    assert call(web,conn,11,'/api/order/b').status_code==404
    conn.execute("UPDATE reconciliation_statement_orders SET total_at_gen=51 WHERE statement_id=62")
    assert call(web,conn,10,path).status_code == call(web,conn,11,path).status_code == 404
    conn.execute("DELETE FROM reconciliation_statement_orders WHERE statement_id=61")
    old = '/api/reconciliation/statements/61'
    assert call(web,conn,10,old).status_code == 404
    conn._raw.execute("""INSERT INTO legacy_partner_statement_evidence
        SELECT 10,statement_id,partner_id,header_sha256,rows_sha256,snapshot_rows,false,'reviewed'
        FROM legacy_partner_statement_manifest WHERE statement_id=61""")
    assert call(web,conn,10,old).status_code == 200
    assert call(web,conn,10,old+'/snapshot-orders').status_code == 404
    conn.execute("UPDATE reconciliation_statements SET total_net_pln=99 WHERE id=61")
    assert call(web,conn,10,old).status_code == 404


def test_market_never_substitutes_for_stock_or_an_existing_user_grant(v1pg, web):
    conn = v1pg
    # Account 18 has CZ and HU market access but no PL permission. Even
    # erroneous approval for the PL site cannot give it the PL order.
    conn.execute("""INSERT INTO legacy_partner_site_grants VALUES
                    (18,61,'https://demo-a.invalid',61,'synthetic wrong market')""")
    assert call(web,conn,18,'/api/order/a').status_code==404
    assert call(web,conn,18,'/api/order/b').status_code==200
    # Other users with country access cannot inherit this site's frozen list.
    assert call(web,conn,11,'/api/order/b').status_code==404
    conn.execute("UPDATE sites SET country='HU' WHERE id=62")
    assert call(web,conn,18,'/api/order/b').status_code==200
    assert call(web,conn,10,'/api/order/b').status_code==404
    conn.execute("UPDATE orders SET warehouse_id=62 WHERE id='b'")
    assert call(web,conn,18,'/api/order/b').status_code==404
    conn.execute("UPDATE legacy_partner_order_evidence SET warehouse_id=62 WHERE order_id='b'")
    assert call(web,conn,18,'/api/order/b').status_code==404
    conn.execute("INSERT INTO warehouses(id,code,name,country) VALUES(63,'HU','self-stock','HU')")
    conn.execute("UPDATE orders SET warehouse_id=63 WHERE id='b'")
    conn.execute("UPDATE legacy_partner_order_evidence SET warehouse_id=63 WHERE order_id='b'")
    assert call(web,conn,18,'/api/order/b').status_code==404
