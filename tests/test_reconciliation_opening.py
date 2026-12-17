"""All data synthetic. No warehouse credentials, contacts or external actions."""
from copy import deepcopy
from decimal import Decimal

import pytest

from reconciliation_opening import SQL, cancellation_preview, cz02_book, summarize
from test_partner_statement_sources import db, order, assign, parcel, snapshot
from test_partner_statement_packing_units import unit_rule
from test_v1_history_postgres import v1pg


def receipt(**changes):
    row = dict(account_key='synthetic',receipt_ref='demo',warehouse_code='CZ02',owner_key='huang_biao',
               site_order_key='31-10',revision=1,evidence_ref='signed-review',currency='PLN',
               status='picking',cod_amount='8.45',accepted_at='2026-12-17T07:00:00Z',service='inpost_home')
    return {**row,**changes}


def test_accounted_separately_and_without_guessing_payment():
    first = receipt()
    current = receipt(revision=2, status='shipped', cod_amount='12.31')
    other = receipt(receipt_ref='other',site_order_key='32-10',status='delivered',service='inpost_locker',
                    dispatch_proof='warehouse proof',accepted_at='2026-12-17T15:00:01+08:00')
    value = cz02_book([first,current,current,other])
    assert value['records']==2 and value['expected']==Decimal('20.76')
    assert value['counts']['after_cutoff']==1 and value['counts']['dispatch_proven']==1
    assert value['counts']['has_remittance_proof']==0
    assert value['services']=={'inpost_home':1,'inpost_locker':1}
    assert value['counts']['pending']==1
    assert cz02_book([current,other,first])==value


@pytest.mark.parametrize('bad',[dict(warehouse_code='HU01'),dict(owner_key='other'),dict(currency='CZK'),
    dict(evidence_ref=''),dict(accepted_at='2026-12-17 13:44:56'),dict(cod_amount=-1)])
def test_bad_receipt_is_not_a_receivable(bad):
    with pytest.raises(ValueError):
        cz02_book([receipt(**bad)])


def test_superseded_receipt_conflict_cannot_depend_on_query_order():
    with pytest.raises(ValueError):
        cz02_book([receipt(revision=2), receipt(), receipt(cod_amount=77)])
    with pytest.raises(ValueError):
        cz02_book([receipt(evidence_ref='  ')])


def test_only_latest_statement_revision_affects_review(db):
    from reconciliation_opening import pending_statement_ids
    db.executescript("""
        INSERT INTO reconciliation_statements(id,partner_id,period_year,period_month)
          VALUES (101,1,2026,9),(102,1,2026,10),(103,1,2026,11),(104,2,2026,11);
        INSERT INTO reconciliation_statement_versions
          (statement_id,revision,summary_json,lines_json,fees_json,previous_json,created_at,settlement_ready,pending_orders)
          SELECT id,1,'{}','[]','[]','{}','2026-12-17',0,1 FROM reconciliation_statements;
        INSERT INTO reconciliation_statement_versions
          (statement_id,revision,summary_json,lines_json,fees_json,previous_json,created_at,settlement_ready,pending_orders)
          VALUES(103,2,'{}','[]','[]','{}','2026-12-17',1,0);
    """)
    assert pending_statement_ids(db,1) == {102}
    assert pending_statement_ids(db,2) == {104}


def test_conflicting_revision_two_references_and_unknown_service():
    with pytest.raises(ValueError):
        cz02_book([receipt(),receipt(cod_amount='5')])
    with pytest.raises(ValueError):
        cz02_book([receipt(),receipt(site_order_key='different',revision=2)])
    test=cz02_book([receipt(),receipt(receipt_ref='another'),
                    receipt(receipt_ref='no-service',site_order_key='3',service='unknown')])
    assert test['counts']['pending']==3 and test['expected']==0


def test_legacy_september_shipment_not_rebilled_october(db):
    unit_rule(db)
    for oid, stamp in [('s','2026-09-30 23:59:59'),('o','2026-10-01 00:00:00')]:
        order(db,oid,date=stamp,items=[{'id':11,'name':'test','quantity':1,'total':'10'}])
        line=assign(db,oid,11,10)
        parcel(db,oid,'ship-'+oid,[line],date='2026-10-03')
    value=snapshot(db,month=10)
    assert [line['order_id'] for line in value['service_lines']]==['o']
    assert value['settlement']['packing_fee_cny']==10


def test_unconfirmed_post_cutover_loss_never_offsets_money(db):
    order(db,warehouse=1,date='2026-10-05',returned=True,loss=27)
    value=snapshot(db,month=10)['settlement']
    assert not value['ready'] and value['unresolved_loss_excluded']==27
    assert value['partner_profit']==value['our_receivable']==value['net']==0


def test_projection_is_nonmutating_and_rejects_a_new_order():
    assert summarize([dict(period='?',bucket='invalid_date',orders=2)])['invalid_dates']==2
    source=[dict(period='prior',bucket='cancel_preview',country='AU',orders=1,crossed=0,
                 review_orders=[dict(id='123',status='pending',local_date='2026-09-30')])]
    before=deepcopy(source)
    assert summarize(source)['cancellations'][0]['proposed']=='cancelled'
    assert source==before
    with pytest.raises(ValueError):
        cancellation_preview(source*2)
    source[0]['review_orders'][0]['local_date']='2026-10-01'
    with pytest.raises(ValueError):
        cancellation_preview(source)


def test_postgres_all_markets_and_warehouse_ownership(v1pg):
    c=v1pg
    c._raw.execute((SQL/'cz02_review_receipts.sql').read_text('utf-8'))
    c._raw.execute((SQL/'cz02_review_receipts.sql').read_text('utf-8'))
    c._raw.execute("""INSERT INTO cz02_review_receipts
        (account_key,receipt_ref,warehouse_code,owner_key,site_order_key,revision,evidence_ref,currency,status,cod_amount,accepted_at,service)
        VALUES ('demo','one','CZ02','huang_biao','61-order',1,'demo','PLN','picking',13,'2026-12-17 07:00:01+00','inpost_home');
        INSERT INTO sites(id,url,country,consumer_key,consumer_secret) VALUES (63,'https://demo-au.invalid','AU','disabled','disabled');
        INSERT INTO orders(id,number,source,status,date_created,date_created_gmt,total,shipping_total,currency,line_items)
        SELECT '63-'||v,v,'https://demo-au.invalid','processing','2026-09-30T23:59:59','2026-09-30T13:59:59',18,1,'AUD','[]'
        FROM unnest(ARRAY['one','paid','trace','started','before']) v;
        UPDATE orders SET date_paid='2026-09-30' WHERE id='63-paid';
        UPDATE orders SET meta_data='[{"key":"_tracking_number","value":"123"}]' WHERE id='63-trace';
        UPDATE orders SET date_created='2026-10-01T00:00:00' WHERE id='63-started';
        INSERT INTO orders(id,number,source,status,date_created,total,shipping_total,currency,line_items,delivery_confirmed)
        SELECT '61-'||v,v,'https://demo-a.invalid','completed','2026-10-02T12:00:00',100,10,'PLN','[{"name":"hifancy"}]',true
        FROM unnest(ARRAY['1','2','3','4']) v;
        UPDATE orders SET warehouse_id=62 WHERE id='61-2';
        UPDATE orders SET is_undelivered=true, shipping_loss_amount=18 WHERE id='61-3';
        UPDATE orders SET status='processing',delivery_confirmed=false WHERE id='61-4';
        INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,carrier_slug,shipped_by,shipped_at,status)
        SELECT id,CASE WHEN id='63-before' THEN 9 ELSE number::bigint END,source,'synthetic-'||id,'test',10,'2026-10-03 12:00:00','shipped'
        FROM orders WHERE id LIKE '61-%' OR id='63-before';
    """)
    # The fixture already has an active transaction. Execute the exact page query.
    from reconciliation_opening import read_rows
    r=read_rows(c)
    assert r['cz02']['expected']==13
    month=next(x for x in r['months'] if x['month']=='2026-10')
    assert month['basis']==90 and month['eligible']==1 and month['unverified']==1
    assert month['loss']==18 and month['incidents']==1
    assert dict((i['id'],i['proposed']) for i in r['cancellations'])=={
        '63-one':'cancelled','63-paid':'processing','63-trace':'processing'}
    assert c.execute("SELECT status FROM orders WHERE id='63-one'").fetchone()[0]=='processing'
