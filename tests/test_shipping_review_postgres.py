"""Isolated PostgreSQL only. Exercise real scopes and SQL against synthetic rows."""

from datetime import datetime
from types import SimpleNamespace

import pytest
from werkzeug.datastructures import MultiDict

from reconciliation_opening import SQL
from shipping_review import BEIJING
from shipping_review_store import BadFilter, pilot, report, scope
from test_v1_history_postgres import v1pg

NOW = datetime(2026, 12, 18, 11, tzinfo=BEIJING)


def employee(uid=65, name='local', role='user'):
    return SimpleNamespace(id=uid, username=name, role=role, name='Demo', is_authenticated=True)


def config():
    return {
        'users': [65, 66, 67, 10, 11, 18],
        'sites': {
            str(i): {
                'url': f'https://demo-{domain}.invalid',
                'methods': {'dpd:1': 'dpd_home', 'inpost:2': 'inpost_home', 'inpost:3': 'inpost_locker'},
                'warehouses': {'61': {'dpd_home': True}, '62': {'inpost_home': True, 'inpost_locker': True}},
                'cz02': {'account': 'lab', 'warehouse': 62},
            }
            for i, domain in [(61, 'a'), (62, 'b')]
        },
    }


def page(c, user=None, **kwargs):
    user = user or employee()
    return report(c, user, pilot(user, config()), MultiDict({'group': 'all', **kwargs}), NOW)


@pytest.fixture
def demo(v1pg):
    raw = v1pg._raw
    raw.execute(
        """
        INSERT INTO users(id,username,name,role,can_view_shipping,can_manage_inventory,password_hash) VALUES
            (65,'local','Demo','user',true,false,'disabled'),(66,'lead','Demo','admin',true,true,'disabled'),
            (67,'partner','Demo','admin',true,true,'disabled');
        INSERT INTO partner_users(partner_id,user_id) VALUES (61,67);
        INSERT INTO user_site_permissions(user_id,site_id) VALUES (65,61),(66,61),(66,62);
        INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view) VALUES (65,61,true);
        INSERT INTO orders(id,number,woo_id,source,status,date_created,date_created_gmt,
                           warehouse_id,shipping_lines,meta_data,shipping,payment_method,currency,total)
        SELECT '61-'||v, v, v, 'https://demo-a.invalid','processing','2026-12-17T12:00:00',
               '2026-12-17T11:00:00',CASE WHEN v=7 THEN 62 WHEN v=8 THEN NULL ELSE 61 END,
               '[{"method_id":"dpd","instance_id":"1"}]','[]',
               '{"city":"Test","address_1":"Demo 10","postcode":"00000"}','cod','PLN',99
        FROM generate_series(1,9) v;
        INSERT INTO orders(id,number,woo_id,source,status,date_created,warehouse_id)
            VALUES('62-1','1',1,'https://demo-b.invalid','processing','2026-12-17',61),
                  ('61-111','111',111,'https://demo-b.invalid','processing','2026-12-17',61);
        INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,carrier_slug,status,is_reship,is_partial)
        SELECT id,woo_id,source,CASE WHEN id='62-1' THEN ' test-61-1 ' ELSE 'TEST-'||id END,'DpD',
            CASE WHEN id='61-4' THEN 'pending_sync' ELSE 'shipped' END, id='61-2', id='61-3'
        FROM orders WHERE id IN ('61-1','61-2','61-3','61-4','62-1');
        INSERT INTO oms_order_fulfillment_state(order_id,revision,has_shortage,aggregate_status)
            VALUES ('61-5',1,true,'stock_shortage'),('61-6',2,false,'partially_shipped'),('61-9',1,false,'shipped');
        INSERT INTO oms_fulfillments(id,order_id,warehouse_id,revision,status,idempotency_key) VALUES
            ('a','61-6',61,2,'shipped','a'),('b','61-6',62,2,'packed','b'),
            ('c','61-9',61,1,'shipped','c'),('d','61-9',61,0,'superseded','d');
        INSERT INTO oms_shipments(id,fulfillment_id,carrier_slug,tracking_number,status)
            VALUES ('x','c','dpd','test-61-2','shipped'),('y','d','dpd','test-61-3','shipped');
        INSERT INTO external_operations(operation_id,operation_type,idempotency_key,order_id,site_id,
                  request_hash,status,external_evidence)
        VALUES (gen_random_uuid(),'ship_order','op1','61-4',61,'x','failed','{"http_status":400}'),
               (gen_random_uuid(),'ship_order','op2','61-1',61,'x','local_committed',
                   '{"shipment_reconciliation":{"outcome":"verified"}}'),
               (gen_random_uuid(),'ship_order','op3','61-1',62,'x','pending','{}');
    """
    )
    return v1pg


def test_review_scoped_before_duplicate_search_and_pagination(demo):
    result = page(demo)
    rows = {r['oid']: r for r in result['rows']}
    assert set(rows) == {f'61-{v}' for v in [1, 2, 3, 4, 5, 9]}
    assert rows['61-1']['group'] == 'clear' and rows['61-1']['keys'] == []
    assert rows['61-2']['keys'] == ['duplicate', 'reship']
    assert rows['61-2']['related'] == ['61-9'] and rows['61-1']['related'] == []
    assert rows['61-3']['keys'] == ['partial']
    assert rows['61-4']['keys'] == ['rejected'] and not rows['61-4']['log_count']
    assert rows['61-5']['keys'] == ['shortage']
    assert rows['61-9']['keys'] == ['duplicate'] and rows['61-9']['packages'] == 1
    assert result['counts'] == dict(action=5, watch=0, clear=1, all=6)
    assert not result['receipts_available']
    assert page(demo, order='61-2')['rows'][0]['keys'] == ['duplicate', 'reship']
    for oid in ['61-6', '62-1', '61-7', '61-8', '61-111', '61-999']:
        assert page(demo, order=oid)['total'] == 0
    with pytest.raises(BadFilter):
        page(demo, warehouse='62')
    demo.execute('UPDATE oms_warehouse_user_permissions SET can_view=0 WHERE user_id=65')
    with pytest.raises(PermissionError):
        page(demo)


def test_internal_mixed_orders_and_role_exclusions(demo):
    lead = employee(66, 'lead', 'admin')
    rows = {r['oid']: r for r in page(demo, lead)['rows']}
    assert {'partial', 'charge', 'service'} <= set(rows['61-6']['keys'])
    assert rows['61-1']['keys'] == ['duplicate']
    assert 'unassigned' in rows['61-8']['keys']
    assert '61-111' not in rows
    assert page(demo, lead, site='61', order='61-1')['rows'][0]['keys'] == ['duplicate']
    with pytest.raises(PermissionError):
        page(demo, employee(67, 'partner', 'admin'))
    for uid in [10, 11, 18]:
        assert not pilot(employee(uid), config())
    demo.execute("INSERT INTO user_site_exclusions(user_id,site_id) VALUES(65,61)")
    assert not scope(demo, employee(), pilot(employee(), config()))[0]


def test_receipt_revision_survives_replay_identity_conflict_and_missing_source(demo):
    lead = employee(66, 'lead', 'admin')
    raw = demo._raw
    raw.execute((SQL / 'cz02_review_receipts.sql').read_text('utf8'))
    raw.execute(
        """
        UPDATE orders SET shipping_lines='[{"method_id":"inpost","instance_id":"2"}]' WHERE id='61-7';
        INSERT INTO cz02_review_receipts (account_key,warehouse_code,owner_key,receipt_ref,revision,site_order_key,
                     accepted_at,service,status,currency,cod_amount,evidence_ref,dispatch_proof)
        VALUES ('lab','CZ02','huang_biao','REF',2,'61-7','2026-12-17 07:00:01+00','inpost_home','shipped','PLN',99,'ev','proof'),
               ('lab','CZ02','huang_biao','REF',1,'61-7','2026-12-17 07:00:01+00','inpost_home','picking','PLN',99,'ev',NULL),
               ('other','CZ02','huang_biao','ALT',1,'61-5','2026-12-17 07:00:01+00','inpost_home','picking','PLN',99,'ev',NULL);
    """
    )
    for _ in range(10):
        result = page(demo, lead, order='61-7')
        assert result['receipts_available'] and result['total'] == 1
        entry = result['rows'][0]
        assert entry['group'] == 'clear' and '上传时间待核' in entry['evidence'][0]
    raw.execute("ALTER TABLE cz02_review_receipts ADD COLUMN uploaded_at timestamptz")
    raw.execute("UPDATE cz02_review_receipts SET uploaded_at=accepted_at WHERE receipt_ref='REF'")
    assert '计划 12-18' in page(demo, lead, order='61-7')['rows'][0]['evidence'][0]
    assert page(demo, lead, order='61-5')['total'] == 0
    raw.execute(
        "UPDATE cz02_review_receipts SET site_order_key='61-8' WHERE revision=1 AND receipt_ref='REF'"
    )
    for oid in ['61-7', '61-8']:
        assert 'conflict' in page(demo, lead, order=oid)['rows'][0]['keys']
    assert demo.execute("SELECT count(*) FROM cz02_review_receipts").fetchone()[0] == 3


def test_pagination_filters_and_large_queries_do_not_return_partial_totals(demo):
    demo._raw.execute(
        """
        INSERT INTO orders(id,number,woo_id,source,status,date_created,warehouse_id)
        SELECT '61-'||v,v,v,'https://demo-a.invalid','processing','2026-12-16',61
        FROM generate_series(1000,1034) v
    """
    )
    first = page(demo, reason='service')
    second = page(demo, reason='service', page='2')
    assert first['total'] == 35 and first['pages'] == 2 and len(second['rows']) == 5
    assert len({r['oid'] for r in first['rows'] + second['rows']}) == 35
    assert page(demo, reason='service', **{'from': '2026-12-17'})['total'] == 0
    assert page(demo, order='61-1012', **{'from': '2026-12-17'})['total'] == 1
    demo._raw.execute(
        """
        INSERT INTO orders(id,number,woo_id,source,status,date_created,warehouse_id)
        SELECT '61-'||v,v,v,'https://demo-a.invalid','processing','2026-12-16',61
        FROM generate_series(2000,4000) v
    """
    )
    assert page(demo)['too_many'] and page(demo, order='61-2400')['total'] == 1


def test_current_parcels_companion_is_not_double_counted_and_stale_revision_not_shown(demo):
    demo._raw.execute(
        """
        INSERT INTO oms_shipments(id,fulfillment_id,carrier_slug,tracking_number,status)
            VALUES ('p','a','dpd','private-1','shipped'),('q','b','inpost','private-2','label_ready');
        INSERT INTO oms_shipment_fulfillments(shipment_id,fulfillment_id,role)
            VALUES ('p','a','primary'),('p','b','companion');
    """
    )
    lead = employee(66, 'lead', 'admin')
    item = page(demo, lead, order='61-6')['rows'][0]
    assert item['packages'] == 2
    assert {p[2] for p in item['package_details']} == {'已标发货', '面单已生成'}
    assert 'charge' in item['keys'] and 'partial' in item['keys']
    assert 'private' not in str(item) and page(demo, order='61-6')['total'] == 0
    assert page(demo, order='61-9')['rows'][0]['packages'] == 1
