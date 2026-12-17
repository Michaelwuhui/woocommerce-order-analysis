"""Synthetic orders only. Exercise the public bill builder and frozen read path."""
import json

import pytest

from partner_statement_sources import build_snapshot, read_version, save_version
from test_partner_statement_packing_units import unit_rule
from test_partner_statement_sources import assign, db, order, parcel, snapshot


NOON = '2026-12-16T12:00:00'


def never_cost(*args):
    pytest.fail('A non-partner or unverified source reached the cost lookup')


def test_legacy_import_needs_a_reviewed_record(db):
    order(db, warehouse=1, date='2026-12-16 10:10:10')
    db.executescript("""CREATE TABLE legacy_partner_order_evidence(order_id TEXT,partner_id INTEGER);
                      CREATE VIEW legacy_partner_visible_orders AS SELECT * FROM orders;""")
    no_goods(snapshot(db, month=12, lookup=never_cost))
    db.execute("INSERT INTO legacy_partner_order_evidence VALUES('o1',1)")
    assert snapshot(db, month=12)['settlement']['partner_profit'] == 60
    db.execute("""UPDATE orders SET line_items=replace(line_items, 'Item A', 'WGA 50')""")
    no_goods(snapshot(db, month=12, lookup=never_cost))


def no_goods(value):
    assert value['restricted_scope'] is True
    s = value['settlement']
    assert not s['ready'] and s['pending_orders'] == 1
    assert s['cost_recovery'] == s['partner_profit'] == s['our_receivable'] == s['net'] == 0


def external(db, code='synthetic-other', country='PL'):
    db.execute('INSERT INTO warehouses VALUES (20,?,?,?)', (code, 'PRIVATE-WAREHOUSE', country))


def proof(db, mode='partner_stock', **extra):
    data = dict(order_id='o1', line_item_id='11', quantity=1, product_id=101,
                variation_id=0, mode=mode, evidence='synthetic receipt')
    data.update(extra)
    db.execute("INSERT INTO rec_objects(id,kind,data,created_at) VALUES(?,?,?,?)",
               (mode, 'legacy_product_source', json.dumps(data), NOON))


@pytest.mark.parametrize('stamp,allowed', [
    ('2026-12-16 11:59:59', True), (NOON, False), ('2026-12-16', False),
    ('2026-12-16T10:59:59Z', True), ('2026-12-16T11:00:00Z', False),
    ('2026-12-16T13:00:00+02:00', False), ('2026-12-17 08:00:00', False),
])
def test_warsaw_cutover_disables_only_the_old_no_oms_convention(db, stamp, allowed):
    order(db, date=stamp)
    value = snapshot(db, month=12)
    if allowed:
        assert value['settlement']['partner_profit'] == 60
        assert '历史合伙人' in value['source_lines'][0]['source_basis']
    else:
        no_goods(value)


def test_gmt_precedes_site_clock_and_country_access_cannot_establish_legacy_rights(db):
    order(db, date='2026-12-16 05:00:00')
    db.execute('ALTER TABLE orders ADD COLUMN date_created_gmt TEXT')
    db.execute("UPDATE orders SET date_created_gmt='2026-12-16T11:00:00'")
    no_goods(snapshot(db, month=12, lookup=never_cost))
    db.execute("UPDATE orders SET date_created_gmt='2026-12-16T10:59:59'")
    assert snapshot(db, month=12)['settlement']['cost_recovery'] == 80
    db.execute('CREATE TABLE partner_sites(partner_id INTEGER, site_id INTEGER)')
    no_goods(snapshot(db, month=12, lookup=never_cost))


@pytest.mark.parametrize('mode', ['contract','actual'])
@pytest.mark.parametrize('warehouse,country', [
    ('synthetic-factory','PL'), ('synthetic-CZ','CZ'), ('PL','CZ'), ('','PL'), (None,'PL'),
])
def test_foreign_or_unidentified_warehouse_cannot_gain_rights_by_site_name_or_proof(db, mode, warehouse, country):
    external(db, warehouse, country)
    order(db, warehouse=1, date=NOON)
    assign(db, 'o1', 11, 20)
    assign(db, 'o1', 12, 999)
    proof(db)
    value = snapshot(db, month=12, mode=mode, lookup=never_cost)
    no_goods(value)
    assert 'PRIVATE-WAREHOUSE' not in json.dumps(value)


def test_legacy_code_and_contradictory_warehouse_ownership(db):
    db.execute("UPDATE warehouses SET code='波兰仓库' WHERE id=1")
    order(db, date=NOON, warehouse=1)
    no_goods(snapshot(db, month=12, lookup=never_cost))
    assign(db, 'o1', 11, 1)
    assign(db, 'o1', 12, 1)
    assert snapshot(db, month=12)['settlement']['partner_profit'] == 60
    db.executescript("""
        CREATE TABLE inv_warehouse_ext(warehouse_id INTEGER, ownership_type TEXT, partner_id INTEGER);
        INSERT INTO inv_warehouse_ext VALUES(1,'partner',88);
    """)
    no_goods(snapshot(db, month=12, lookup=never_cost))
    db.execute("UPDATE inv_warehouse_ext SET ownership_type='self', partner_id=1")
    no_goods(snapshot(db, month=12, lookup=never_cost))


@pytest.mark.parametrize('mode,cost,profit', [('actual',40,30), ('contract',50,25)])
def test_mixed_part_uses_exact_quantity_and_does_not_export_foreign_cart(db, mode, cost, profit):
    external(db)
    order(db, date=NOON, items=[
        {'id':11, 'product_id':101, 'name':'Shared', 'quantity':3, 'total':'300'},
        {'id':12, 'product_id':102, 'name':'PRIVATE-SKU', 'quantity':1, 'total':'5432'},
    ])
    assign(db,'o1',11,1)
    assign(db,'o1',11,20,2)
    assign(db,'o1',12,20)
    partner = dict(db.execute('SELECT * FROM partners').fetchone())
    business = {'total_net_pln':5732, 'total_gross_pln':5757, 'by_product':[{'label':'PRIVATE-SKU'}]}
    seen = []
    def lookup(name, site, warehouse, day):
        seen.append((name, warehouse))
        return {'unit_cost':40}
    value = build_snapshot(db, partner, 2026, 12, mode, business, lookup)
    s = value['settlement']
    assert value['restricted_scope'] is True
    assert (s['net'], s['cost_recovery'], s['partner_profit']) == (100, cost, profit)
    assert seen == [('Shared',1)] and s['pending_orders'] == 1 and not s['ready']
    assert value['groups'][0]['quantity'] == 1
    save_version(db, 88, value, 1)
    assert read_version(db, 88)['restricted_scope'] is True
    frozen = json.dumps(read_version(db, 88, details=True))
    assert not any(token in frozen for token in ('PRIVATE-', '5732', '5757', '5432'))
    db.execute('UPDATE orders SET total=total+77')
    no_goods(snapshot(db, month=12, mode=mode, lookup=never_cost))


@pytest.mark.parametrize('issue', ['superseded','empty','partial','excess','cross_order','duplicate','wrong_product'])
def test_oms_inconsistency_never_reverts_to_order_warehouse(db, issue):
    item = {'id':11,'name':'Shared','quantity':2,'product_id':101,'total':'200'}
    order(db, warehouse=1, date=NOON, items=[item])
    assign(db, 'o1', 11, 1, 2)
    if issue == 'duplicate':
        db.execute('UPDATE orders SET total=425,line_items=?', (json.dumps([item,item]),))
    elif issue == 'cross_order':
        db.execute("ALTER TABLE oms_order_items ADD COLUMN order_id TEXT DEFAULT 'another'")
    elif issue == 'wrong_product':
        db.execute("ALTER TABLE oms_order_items ADD COLUMN wc_product_id INTEGER DEFAULT 999")
    else:
        db.execute({'superseded':"UPDATE oms_fulfillments SET status='superseded'",
                    'empty':'DELETE FROM oms_fulfillment_items',
                    'partial':'UPDATE oms_fulfillment_items SET allocated_qty=1,fulfilled_qty=1',
                    'excess':'UPDATE oms_fulfillment_items SET allocated_qty=3,fulfilled_qty=3'}[issue])
    proof(db, quantity=2)
    no_goods(snapshot(db, month=12, lookup=never_cost))


@pytest.mark.parametrize('unit', [False, True])
@pytest.mark.parametrize('table', ['rec_orders','rec_sources','rec_entries','rec_actions'])
def test_modern_rights_exclude_goods_and_next_month_parcel(db, unit, table):
    order(db, date=NOON)
    assign(db,'o1',11,1)
    transit = assign(db,'o1',12,10)
    parcel(db,'o1','sent',[transit],date='2027-01-02')
    if unit:
        unit_rule(db)
    db.execute(f'CREATE TABLE {table}(order_id TEXT, kind TEXT)')
    db.execute(f"INSERT INTO {table} VALUES('o1','economic_recognized')")
    no_goods(snapshot(db, month=12, lookup=never_cost))
    partner = dict(db.execute('SELECT * FROM partners').fetchone())
    value = build_snapshot(db, partner, 2027, 1, 'actual', {}, never_cost)
    assert value['restricted_scope'] is True
    assert value['settlement']['packing_fee_cny'] == 0 and not value['service_lines']
    db.execute(f"UPDATE {table} SET order_id='unrelated'")
    assert build_snapshot(db, partner, 2027, 1, 'actual', {}, never_cost)['settlement']['packing_fee_cny'] == (10 if unit else 20)


def test_old_recognized_order_and_frozen_copy_are_independent(db):
    order(db, warehouse=1)
    original = snapshot(db)
    assert original['restricted_scope'] is False
    save_version(db, 21, original, 1)
    db.executescript("CREATE TABLE rec_entries(order_id TEXT); INSERT INTO rec_entries VALUES('o1');")
    no_goods(snapshot(db, lookup=never_cost))
    assert read_version(db, 21, details=True)['settlement'] == original['settlement']


@pytest.mark.parametrize('unit', [False, True])
def test_parcel_cannot_be_reassigned_by_manual_classification_or_foreign_proof(db, unit):
    if unit:
        unit_rule(db)
    external(db)
    order(db, date=NOON)
    item = assign(db,'o1',11,20)
    parcel(db,'o1','sent',[item],primary=20,date='2026-12-17')
    proof(db, 'transit_service')
    assert not snapshot(db, month=12)['service_lines']
    with pytest.raises(ValueError, match='范围外'):
        snapshot(db, month=12, decisions={'sent':{'reason':'ordinary','evidence':'manual'}})
    with pytest.raises(ValueError, match='分类'):
        snapshot(db, month=12, decisions={'sent':{'reason':'ordinary','evidence':'manual','amount_cny':9}})


def test_legacy_fee_requires_physical_items_and_a_matching_partner_rule(db):
    order(db, date=NOON)
    item = assign(db,'o1',11,10)
    assign(db,'o1',12,1)
    parcel(db,'o1','sent',[item],date='2026-12-17')
    assert snapshot(db, month=12)['settlement']['packing_fee_cny'] == 20
    db.execute("UPDATE rec_objects SET data=json_set(data,'$.partner_id',99)")
    assert snapshot(db, month=12)['service_lines'][0]['amount_cny'] is None
    db.execute("UPDATE rec_objects SET data=json_set(data,'$.partner_id',1)")
    db.execute('DELETE FROM oms_shipment_items')
    value = snapshot(db, month=12)
    assert not value['settlement']['ready'] and value['service_lines'][0]['amount_cny'] is None
