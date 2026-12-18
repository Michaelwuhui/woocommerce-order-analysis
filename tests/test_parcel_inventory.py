"""Read-only inventory checks on the same synthetic schema as the parcel pilot."""

from copy import deepcopy
import json
import os

import db_backend
import pytest

from parcel_inventory import inspect_order, permitted
from parcel_promise import Hold
from parcel_seed import place, seed
from parcel_store import lab, reserve
from test_parcels_postgres import actor, add_member, inventory, scalar


pytestmark = pytest.mark.skipif(
    not (
        db_backend.is_postgres_backend()
        and os.getenv('WOO_DB_HOST') == '127.0.0.1'
        and os.getenv('WOO_DB_NAME_OVERRIDE') == 'woo_parcels_test_lab'
    ),
    reason='requires independent isolated loopback PostgreSQL stock review lab',
)


@pytest.fixture
def scenario():
    # Seed and roll back per case so the suite can share a disposable database.
    c = db_backend.connect()
    try:
        lab(c)
        ctx = seed(c)
        yield c, ctx
    finally:
        c.rollback()
        c.close()


def inspect(c, ctx, oid):
    return inspect_order(c, actor(c), ctx.cfg, oid)


def doc(c, kind, state, qty, *, parent=None, damaged=0, missing=0, wid=62, src=None):
    from uuid import uuid4

    ref = uuid4().hex
    did = c.execute(
        """INSERT INTO inv_documents
        (kind,status,warehouse_id,source_warehouse_id,parent_id,reference,note,request_key,request_hash,created_by,created_name,created_at)
        VALUES (?,?,?,?,?,?,'fixture',?,'demo',1,'Staff','2026-12-17') RETURNING id""",
        (kind, state, wid, src, parent, ref, ref),
    ).fetchone()[0]
    c.execute(
        """INSERT INTO inv_document_lines(document_id,sku_id,qty,damaged_qty,short_qty)
        VALUES (?,501,?,?,?)""",
        (did, qty, damaged, missing),
    )
    return did


def test_own_reservation_is_not_deducted_twice_across_sites(scenario):
    c, ctx = scenario
    other = place(c, ctx, 8111, 2, 'home', 7)
    ours = place(c, ctx, 8111, 1, 'home', 3)
    assert reserve(c, *other)['status'] == 'reserved'
    assert reserve(c, *ours)['status'] == 'reserved'
    before = inventory(c)
    events = scalar(c, 'SELECT count(*) FROM inv_movements')
    for args, qty in ((ours, 3), (other, 7)):
        page = inspect(c, ctx, args[0])
        assert page['assigned']
        (row,) = page['lines']
        assert row['warehouse_id'] == 62 and row['reserved'] == 10 and row['own'] == qty
        assert row['short'] == 0 and row['free'] == row['available'] == 0 and not row['reason']
        assert 'example.invalid' not in str(page)
    assert before == inventory(c) and scalar(c, 'SELECT count(*) FROM inv_movements') == events


def test_transfer_and_replenishment_do_not_increase_stock(scenario):
    c, ctx = scenario
    args = place(c, ctx, mode='home', quantity=13)
    assert reserve(c, *args)['reason'] == 'stock'
    t = doc(c, 'transfer', 'partial', 15, src=61)
    doc(c, 'receipt', 'approved', 3, parent=t, damaged=1)
    doc(c, 'receipt', 'approved', 2, parent=t, missing=2)
    doc(c, 'receipt', 'submitted', 4, parent=t)
    doc(c, 'receipt', 'rejected', 3, parent=t)
    doc(c, 'transfer', 'submitted', 90, src=61)
    doc(c, 'replenishment', 'open', 8)
    doc(c, 'replenishment', 'cancelled', 19)
    before = inventory(c)
    (row,) = inspect(c, ctx, args[0])['lines']
    assert row['short'] == 3 and row['available'] == 10 and not row['reason']
    assert row['incoming'] == dict(
        count=2, good=5, transit=7, ordered=8, damaged=1, missing=2, pending=4, conflicts=0
    )
    assert inventory(c) == before


def test_prevent_negative_incoming_and_wrong_warehouse(scenario):
    c, ctx = scenario
    args = place(c, ctx, mode='home')
    p = doc(c, 'transfer', 'partial', 3, src=61)
    doc(c, 'receipt', 'approved', 4, parent=p)
    doc(c, 'replenishment', 'open', 4, wid=61)
    (row,) = inspect(c, ctx, args[0])['lines']
    incoming = row['incoming']
    assert incoming['count'] == incoming['conflicts'] == 1 and incoming['transit'] == incoming['ordered'] == 0


def test_shared_sku_separate_owners_and_no_merging_sibling_warehouses(scenario):
    c, ctx = scenario
    args = place(c, ctx, mode='home', quantity=7)
    c.execute('UPDATE inv_batches SET qty_remaining=4 WHERE id=502')
    c.execute(
        'INSERT INTO inv_batches (id,warehouse_id,sku_id,qty_received,qty_remaining) VALUES(504,62,501,6,6)'
    )
    c.execute(
        'INSERT INTO rec_batches(batch_id,pool_id,unit_cost,currency) VALUES(504,?,? ,?)',
        (ctx.pool, '1', 'PLN'),
    )
    (row,) = inspect(c, ctx, args[0])['lines']
    assert (row['free'], row['other'], row['available'], row['short']) == (10, 6, 4, 3)


def test_duplicate_product_lines_group_by_inventory_sku(scenario):
    c, ctx = scenario
    args = place(
        c,
        ctx,
        mode='home',
        line_items=[dict(id=i, product_id=i, sku='NOTEBOOK', quantity=6) for i in [21, 22]],
    )
    (row,) = inspect(c, ctx, args[0])['lines']
    assert row['qty'] == 12 and row['short'] == 2


def test_split_demand_is_by_warehouse_with_no_cross_reference(scenario):
    c, ctx = scenario
    args = place(c, ctx, mode='split', quantity=3)
    assert not inspect(c, ctx, args[0])['lines']
    assert reserve(c, *args)['status'] == 'reserved'
    page = inspect(c, ctx, args[0])
    assert [(r['warehouse_id'], r['qty'], r['own'], r['available']) for r in page['lines']] == [
        (61, 3, 3, 7),
        (62, 3, 3, 7),
    ]
    c.execute("UPDATE orders SET total=199 WHERE id=?", (args[0],))
    changed = inspect(c, ctx, args[0])
    assert changed['warning'] and not changed['lines']


@pytest.mark.parametrize(
    ('sql', 'fragment'),
    [
        ('DELETE FROM inv_stock WHERE warehouse_id=62', '缺少实物'),
        ('UPDATE inv_stock SET on_hand=8 WHERE warehouse_id=62', '批次余量'),
        ('UPDATE inv_stock SET reserved=1 WHERE warehouse_id=62', '预留数'),
        ('UPDATE inv_stock SET reserved=20 WHERE warehouse_id=62', '数量异常'),
        ('DELETE FROM rec_batches WHERE batch_id=502', '尚未登记'),
        ("UPDATE inv_batches SET expiry_date='invalid' WHERE id=502", '有效期'),
        ('UPDATE oms_sku_warehouses SET is_enabled=false WHERE warehouse_id=62', '未启用'),
    ],
)
def test_stock_discrepancy_is_unknown_not_zero(scenario, sql, fragment):
    c, ctx = scenario
    args = place(c, ctx, mode='home')
    c.execute(sql)
    (row,) = inspect(c, ctx, args[0])['lines']
    assert fragment in row['reason'] and row['short'] is None and row['available'] is None


def test_exclude_expired_and_ineligible_batches(scenario):
    c, ctx = scenario
    args = place(c, ctx, mode='home', quantity=3)
    c.execute("UPDATE inv_batches SET expiry_date='2001-01-01' WHERE id=502")
    (item,) = inspect(c, ctx, args[0])['lines']
    assert item['expired'] == 10 and item['available'] == 0 and item['short'] == 3
    terms = deepcopy(ctx.terms)
    terms['preferred_batches'] = [501]
    c.execute("UPDATE rec_orders SET data=? WHERE order_id=?", (json.dumps(terms), args[0]))
    (item,) = inspect(c, ctx, args[0])['lines']
    assert item['excluded'] == 10 and item['available'] == 0 and item['short'] == 3


def test_contract_and_mapping_fail_closed(scenario):
    c, ctx = scenario
    args = place(c, ctx, mode='home')
    c.execute(
        """UPDATE rec_objects SET data=jsonb_set(data::jsonb, '{effective_to}', '"2001-01-01"'::jsonb)::text
            WHERE id=?""",
        (ctx.terms['contracts'][ctx.cz],),
    )
    (item,) = inspect(c, ctx, args[0])['lines']
    assert '有效期' in item['reason'] and item['available'] is None
    c.execute("UPDATE inv_site_sku_map SET is_active=false WHERE site_id=1")
    bad = inspect(c, ctx, args[0])
    assert 'SKU' in bad['warning'] and not bad['lines']


def test_site_exclusion_and_wrong_order_identity(scenario):
    c, ctx = scenario
    oid = place(c, ctx, mode='home')[0]
    for bad in ['8001', '01-8001', '2-8001', '1-8001-more']:
        with pytest.raises(Hold):
            inspect(c, ctx, bad)
    c.execute("INSERT INTO user_site_exclusions(user_id,site_id) VALUES(1,1)")
    with pytest.raises(Hold):
        inspect(c, ctx, oid)


def test_warehouse_revocation_and_inventory_rights_are_both_required(scenario):
    c, ctx = scenario
    oid = place(c, ctx, mode='home')[0]
    add_member(c)
    ctx.cfg['users'].append(65)
    user = actor(c, 65)
    c.execute('UPDATE users SET can_view_inventory=true WHERE id=65')
    assert not permitted(c, user, ctx.cfg, oid)
    c.execute("INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view) VALUES(65,62,true)")
    assert permitted(c, user, ctx.cfg, oid)
    c.execute('UPDATE users SET can_view_inventory=false WHERE id=65')
    assert not permitted(c, user, ctx.cfg, oid)
    with pytest.raises(Hold):
        inspect_order(c, user, ctx.cfg, oid)


def test_archived_and_unapproved_sites(scenario):
    c, ctx = scenario
    oid = place(c, ctx, mode='home')[0]
    c.execute("UPDATE sites SET api_status='archived' WHERE id=1")
    assert not permitted(c, actor(c), ctx.cfg, oid)
    ctx.cfg['sites']['1']['url'] = 'https://changed.invalid'
    with pytest.raises(Hold):
        inspect(c, ctx, oid)


def test_frozen_mapping_change(scenario):
    c, ctx = scenario
    args = place(c, ctx, mode='home')
    assert reserve(c, *args)['status'] == 'reserved'
    c.execute("INSERT INTO inv_skus(id,sku_code,name) VALUES (508,'BOOK-X','Other item')")
    c.execute("UPDATE inv_site_sku_map SET sku_id=508 WHERE site_id=1")
    page = inspect(c, ctx, args[0])
    assert page['warning'] and not page['lines']


def test_external_stock_not_estimated_from_local_counts(scenario):
    c, ctx = scenario
    oid = place(c, ctx, mode='home')[0]
    c.execute(
        "INSERT INTO oms_warehouse_integrations(warehouse_id,inventory_authority) VALUES (62,'manual_partner')"
    )
    (item,) = inspect(c, ctx, oid)['lines']
    assert '外部系统' in item['reason'] and item['available'] is None


def test_order_without_authorized_carrier_or_cod_is_not_reassigned(scenario):
    c, ctx = scenario
    oid = place(c, ctx, mode='home')[0]
    ctx.cfg['sites']['1']['warehouses']['62']['inpost_home'] = False
    result = inspect(c, ctx, oid)
    assert '配送方式' in result['warning'] and not result['lines']


def test_partial_dispatch_and_returns_do_not_restore_units(scenario):
    from test_parcels_postgres import check, dispatch, receipt

    c, ctx = scenario
    args = place(c, ctx)
    _, ref = reserve(c, *args)['refs']
    event = receipt(ctx, ref)
    assert check(c, args, dispatch(event))['status'] == 'partially_shipped'
    page = inspect(c, ctx, args[0])
    first, second = page['lines']
    assert first['own'] == 1 and first['sent'] == 0 and second['own'] == 0 and second['sent'] == 1
    assert first['available'] == second['available'] == 9 and second['short'] == 0
    assert check(c, args, dispatch(event, status='returned', revision=3))['status'] == 'exception'
    after = inspect(c, ctx, args[0])
    assert after['review'] and after['lines'][1]['available'] == 9


def test_prior_manual_upload_not_treated_as_fresh_demand(scenario):
    from pathlib import Path

    c, ctx = scenario
    oid = place(c, ctx, mode='locker')[0]
    c._raw.execute((Path(__file__).resolve().parents[1] / 'sql/cz02_review_receipts.sql').read_text('utf8'))
    c.execute(
        """INSERT INTO cz02_review_receipts(account_key,warehouse_code,owner_key,
                 receipt_ref,revision,site_order_key,accepted_at,service,status,currency,evidence_ref)
                 VALUES ('lab-account','CZ02','huang_biao','upload',1,?,now(),'inpost_locker','accepted','PLN','lab')""",
        (oid,),
    )
    report = inspect(c, ctx, oid)
    assert '人工发货' in report['warning'] and not report['lines']
