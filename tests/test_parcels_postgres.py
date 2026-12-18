"""Dedicated disposable PG only. No external endpoints or worker tasks."""

import os
from concurrent.futures import ThreadPoolExecutor
from copy import deepcopy
from threading import Barrier

import pytest
import db_backend
from parcel_promise import Hold
from parcel_seed import seed, place
from parcel_store import lab, reserve, release, source, packages

pytestmark = pytest.mark.skipif(
    not (
        db_backend.is_postgres_backend()
        and os.getenv('WOO_DB_HOST') == '127.0.0.1'
        and os.getenv('WOO_DB_NAME_OVERRIDE') == 'woo_parcels_test_lab'
    ),
    reason='requires isolated loopback PostgreSQL parcels lab',
)


@pytest.fixture(scope='module')
def ctx():
    c = db_backend.connect()
    try:
        lab(c)
        data = seed(c)
        c.commit()
        return data
    finally:
        c.close()


@pytest.fixture
def db(ctx):
    c = db_backend.connect()
    try:
        lab(c)
        yield c
    finally:
        c.rollback()
        c.close()


def inventory(c):
    return [
        tuple(r)
        for r in c.execute(
            """SELECT s.warehouse_id,s.on_hand,s.reserved,b.qty_remaining,r.reserved
         FROM inv_stock s JOIN inv_batches b USING (warehouse_id,sku_id) JOIN rec_batches r ON r.batch_id=b.id
         WHERE s.sku_id=501 ORDER BY s.warehouse_id"""
        )
    ]


def scalar(c, sql, args=()):
    return c.execute(sql, args).fetchone()[0]


def race(*functions):
    barrier = Barrier(len(functions))

    def run(fn):
        c = db_backend.connect()
        try:
            lab(c)
            barrier.wait(timeout=10)
            r = fn(c)
            c.commit()
            return r
        finally:
            c.close()

    with ThreadPoolExecutor(max_workers=len(functions)) as pool:
        return list(pool.map(run, functions))


def test_full_reservation_replay_cancel_and_no_accounting(db, ctx):
    args = place(db, ctx)
    before = inventory(db)
    assert reserve(db, *args) == dict(status='reserved', refs=['LAB-1-8001-31', 'LAB-1-8001-32'])
    assert [reserve(db, *args)['status'] for _ in range(10)] == ['repeat'] * 10
    assert inventory(db) == [(61, 10, 1, 10, 1), (62, 10, 1, 10, 1)]
    assert scalar(db, 'SELECT count(*) FROM rec_entries') == 0
    assert release(db, *args[:2]) == 'cancelled'
    assert release(db, *args[:2]) == 'repeat'
    assert reserve(db, *args)['status'] == 'repeat'
    assert inventory(db) == before
    assert scalar(db, 'SELECT count(*) FROM inv_movements WHERE order_id=?', (args[0],)) == 4


def test_batch_shortage_rolls_back_the_other_warehouse_before_retry(db, ctx):
    args = place(db, ctx)
    db.execute('UPDATE inv_batches SET qty_remaining=0 WHERE id=502')
    assert reserve(db, *args) == dict(status='hold', reason='batch_or_contract')
    assert scalar(db, 'SELECT count(*) FROM inv_movements WHERE order_id=?', (args[0],)) == 0
    assert scalar(db, 'SELECT count(*) FROM parcel_choices WHERE order_id=?', (args[0],)) == 0
    assert scalar(db, 'SELECT reserved FROM inv_stock WHERE warehouse_id=61') == 0
    db.execute('UPDATE inv_batches SET qty_remaining=10 WHERE id=502')
    assert reserve(db, *args)['status'] == 'reserved'
    assert not scalar(db, 'SELECT count(*) FROM parcel_review WHERE order_id=?', (args[0],))


def test_cross_site_last_stock_and_simultaneous_replay(db, ctx):
    a = place(db, ctx, 8101, 1, 'dpd', 10)
    b = place(db, ctx, 8101, 2, 'dpd', 10)
    db.commit()
    outcomes = race(*[lambda c, x=x: reserve(c, *x)['status'] for x in (a, b, a, b, a, b)])
    assert sorted(outcomes) == ['hold'] * 3 + ['repeat'] * 2 + ['reserved']
    assert inventory(db)[0] == (61, 10, 10, 10, 10)
    winner = a if outcomes[0] != 'hold' else b
    assert release(db, *winner[:2]) == 'cancelled'
    db.commit()


def test_changed_version_and_wrong_pool_leave_reservation_frozen(db, ctx):
    args = place(db, ctx)
    wrong = deepcopy(args)
    wrong[1]['packages']['limits']['61']['dpd_home']['pools'] = [ctx.cz]
    wrong[2]['31']['pool'] = ctx.cz
    assert reserve(db, *wrong)['reason'] == 'ownership'
    assert reserve(db, *args)['status'] == 'reserved'
    db.execute("UPDATE orders SET status='cancelled' WHERE id=?", (args[0],))
    assert reserve(db, *args)['reason'] == 'changed'
    with pytest.raises(Hold):
        release(db, *args[:2])
    assert inventory(db)[0] == (61, 10, 1, 10, 1)


def test_foreign_activity_mapping_and_contract_fail_closed(db, ctx):
    args = place(db, ctx)
    db.execute('UPDATE inv_site_sku_map SET qty_per_item=2 WHERE site_id=1')
    assert reserve(db, *args)['reason'] == 'mapping'
    db.execute("INSERT INTO inv_order_state(order_id,inv_state) VALUES (?,'reserved')", (args[0],))
    assert reserve(db, *args)['reason'] == 'prior_activity'
    db.execute("DELETE FROM rec_orders WHERE order_id=?", (args[0],))
    assert reserve(db, *args)['reason'] == 'ownership'
