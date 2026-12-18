"""Order revision and note invariants. Never import a worker or queue here."""

import sqlite3
from copy import deepcopy

import pytest

from sync_order_versions import decide, revision
from sync_utils import WC_ORDER_FIELDS, upsert_order_notes_in_transaction, upsert_orders_in_transaction


def order(seq=2, **fields):
    stamp = f'2026-12-17T05:00:0{seq}'
    return dict(
        {
            'id': 111,
            'source': 'https://guarded.invalid',
            'number': '111',
            'status': 'processing',
            'date_modified': stamp,
            'date_modified_gmt': stamp,
            'total': '17.20',
            'line_items': [{'id': 11, 'quantity': 1}],
        },
        **fields,
    )


@pytest.fixture
def conn(monkeypatch):
    monkeypatch.setenv('WOO_SYNC_VERSION_SITES', '1,2')
    c = sqlite3.connect(':memory:')
    c.row_factory = sqlite3.Row
    c.execute("CREATE TABLE sites(id INTEGER PRIMARY KEY,url TEXT)")
    c.executescript(
        """
        INSERT INTO sites VALUES(1,'https://guarded.invalid'),(2,'https://other.invalid'),(3,'https://legacy.invalid');
        CREATE TABLE order_notes(wc_note_id INTEGER,order_id TEXT,note TEXT,date_created TEXT,
           customer_note INTEGER,author TEXT,added_by_user INTEGER,UNIQUE(order_id,wc_note_id));
    """
    )
    c.execute(
        'CREATE TABLE orders(id TEXT PRIMARY KEY,'
        + ','.join(k + ' TEXT' for k in WC_ORDER_FIELDS if k != 'id')
        + ',woo_id INTEGER,updated_at TEXT)'
    )
    yield c
    c.close()


def save(c, *items):
    result = upsert_orders_in_transaction(items, c)
    c.commit()
    return result


def test_replayed_ten_times_then_old_and_newer_versions(conn):
    item = order(status='completed')
    copies = deepcopy(item)
    results = [save(conn, item) for _ in range(10)]
    assert sum(r['written'] for r in results) == sum(len(r['planning_candidates']) for r in results) == 1
    assert item == copies
    assert save(conn, order(1))['version_skips'] == {'1-111': 'stale'}
    assert save(conn, order(2))['version_skips'] == {'1-111': 'conflict'}
    assert conn.execute('SELECT status FROM orders').fetchone()[0] == 'completed'
    assert save(conn, order(3, status='refunded'))['written'] == 1
    assert conn.execute('SELECT status FROM orders').fetchone()[0] == 'refunded'


def test_same_second_multiple_versions_and_cross_site_numbers(conn):
    same = order(source='https://other.invalid')
    r = save(conn, order(3), order(1), order(3), same)
    assert r['inserted'] == r['written'] == len(r['planning_candidates']) == 2
    assert {p['order_id'] for p in r['planning_candidates']} == {'1-111', '2-111'}
    assert save(conn, order(4), order(4, shipping={'city': 'different'}))['version_skips'] == {
        '1-111': 'conflict'
    }
    assert save(conn, order(4, line_items=[]))['written'] == 1
    assert save(conn, order(4))['version_skips'] == {'1-111': 'conflict'}


@pytest.mark.parametrize(
    'value', [None, 'bad', '2026-12-17', '2026-11-31T24:00:00', '2026-12-17T08:00:00+03:00']
)
def test_missing_or_ambiguous_clock(conn, value):
    assert save(conn, order(date_modified_gmt=value))['version_skips'] == {'1-111': 'missing'}
    assert conn.execute('SELECT COUNT(*) FROM orders').fetchone()[0] == 0


def test_zoned_fallback_and_utc_rules():
    local = order(date_modified_gmt=None, date_modified='2026-12-17T06:00:02+01:00')
    assert revision(order()) == revision(local)
    assert decide([order(1), local], order())[1] == 'repeat'
    assert decide([order(3)], order(date_modified_gmt=None))[1] == 'missing'


def test_identity_and_site_scope(conn):
    with pytest.raises(ValueError):
        upsert_orders_in_transaction([order()], conn, expected_site=2)
    with pytest.raises(ValueError):
        upsert_orders_in_transaction([order()], conn, expected_site=1, expected_woo=222)
    assert conn.execute('SELECT COUNT(*) FROM orders').fetchone()[0] == 0
    save(conn, order())
    conn.execute("UPDATE orders SET source='https://other.invalid'")
    assert save(conn, order(3))['version_skips'] == {'1-111': 'identity'}


def test_nonpilot_and_disabled_maintain_existing_behavior(conn, monkeypatch):
    for source in ('https://legacy.invalid', 'https://guarded.invalid'):
        if source.endswith('guarded.invalid'):
            monkeypatch.delenv('WOO_SYNC_VERSION_SITES')
        item = order(source=source)
        assert save(conn, item)['written'] == 1
        r = save(conn, item)
        assert r['written'] == 1 and 'version_skips' not in r


def test_notes_can_arrive_late_without_restoring_old_text(conn):
    def apply(v, *notes):
        result = upsert_orders_in_transaction([order(v)], conn)
        upsert_order_notes_in_transaction(
            [dict(id=k, note=text, _local_order_id=oid) for k, text, oid in notes], conn, order_result=result
        )
        conn.commit()

    apply(2, (1, 'original', '1-111'))
    apply(1, (1, 'stale', '1-111'), (3, 'stale', '1-111'))
    apply(2, (1, 'old', '1-111'), (2, 'new', '1-111'), (4, 'cross-site', '2-111'))
    assert [
        tuple(r) for r in conn.execute('SELECT wc_note_id,note FROM order_notes ORDER BY wc_note_id')
    ] == [(1, 'original'), (2, 'new')]


def test_guard_does_not_commit_on_behalf_of_caller(conn):
    upsert_orders_in_transaction([order()], conn)
    conn.rollback()
    assert conn.execute("SELECT count(*) FROM orders").fetchone()[0] == 0
