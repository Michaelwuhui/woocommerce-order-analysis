"""Opt in only in the empty, loopback sync lab with four synthetic sites."""

import os
from concurrent.futures import ThreadPoolExecutor
from threading import Barrier

import pytest

import db_backend as db
import sync_service
import sync_tasks
import woo_order_webhooks as webhook
from sync_utils import upsert_orders_in_transaction


pytestmark = pytest.mark.skipif(
    not (
        db.is_postgres_backend()
        and os.environ.get('WOO_DB_HOST') == '127.0.0.1'
        and os.environ.get('WOO_DB_NAME_OVERRIDE') == 'woo_return_loss_test_sync_lab'
    ),
    reason='requires the isolated synthetic PostgreSQL sync lab',
)


def order(woo=99000007, version=3, **fields):
    stamp = f'2026-12-18T00:00:0{version}'
    return dict(
        {
            'id': woo,
            'number': str(woo),
            'date_modified': stamp,
            'date_modified_gmt': stamp,
            'status': 'completed',
            'order_key': f'pytest-sync-{woo}',
            'source': 'https://site1.invalid',
            'total': '17.20',
            'currency': 'PLN',
            'line_items': [{'id': 1, 'quantity': 4}],
        },
        **fields,
    )


def query(sql, args=()):
    c = sync_service.get_connection()
    try:
        assert c.execute("SELECT current_database()").fetchone()[0] == 'woo_return_loss_test_sync_lab'
        result = c.execute(sql, args).fetchall()
        c.commit()
        return [tuple(r) for r in result]
    finally:
        c.close()


@pytest.fixture(autouse=True)
def guard(monkeypatch):
    assert query('SELECT url FROM sites WHERE id=1') == [('https://site1.invalid',)]
    monkeypatch.setenv('WOO_SYNC_VERSION_SITES', '1')
    monkeypatch.setenv('WOO_SYNC_POST_COMMIT_ACTIONS_ENABLED', '1')
    events = []
    monkeypatch.setattr(webhook, 'run_post_commit_sync_actions', lambda rows, **k: events.extend(rows))
    return events


def payload_for(item):
    state, _ = sync_service.start_sync(mode='quick', created_by='pytest:guard', site_ids=[1], publish=False)
    digest = sync_tasks._canonical_hash([item], [])
    query(
        """UPDATE sync_page_dispatches SET status='fetched',content_hash=?,fetched_count=1
             WHERE run_id=? AND site_id=1 AND page=1 RETURNING site_id""",
        (digest, state['run_id']),
    )
    return dict(
        run_id=state['run_id'],
        site_id=1,
        page=1,
        orders=[item],
        notes=[],
        content_hash=digest,
        fetched_count=1,
        total_pages=1,
        is_last_page=True,
    )


def test_concurrent_webhook_and_periodic_page_have_one_winner(guard):
    item = order()
    payload = payload_for(item)
    barrier = Barrier(2)

    def page():
        barrier.wait(timeout=5)
        return sync_tasks._write_page_transaction(payload)

    def push():
        barrier.wait(timeout=5)
        return webhook.apply_webhook_order_write(1, item['id'], item)

    with ThreadPoolExecutor(2) as pool:
        p, w = pool.submit(page), pool.submit(push)
        r1, r2 = p.result(timeout=10), w.result(timeout=10)
    assert r1['written'] + r2['written'] == 1
    assert len(guard) + len(r1['planning_candidates']) == 1
    assert query("SELECT status FROM orders WHERE id='1-99000007'") == [('completed',)]
    assert sync_tasks._write_page_transaction(payload)['duplicate']
    assert webhook.apply_webhook_order_write(1, item['id'], item)['ignored'] == 'repeat'
    assert len(guard) + len(r1['planning_candidates']) == 1


def test_separate_fetch_cannot_close_newer_delivery_or_roll_back_order(guard):
    item = order(99000008)
    assert webhook.apply_webhook_order_write(1, item['id'], item)['written'] == 1

    def inbox(label, status):
        return query(
            """INSERT INTO woo_webhook_deliveries(delivery_key,site_id,woo_order_id,topic,payload_hash,status)
                        VALUES(?,1,99000008,'order.updated','lab',?) RETURNING id""",
            (label, status),
        )[0][0]

    early = inbox('lab-early', 'fetching')
    late = inbox('lab-later', 'queued')
    older = order(item['id'], 1, status='processing')
    r = webhook.apply_webhook_order_write(1, item['id'], older, delivery_ids=[early])
    assert r['ignored'] == 'stale'
    assert query(
        "SELECT status FROM woo_webhook_deliveries WHERE id IN (?,?) ORDER BY id", (early, late)
    ) == [('ignored',), ('queued',)]
    conflict = inbox('lab-equal', 'fetching')
    p = webhook.apply_webhook_order_write(
        1, item['id'], dict(item, status='refunded'), delivery_ids=[conflict]
    )
    assert p['ignored'] == 'conflict' and query(
        'SELECT status FROM woo_webhook_deliveries WHERE id=?', (conflict,)
    ) == [('error',)]
    assert len(guard) == 1
    assert query("SELECT status FROM orders WHERE id='1-99000008'") == [('completed',)]
    failed = inbox('lab-failure', 'fetching')
    webhook.mark_webhook_delivery_error(1, item['id'], 'failure', delivery_ids=[failed])
    assert query(
        "SELECT status FROM woo_webhook_deliveries WHERE id IN (?,?) ORDER BY id", (late, failed)
    ) == [('queued',), ('error',)]


def test_true_fetch_to_write_claims_only_its_delivery(guard, monkeypatch):
    import redis
    from fakeredis import FakeRedis

    fake = FakeRedis()
    monkeypatch.setattr(redis.Redis, 'from_url', lambda *a, **k: fake)
    item = order(99000009)
    query(
        """INSERT INTO woo_webhook_deliveries(delivery_key,site_id,woo_order_id,topic,payload_hash,status)
             VALUES('lab-fresh',1,99000009,'order.updated','lab','queued') RETURNING id"""
    )
    monkeypatch.setattr(webhook, 'fetch_single_order_from_woo', lambda *args: {'order': item, 'notes': []})
    sent = []
    monkeypatch.setattr(sync_tasks.write_webhook_order, 'apply_async', lambda args: sent.extend(args))
    sync_tasks.fetch_webhook_order.run(1, item['id'])
    assert len(sent) == 1 and len(sent[0]['delivery_ids']) == 1
    # A lost response must not orphan the original fetching row.
    sync_tasks.fetch_webhook_order.run(1, item['id'])
    assert sent[1]['delivery_ids'] == sent[0]['delivery_ids']
    assert sync_tasks.write_webhook_order.run(sent[0])['written'] == 1
    assert sync_tasks.write_webhook_order.run(sent[1])['ignored'] == 'repeat'
    assert query("SELECT status FROM woo_webhook_deliveries WHERE delivery_key='lab-fresh'") == [('synced',)]
    assert len(guard) == 1


def test_stale_page_has_no_candidates_and_no_outbox_for_this_page(guard):
    item = order(99000010)
    webhook.apply_webhook_order_write(1, item['id'], item)
    payload = payload_for(order(item['id'], 1, status='processing'))
    result = sync_tasks._write_page_transaction(payload)
    assert result['written'] == 0 and result['planning_candidates'] == []
    assert result['version_skips'] == {'1-99000010': 'stale'}
    assert query(
        'SELECT post_commit_status FROM sync_page_receipts WHERE run_id=?', (payload['run_id'],)
    ) == [('skipped',)]
    assert query(
        "SELECT count(*) FROM sync_task_outbox WHERE dedupe_key=?",
        ('postcommit:' + str(payload['run_id']) + ':1:1',),
    ) == [(0,)]
    assert query("SELECT status FROM orders WHERE id='1-99000010'") == [('completed',)]
    assert len(guard) == 1


def test_advisory_lock_orders_independent_transactions(guard):
    barrier = Barrier(6)

    def worker(version):
        c = sync_service.get_connection()
        try:
            barrier.wait(timeout=5)
            result = upsert_orders_in_transaction([order(99000011, version)], c)
            c.commit()
            return result
        finally:
            c.close()

    with ThreadPoolExecutor(6) as pool:
        results = list(pool.map(worker, [1, 4, 4, 2, 2, 3]))
    assert sum(r['inserted'] for r in results) == 1
    assert query("SELECT date_modified_gmt FROM orders WHERE id='1-99000011'") == [('2026-12-18T00:00:04',)]


def test_new_notes_on_replay_are_inserted_only_once(guard):
    item = order(99000012)
    note = {'id': 98172, '_local_order_id': '1-99000012', 'note': 'new'}
    assert webhook.apply_webhook_order_write(1, item['id'], item)['written'] == 1
    for text in ['new', 'old']:
        assert (
            webhook.apply_webhook_order_write(1, item['id'], item, notes=[dict(note, note=text)])['ignored']
            == 'repeat'
        )
    assert query("SELECT note FROM order_notes WHERE order_id='1-99000012'") == [('new',)]
    assert len(guard) == 1


def test_disabled_external_receipt_behavior(guard, monkeypatch):
    monkeypatch.delenv('WOO_SYNC_VERSION_SITES')
    item = order(99000013)
    query(
        """INSERT INTO woo_webhook_deliveries(delivery_key,site_id,woo_order_id,topic,payload_hash,status)
             VALUES('lab-default',1,99000013,'order.updated','lab','queued') RETURNING id"""
    )
    assert webhook.apply_webhook_order_write(1, item['id'], item)['written'] == 1
    assert query("SELECT status FROM woo_webhook_deliveries WHERE delivery_key='lab-default'") == [
        ('synced',)
    ]
    assert len(guard) == 1
