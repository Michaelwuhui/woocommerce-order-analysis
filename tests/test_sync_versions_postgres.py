"""真实 PG17 事务、分页回执与 Webhook 交错测试，只接受回环合成实验库。"""

from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from datetime import datetime
import json
import os
from threading import Barrier
from unittest.mock import Mock

import pytest
import redis

import db_backend as db
import shipment_reconciliation_tasks
import sync_service
import sync_tasks
import sync_utils
import woo_order_webhooks as webhook
from test_sync_versions import OrderLab, VersionContract, note, order


DATABASE = 'woo_return_loss_test_sync_lab'
pytestmark = pytest.mark.skipif(
    not (db.is_postgres_backend() and os.getenv('WOO_DB_HOST') == '127.0.0.1'
         and os.getenv('WOO_DB_NAME_OVERRIDE') == DATABASE),
    reason='仅限独立回环 PostgreSQL 合成同步库',
)


class PostgresLab(OrderLab):
    def payload(self, *items, notes=None):
        state, created = sync_service.start_sync(
            mode='quick', created_by='pytest:guard', site_ids=[1], publish=False,
        )
        assert created
        notes = notes or []
        digest = sync_tasks._canonical_hash(items, notes)
        assert self.query(
            """UPDATE sync_page_dispatches SET status='fetched',content_hash=?,fetched_count=?
               WHERE run_id=? AND site_id=1 AND page=1 RETURNING site_id""",
            (digest, len(items), state['run_id']),
        ) == [(1,)]
        return dict(run_id=state['run_id'], site_id=1, page=1, orders=list(items), notes=notes,
                    content_hash=digest, fetched_count=len(items), total_pages=1, is_last_page=True)

    def page(self, item):
        payload = self.payload(item)
        result = sync_tasks._write_page_transaction(payload)
        run_id = payload['run_id']
        if result['written']:
            receipt = self.query(
                'SELECT post_commit_status,written_count,planning_candidates FROM sync_page_receipts WHERE run_id=?',
                (run_id,),
            )
            assert len(receipt) == 1 and receipt[0][:2] == ('pending', 1)
            assert json.loads(receipt[0][2]) == result['planning_candidates']
            assert self.query('SELECT count(*) FROM sync_task_outbox WHERE dedupe_key=?',
                              (f'postcommit:{run_id}:1:1',)) == [(1,)]
            events = self.query("SELECT details FROM sync_events WHERE run_id=? AND event_type='page_committed'",
                                (run_id,))
            assert len(events) == 1 and json.loads(events[0][0])['written'] == 1
        post = sync_tasks.post_commit_page.run(payload)
        if result['written']:
            assert post == {'run_id': run_id, 'site_id': 1, 'page': 1}
            assert self.query('SELECT post_commit_status FROM sync_page_receipts WHERE run_id=?',
                              (run_id,)) == [('completed',)]
            assert sync_tasks.post_commit_page.run(payload) == {'duplicate_or_skipped': True}
        if not result['written']:
            assert post == {'duplicate_or_skipped': True}
            self.check_no_outbox(payload, result['version_skips'])
        return result

    def check_no_outbox(self, payload, skipped):
        run_id = payload['run_id']
        assert self.query(
            'SELECT post_commit_status,written_count,planning_candidates FROM sync_page_receipts WHERE run_id=?',
            (run_id,),
        ) == [('skipped', 0, '[]')]
        assert self.query('SELECT count(*) FROM sync_task_outbox WHERE dedupe_key=?',
                          (f'postcommit:{run_id}:1:1',)) == [(0,)]
        event = self.query("SELECT details FROM sync_events WHERE run_id=? AND event_type='page_committed'",
                           (run_id,))
        assert len(event) == 1 and json.loads(event[0][0])['version_skips'] == skipped


@pytest.fixture
def lab(monkeypatch):
    monkeypatch.setenv('WOO_DB_POOL_MAX', '10')
    with closing(sync_service.get_connection()) as c:
        assert c.execute('SELECT current_database()').fetchone()[0] == DATABASE
        assert c.execute('SHOW server_version_num').fetchone()[0].startswith('17')
        assert [tuple(row) for row in c.execute('SELECT id,url FROM sites ORDER BY id')] == [
            (i, f'https://site{i}.invalid') for i in range(1, 5)]
        assert c.execute('SELECT count(*) FROM orders').fetchone()[0] == 0
        assert c.execute('SELECT count(*) FROM woo_webhook_deliveries').fetchone()[0] == 0
        assert c.execute('SELECT count(*) FROM sync_runs').fetchone()[0] == 0
    lab = PostgresLab(sync_service.get_connection, monkeypatch)
    monkeypatch.setattr(shipment_reconciliation_tasks, 'enqueue_orders', Mock())
    yield lab
    with closing(lab.connect()) as c:
        for table in ('oms_order_fulfillment_state', 'order_notes', 'order_note_sync_state'):
            c.execute(f"DELETE FROM {table} WHERE order_id IN ('1-111','2-111','3-111','1-112','1-113','1-114')")
        c.execute("DELETE FROM orders WHERE id IN ('1-111','2-111','3-111','1-112','1-113','1-114')")
        c.execute("DELETE FROM woo_webhook_deliveries WHERE site_id=1 AND woo_order_id=111")
        c.execute("DELETE FROM sync_runs WHERE created_by='pytest:guard'")
        c.commit()


class TestPostgresVersions(VersionContract):
    def test_concurrent_webhook_and_periodic_page_have_one_winner(self, lab):
        item = order(status='completed')
        payload = lab.payload(item)
        barrier = Barrier(2)

        def page():
            barrier.wait(timeout=5)
            return sync_tasks._write_page_transaction(payload)

        def push():
            barrier.wait(timeout=5)
            return lab.push(item)

        with ThreadPoolExecutor(2) as pool:
            p, w = pool.submit(page), pool.submit(push)
            r1, r2 = p.result(timeout=10), w.result(timeout=10)
        assert r1['written'] + r2['written'] == 1
        assert len(lab.plans) + len(r1['planning_candidates']) == 1
        assert lab.query("SELECT status FROM orders WHERE id='1-111'") == [('completed',)]
        assert sync_tasks._write_page_transaction(payload)['duplicate']
        assert lab.push(item)['ignored'] == 'repeat'
        assert len(lab.plans) + len(r1['planning_candidates']) == 1

    def test_separate_fetch_cannot_close_newer_delivery_or_roll_back_order(self, lab):
        item = order(3, status='completed')
        assert lab.push(item)['written'] == 1
        early, late = lab.inbox('lab-early', 'fetching'), lab.inbox('lab-later', 'queued')
        assert lab.push(order(1), delivery_ids=[early])['ignored'] == 'stale'
        assert lab.query('SELECT status FROM woo_webhook_deliveries WHERE id IN (?,?) ORDER BY id',
                         (early, late)) == [('ignored',), ('queued',)]
        conflict = lab.inbox('lab-equal', 'fetching')
        result = lab.push(dict(item, status='refunded'), delivery_ids=[conflict])
        assert result['ignored'] == 'conflict'
        assert lab.query('SELECT status FROM woo_webhook_deliveries WHERE id=?', (conflict,)) == [('error',)]
        assert len(lab.plans) == 1
        assert lab.query("SELECT status FROM orders WHERE id='1-111'") == [('completed',)]
        failed = lab.inbox('lab-failure', 'fetching')
        webhook.mark_webhook_delivery_error(1, item['id'], 'failure', delivery_ids=[failed])
        assert lab.query('SELECT status FROM woo_webhook_deliveries WHERE id IN (?,?) ORDER BY id',
                         (late, failed)) == [('queued',), ('error',)]

    def test_true_fetch_to_write_claims_only_its_delivery(self, lab, monkeypatch):
        monkeypatch.setattr(redis.Redis, 'from_url', Mock(return_value=Mock(get=Mock(return_value=b'1'))))
        item = order()
        early = lab.inbox('lab-fresh', 'queued')
        monkeypatch.setattr(webhook, 'fetch_single_order_from_woo', lambda *args: {'order': item, 'notes': []})
        sent = []
        monkeypatch.setattr(sync_tasks.write_webhook_order, 'apply_async', lambda args: sent.extend(args))
        sync_tasks.fetch_webhook_order.run(1, item['id'])
        assert len(sent) == 1 and sent[0]['delivery_ids'] == [early]
        # 模拟写任务响应丢失，恢复时需重新认领遗留记录。
        sync_tasks.fetch_webhook_order.run(1, item['id'])
        assert sent[1]['delivery_ids'] == sent[0]['delivery_ids']
        assert sync_tasks.write_webhook_order.run(sent[0])['written'] == 1
        assert sync_tasks.write_webhook_order.run(sent[1])['ignored'] == 'repeat'
        assert lab.query("SELECT status FROM woo_webhook_deliveries WHERE delivery_key='lab-fresh'") == [('synced',)]
        assert len(lab.plans) == len(lab.notifications) == 1

    def test_stale_page_has_no_candidates_and_no_outbox_for_this_page(self, lab):
        lab.push(order(3, status='completed'))
        result = lab.page(order(1))
        assert result['written'] == 0 and result['planning_candidates'] == []
        assert result['version_skips'] == {'1-111': 'stale'}
        assert lab.query("SELECT status FROM orders WHERE id='1-111'") == [('completed',)]
        assert len(lab.plans) == 1

    def test_new_notes_on_replay_are_inserted_only_once(self, lab):
        assert lab.push(order())['written'] == 1
        for text in ['new', 'old']:
            assert lab.push(order(), notes=[note(98172, text)])['ignored'] == 'repeat'
        assert lab.query("SELECT note FROM order_notes WHERE order_id='1-111'") == [('new',)]
        assert len(lab.plans) == 1

    def test_page_notes_and_conflict(self, lab):
        lab.push(order(3))
        for batch, reason, expected in [
            ([order(3), order(3)], 'repeat', 0), ([order(1), order(3)], 'repeat', 0),
            ([order(4), order(4, total='10')], 'conflict', 0), ([order(3)], 'repeat', 1),
            ([order(3)], 'repeat', 0), ([order(1)], 'stale', 0),
        ]:
            payload = lab.payload(*batch, notes=[note(1, 'new' if expected else 'old')])
            result = sync_tasks._write_page_transaction(payload)
            assert result['notes'] == expected and result['version_skips'] == {'1-111': reason}
            lab.check_no_outbox(payload, result['version_skips'])
        assert lab.query("SELECT note FROM order_notes WHERE order_id='1-111'") == [('new',)]

    def test_failure_after_notes_rolls_back_page_and_receipt(self, lab, monkeypatch):
        payload = lab.payload(order(), notes=[note(1, 'rollback')])
        monkeypatch.setattr(sync_tasks, '_event', Mock(side_effect=RuntimeError('模拟提交前故障')))
        with pytest.raises(RuntimeError, match='模拟提交前故障'):
            sync_tasks._write_page_transaction(payload)
        assert lab.query("SELECT count(*) FROM orders WHERE id='1-111'") == [(0,)]
        assert lab.query("SELECT count(*) FROM order_notes WHERE order_id='1-111'") == [(0,)]
        assert lab.query("SELECT count(*) FROM orders") == [(0,)]
        assert lab.query("SELECT count(*) FROM order_notes") == [(0,)]
        assert lab.query('SELECT count(*) FROM sync_page_receipts WHERE run_id=?', (payload['run_id'],)) == [(0,)]
        assert lab.query('SELECT count(*) FROM sync_task_outbox WHERE dedupe_key=?',
                         (f"postcommit:{payload['run_id']}:1:1",)) == [(0,)]

    @pytest.mark.parametrize('full', [True, False])
    @pytest.mark.parametrize('setting', [None, 'off'])
    def test_direct_page_with_prepared_note_state(self, lab, monkeypatch, full, setting):
        # 共用夹具使用灰度名单。这里分别验证默认保护与关闭时的真实线程连接。
        if setting is None:
            monkeypatch.delenv('WOO_SYNC_VERSION_SITES', raising=False)
        else:
            monkeypatch.setenv('WOO_SYNC_VERSION_SITES', setting)
        pages, requests = [], []

        def get(path, params=None):
            if path == 'orders':
                pages.append((params['page'], 'modified_after' in params))
                rows = [order(5)] if params['page'] == 1 else []
            else:
                requests.append(path)
                rows = [{'id': 91, 'note': '新备注'}]
            return Mock(status_code=200, json=Mock(return_value=rows))

        monkeypatch.setattr(sync_utils, 'create_robust_wcapi', lambda *args: Mock(get=get))
        with closing(lab.connect()) as reader:
            writer = sync_utils.get_thread_db_connection()
            try:
                access = writer.execute("""SELECT pg_backend_pid(),session_user,current_user,
                    pg_get_userbyid(relowner),has_schema_privilege('public','CREATE'),
                    has_table_privilege(oid,'SELECT'),has_table_privilege(oid,'INSERT'),
                    has_table_privilege(oid,'UPDATE'),has_table_privilege(oid,'DELETE')
                    FROM pg_class WHERE oid=to_regclass('order_note_sync_state')
                    AND oid=to_regclass('public.order_note_sync_state')""").fetchone()
                assert access is not None
                pid, login, role, owner, can_create, *dml = access
                assert pid != reader.execute('SELECT pg_backend_pid()').fetchone()[0]
                assert login == role == os.getenv('WOO_DB_USER', 'woo_analysis_app')
                assert all(dml)
                if role == 'woo_analysis_app':
                    assert owner != role and not can_create
                else:
                    assert owner == role and can_create
                execute = Mock(wraps=writer.execute)
                monkeypatch.setattr(writer, 'execute', execute)
                started = datetime.now().replace(microsecond=0)
                result = sync_utils.sync_site('https://site1.invalid', 'test', 'test',
                                              full_history=full, sync_days=1, notes_active_limit=0)
            finally:
                sync_utils.close_thread_db_connection()
            assert not any(call.args[0].lstrip().upper().startswith('CREATE') for call in execute.call_args_list)
            assert result == dict(status='success', fetched_orders=1, new_orders=int(full),
                                  updated_orders=int(not full), notes_checked=1, note_failures=0)
            assert pages == [(1, not full), (2, not full)] and requests == ['orders/111/notes']
            assert [tuple(r) for r in reader.execute('SELECT id,status,date_modified_gmt FROM orders')] == [
                ('1-111', 'processing', order(5)['date_modified_gmt'])]
            assert [tuple(r) for r in reader.execute('SELECT order_id,wc_note_id,note FROM order_notes')] == [
                ('1-111', 91, '新备注')]
            state = reader.execute('SELECT order_id,last_synced_at FROM order_note_sync_state').fetchall()
            assert len(state) == 1 and state[0][0] == '1-111'
            assert started <= datetime.fromisoformat(state[0][1]) <= datetime.now()
            assert len(lab.plans) == len(lab.notifications) == 1

    def test_note_state_check_preserves_caller_transaction(self, lab):
        with closing(lab.connect()) as conn:
            conn.execute("INSERT INTO order_note_sync_state(order_id,last_synced_at) "
                         "VALUES ('1-114','2026-12-12T00:00:01')")
            sync_utils._ensure_note_sync_state(conn)
            assert conn.in_transaction
            assert conn.execute('SELECT order_id FROM order_note_sync_state').fetchone()[0] == '1-114'
            assert lab.query('SELECT order_id FROM order_note_sync_state') == []
            conn.rollback()
        assert lab.query('SELECT order_id FROM order_note_sync_state') == []

    @pytest.mark.parametrize('full', [True, False])
    def test_direct_checkpoint_failure_and_retry(self, lab, monkeypatch, full):
        monkeypatch.delenv('WOO_SYNC_VERSION_SITES', raising=False)
        save = sync_utils._save_fetched_notes

        def fail_after_checkpoint(conn, *args):
            assert save(conn, *args) == {'synced': 1, 'failed': 0, 'notes': 2}
            assert conn.execute('SELECT order_id FROM order_note_sync_state').fetchone()[0] == '1-111'
            raise RuntimeError('模拟检查点写入后失败')

        with monkeypatch.context() as m:
            m.setattr(sync_utils, '_save_fetched_notes', fail_after_checkpoint)
            failed, _ = lab.direct([[order(5)]], full=full)
        assert failed == {'status': 'error', 'message': '模拟检查点写入后失败'}
        for table in ('orders', 'order_notes', 'order_note_sync_state'):
            assert lab.query(f'SELECT count(*) FROM {table}') == [(0,)]
        assert lab.plans == lab.notifications == []
        retry, calls = lab.direct([[order(5)]], full=full)
        assert retry == dict(status='success', fetched_orders=1, new_orders=int(full),
                             updated_orders=int(not full), notes_checked=1, note_failures=0)
        assert calls == ['orders/111/notes']
        assert lab.query('SELECT id FROM orders') == [('1-111',)]
        assert lab.query('SELECT wc_note_id FROM order_notes ORDER BY 1') == [(91,), (92,)]
        assert lab.query('SELECT order_id FROM order_note_sync_state') == [('1-111',)]
        assert len(lab.plans) == len(lab.notifications) == 1

    def test_rotation_holds_site_and_order_locks_through_checkpoint(self, lab, monkeypatch):
        """远端读取期间释放预读事务，保存阶段持有与主单相同的事务锁。"""
        lab.save(order(5))
        save = sync_utils._save_fetched_notes
        locked = []

        def observe(c, *args):
            assert c.in_transaction
            with closing(lab.connect()) as other:
                assert c._raw.info.backend_pid != other._raw.info.backend_pid
                assert not other.execute(
                    'SELECT pg_try_advisory_xact_lock(47823,hashtext(?))', ('1',)
                ).fetchone()[0]
                for sql in ("UPDATE sites SET api_status='archived' WHERE id=1",
                            "UPDATE orders SET status='completed' WHERE id='1-111'"):
                    other.execute("SET LOCAL lock_timeout='250ms'")
                    with pytest.raises(db.psycopg.errors.LockNotAvailable):
                        other.execute(sql)
                    other.rollback()
                    locked.append(sql)
            return save(c, *args)

        monkeypatch.setattr(sync_utils, '_save_fetched_notes', observe)
        result, calls = lab.direct([], full=False, active=1)
        assert len(locked) == 2 and calls == ['orders/111/notes']
        assert result['notes_checked'] == 1 and result['note_failures'] == 0
        assert lab.query('SELECT id,status FROM orders') == [('1-111', 'processing')]
        assert lab.query('SELECT wc_note_id,note FROM order_notes ORDER BY 1') == [(91, '回源正文'), (92, '新增')]
        assert lab.query('SELECT order_id FROM order_note_sync_state') == [('1-111',)]
        assert lab.plans == lab.notifications == []
