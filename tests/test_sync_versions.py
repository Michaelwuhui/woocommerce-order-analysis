"""SQLite 及两个数据库共用的订单版本、备注、投递和事务用例。"""

from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from copy import deepcopy
import json
import logging
import os
import sqlite3
from threading import Barrier
from threading import Event
from unittest.mock import Mock, patch

import pytest

from sync_order_versions import REASONS, decide, pilot_sites, revision
import sync_utils
import woo_order_webhooks as webhook


def order(seq=2, **fields):
    stamp = f'2026-12-17T05:00:0{seq}'
    return dict({
        'id': 111, 'source': 'https://site1.invalid', 'number': '111', 'status': 'processing',
        'date_modified': stamp, 'date_modified_gmt': stamp, 'total': '17.20',
        'currency': 'PLN', 'order_key': 'pytest-sync-111',
        'line_items': [{'id': 11, 'quantity': 1}],
    }, **fields)


def note(key, text, oid='1-111'):
    return {'id': key, 'note': text, '_local_order_id': oid}


class OrderLab:
    """每次操作使用专用连接，两个下游入口均只记录模拟调用。"""

    def __init__(self, connect, monkeypatch):
        self.connect = connect
        self.plans, self.notifications = [], []
        monkeypatch.setenv('WOO_SYNC_VERSION_SITES', '1,2')
        monkeypatch.setenv('WOO_SYNC_POST_COMMIT_ACTIONS_ENABLED', '1')
        monkeypatch.setattr(sync_utils, '_enqueue_fulfillment_plans', lambda rows, **kw: self.plans.extend(rows))
        monkeypatch.setattr(sync_utils, '_enqueue_order_notifications', lambda rows, **kw: self.notifications.extend(rows))

    def query(self, sql, args=()):
        with closing(self.connect()) as c:
            rows = c.execute(sql, args).fetchall()
            c.commit()
            return [tuple(row) for row in rows]

    def save(self, *items, notes=(), **expected):
        with closing(self.connect()) as c:
            result = sync_utils.upsert_orders_in_transaction(items, c, **expected)
            result['notes'] = sync_utils.upsert_order_notes_in_transaction(notes, c, order_result=result)
            c.commit()
            return result

    def push(self, item, **kwargs):
        return webhook.apply_webhook_order_write(1, item['id'], item, **kwargs)

    def page(self, item):
        api, results, pages = Mock(), [], []
        original = sync_utils.save_orders_to_db

        def fetch(path, params):
            pages.append((path, params['page']))
            return Mock(status_code=200, json=Mock(return_value=[deepcopy(item)] if len(pages) == 1 else []))

        def save(*args, **kwargs):
            results.append(original(*args, **kwargs))
            return results[-1]

        api.get.side_effect = fetch
        with closing(self.connect()) as c, patch.object(sync_utils, 'save_orders_to_db', side_effect=save):
            assert sync_utils.fetch_orders_modified_after(api, item['source'], connection=c) == [item]
        assert pages == [('orders', 1), ('orders', 2)] and len(results) == 1
        return results[0]

    def direct(self, pages, *, full, active=0, during_notes=None, site=1):
        """调用真实全量或增量分页，远端只返回指定的合成页面和备注。"""
        calls, requests = [], []

        def get(path, params=None):
            if path == 'orders':
                requests.append(dict(params))
                index = params['page'] - 1
                rows = deepcopy(pages[index]) if index < len(pages) else []
            else:
                calls.append(path)
                if during_notes:
                    during_notes()
                rows = [{'id': 91, 'note': '回源正文'}, {'id': 92, 'note': '新增'}]
            return Mock(status_code=200, json=Mock(return_value=rows))

        with closing(self.connect()) as c, patch.object(
            sync_utils, 'create_robust_wcapi', return_value=Mock(get=get)
        ), patch.object(sync_utils, 'get_thread_db_connection', return_value=c), patch.object(
            sync_utils, 'close_thread_db_connection'
        ):
            result = sync_utils.sync_site(f'https://site{site}.invalid', 'test', 'test',
                                          full_history=full, sync_days=1, notes_active_limit=active)
        assert [p['page'] for p in requests] == list(range(1, len(requests) + 1))
        assert requests and all(('modified_after' in p) == (not full) for p in requests)
        if result['status'] == 'success':
            assert len(requests) == len(pages) + 1
            assert result['fetched_orders'] == sum(map(len, pages))
            assert result['note_failures'] == 0
        return result, calls

    def inbox(self, label, status, woo=111):
        return self.query(
            """INSERT INTO woo_webhook_deliveries(delivery_key,site_id,woo_order_id,topic,payload_hash,status)
               VALUES (?,1,?,'order.updated','lab',?) RETURNING id""", (label, woo, status),
        )[0][0]

    def snapshot(self):
        return (self.query("SELECT * FROM orders WHERE id='1-111'"),
                self.query("SELECT * FROM oms_order_fulfillment_state WHERE order_id='1-111'"),
                self.query("SELECT * FROM order_notes WHERE order_id='1-111'"),
                list(self.plans), list(self.notifications))


@pytest.fixture
def lab(tmp_path, monkeypatch):
    path = tmp_path / 'guard.sqlite'
    monkeypatch.setenv('WOO_DB_BACKEND', 'sqlite')
    monkeypatch.setenv('WOO_SQLITE_PATH', str(path))

    def connect():
        return webhook.get_db_conn(str(path))

    with closing(connect()) as c:
        c.executescript("""
            CREATE TABLE sites(id INTEGER PRIMARY KEY,url TEXT,api_status TEXT,
                               consumer_key TEXT DEFAULT '',consumer_secret TEXT DEFAULT '');
            INSERT INTO sites(id,url) VALUES(1,'https://site1.invalid'),(2,'https://site2.invalid'),
                                            (3,'https://site3.invalid');
            CREATE TABLE settings(key TEXT PRIMARY KEY,value TEXT);
            CREATE TABLE order_notes(wc_note_id INTEGER,order_id TEXT,note TEXT,date_created TEXT,
                customer_note INTEGER,author TEXT,added_by_user INTEGER,UNIQUE(order_id,wc_note_id));
            CREATE TABLE oms_order_fulfillment_state(order_id TEXT PRIMARY KEY,revision INTEGER,
                plan_hash TEXT,aggregate_status TEXT,has_shortage INTEGER,manual_review INTEGER,manual_reason TEXT);
        """)
        c.execute('CREATE TABLE orders(id TEXT PRIMARY KEY,'
                  + ','.join(k + ' TEXT' for k in sync_utils.WC_ORDER_FIELDS if k != 'id')
                  + ',woo_id INTEGER,updated_at TEXT,delivery_confirmed INTEGER,'
                    'carrier_status TEXT,carrier_status_at TEXT,warehouse_id INTEGER)')
        webhook.init_woo_order_webhook_tables(c)
    return OrderLab(connect, monkeypatch)


@pytest.mark.parametrize('config', [None, '', '   ', '\t', 'ALL', ' aLl ', '*'])
def test_default_all_positive_sites(monkeypatch, config):
    if config is None:
        monkeypatch.delenv('WOO_SYNC_VERSION_SITES', raising=False)
    else:
        monkeypatch.setenv('WOO_SYNC_VERSION_SITES', config)
    sites = pilot_sites()
    assert all(i in sites for i in (1, 2, 2147483648, 9223372036854775807))
    assert all(i not in sites for i in (0, -1, True, None, 1.0, '1'))


@pytest.mark.parametrize('config', ['aBc', '-1', '1,,2', '1,  ,2', '1,0', '1,abc', '1,', ',2',
                                    '01', '+2', '1.0', '1，2', 'all,1', '１', '9' * 5000],
                         ids=lambda v: v[:18])
def test_invalid_config_disables_whole_list(lab, monkeypatch, caplog, config):
    monkeypatch.setenv('WOO_SYNC_VERSION_SITES', config)
    with caplog.at_level(logging.ERROR, logger='sync_order_versions'):
        assert not pilot_sites()
        assert lab.save(order(3))['written'] == 1
        result = lab.save(order(1))
    assert result['written'] == 1 and 'version_skips' not in result
    assert any(r.levelno == logging.ERROR and 'WOO_SYNC_VERSION_SITES' in r.message for r in caplog.records)


def test_zoned_fallback_and_utc_rules():
    local = order(date_modified_gmt=None, date_modified='2026-12-17T06:00:02+01:00')
    assert revision(order()) == revision(local)
    assert decide([order(1), local], order())[1] == 'repeat'
    assert decide([order(3)], order(date_modified_gmt=None))[1] == 'missing'
    for bad in ('', False, 0, 'bad', '2026-12-17T05:00:02+01:00'):
        assert revision(dict(local, date_modified_gmt=bad)) is None
    assert revision(dict(local, date_modified='2026-12-17T04:00:02-00:60')) is None


class VersionContract:
    """同一组业务断言由文件 SQLite 和独立 PostgreSQL 17 分别执行。"""

    @pytest.mark.parametrize('config,enabled,invalid', [
        (None, True, False), ('', True, False), (' \t ', True, False), ('aLL', True, False),
        (' * ', True, False), ('2, 1,2', True, False), ('2, 3', False, False), ('oFf', False, False),
        ('abc', False, True), ('-1', False, True), ('1,,2', False, True),
    ])
    def test_configuration_controls_real_writes(self, lab, monkeypatch, caplog, config, enabled, invalid):
        if config is None:
            monkeypatch.delenv('WOO_SYNC_VERSION_SITES', raising=False)
        else:
            monkeypatch.setenv('WOO_SYNC_VERSION_SITES', config)
        with caplog.at_level(logging.ERROR, logger='sync_order_versions'):
            assert lab.push(order(3, status='completed'))['written'] == 1
            result = lab.page(order(1))
        assert result['written'] == int(not enabled)
        assert result.get('version_skips') == ({'1-111': 'stale'} if enabled else None)
        assert lab.query("SELECT status FROM orders WHERE id='1-111'") == [
            ('completed' if enabled else 'processing',)]
        assert any(r.levelno == logging.ERROR and 'WOO_SYNC_VERSION_SITES' in r.message
                   for r in caplog.records) == invalid

    def test_replayed_ten_times_then_old_and_newer_versions(self, lab):
        item = order(status='completed')
        original = deepcopy(item)
        results = [lab.save(item) for _ in range(10)]
        assert sum(r['written'] for r in results) == sum(len(r['planning_candidates']) for r in results) == 1
        assert all(r['version_skips'] == {'1-111': 'repeat'} for r in results[1:])
        assert item == original
        assert lab.save(order(1))['version_skips'] == {'1-111': 'stale'}
        assert lab.save(order(2))['version_skips'] == {'1-111': 'conflict'}
        assert lab.query("SELECT status FROM orders WHERE id='1-111'") == [('completed',)]
        assert lab.save(order(3, status='refunded'))['written'] == 1
        assert lab.query("SELECT status FROM orders WHERE id='1-111'") == [('refunded',)]

    def test_same_second_multiple_versions_and_cross_site_numbers(self, lab):
        same = order(source='https://site2.invalid')
        r = lab.save(order(3), order(1), order(3), same)
        assert r['inserted'] == r['written'] == len(r['planning_candidates']) == 2
        assert {p['order_id'] for p in r['planning_candidates']} == {'1-111', '2-111'}
        assert lab.save(order(4), order(4, shipping={'city': 'different'}))['version_skips'] == {
            '1-111': 'conflict'
        }
        assert lab.save(order(4, line_items=[]))['written'] == 1
        assert lab.save(order(4))['version_skips'] == {'1-111': 'conflict'}
        assert lab.query("SELECT date_modified_gmt FROM orders WHERE id='2-111'") == [(same['date_modified_gmt'],)]

    @pytest.mark.parametrize('value', [None, 'bad', '2026-12-17', '2026-11-31T24:00:00',
                                       '2026-12-17T08:00:00+03:00'])
    def test_missing_or_ambiguous_clock(self, lab, value):
        assert lab.save(order(date_modified_gmt=value))['version_skips'] == {'1-111': 'missing'}
        assert lab.query("SELECT COUNT(*) FROM orders WHERE id='1-111'") == [(0,)]
        assert lab.query("SELECT COUNT(*) FROM orders") == [(0,)]
        lab.save(order())
        lab.query("UPDATE orders SET date_modified_gmt=? WHERE id='1-111' RETURNING id", (value,))
        assert lab.save(order(4))['version_skips'] == {'1-111': 'missing'}

    def test_offset_and_equivalent_facts(self, lab):
        item = order()
        del item['date_modified_gmt']
        item['date_modified'] = '2026-12-17T00:00:02-05:00'
        assert lab.save(item)['inserted'] == 1
        assert lab.save(order(total='17.2'))['version_skips'] == {'1-111': 'repeat'}
        assert lab.save(order(date_modified_gmt=None, date_modified='2026-12-17T07:00:01+02:00'))[
            'version_skips'] == {'1-111': 'stale'}
        assert lab.save(order(date_modified_gmt='2026-12-17T05:00:03Z'))['written'] == 1

    def test_identity_and_site_scope(self, lab):
        with pytest.raises(ValueError):
            lab.save(order(), expected_site=2)
        with pytest.raises(ValueError):
            lab.save(order(), expected_site=1, expected_woo=222)
        assert lab.query("SELECT COUNT(*) FROM orders WHERE id='1-111'") == [(0,)]
        assert lab.query("SELECT COUNT(*) FROM orders") == [(0,)]
        lab.save(order())
        lab.query("UPDATE orders SET source='https://site2.invalid' WHERE id='1-111' RETURNING id")
        assert lab.save(order(3))['version_skips'] == {'1-111': 'identity'}
        lab.query("UPDATE orders SET source='https://site1.invalid',woo_id=112 WHERE id='1-111' RETURNING id")
        assert lab.save(order(4))['version_skips'] == {'1-111': 'identity'}

    @pytest.mark.parametrize('config', ['off', ' 0 ', 'nONe', 'FaLSe', ' 2, 3, 2 '])
    def test_nonpilot_and_disabled_maintain_existing_behavior(self, lab, monkeypatch, config):
        for source in ('https://site3.invalid', 'https://site1.invalid'):
            if source.endswith('site1.invalid'):
                monkeypatch.setenv('WOO_SYNC_VERSION_SITES', config)
            item = order(source=source)
            assert lab.save(item)['written'] == 1
            result = lab.save(item)
            assert result['written'] == 1 and 'version_skips' not in result
        assert lab.plans == lab.notifications == []
        page = lab.page(order(1))
        assert page['written'] == 1
        candidate = dict(order_id='1-111', status='processing', source=order()['source'],
                         date_modified=order(1)['date_modified'])
        assert page['planning_candidates'] == lab.plans == lab.notifications == [candidate]
        lab.inbox('lab-default', 'queued')
        assert lab.push(order(1))['written'] == 1
        assert lab.plans == lab.notifications == [candidate, candidate]
        assert lab.query("SELECT status FROM woo_webhook_deliveries WHERE delivery_key='lab-default'") == [
            ('synced',)]
        assert len(lab.notifications) == 2
        if ',' in config:
            assert 2 in pilot_sites() and 3 in pilot_sites() and 1 not in pilot_sites()
            assert lab.save(order(3, source='https://site2.invalid'))['written'] == 1
            assert lab.save(order(2, source='https://site2.invalid'))['version_skips'] == {'2-111': 'stale'}

    def test_notes_can_arrive_late_without_restoring_old_text(self, lab):
        assert lab.save(order(), notes=[note(1, 'original')])['notes'] == 1
        assert lab.save(order(1), notes=[note(1, 'stale'), note(3, 'stale')])['notes'] == 0
        notes = [note(1, 'old'), note(2, 'new'), note(4, 'cross-site', '2-111')]
        assert lab.save(order(), notes=notes)['notes'] == 1
        assert lab.save(order(), notes=notes)['notes'] == 0
        assert lab.query("SELECT wc_note_id,note FROM order_notes WHERE order_id='1-111' ORDER BY wc_note_id") == [
            (1, 'original'), (2, 'new')]
        assert lab.query("SELECT order_id,wc_note_id,note FROM order_notes ORDER BY order_id,wc_note_id") == [
            ('1-111', 1, 'original'), ('1-111', 2, 'new')]
        assert lab.query("SELECT * FROM order_notes WHERE order_id='2-111'") == []

    @pytest.mark.parametrize('reverse', [True, False])
    def test_highest_version_batch_and_notes(self, lab, reverse):
        batch = [order(1), order(4), order(3), order(4)]
        if reverse:
            batch.reverse()
        assert lab.save(*batch, notes=[note(1, 'ambiguous')])['notes'] == 0
        assert lab.save(order(4), order(4), notes=[note(2, 'repeat')])['notes'] == 0
        conflict = lab.save(order(5), order(5, refunds=[{'id': 1}]), order(1), notes=[note(3, 'conflict')])
        assert conflict['version_skips'] == {'1-111': 'conflict'} and not conflict['planning_candidates']
        assert lab.query("SELECT date_modified_gmt FROM orders WHERE id='1-111'") == [(order(4)['date_modified_gmt'],)]
        assert lab.query("SELECT note FROM order_notes WHERE order_id='1-111'") == []
        assert lab.save(order(4), notes=[note(4, 'late')])['notes'] == 1

    @pytest.mark.parametrize('reverse', [False, True])
    @pytest.mark.parametrize('left,right', [
        (True, 1), (False, 0), ([{'flag': [True]}], [{'flag': [1]}]),
        ({'nested': [False]}, {'nested': [0]}), ([1, 2], [2, 1]), (1, '1'),
    ])
    def test_same_second_json_types_and_array_order(self, lab, reverse, left, right):
        pair = [order(5, meta_data=[{'key': 'flag', 'value': x}]) for x in (left, right)]
        if reverse:
            pair.reverse()
        with closing(lab.connect()) as c:
            result = sync_utils.save_orders_to_db(pair, c)
        assert result['version_skips'] == {'1-111': 'conflict'}
        assert result['written'] == 0 and result['planning_candidates'] == result['version_note_ids'] == []
        assert lab.query('SELECT id FROM orders') == lab.query('SELECT order_id FROM order_notes') == []
        assert lab.plans == lab.notifications == []
        assert lab.save(pair[0], notes=[note(91, '初始')])['notes'] == 1
        before = lab.snapshot()
        rejected = lab.push(pair[1], notes=[note(91, '覆盖'), note(92, '多写')])
        assert rejected['ignored'] == 'conflict' and not rejected['written']
        assert lab.snapshot() == before

    def test_json_object_key_order_and_equivalent_numbers(self, lab):
        a = order(meta_data=[{'key': 'flag', 'value': {'n': 1, 'a': [True, 0]}}])
        b = order(meta_data=[{'value': {'a': [True, 0.0], 'n': 1.0}, 'key': 'flag'}])
        assert lab.save(a, b)['written'] == 1
        assert lab.push(b, notes=[note(91, '新增')])['ignored'] == 'repeat'
        assert lab.query('SELECT order_id,wc_note_id,note FROM order_notes') == [('1-111', 91, '新增')]
        assert lab.plans == lab.notifications == []

    @pytest.mark.parametrize('full', [True, False])
    @pytest.mark.parametrize('kind', ['stale', 'missing', 'conflict', 'identity', 'repeat', 'multi', 'mixed'])
    def test_direct_page_note_scope_and_counts(self, lab, full, kind):
        base = order(5, status='completed')
        lab.save(base, notes=[note(91, '初始')])
        lab.save(order(8, source='https://site2.invalid'), notes=[note(91, '另站', '2-111')])
        if kind == 'identity':
            lab.query("UPDATE orders SET woo_id=112 WHERE id='1-111' RETURNING id")
        batch = {
            'stale': [order(3)], 'missing': [order(6, date_modified_gmt='bad')],
            'conflict': [order(5)], 'identity': [order(7)], 'repeat': [base],
            'multi': [base, base], 'mixed': [order(7), order(3)],
        }[kind]
        result, calls = lab.direct([batch], full=full)
        written = int(kind == 'mixed')
        assert result['status'] == 'success'
        assert result['new_orders'] == (written if full else 0)
        assert result['updated_orders'] == (0 if full else written)
        assert calls == (['orders/111/notes'] if kind == 'repeat' else [])
        assert result['notes_checked'] == len(calls)
        expected = [('1-111', 91, '初始')]
        if kind == 'repeat':
            expected.append(('1-111', 92, '新增'))
            assert lab.direct([batch], full=full)[0]['notes_checked'] == 1
        assert lab.query("SELECT order_id,wc_note_id,note FROM order_notes ORDER BY 1,2") == (
            expected + [('2-111', 91, '另站')])
        assert lab.query("SELECT id,date_modified_gmt FROM orders ORDER BY id") == [
            ('1-111', order(7 if written else 5)['date_modified_gmt']), ('2-111', order(8)['date_modified_gmt'])]
        assert len(lab.plans) == len(lab.notifications) == written
        assert lab.query('SELECT order_id FROM order_note_sync_state') == ([('1-111',)] if calls else [])

    @pytest.mark.parametrize('full', [True, False])
    def test_direct_page_rechecks_after_remote_read_and_rolls_back(self, lab, monkeypatch, full):
        lab.save(order(5), notes=[note(91, '初始')])
        before = lab.snapshot()
        write = sync_utils.upsert_order_notes_in_transaction

        def fail_after_notes(*args, **kwargs):
            assert write(*args, **kwargs) == 2
            raise RuntimeError('合成写入故障')

        with monkeypatch.context() as m:
            m.setattr(sync_utils, 'upsert_order_notes_in_transaction', fail_after_notes)
            failed, _ = lab.direct([[order(7)]], full=full)
        assert failed == {'status': 'error', 'message': '合成写入故障'}
        assert lab.snapshot() == before
        assert lab.query('SELECT order_id FROM order_note_sync_state') == []

        committed = []

        def concurrent_webhook():
            committed.append(lab.push(order(9, status='completed'), notes=[note(91, '高版本')]))

        result, calls = lab.direct([[order(7)]], full=full, during_notes=concurrent_webhook)
        assert calls == ['orders/111/notes'] and len(committed) == committed[0]['written'] == 1
        assert result['new_orders'] == result['updated_orders'] == result['notes_checked'] == 0
        assert lab.query('SELECT status,date_modified_gmt FROM orders') == [
            ('completed', order(9)['date_modified_gmt'])]
        assert lab.query('SELECT wc_note_id,note FROM order_notes') == [(91, '高版本')]
        assert lab.query('SELECT order_id FROM order_note_sync_state') == []
        assert len(lab.plans) == len(lab.notifications) == 1

    @pytest.mark.parametrize('full', [True, False])
    @pytest.mark.parametrize('active', [0, 1])
    def test_direct_multiple_pages_keep_rejected_orders_out_of_rotation(self, lab, full, active):
        lab.save(order(8), order(1, id=112), notes=[note(91, '初始')])
        pages = [[order(3), order(1, id=113, status='checkout-draft')], [order(7, id=114)]]
        result, calls = lab.direct(pages, full=full, active=active)
        assert result['new_orders'] == int(full) and result['updated_orders'] == int(not full)
        assert calls == ['orders/114/notes'] + ['orders/112/notes'] * active
        assert result['notes_checked'] == len(calls)
        assert lab.query("SELECT wc_note_id,note FROM order_notes WHERE order_id='1-111'") == [(91, '初始')]
        assert lab.query("SELECT id FROM orders ORDER BY id") == [('1-111',), ('1-112',), ('1-114',)]
        assert lab.plans == lab.notifications and [p['order_id'] for p in lab.plans] == ['1-114']
        assert lab.query("SELECT wc_note_id,note FROM order_notes WHERE order_id='1-114' ORDER BY 1") == [
            (91, '回源正文'), (92, '新增')]

    @pytest.mark.parametrize('full', [True, False])
    @pytest.mark.parametrize('pages', [[], [[order(3, status='checkout-draft')]], [[order(4, date_modified_gmt=None)]]])
    def test_direct_no_valid_order_preserves_independent_rotation(self, lab, full, pages):
        lab.save(order(2, id=112))
        result, calls = lab.direct(pages, full=full, active=1)
        assert result['new_orders'] == result['updated_orders'] == 0
        assert result['notes_checked'] == 1 and calls == ['orders/112/notes']
        assert lab.query('SELECT id FROM orders') == [('1-112',)]
        assert lab.plans == lab.notifications == []

    @pytest.mark.parametrize('full', [True, False])
    @pytest.mark.parametrize('config', ['off', '2,3'])
    def test_direct_legacy_note_path(self, lab, monkeypatch, full, config):
        monkeypatch.setenv('WOO_SYNC_VERSION_SITES', config)
        lab.save(order(5, status='completed'), notes=[note(91, '初始')])
        result, calls = lab.direct([[order(3)]], full=full)
        assert result['new_orders'] == int(full) and result['updated_orders'] == int(not full)
        assert calls == ['orders/111/notes'] and result['notes_checked'] == 1
        assert lab.query('SELECT status FROM orders') == [('processing',)]
        assert lab.query('SELECT wc_note_id,note FROM order_notes ORDER BY 1') == [(91, '回源正文'), (92, '新增')]
        assert len(lab.plans) == len(lab.notifications) == 1

    @pytest.mark.parametrize('full', [True, False])
    @pytest.mark.parametrize('other_page', [True, False])
    @pytest.mark.parametrize('setting,event,guarded', [
        (None, 'webhook', True), (None, 'archive', True), (None, 'normal', True),
        ('1,2', 'webhook', True), ('1', 'archive', True), (None, 'rebound', True),
        ('2,3', 'webhook', False), ('off', 'webhook', False), ('off', 'archive', False),
    ])
    def test_independent_rotation_after_commit(self, lab, monkeypatch, full, other_page, setting, event, guarded):
        """冻结旧响应，必须等另一连接提交且第三连接读回后才允许轮询保存。"""
        if setting is None:
            monkeypatch.delenv('WOO_SYNC_VERSION_SITES', raising=False)
        else:
            monkeypatch.setenv('WOO_SYNC_VERSION_SITES', setting)
        monkeypatch.setattr(sync_utils, 'DB_FILE', os.getenv('WOO_SQLITE_PATH', sync_utils.DB_FILE))
        first, newer = order(5), order(9, status='completed')
        old_time, new_time = first['date_modified_gmt'], newer['date_modified_gmt']
        lab.save(first, notes=[dict(note(91, '初始正文'), date_created=old_time)])
        claimed = lab.inbox('轮询前认领', 'fetching')
        prior = [] if full else [('2001-01-01T00:00:00',)]
        with closing(lab.connect()) as c:
            sync_utils._ensure_note_sync_state(c)
            if prior:
                c.execute("INSERT INTO order_note_sync_state VALUES ('1-111',?)", prior[0])
            c.commit()

        fixed, release = Event(), Event()
        calls, waiting = [], []

        def get(path, params=None):
            calls.append(path)
            if path == 'orders':
                assert ('modified_after' in params) == (not full)
                rows = [order(4, id=112, status='completed')] if other_page and params['page'] == 1 else []
            elif path == 'orders/112/notes':
                rows = [{'id': 93, 'note': '本页备注', 'date_created': old_time}]
            else:
                assert path == 'orders/111/notes'
                payload = json.dumps([{'id': 91, 'note': '旧响应', 'date_created': old_time},
                                      {'id': 92, 'note': '随附', 'date_created': old_time}])
                writer = sync_utils.get_thread_db_connection()
                waiting.append((writer, writer.in_transaction))
                fixed.set()
                assert release.wait(timeout=15)
                rows = json.loads(payload)
            return Mock(status_code=200, json=Mock(return_value=rows))

        def read(c, sql):
            rows = [tuple(row) for row in c.execute(sql)]
            c.commit()
            return rows

        master = "SELECT status,date_modified_gmt FROM orders WHERE id='1-111'"
        notes = "SELECT wc_note_id,note,date_created FROM order_notes WHERE order_id='1-111' ORDER BY 1"
        checkpoint = "SELECT last_synced_at FROM order_note_sync_state WHERE order_id='1-111'"
        deliveries = 'SELECT id,status FROM woo_webhook_deliveries ORDER BY id'
        site = 'SELECT api_status FROM sites WHERE id=1'
        monkeypatch.setattr(sync_utils, 'create_robust_wcapi', lambda *args: Mock(get=get))
        old_site = lab.query(site)
        try:
            with closing(lab.connect()) as reader, ThreadPoolExecutor(1) as pool:
                work = pool.submit(sync_utils.sync_site, first['source'], 'test', 'test',
                                   full_history=full, sync_days=1, notes_active_limit=1, note_workers=1)
                try:
                    assert fixed.wait(timeout=10)
                    assert waiting[0][0] is not reader
                    if guarded:
                        assert not waiting[0][1]
                    assert read(reader, master) == [('processing', old_time)]
                    assert read(reader, notes) == [(91, '初始正文', old_time)]
                    assert read(reader, checkpoint) == prior
                    assert read(reader, deliveries) == [(claimed, 'fetching')]
                    if event == 'webhook':
                        high = dict(note(91, '新版备注'), date_created=new_time)
                        assert lab.push(newer, notes=[high], delivery_ids=[claimed])['written'] == 1
                    if event == 'archive':
                        lab.query("UPDATE sites SET api_status='archived' WHERE id=1 RETURNING id")
                    if event == 'rebound':
                        lab.query("UPDATE sites SET url='https://moved.invalid' WHERE id=1 RETURNING id")
                        assert read(reader, 'SELECT url FROM sites WHERE id=1') == [('https://moved.invalid',)]
                    expected_master = [('completed', new_time)] if event == 'webhook' else [('processing', old_time)]
                    expected_notes = [(91, '新版备注', new_time)] if event == 'webhook' else [(91, '初始正文', old_time)]
                    expected_delivery = [(claimed, 'synced' if event == 'webhook' else 'fetching')]
                    assert read(reader, master) == expected_master
                    assert read(reader, notes) == expected_notes
                    assert read(reader, deliveries) == expected_delivery
                    assert read(reader, checkpoint) == prior
                    if event == 'archive':
                        assert read(reader, site) == [('archived',)]
                finally:
                    release.set()
                result = work.result(timeout=10)
                valid = not guarded or event == 'normal'
                assert result == dict(status='success', fetched_orders=int(other_page),
                                      new_orders=int(other_page and full), updated_orders=int(other_page and not full),
                                      notes_checked=int(other_page) + int(valid), note_failures=0)
                assert calls.count('orders/111/notes') == 1
                assert calls.count('orders/112/notes') == int(other_page)
                assert read(reader, master) == expected_master
                assert read(reader, deliveries) == expected_delivery
                if event == 'archive':
                    assert read(reader, site) == [('archived',)]
                if valid:
                    assert read(reader, notes) == [(91, '旧响应', old_time), (92, '随附', old_time)]
                    mark = read(reader, checkpoint)
                    assert len(mark) == 1 and mark[0][0] and mark != prior
                else:
                    assert read(reader, notes) == expected_notes
                    assert read(reader, checkpoint) == prior
                assert read(reader, "SELECT wc_note_id,note FROM order_notes WHERE order_id='1-112'") == [
                    (93, '本页备注')] * int(other_page)
                assert read(reader, "SELECT order_id FROM order_note_sync_state WHERE order_id='1-112'") == [
                    ('1-112',)] * int(other_page)
                assert lab.plans == lab.notifications
                assert [x['order_id'] for x in lab.plans] == ['1-112'] * int(other_page) + [
                    '1-111'] * int(event == 'webhook')
        finally:
            if event == 'archive':
                lab.query('UPDATE sites SET api_status=? WHERE id=1 RETURNING id', (old_site[0][0],))
            if event == 'rebound':
                lab.query('UPDATE sites SET url=? WHERE id=1 RETURNING id', (first['source'],))

    @pytest.mark.parametrize('change', [
        'source', 'woo', 'deleted', 'earlier', 'missing', 'same_second', 'missing_before', 'equivalent',
    ])
    def test_rotation_revalidates_each_candidate(self, lab, change):
        first = order(5)
        if change == 'missing_before':
            first['date_modified_gmt'] = None
            first['date_modified'] = '2026-12-17T06:00:05+01:00'
        lab.save(first, order(4, id=112), notes=[note(91, '保留')])
        if change == 'missing_before':
            lab.query("UPDATE orders SET date_modified='2026-12-17T05:00:05' WHERE id='1-111' RETURNING id")
        statements = {
            'source': "UPDATE orders SET source='https://site2.invalid'",
            'woo': 'UPDATE orders SET woo_id=113',
            'deleted': 'DELETE FROM orders',
            'earlier': "UPDATE orders SET date_modified_gmt='2026-12-17T05:00:02'",
            'missing': 'UPDATE orders SET date_modified_gmt=NULL',
            'same_second': "UPDATE orders SET status='completed'",
            'equivalent': "UPDATE orders SET date_modified_gmt=NULL,date_modified='2026-12-17T06:00:05+01:00'",
        }
        changed = []
        sql = "SELECT id,source,woo_id,status,date_modified_gmt,date_modified FROM orders ORDER BY id"

        def change_once():
            if not changed:
                if change in statements:
                    assert lab.query(statements[change] + " WHERE id='1-111' RETURNING id") == [('1-111',)]
                changed.append(lab.query(sql))

        result, calls = lab.direct([], full=True, active=2, during_notes=change_once)
        assert len(changed) == 1 and lab.query(sql) == changed[0]
        assert sorted(calls) == ['orders/111/notes'] * int(change != 'missing_before') + ['orders/112/notes']
        valid = change == 'equivalent'
        assert result == dict(status='success', fetched_orders=0, new_orders=0, updated_orders=0,
                              notes_checked=1 + int(valid), note_failures=0)
        fresh = [(91, '回源正文'), (92, '新增')]
        assert lab.query("SELECT wc_note_id,note FROM order_notes WHERE order_id='1-111' ORDER BY 1") == (
            fresh if valid else [(91, '保留')])
        assert lab.query("SELECT wc_note_id,note FROM order_notes WHERE order_id='1-112' ORDER BY 1") == fresh
        assert lab.query('SELECT order_id FROM order_note_sync_state ORDER BY 1') == (
            [('1-111',)] * int(valid) + [('1-112',)])
        assert lab.query('SELECT id FROM woo_webhook_deliveries') == []
        assert lab.plans == lab.notifications == []

    def test_rotation_rollback_and_retry(self, lab, monkeypatch):
        lab.save(order(5), notes=[note(91, '原文')])
        api = Mock()
        api.get.return_value = Mock(status_code=200, json=lambda: [{'id': 91, 'note': '更新'}, {'id': 92, 'note': '新'}])
        save = sync_utils._save_fetched_notes

        observed = []

        def fail_after_checkpoint(c, *args):
            assert save(c, *args) == dict(synced=1, failed=0, notes=2)
            assert c.execute('SELECT order_id FROM order_note_sync_state').fetchone()[0] == '1-111'
            assert lab.query('SELECT order_id FROM order_note_sync_state') == []
            observed.append('真实写入后')
            raise RuntimeError('模拟独立轮询检查点写入失败')

        before = lab.snapshot()
        with closing(lab.connect()) as c, monkeypatch.context() as m:
            m.setattr(sync_utils, '_save_fetched_notes', fail_after_checkpoint)
            failed = sync_utils.sync_order_notes(api, order()['source'], c, active_limit=1)
        assert observed == ['真实写入后']
        assert failed == dict(candidates=1, synced=0, failed=1, notes=0)
        assert lab.snapshot() == before
        assert lab.query('SELECT order_id FROM order_note_sync_state') == []
        with closing(lab.connect()) as c:
            retry = sync_utils.sync_order_notes(api, order()['source'], c, active_limit=1)
        assert retry == dict(candidates=1, synced=1, failed=0, notes=2)
        assert lab.query('SELECT wc_note_id,note FROM order_notes ORDER BY 1') == [(91, '更新'), (92, '新')]
        assert lab.query('SELECT order_id FROM order_note_sync_state') == [('1-111',)]
        assert lab.plans == lab.notifications == []


    def test_same_time_each_business_fact(self, lab):
        item = order()
        lab.save(item)
        before = lab.snapshot()
        for field, value in {
            'total': '17.21', 'total_tax': '0.01', 'shipping_total': '1', 'shipping_tax': '2',
            'cart_tax': '3', 'discount_total': '4', 'discount_tax': '5', 'prices_include_tax': True,
            'status': 'cancelled', 'currency': 'EUR', 'payment_method': 'cod', 'payment_method_title': 'test',
            'order_key': 'other', 'number': '112', 'transaction_id': 'txn', 'customer_note': 'x',
            'date_created': '2026-12-01', 'date_created_gmt': '2026-12-01', 'created_via': 'api', 'cart_hash': 'x',
            'line_items': [], 'shipping_lines': [{}], 'billing': {'city': 'a'}, 'shipping': {'city': 'b'},
            'meta_data': [{'id': 1}], 'refunds': [{}], 'fee_lines': [{}], 'tax_lines': [{}], 'coupon_lines': [{}],
        }.items():
            result = lab.save(dict(item, **{field: value}), notes=[note(1, field)])
            assert result['version_skips'] == {'1-111': 'conflict'}, field
            assert not result['written'] and not result['planning_candidates'] and not result['notes']
        assert lab.snapshot() == before

    @pytest.mark.parametrize('state', ['completed', 'cancelled', 'shipped', 'on-hold'])
    @pytest.mark.parametrize('entry', ['push', 'page'])
    def test_delayed_processing_preserves_local_state(self, lab, monkeypatch, state, entry):
        monkeypatch.delenv('WOO_SYNC_VERSION_SITES', raising=False)
        assert lab.push(order(4, status=state))['inserted'] == 1
        lab.query("""UPDATE orders SET delivery_confirmed=1,carrier_status='delivered',
                     carrier_status_at='2026-12-18',warehouse_id=11 WHERE id='1-111' RETURNING id""")
        lab.query("""INSERT INTO oms_order_fulfillment_state
                     (order_id,revision,plan_hash,aggregate_status,has_shortage,manual_review)
                     VALUES ('1-111',3,'lab','allocated',0,1) RETURNING order_id""")
        before = lab.snapshot()
        assert len(lab.plans) == len(lab.notifications) == 1
        result = getattr(lab, entry)(order(1))
        assert result['written'] == result['changed'] == result['inserted'] == 0
        if entry == 'push':
            assert result['ignored'] == 'stale'
        else:
            assert result['version_skips'] == {'1-111': 'stale'}
            assert result['planning_candidates'] == []
        assert lab.snapshot() == before
        assert getattr(lab, entry)(order(5, status='refunded'))['written'] == 1
        assert lab.query("""SELECT status,delivery_confirmed,carrier_status,carrier_status_at,warehouse_id
                            FROM orders WHERE id='1-111'""") == [('refunded', 1, 'delivered', '2026-12-18', 11)]
        assert lab.snapshot()[1] == before[1]
        assert len(lab.plans) == len(lab.notifications) == 2

    def test_guard_does_not_commit_on_behalf_of_caller(self, lab):
        with closing(lab.connect()) as c:
            result = sync_utils.upsert_orders_in_transaction([order()], c)
            sync_utils.upsert_order_notes_in_transaction([note(1, 'rollback')], c, order_result=result)
            c.rollback()
        assert lab.query("SELECT count(*) FROM orders WHERE id='1-111'") == [(0,)]
        assert lab.query("SELECT COUNT(*) FROM orders") == [(0,)]
        assert lab.query("SELECT count(*) FROM order_notes WHERE order_id='1-111'") == [(0,)]
        assert lab.query("SELECT COUNT(*) FROM order_notes") == [(0,)]

    def test_six_independent_transactions(self, lab):
        barrier = Barrier(6)

        def worker(version):
            with closing(lab.connect()) as c:
                identity = c.execute('SELECT pg_backend_pid()').fetchone()[0] if hasattr(c, '_raw') else id(c)
                barrier.wait(timeout=10)
                result = sync_utils.upsert_orders_in_transaction([order(version)], c)
                c.commit()
                return identity, result

        with ThreadPoolExecutor(6) as pool:
            futures = [pool.submit(worker, v) for v in [1, 4, 4, 2, 2, 3]]
            results = [f.result(timeout=20) for f in futures]
        assert len({i for i, _ in results}) == 6
        assert sum(r['inserted'] for _, r in results) == 1
        assert lab.query("SELECT date_modified_gmt FROM orders WHERE id='1-111'") == [('2026-12-17T05:00:04',)]

    @pytest.mark.parametrize('reason', ['synced', 'repeat', 'stale', 'conflict', 'identity', 'missing', 'failure'])
    @pytest.mark.parametrize('with_old', [True, False])
    def test_fetch_never_settles_new_arrivals(self, lab, monkeypatch, reason, with_old):
        import redis
        import sync_tasks

        monkeypatch.setattr(sync_tasks, 'get_connection', lab.connect)
        monkeypatch.setattr(redis.Redis, 'from_url', Mock(return_value=Mock(get=Mock(return_value=b'1'))))
        sent = []
        monkeypatch.setattr(sync_tasks.write_webhook_order, 'apply_async', lambda args: sent.extend(args))
        old = [lab.inbox(s, s) for s in ('queued', 'coalesced', 'fetching')] if with_old else []
        if reason not in ('synced', 'failure'):
            lab.save(order())
        if reason == 'identity':
            lab.query("UPDATE orders SET woo_id=999 WHERE id='1-111' RETURNING id")
        incoming = {'stale': order(1), 'conflict': order(total='0.10'),
                    'missing': order(date_modified_gmt='bad')}.get(reason, order())

        def fetch(*args):
            assert lab.query("SELECT id,status FROM woo_webhook_deliveries WHERE woo_order_id=111 ORDER BY id") == [
                (i, 'fetching') for i in old]
            lab.inbox('later', 'queued')
            lab.inbox('later-coalesced', 'coalesced')
            if reason == 'failure':
                raise webhook.WooWebhookApiError('模拟回源失败', status_code=403)
            return {'order': incoming, 'notes': [note(1, 'late')]}

        monkeypatch.setattr(webhook, 'fetch_single_order_from_woo', fetch)
        fetched = sync_tasks.fetch_webhook_order.run(1, 111)
        if reason == 'failure':
            assert not sent and fetched['error'] == '模拟回源失败'
        else:
            assert len(sent) == 1 and sent[0]['delivery_ids'] == old
            result = sync_tasks.write_webhook_order.run(sent[0])
            if reason == 'synced':
                assert result['written'] == 1
            else:
                assert result['ignored'] == reason
        status = 'synced' if reason == 'synced' else ('ignored' if reason in ('repeat', 'stale') else 'error')
        assert lab.query("SELECT status FROM woo_webhook_deliveries WHERE woo_order_id=111 ORDER BY id") == (
            [(status,)] * len(old) + [('queued',), ('coalesced',)])
        if with_old and reason in REASONS:
            assert lab.query("SELECT error_message FROM woo_webhook_deliveries WHERE id=?", (old[0],)) == [
                (REASONS[reason],)]
        assert len(lab.plans) == len(lab.notifications) == int(reason == 'synced')
        assert lab.query("SELECT note FROM order_notes WHERE order_id='1-111'") == (
            [('late',)] if reason in ('synced', 'repeat') else [])

    @pytest.mark.parametrize('reason', ['order_not_found', 'draft_order', 'site_archived'])
    def test_ignored_receipts_stay_in_claimed_scope(self, lab, reason):
        early, later = lab.inbox('early', 'fetching'), lab.inbox('later', 'queued')
        if reason == 'site_archived':
            lab.query("UPDATE sites SET api_status='archived' WHERE id=1 RETURNING id")
        try:
            item = order(status='checkout-draft') if reason == 'draft_order' else order()
            assert lab.push(item, not_found=reason == 'order_not_found', delivery_ids=[early])['ignored'] == reason
            assert lab.query("SELECT id,status FROM woo_webhook_deliveries ORDER BY id") == [
                (early, 'ignored'), (later, 'queued')]
            assert not lab.plans and not lab.notifications
        finally:
            if reason == 'site_archived':
                lab.query("UPDATE sites SET api_status='ok' WHERE id=1 RETURNING id")

    def test_unclaimed_message_and_failed_write(self, lab, monkeypatch):
        early = lab.inbox('early', 'fetching')
        later = lab.inbox('later', 'queued')
        assert lab.push(order())['written'] == 1
        webhook.mark_webhook_delivery_error(1, 111, '无认领信息')
        assert lab.query("SELECT id,status FROM woo_webhook_deliveries ORDER BY id") == [
            (early, 'fetching'), (later, 'queued')]
        before = lab.snapshot()
        monkeypatch.setattr(webhook, 'upsert_order_notes_in_transaction', Mock(side_effect=RuntimeError('模拟回滚')))
        with pytest.raises(RuntimeError, match='模拟回滚'):
            lab.push(order(3), notes=[note(1, 'failed')], delivery_ids=[early])
        assert lab.snapshot() == before
        webhook.mark_webhook_delivery_error(1, 111, '模拟失败', delivery_ids=[early])
        assert lab.query("SELECT id,status FROM woo_webhook_deliveries ORDER BY id") == [
            (early, 'error'), (later, 'queued')]


class TestSQLiteVersions(VersionContract):
    def test_recent_note_refresh_with_space_separator(self, lab, monkeypatch):
        from datetime import datetime

        clock, api = Mock(), Mock()
        clock.now.return_value = datetime(2026, 12, 31, 7)
        monkeypatch.setattr(sync_utils, 'datetime', clock)
        lab.save(order())
        with closing(lab.connect()) as c:
            c.execute("CREATE TABLE order_note_sync_state(order_id TEXT PRIMARY KEY,last_synced_at TEXT)")
            c.execute("INSERT INTO order_note_sync_state VALUES ('1-111','2026-12-30 23:00:00')")
            c.commit()
            result = sync_utils.sync_order_notes(api, order()['source'], connection=c, active_refresh_interval_hours=24)
        assert result['candidates'] == result['failed'] == 0
        api.get.assert_not_called()

    def test_immediate_precedes_source_and_order_reads(self, lab):
        statements = []
        with closing(lab.connect()) as c:
            c.row_factory = None
            c.set_trace_callback(statements.append)
            assert sync_utils.upsert_orders_in_transaction([order()], c)['written'] == 1
            assert statements[0] == 'BEGIN IMMEDIATE'
            c.commit()
            c.execute('BEGIN')
            assert sync_utils.upsert_orders_in_transaction([order(1)], c)['version_skips'] == {'1-111': 'stale'}
            c.rollback()

    def test_archived_site_rejected(self, lab):
        from site_connection_service import SiteConnectionError

        lab.query("UPDATE sites SET api_status='archived' WHERE id=1 RETURNING id")
        with pytest.raises(SiteConnectionError):
            lab.save(order())
        assert lab.push(order())['ignored'] == 'site_archived'
        assert lab.query('SELECT COUNT(*) FROM orders') == [(0,)]

    def test_rotation_holds_sqlite_write_lock_until_checkpoint(self, lab, monkeypatch):
        lab.save(order(5))
        save = sync_utils._save_fetched_notes
        locked = []

        def observe(c, *args):
            assert c.in_transaction
            with closing(lab.connect()) as other:
                other.execute('PRAGMA busy_timeout=50')
                with pytest.raises(sqlite3.OperationalError, match='locked'):
                    other.execute("UPDATE orders SET status='completed' WHERE id='1-111'")
                locked.append(True)
            return save(c, *args)

        monkeypatch.setattr(sync_utils, '_save_fetched_notes', observe)
        result, calls = lab.direct([], full=False, active=1)
        assert locked == [True] and calls == ['orders/111/notes']
        assert result['notes_checked'] == 1 and result['note_failures'] == 0
        assert lab.query('SELECT id,status FROM orders') == [('1-111', 'processing')]
        assert lab.query('SELECT order_id FROM order_note_sync_state') == [('1-111',)]
