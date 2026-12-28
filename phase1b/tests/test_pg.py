"""真实 Flask 路由、数据库角色、冲突与故障注入。"""

from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from datetime import datetime, timedelta
import json
from pathlib import Path
import subprocess
import time

import psycopg
import pytest
import requests
from psycopg.types.json import Jsonb
from fulfillment_common import get_conn
from fulfillment_service import plan_order
import inventory_replan
from phase1a.core import BJ
from phase1b import store
from phase1b.import_local_uploaded import import_uploaded

BASE = '/api/shipping/cz02/'


def stock_rows(db):
    return db.execute('SELECT * FROM oms_external_stock WHERE warehouse_id=11 ORDER BY sku_barcode').fetchall()


def manual_audits(db):
    return db.execute("SELECT * FROM phase1b.audit WHERE action='手动同步捷克仓库存' ORDER BY at_time").fetchall()


def toggle(target, push, backfill):
    subprocess.run(
        [
            'psql',
            '-X',
            '-q',
            '-v',
            'ON_ERROR_STOP=1',
            '-v',
            'site=' + target,
            '-v',
            'push=' + push,
            '-v',
            'backfill=' + backfill,
            '-f',
            Path(__file__).parents[1] / 'switches.sql',
        ],
        check=True,
    )


def test_switches_and_minimum_privileges(db):
    def enabled():
        return {
            r['site_id']
            for r in db.execute('SELECT * FROM phase1b.site_flags')
            if r['web_push_enabled'] and r['auto_woo_backfill_enabled']
        }

    assert enabled() == {2, 16, 34, 39, 51, 71, 72}
    toggle('4', 'on', 'keep')
    assert 4 not in enabled()
    toggle('all', 'on', 'on')
    assert len(enabled()) == 20
    db.execute(
        'UPDATE phase1b.site_flags SET web_push_enabled=false,auto_woo_backfill_enabled=false '
        'WHERE site_id NOT IN (2,16,34,39,51,71,72)'
    )
    with db.transaction():
        db.execute('SET LOCAL ROLE woo_cz02_sync')
        assert db.execute('SELECT count(id) n FROM public.sites').fetchone()['n'] == 20
        for target in (
            'SELECT consumer_secret FROM public.sites',
            'SELECT * FROM public.sites',
            'SELECT * FROM phase1b.woo_backfill_jobs',
            'SELECT * FROM phase1b.submissions',
        ):
            with pytest.raises(psycopg.errors.InsufficientPrivilege), db.transaction():
                db.execute(target)
    with store.connect() as app:
        for target in (
            'UPDATE phase1b.site_flags SET web_push_enabled=false',
            'INSERT INTO phase1b.woo_backfill_jobs DEFAULT VALUES',
            'DELETE FROM phase1b.audit',
        ):
            with pytest.raises(psycopg.errors.InsufficientPrivilege), app.transaction():
                app.execute(target)


def test_double_submission_and_adoption(db, client, queue, provider, seed):
    oid = seed(1001, display=9001)
    provider.insert('strefa9001', '620' + '1' * 21)
    data, result = queue([oid], post=False)
    assert provider.reads == [{'strefa1001', 'strefa9001'}]
    assert result['rows'][0]['group'] == 'adopted_remote'

    def send(_):
        return client().post(BASE + 'submit', json=data)

    with ThreadPoolExecutor(2) as pool:
        responses = list(pool.map(send, range(2)))
    assert sorted(r.status_code for r in responses) == [200, 409]
    assert db.execute('SELECT count(*) n FROM phase1b.submissions WHERE order_id=%s', (oid,)).fetchone()['n'] == 1
    row = db.execute('SELECT * FROM phase1b.submissions WHERE order_id=%s', (oid,)).fetchone()
    assert (row['origin'], row['invoice_code'], row['remote_code'], row['status']) == (
        'adopted_remote',
        'strefa1001',
        'strefa9001',
        'submitted',
    )
    assert not provider.creates
    assert client().get(BASE + 'batch/' + str(row['batch_id'])).get_json()['done'] == 1
    assert client(16).get(BASE + 'batch/' + str(row['batch_id'])).status_code == 403
    assert (
        client()
        .post('/api/shipping/ship', json=dict(order_id=oid, carrier_slug='inpost', tracking_number='5' * 24))
        .status_code
        == 409
    )


@pytest.mark.parametrize('uid', [10, 11, 18, 63, 64, 65, 16])
def test_isolation(uid, db, client, provider, seed):
    oid = seed(2000 + uid)
    c = client(uid)
    for action in ('preview', 'submit', 'retry', 'reread'):
        r = c.post(BASE + action, json=dict(order_ids=[oid], order_id=oid))
        assert r.status_code == 403 and oid.encode() not in r.data
    assert c.get(BASE + 'batch/00000000-0000-0000-0000-000000000000').status_code == 403
    assert not provider.reads and not provider.creates
    page = c.get('/shipping')
    orders = c.get('/api/shipping/pending')
    assert page.status_code == 200 and orders.status_code == 200
    if uid in (10, 11, 18):
        assert b'cz02' not in orders.data.lower() and oid.encode() not in orders.data
        assert b'shipping_cz02' not in page.data and '推捷克02仓'.encode() not in page.data
        with db.transaction():
            db.execute('SET LOCAL ROLE phase1a_reader')
            db.execute("SELECT set_config('phase1a.uid',%s,true)", (str(uid),))
            assert not db.execute('SELECT * FROM phase1a_history.orders WHERE id=%s', (oid,)).fetchall()
            with pytest.raises(psycopg.errors.InsufficientPrivilege), db.transaction():
                db.execute('SELECT * FROM phase1b.receipts')
    assert not any(row.get('cz02') for row in orders.get_json() if row['id'] == oid)


def test_scope_warning_stock_and_lockers(client, seed, queue, provider, db):
    oid = seed(3010, minutes=115, locker='NEW999ZZ', amount='800')
    other = seed(3011, buyer=3010)
    _, result = queue([oid], post=False)
    row = result['rows'][0]
    assert row['group'] == 'needs_locker_fix'
    fix = {oid: row['suggestions'][0]['code']}
    data, result = queue([oid], replacements=fix, post=False)
    assert len(result['rows'][0]['warnings']) == 3
    assert queue([oid], replacements=fix, acknowledge=False).status_code == 409
    assert client().post(BASE + 'submit', json=data | dict(reviewed=False)).status_code == 409
    assert (
        client()
        .post(BASE + 'submit', json=data | dict(replacements={oid: 'CWI02M'}, payload_hash='伪造'))
        .status_code
        == 409
    )
    provider.insert('strefa3010', '7' * 24)
    assert client().post(BASE + 'submit', json=data).status_code == 409
    assert queue([oid], replacements=fix).status_code == 200
    event = db.execute('SELECT * FROM phase1b.audit WHERE order_id=%s', (oid,)).fetchone()
    assert (
        event['operator_id'] == 2
        and event['details']['original'] == 'NEW999ZZ'
        and event['details']['replacement'] == fix[oid]
    )
    assert queue([other], post=False)[1]['rows'][0]['group'] == 'warning'
    items = [seed(3012, sku='40K-BR', qty=2), seed(3013, sku='40K-BR', qty=2)]
    assert all(r['group'] == 'blocked' for r in queue(items, post=False)[1]['rows'])
    assert queue(items).status_code == 409
    assert queue([items[0]], post=False)[1]['rows'][0]['group'] == 'ready'
    data, _ = queue([other], post=False)
    db.execute("UPDATE orders SET customer_note='已申请取消' WHERE id=%s", (other,))
    assert client().post(BASE + 'submit', json=data).status_code == 409
    db.execute("INSERT INTO phase1a.holds(order_id) VALUES(%s)", (other,))
    assert queue([other]).status_code == 409
    assert queue([seed(3014, site=4)], uid=42, post=False)[1]['rows'][0]['group'] == 'blocked'


def test_manual_locker_lookup_and_push(db, client, seed, provider, run_worker):
    oid = seed(15577)
    db.execute("""UPDATE orders SET shipping_lines='[{"method_id":"inpost_paczkomaty:4"}]',
               customer_note='Proszę o jrc01m. Nie CIL01M.' WHERE id=%s""", (oid,))
    c = client()
    data = dict(order_ids=[oid])
    first = c.post(BASE + 'preview', json=data).json['rows'][0]
    assert first['group'] == 'needs_locker_fix' and first['original'] == ''
    assert [p['code'] for p in first['note_lockers']] == ['JRC01M', 'CIL01M']
    assert 'JRC01M' not in {p['code'] for p in first['suggestions']}
    check = dict(order_id=oid, code='  jRc01m  ')
    assert c.post(BASE + 'check-locker', json=check).json == dict(
        valid=True, code='JRC01M', address='NSZZ Solidarności 8, 63-200 Jarocin'
    )
    bad = c.post(BASE + 'check-locker', json=check | dict(code='ZZ999X')).json
    assert bad['valid'] is False and '不在白名单' in bad['message']
    assert not provider.reads and not provider.creates
    assert not db.execute('SELECT FROM phase1b.submissions WHERE order_id=%s', (oid,)).fetchone()
    data['manual_lockers'] = {oid: check['code']}
    preview = c.post(BASE + 'preview', json=data).json
    row = preview['rows'][0]
    assert row['group'] == 'warning' and row['locker'] == 'JRC01M' and '手动指定' in row['warnings'][0]
    assert row['locker_address'] == 'NSZZ Solidarności 8, 63-200 Jarocin'
    assert row['locker_note'] == first['locker_note'] == 'Proszę o jrc01m. Nie CIL01M.'
    data.update(selected=[oid], reviewed=True, payload_hash=preview['payload_hash'])
    assert c.post(BASE + 'submit', json=data).status_code == 409
    data['confirmed_warnings'] = [oid]
    assert c.post(BASE + 'submit', json=data | dict(manual_lockers={oid: 'CIL01M'})).status_code == 409
    assert c.post(BASE + 'submit', json=data).status_code == 200
    audit = db.execute('SELECT operator_id,details FROM phase1b.audit WHERE order_id=%s', (oid,)).fetchone()
    assert audit['operator_id'] == 2 and audit['details']['manual_locker'] is True
    assert audit['details']['replacement'] == 'JRC01M' and not audit['details']['original']
    assert first['locker_note'] not in str(audit['details'])
    assert run_worker()
    assert len(provider.creates) == 1
    payload = provider.creates[0]
    assert payload['polandParcelLocker'] == 'JRC01M' and payload['channelCode'] == '欧洲备货-55ZTG'
    assert payload['zipCode'] == '63-200' and payload['city'] == 'Jarocin'
    assert first['locker_note'] not in str(payload)
    assert c.post(BASE + 'check-locker', json=check).status_code == 409
    assert c.post(BASE + 'submit', json=data).status_code == 409
    assert len(provider.creates) == 1


def test_manual_locker_permissions_and_invalid_input(db, client, seed, provider):
    import app

    oid = seed(15578, locker='NEW999ZZ')
    other = seed(15579, site=16, locker='NEW999ZZ')
    c = client()
    check = dict(order_id=oid, code='POP-WAW640')
    assert app.app.test_client().post(BASE + 'check-locker', json=check).status_code == 403
    for uid in (10, 11, 18, 63, 16):
        assert client(uid).post(BASE + 'check-locker', json=check).status_code == 403
    assert c.post(BASE + 'check-locker', json=check | dict(order_id=other)).status_code == 403
    for invalid in (None, 123456, {}, '', 'X' * 33, 'ABC X', 'CWI02M, 地址', 'ß999M'):
        assert c.post(BASE + 'check-locker', json=check | dict(code=invalid)).status_code == 409
        assert c.post(BASE + 'preview', json=dict(order_ids=[oid], manual_lockers={oid:invalid})).status_code == 409
    for fixes in ([], {other:'JRC01M'}, {oid:'JRC01M'}):
        assert c.post(BASE + 'preview', json=dict(
            order_ids=[oid], manual_lockers=fixes, replacements={oid:'BCE01M'}
        )).status_code == 409
    for locked in (seed(15580), seed(15581, locker='CWI02M')):
        assert c.post(BASE + 'check-locker', json=check | dict(order_id=locked)).status_code == 409
        r = c.post(BASE + 'preview', json=dict(order_ids=[locked], manual_lockers={locked:'JRC01M'}))
        assert r.json['rows'][0]['group'] == 'blocked'
    for patch in (dict(replacements={oid:'POP-WAW640'}), dict(manual_lockers={oid:'ZZ999X'})):
        data = dict(order_ids=[oid], **patch)
        preview = c.post(BASE + 'preview', json=data).json
        assert preview['rows'][0]['group'] == 'blocked'
        data.update(selected=[oid], reviewed=True, confirmed_warnings=[oid], payload_hash=preview['payload_hash'])
        assert c.post(BASE + 'submit', json=data).status_code == 409
    assert not provider.reads and not provider.creates
    assert not db.execute('SELECT FROM phase1b.submissions WHERE order_id=%s', (oid,)).fetchone()


def test_manual_locker_rechecked_before_create(db, client, seed, provider, run_worker, monkeypatch):
    from phase1b import rules

    oid = seed(15582, locker='NEW999ZZ')
    c = client()
    data = dict(order_ids=[oid], manual_lockers={oid:'POP-WAW640'})
    preview = c.post(BASE + 'preview', json=data).json
    data.update(selected=[oid], reviewed=True, confirmed_warnings=[oid], payload_hash=preview['payload_hash'])
    assert c.post(BASE + 'submit', json=data).status_code == 200
    monkeypatch.delitem(rules.lockers()[0], 'POP-WAW640')
    assert run_worker() and not provider.creates
    row = db.execute('SELECT status,message FROM phase1b.submissions WHERE order_id=%s', (oid,)).fetchone()
    assert row['status'] == 'blocked' and '不在白名单' in row['message']


def test_manual_locker_existing_warehouse_order_is_adopted_only(db, client, seed, provider):
    oid = seed(15583, locker='NEW999ZZ')
    c = client()
    provider.insert('strefa15583', '15583'.zfill(24))
    data = dict(order_ids=[oid], manual_lockers={oid:'POP-WAW640'})
    preview = c.post(BASE + 'preview', json=data).json
    row = preview['rows'][0]
    assert row['group'] == 'adopted_remote' and '不会修改已有仓单' in row['message']
    data.update(selected=[oid], reviewed=True, confirmed_warnings=[oid], payload_hash=preview['payload_hash'])
    assert c.post(BASE + 'submit', json=data).status_code == 200
    record = db.execute('SELECT origin,status FROM phase1b.submissions WHERE order_id=%s', (oid,)).fetchone()
    assert record == dict(origin='adopted_remote', status='submitted') and not provider.creates


def test_batch_25_preview(client, provider, seed):
    ids = [seed(3200 + i, display=13200 + i) for i in range(25)]
    start = time.monotonic()
    r = client().post(BASE + 'preview', json=dict(order_ids=ids))
    elapsed = time.monotonic() - start
    print('二十五笔预检秒数', round(elapsed, 4))
    assert r.status_code == 200 and len(r.get_json()['rows']) == 25 and elapsed < 2
    assert len(provider.reads) == 1 and len(provider.reads[0]) == 50
    forbidden = seed(3250, site=16)
    assert client().post(BASE + 'preview', json=dict(order_ids=[ids[0], forbidden])).status_code == 403
    assert len(provider.reads) == 1


def test_queue_crash_unknown_and_read_only(db, queue, provider, client, seed, run_worker):
    oid = seed(3301, display=8301)
    assert queue([oid]).status_code == 200
    with store.connect() as busy:
        busy.execute('SELECT pg_advisory_lock(9072,602)')
        assert run_worker() is False and not provider.creates
    provider.timeout = True
    assert run_worker()
    assert (
        db.execute('SELECT status FROM phase1b.submissions WHERE order_id=%s', (oid,)).fetchone()['status']
        == 'unknown_outcome'
    )
    assert not run_worker() and len(provider.creates) == 1
    assert queue([oid]).status_code == 409
    assert client(16).post(BASE + 'reread', json=dict(order_id=oid)).status_code == 403
    assert client().post(BASE + 'reread', json=dict(order_id=oid)).status_code == 200
    assert provider.reads[-1] == {'strefa3301'} and len(provider.creates) == 1
    assert db.execute("SELECT status FROM orders WHERE id=%s", (oid,)).fetchone()['status'] == 'processing'
    assert not db.execute("SELECT FROM phase1b.woo_backfill_jobs WHERE order_id=%s", (oid,)).fetchone()
    assert queue([seed(3302)]).status_code == 200
    db.execute("UPDATE phase1b.submissions SET status='submitting',submitting_at=now() WHERE order_id='2-3302'")
    assert not run_worker() and len(provider.creates) == 1
    assert (
        db.execute("SELECT status FROM phase1b.submissions WHERE order_id='2-3302'").fetchone()['status']
        == 'unknown_outcome'
    )


def test_queue_rechecks_and_paces(db, queue, provider, seed, run_worker):
    ids = [seed(i) for i in (3401, 3402, 3403, 3404)]
    assert queue(ids).status_code == 200
    db.execute("UPDATE orders SET total=99 WHERE id='2-3401'")
    provider.insert('strefa3402', '6' * 24)
    for _ in ids:
        assert run_worker()
    assert [p['invoiceCode'] for p in provider.creates] == ['strefa3403', 'strefa3404']
    sequence = provider.clock
    sent = [stamp for action, stamp in sequence if action == '建单']
    waits = [sequence[i + 1][1] - stamp for i, (action, stamp) in enumerate(sequence) if action == '建单']
    print('实测建单间隔及回读等待', sent[1] - sent[0], waits)
    assert sent[1] - sent[0] >= 4.2 and min(waits) >= 3
    assert (
        db.execute("SELECT status FROM phase1b.submissions WHERE order_id='2-3401'").fetchone()['status']
        == 'blocked'
    )
    assert (
        db.execute("SELECT origin FROM phase1b.submissions WHERE order_id='2-3402'").fetchone()['origin']
        == 'adopted_remote'
    )


def test_import_window_and_idempotency(db, seed, provider, monkeypatch):
    now = datetime.now(BJ)
    rows = {}
    for i, days in enumerate([0, 1, 15, 3, 13], start=3501):
        seed(i, wh=None, minutes=15 * 1440)
        ref = f'strefa{i}'
        rows[ref] = dict(
            domain='strefajednorazowek.com',
            cust_order_no=ref,
            wc_order_id=i,
            uploaded_at=(now - timedelta(days=days)).replace(tzinfo=None).isoformat(),
            wc_tracking_synced=i == 3504,
        )
        provider.insert(ref, str(i).zfill(24), status=60 if i == 3502 else 5)
    with store.connect() as app:
        counts = import_uploaded(app, rows, provider, now=now)
        assert (
            counts['可导入'] == 2 and counts['远端已出库需一期核对'] == 1 and counts['超过窗口或已出库回填'] == 2
        )
        assert import_uploaded(app, rows, provider, now=now, apply=True)['已导入'] == 2
        assert import_uploaded(app, rows, provider, now=now, apply=True)['已在系统登记'] == 2
    assert not provider.creates
    assert (
        db.execute("SELECT count(*) n FROM phase1b.submissions WHERE origin='imported_local'").fetchone()['n'] == 2
    )
    monkeypatch.syspath_prepend(str(Path(__file__).resolve().parents[2] / 'phase1a'))
    from phase1a import sync

    with db.transaction():
        db.execute('SET LOCAL ROLE woo_cz02_sync')
        window = (now.date() - timedelta(days=6), now.date())
        keys = {r['prefix']: r['site_id'] for r in db.execute('SELECT * FROM phase1a.prefixes')}
        refs, orders = sync.scan(db, keys, window, [])
        assert {'strefa3501', 'strefa3505'} <= refs and 'strefa3503' not in refs
        assert any(o['id'] == '2-3505' for o in orders)


def test_monitor_when_push_disabled(seed, queue, provider, client, db):
    oid = seed(3550, site=16)
    provider.insert('vapegopl3550', '520' + '5' * 21)
    assert queue([oid], uid=16).status_code == 200
    toggle('16', 'off', 'keep')
    try:
        html = client(16).get('/shipping').get_data(as_text=True)
        assert 'id="czBatch"' not in html and 'shipping_cz02.js' in html
        assert 'id="czSelectAll"' not in html
        data = client(16).get('/api/shipping/pending').get_json()
        assert next(o['cz02']['status'] for o in data if o['id'] == oid) == 'submitted'
    finally:
        toggle('16', 'on', 'keep')


def test_import_legacy_display_number_and_conflicts(seed, provider, db):
    now = datetime.now(BJ)
    oid = seed(3570, display=8570)
    way = '520' + '1' * 21
    item = dict(
        domain='strefajednorazowek.com',
        cust_order_no='strefa8570',
        wc_order_id=3570,
        uploaded_at=now.isoformat(),
        tracking_number=way,
    )
    rows = {'strefa8570': item}
    provider.insert('strefa8570', way)
    with store.connect() as app:
        conflict = rows | {'strefa3570': dict(item, cust_order_no='strefa3570')}
        assert import_uploaded(app, conflict, provider, now=now, apply=True)['需核对'] == 2
        wrong = {'strefa8570': dict(item, tracking_number='5' * 24)}
        assert import_uploaded(app, wrong, provider, now=now, apply=True)['需核对'] == 1
        assert import_uploaded(app, rows, provider, now=now, apply=True)['已导入'] == 1
    row = db.execute(
        'SELECT invoice_code,remote_code FROM phase1b.submissions WHERE order_id=%s', (oid,)
    ).fetchone()
    assert row == dict(invoice_code='strefa3570', remote_code='strefa8570') and not provider.creates


def test_real_receipt_transaction_and_guards(seed, record, db):
    oid = seed(3601)
    way = '523' + '4' * 21
    assert record(oid, way, '5') == 'unverified'
    assert record(oid, way, confirmed='8' * 24) == 'unverified'
    assert record(oid, way, raw='2026-12-19 11:00:00') == 'time_unverified'
    assert record(oid, '123') == 'unverified'
    assert not db.execute('SELECT FROM phase1b.woo_backfill_jobs WHERE order_id=%s', (oid,)).fetchone()
    assert record(seed(3602, site=4), '1' * 24) == 'inserted'
    assert not db.execute("SELECT FROM phase1b.woo_backfill_jobs WHERE order_id='4-3602'").fetchone()
    with db.transaction(force_rollback=True):
        assert record(oid, way, '') == 'inserted'
        assert db.execute('SELECT FROM phase1b.woo_backfill_jobs WHERE order_id=%s', (oid,)).fetchone() is not None
    assert not db.execute('SELECT FROM phase1a.receipts WHERE order_id=%s', (oid,)).fetchone()
    assert record(oid, way) == 'inserted' and record(oid, way) == 'unchanged'
    jobs = db.execute('SELECT * FROM phase1b.woo_backfill_jobs WHERE order_id=%s', (oid,)).fetchall()
    assert len(jobs) == 1 and 'consumer_key' not in jobs[0] and jobs[0]['tracking_number'] == way
    db.execute(
        "UPDATE phase1b.woo_backfill_jobs SET next_attempt_at=now()+interval '1 day' WHERE order_id=%s", (oid,)
    )


def test_oms_planned_reference_is_not_a_receipt(seed, db, queue, client, provider, run_worker):
    oid = seed(3701, wh=None)
    db.execute(
        """INSERT INTO oms_order_fulfillment_state(order_id,revision,aggregate_status)
                  VALUES(%s,1,'allocated')""",
        (oid,),
    )
    db.execute(
        """INSERT INTO oms_fulfillments(id,order_id,warehouse_id,revision,status,provider,
                  external_invoice_code,idempotency_key) VALUES('plan',%s,11,1,'ready_to_submit',
                  'cz02_wms','OMS23701CZ02R1','plan')""",
        (oid,),
    )
    rows = client().get('/api/shipping/pending').get_json()
    assert next(row['cz02']['warehouse_id'] for row in rows if row['id'] == oid) == 11
    data, preview = queue([oid], post=False)
    assert preview['rows'][0]['invoice_code'] == 'strefa3701'

    def send(_):
        return client().post(BASE + 'submit', json=data).status_code

    with ThreadPoolExecutor(2) as pool:
        assert sorted(pool.map(send, range(2))) == [200, 409]
    provider.insert('strefa3701', '620' + '7' * 21)
    assert run_worker() and not provider.creates
    assert (
        db.execute("SELECT origin FROM phase1b.submissions WHERE order_id=%s", (oid,)).fetchone()['origin']
        == 'adopted_remote'
    )


def test_inventory_race_and_scope_revocation(seed, db, queue, provider, run_worker):
    ids = [seed(3801, sku='40K-BR', qty=2), seed(3802, sku='40K-BR', qty=2)]
    assert queue(ids[:1], uid=66).status_code == 200
    assert queue(ids[1:]).status_code == 409
    db.execute("DELETE FROM user_site_permissions WHERE user_id=66")
    assert run_worker() and not provider.creates
    assert (
        db.execute("SELECT status FROM phase1b.submissions WHERE order_id=%s", (ids[0],)).fetchone()['status']
        == 'blocked'
    )
    assert queue(ids[1:], post=False)[1]['rows'][0]['group'] == 'ready'


def test_label_conflict_keeps_verified_receipt(seed, db, queue, provider, record):
    first, second = seed(3901), seed(3902)
    way = '520' + '6' * 21
    provider.insert('strefa3901', way)
    provider.insert('strefa3902', '620' + '4' * 21)
    assert queue([first, second]).status_code == 200
    with db.transaction(force_rollback=True):
        assert record(second, way) == 'inserted'
        assert (
            db.execute('SELECT tracking FROM phase1a.receipts WHERE order_id=%s', (second,)).fetchone()['tracking']
            == way
        )
        assert (
            db.execute(
                'SELECT tracking_number FROM phase1b.woo_backfill_jobs WHERE order_id=%s', (second,)
            ).fetchone()['tracking_number']
            == way
        )
        assert db.execute(
            "SELECT 1 FROM phase1b.audit WHERE order_id=%s AND action LIKE '预分配单号冲突%%'", (second,)
        ).fetchone()
    assert not provider.creates


def test_rejected_resubmittable_delayed_pickcode_and_www_import(seed, db, queue, provider, run_worker, monkeypatch):
    from phase1b.import_local_uploaded import import_uploaded
    from phase1b.transport import Rejected

    oid = seed(3951)
    assert queue([oid]).status_code == 200
    orig_create = provider.create

    def reject_once(payload):
        raise Rejected('跨速达拒单：测试地址拒单')

    monkeypatch.setattr(provider, 'create', reject_once)
    assert run_worker()
    sub = db.execute('SELECT status,submitting_at,message FROM phase1b.submissions WHERE order_id=%s', (oid,)).fetchone()
    assert sub['status'] == 'blocked' and sub['submitting_at'] is None and '测试地址拒单' in sub['message']
    monkeypatch.setattr(provider, 'create', orig_create)
    # 修正后允许重新入队，且模拟首次 3s 尚未出 pickCode、二次 4s 回读拿到 24 位单号
    assert queue([oid]).status_code == 200
    calls = {'n': 0}
    orig_lookup = provider.lookup

    def slow_label(refs, deadline=None):
        res = orig_lookup(refs, deadline=deadline)
        if 'strefa3951' in res and calls['n'] == 0:
            calls['n'] += 1
            return {'strefa3951': dict(res['strefa3951'], pickCode='')}
        return res

    monkeypatch.setattr(provider, 'lookup', slow_label)
    assert run_worker()
    sub2 = db.execute('SELECT status,tracking_number FROM phase1b.submissions WHERE order_id=%s', (oid,)).fetchone()
    assert sub2['status'] == 'submitted' and len(sub2['tracking_number']) == 24
    monkeypatch.setattr(provider, 'lookup', orig_lookup)

    # 验证 www.vapixo.pl 在账本写作 vapixo.pl 时可正常匹配导入
    vapixo_oid = seed(9901, site=18, wh=None)
    provider.insert('vapixo9901', '620' + '8' * 21)
    now = datetime.now(BJ)
    ledger = {
        'vapixo9901': dict(
            domain='vapixo.pl',
            cust_order_no='vapixo9901',
            wc_order_id=9901,
            uploaded_at=now.isoformat(timespec='seconds'),
            tracking_number='620' + '8' * 21,
        )
    }
    counts = import_uploaded(db, ledger, provider, now=now, apply=True)
    assert counts['已导入'] == 1
    assert db.execute('SELECT status FROM phase1b.submissions WHERE order_id=%s', (vapixo_oid,)).fetchone()['status'] == 'submitted'

    # 验证 Sequential Order Numbers 站点（如 hifancypl/merrymipl）：新单 number 与历史旧单 woo_id 相同但新单 woo_id 唯一时正常放行；若远端存在旧展示号仓单则拦截防误认领
    seed(3126, site=39, display=2922, status='cancelled')
    seq_oid = seed(3779, site=39, display=3126)
    _, seq_prev = queue([seq_oid], uid=42, post=False)
    assert seq_prev['rows'][0]['group'] == 'ready' and seq_prev['rows'][0]['invoice_code'] == 'hifancypl3779'
    provider.insert('hifancypl3126', '620' + '9' * 21)
    _, seq_prev_conflict = queue([seq_oid], uid=42, post=False)
    assert seq_prev_conflict['rows'][0]['group'] == 'blocked' and '重叠' in seq_prev_conflict['rows'][0]['message'
]


def test_self_service_site_onboarding_and_db_prefixes(db, client, seed, queue):
    # 提升 uid=42 为系统设置管理员（can_manage_users）以完整测试 /settings 与 /api/sites 自助接入
    db.execute('ALTER TABLE public.users ADD COLUMN IF NOT EXISTS can_manage_users boolean DEFAULT false')
    db.execute('UPDATE public.users SET can_manage_users=true WHERE id=42')
    admin_c = client(42)

    # 1. 前缀数字后缀冲突拦截（merrymipl2 与 merrymipl 冲突）且不得脏写 sites 表
    bad_res = admin_c.post(
        '/api/sites',
        json=dict(
            url='https://merrymipl.pl',
            consumer_key='ck_test_new',
            consumer_secret='cs_test_new',
            manager='负责人2',
            country='PL',
            sync_to_umami=False,
            cz02_prefix='merrymipl2',
            cz02_web_push=True,
            cz02_auto_backfill=True,
        ),
    )
    assert bad_res.status_code == 409 and '冲突' in bad_res.get_json()['error']
    assert not db.execute("SELECT 1 FROM public.sites WHERE url='https://merrymipl.pl'").fetchone()

    # 2. 使用纯字母不撞车前缀 merrymiplpl 一键创建新站并自动开启双开关（无需先点 API 测试即 ready=True）
    ok_res = admin_c.post(
        '/api/sites',
        json=dict(
            url='https://merrymipl.pl',
            consumer_key='ck_test_new',
            consumer_secret='cs_test_new',
            manager='负责人2',
            country='PL',
            sync_to_umami=False,
            cz02_prefix='merrymiplpl',
            cz02_web_push=True,
            cz02_auto_backfill=True,
        ),
    )
    assert ok_res.status_code == 200, ok_res.get_json()
    new_sid = ok_res.get_json()['id']
    cfg = db.execute('SELECT * FROM phase1b.sites WHERE site_id=%s', (new_sid,)).fetchone()
    assert cfg and cfg['prefix'] == 'merrymiplpl' and cfg['ready'] and cfg['web_push_enabled'] and cfg['auto_woo_backfill_enabled']

    # 3. 验证 /settings 页面渲染了新站捷克02仓徽章，且新站新订单立即可预检推仓
    settings_html = admin_c.get('/settings').get_data(as_text=True)
    assert '📦 捷克02仓 · merrymiplpl' in settings_html
    new_oid = seed(7701, site=new_sid)
    _, prev = queue([new_oid], uid=2, post=False)
    assert prev['rows'][0]['group'] == 'ready' and prev['rows'][0]['invoice_code'] == 'merrymiplpl7701'

    # 4. 已绑定站点禁止篡改前缀，但允许在编辑站点时切换开关
    tamper = admin_c.put(
        f'/api/sites/{new_sid}',
        json=dict(
            url='https://merrymipl.pl',
            consumer_key='ck_test_new',
            consumer_secret='cs_test_new',
            manager='负责人2',
            country='PL',
            cz02_prefix='otherprefix',
            cz02_web_push=True,
            cz02_auto_backfill=True,
        ),
    )
    assert tamper.status_code == 409 and '禁止修改前缀' in tamper.get_json()['error']

    pause_res = admin_c.post(
        '/api/shipping/cz02/site-config',
        json=dict(site_id=new_sid, prefix='merrymiplpl', web_push_enabled=False, auto_woo_backfill_enabled=True),
    )
    assert pause_res.status_code == 200
    cfg2 = db.execute('SELECT * FROM phase1b.sites WHERE site_id=%s', (new_sid,)).fetchone()
    assert not cfg2['web_push_enabled'] and cfg2['auto_woo_backfill_enabled']

    # 5. 冻结旧仓账号 10/11/18 与非管理员 63 调用站点配置接口一律 403，且应用角色无裸删改 phase1a.prefixes 权限
    for forbidden_uid in (10, 11, 18, 63):
        assert (
            client(forbidden_uid)
            .post('/api/shipping/cz02/site-config', json=dict(site_id=new_sid, web_push_enabled=True))
            .status_code
            == 403
        )
    with store.connect() as app_db:
        with pytest.raises(psycopg.errors.InsufficientPrivilege), app_db.transaction():
            app_db.execute("DELETE FROM phase1a.prefixes WHERE prefix='merrymiplpl'")


def test_auto_push_colleague_isolation_and_cancel_guards(db, client, provider, seed, monkeypatch):
    from datetime import datetime, timezone
    from phase1b import auto_push, worker

    monkeypatch.setattr(worker.time, 'sleep', lambda *_: None)
    orig_insert = provider.insert
    monkeypatch.setattr(
        provider,
        'insert',
        lambda ref, tracking, **kw: orig_insert(ref, tracking if tracking.isdigit() else ''.join(c for c in ref if c.isdigit()).zfill(24), **kw),
    )

    # 初始化站点开关：仅单独对测试用吴辉站 51 (puffpl) 开启 auto_push，避免消费前面用例在 site 2 留下的未清理订单；同事站 13 关闭 auto_push
    prev_flags = {
        r['site_id']: dict(r) for r in db.execute('SELECT * FROM phase1b.site_flags').fetchall()
    }
    assert prev_flags[2]['auto_push_enabled'] and prev_flags[51]['auto_push_enabled'] and not prev_flags[13]['auto_push_enabled']
    db.execute('UPDATE phase1b.site_flags SET auto_push_enabled = (site_id = 51)')
    db.execute("UPDATE phase1b.site_flags SET web_push_enabled=true, auto_woo_backfill_enabled=true, auto_push_enabled=false WHERE site_id=13")
    db.execute(
        """INSERT INTO public.notification_targets(
               id, name, channel_type, enabled, environment, manager_scope, manager_names_json, secret_ref
           ) VALUES
           ('wecom_all_fallback', '全部站点订单群', 'WECOM_BOT', true, 'production', 'all', '[]', 'env:FALLBACK_KEY'),
           ('wecom_mgr51_only', '吴辉站点通知', 'WECOM_BOT', true, 'production', 'selected', '["负责人51"]', 'env:WUHUI_KEY')
           ON CONFLICT (id) DO NOTHING"""
    )

    created_oids = []
    try:
        oid_colleague = seed(8101, site=13, minutes=240)
        oid_cooldown = seed(8102, site=51, minutes=30)
        oid_held = seed(8103, site=51, minutes=240)
        oid_inbox_hold = seed(8104, site=51, minutes=240)
        oid_src_cancelled = seed(8105, site=51, minutes=240)
        oid_bad_locker = seed(8106, site=51, minutes=240, locker='NOTEXIST99')
        oid_ready = seed(8107, site=51, minutes=240)
        created_oids.extend([
            oid_colleague, oid_cooldown, oid_held, oid_inbox_hold, oid_src_cancelled, oid_bad_locker, oid_ready
        ])

        db.execute(
            "INSERT INTO phase1b.customer_holds(hold_key, hold_until, reason, released) VALUES ('puffpl8103', '2026-12-30', '客户假期延后发货', false)"
        )

        sent_messages = []

        def fake_wecom(target, text):
            assert target['id'] == 'wecom_mgr51_only'
            sent_messages.append((target['id'], text))
            return {'accepted': True}

        def fake_source(meta):
            if meta['id'] == oid_src_cancelled:
                return 'cancelled', '客户已在源站取消'
            return 'processing', ''

        cur_time = datetime(2026, 12, 22, 5, 25, tzinfo=timezone.utc)

        # 1. Fail-Closed 验证：当邮件/社媒扫描失败时，整轮绝不裸推任何订单，并向专属群发一次安全暂缓告警
        def broken_inbox():
            raise auto_push.InboxGuardError('模拟邮件中心连接超时')

        with store.connect() as app_db:
            fail_res = auto_push.run_auto_push(
                app_db,
                provider=provider,
                inbox_scanner=broken_inbox,
                source_checker=fake_source,
                wecom_sender=fake_wecom,
                now=cur_time,
            )
        assert fail_res['status'] == 'inbox_guard_failed' and fail_res['enqueued'] == 0
        assert len(sent_messages) == 1 and 'Fail-Closed' in sent_messages[0][1]
        assert (
            db.execute('SELECT count(*) c FROM phase1b.submissions WHERE order_id=ANY(%s)', (created_oids,)).fetchone()['c']
            == 0
        )

        # 2. 正常轮次：同事站 8101 不碰、未满2h 8102 顺延、延期池 8103 跳过、有未回邮件的 8104 暂缓、源站已撤单 8105 同步取消、坏柜号 8106 提醒、全绿 8107 自动入队推仓
        sent_messages.clear()

        def active_inbox():
            return auto_push.UnhandledContacts(emails={'8104@test.example'})

        with store.connect() as app_db:
            ok_res = auto_push.run_auto_push(
                app_db,
                provider=provider,
                inbox_scanner=active_inbox,
                source_checker=fake_source,
                wecom_sender=fake_wecom,
                now=cur_time,
            )
        assert ok_res['status'] == 'ok'
        assert ok_res['enqueued'] >= 1
        assert ok_res['cooldown_skipped'] >= 1
        assert ok_res['held_skipped'] >= 1
        assert ok_res['source_cancelled_synced'] == 1
        assert ok_res['manual_attention'] >= 2

        # 核对数据库状态：本组仅 8107 入队，同事站 8101 完全未动，8105 已同步为 cancelled
        subs = {
            r['order_id']: r['status']
            for r in db.execute(
                'SELECT order_id, status FROM phase1b.submissions WHERE order_id=ANY(%s)', (created_oids,)
            ).fetchall()
        }
        assert subs == {oid_ready: 'queued'}
        assert oid_colleague not in subs
        assert (
            db.execute('SELECT status FROM public.orders WHERE id=%s', (oid_src_cancelled,)).fetchone()['status']
            == 'cancelled'
        )

        # 核对企微消息：精准发往专属群（绝不发往全部站点公共群），包含自动入队 #8107 及异常单 #8104(客诉待回) / #8106(需换柜号)，不含冷静期 #8102 和延期锁单 #8103
        assert len(sent_messages) == 1
        msg_txt = sent_messages[0][1]
        assert '#8107' in msg_txt and '#8104' in msg_txt and '#8106' in msg_txt
        assert '#8102' not in msg_txt and '#8103' not in msg_txt and '#8101' not in msg_txt

        # 3. 执行器消费队列送达跨速达；随后立即重跑一轮 auto_push，因无新单且异常单在 12h 去重期内，应零重复刷屏
        with store.connect() as app_db:
            for _ in range(40):
                st = db.execute('SELECT status FROM phase1b.submissions WHERE order_id=%s', (oid_ready,)).fetchone()['status']
                if st == 'submitted':
                    break
                if not worker.push_one(app_db, provider):
                    break
        assert (
            db.execute('SELECT status FROM phase1b.submissions WHERE order_id=%s', (oid_ready,)).fetchone()['status']
            == 'submitted'
        )

        sent_messages.clear()
        with store.connect() as app_db:
            dedup_res = auto_push.run_auto_push(
                app_db,
                provider=provider,
                inbox_scanner=active_inbox,
                source_checker=fake_source,
                wecom_sender=fake_wecom,
                now=cur_time,
            )
        assert dedup_res['enqueued'] == 0 and dedup_res['alerts_sent'] == 0 and not sent_messages

        # 4. 双旦停交缓冲窗验证：圣诞期间自动静默暂停推仓
        holiday_time = datetime.fromisoformat('2026-12-25T13:25:00+08:00')
        with store.connect() as app_db:
            hol_res = auto_push.run_auto_push(app_db, provider=provider, now=holiday_time)
        assert hol_res['status'] == 'holiday_paused' and hol_res['enqueued'] == 0
    finally:
        if created_oids:
            db.execute("UPDATE phase1b.submissions SET status='blocked' WHERE order_id=ANY(%s) AND status='queued'", (created_oids,))
            db.execute("UPDATE public.orders SET status='cancelled' WHERE id=ANY(%s) AND status='processing'", (created_oids,))
        for sid, pf in prev_flags.items():
            db.execute(
                'UPDATE phase1b.site_flags SET web_push_enabled=%s, auto_woo_backfill_enabled=%s, auto_push_enabled=%s WHERE site_id=%s',
                (pf['web_push_enabled'], pf['auto_woo_backfill_enabled'], pf['auto_push_enabled'], sid),
            )


def test_stock_initial_sync_and_utc_clock(db, client, stock_http):
    db.execute("DELETE FROM oms_external_stock WHERE warehouse_id=11")
    empty = client().get(BASE + 'stock-status').json
    assert empty == dict(warehouse_id=11, total_skus=0, in_stock_skus=0, available_units=0,
                         last_synced_at=None, seconds_since_sync=None, cooldown_remaining=0)
    response = client().post(BASE + 'sync-stock')
    assert response.status_code == 200 and response.json['throttled'] is False
    with store.connect() as conn:
        conn.execute("SET LOCAL TIME ZONE 'Asia/Shanghai'")
        current = conn.execute('SELECT phase1b.stock_status() AS result').fetchone()['result']
        assert current['last_synced_at'] == response.json['last_synced_at']
        assert current['cooldown_remaining'] == 60 - current['seconds_since_sync'] > 0
    stock_http.assert_called_once()


def test_stock_permission_revoked_during_fetch(db, client, stock_http):
    def revoke(*args, **kwargs):
        db.execute('UPDATE users SET can_view_shipping=false WHERE id=63')
        return stock_http.return_value

    before, audits = stock_rows(db), manual_audits(db)
    stock_http.side_effect = revoke
    try:
        assert client(63).post(BASE + 'sync-stock').status_code == 403
        stock_http.assert_called_once()
        assert stock_rows(db) == before and manual_audits(db) == audits
    finally:
        db.execute('UPDATE users SET can_view_shipping=true WHERE id=63')


def test_stock_refresh_replans_and_throttles_globally(db, client, seed, stock_http):
    db.execute("UPDATE oms_external_stock SET sku_id=NULL WHERE warehouse_id=11 AND sku_barcode='9K-SW'")
    oid = seed(9301, sku='9K-SW')
    with closing(get_conn()) as conn:
        assert plan_order(conn, oid)['aggregate_status'] == 'stock_shortage'
    before = client().get(BASE + 'stock-status')
    assert before.status_code == 200 and before.cache_control.no_store
    assert before.json['seconds_since_sync'] >= 46 * 60 and before.json['cooldown_remaining'] == 0
    assert not stock_http.called
    audits = manual_audits(db)
    result = client().post(BASE + 'sync-stock', json={'operator_id': 10, 'items': [], 'warehouse_id': 1})
    assert result.status_code == 200, result.json
    data = result.json
    assert data['throttled'] is False and data['replan_queued'] is True
    assert data['replanned_orders'] == 1 and '已自动恢复 1 笔缺货订单' in data['message']
    assert data['warehouse_id'] == 11 and data['in_stock_skus'] == 1 and data['available_units'] == 5990
    assert data['last_synced_at'].endswith('Z') and 0 < data['cooldown_remaining'] <= 60
    rows = {r['sku_barcode']: r for r in stock_rows(db)}
    assert data['total_skus'] == len(rows)
    assert rows['9K-SW']['sku_id'] and rows['9K-SW']['available_quantity'] == 5990
    assert rows['ZERO-OLD']['available_quantity'] == 0
    assert {r['synced_at'] for r in rows.values()} == {data['last_synced_at'][:-1].replace('T', ' ')}
    assert rows['ZERO-OLD']['synced_at'] != before.json['last_synced_at'][:-1].replace('T', ' ')
    assert db.execute('SELECT aggregate_status,has_shortage,manual_review FROM oms_order_fulfillment_state '
                      'WHERE order_id=%s', (oid,)).fetchone() == dict(
        aggregate_status='allocated', has_shortage=False, manual_review=0)
    row = next(o for o in client().get('/api/shipping/pending').json if o['id'] == oid)
    assert not row['has_shortage'] and not row['manual_review'] and row['cz02']['web_push_enabled']
    with closing(get_conn()) as conn:
        assert not inventory_replan.eligible_restock_orders(conn, 11, oid)
    second = client(63).post(BASE + 'sync-stock', json={})
    assert second.status_code == 200 and second.json['throttled'] is True
    assert second.json['replanned_orders'] == 0 and second.json['available_units'] == 5990
    assert second.json['last_synced_at'] == data['last_synced_at']
    assert 0 < second.json['cooldown_remaining'] <= 60 and '1 分钟内刚同步过' in second.json['message']
    stock_http.assert_called_once()
    url = stock_http.call_args.args[0]
    options = stock_http.call_args.kwargs
    assert url.endswith('/apicall/api/open/v2/inventory/inventoryList') and not options['allow_redirects']
    assert options['json']['appKey'] == '907-2' and options['json']['sign']
    assert json.loads(options['json']['data']) == {'storehouseCode': 'CZ02'}
    new = manual_audits(db)[len(audits):]
    assert len(new) == 1 and new[0]['operator_id'] == 2 and new[0]['details']['available_units'] == 5990


def test_stock_cooldown_after_timer_and_during_fetch(db, client, stock_http):
    def scheduled(*args, **kwargs):
        with db.transaction():
            db.execute('SET LOCAL ROLE woo_cz02_sync')
            db.execute('SELECT phase1a.refresh_stock(%s)', (Jsonb([
                dict(productSkuBarcode='9K-SW', available_quantity=8, quantity=8),
            ]),))
        return stock_http.return_value

    audits = manual_audits(db)
    stock_http.side_effect = scheduled
    for uid in (2, 63):
        res = client(uid).post(BASE + 'sync-stock')
        assert res.status_code == 200 and res.json['throttled'] is True
        assert res.json['available_units'] == 8 and res.json['cooldown_remaining'] > 0
    stock_http.assert_called_once()
    with store.connect() as app:
        for seconds in (0, None, -1, 90):
            data = app.execute("SELECT phase1b.manual_refresh_stock(2,'[]',%s) AS res", (seconds,)).fetchone()['res']
            assert data['throttled'] and data['cooldown_remaining'] > 0 and data['available_units'] == 8
    assert manual_audits(db) == audits


def test_stock_concurrent_requests_only_fetch_once(db, client, stock_http):
    from threading import Barrier
    gate = Barrier(2)

    def slow(*args, **kwargs):
        time.sleep(0.25)
        return stock_http.return_value

    def click(uid):
        c = client(uid)
        gate.wait(timeout=5)
        return c.post(BASE + 'sync-stock')

    stock_http.side_effect = slow
    with ThreadPoolExecutor(2) as pool:
        responses = list(pool.map(click, [2, 63]))
    assert all(r.status_code == 200 and r.json['available_units'] == 5990 for r in responses)
    assert sorted(r.json['throttled'] for r in responses) == [False, True]
    stock_http.assert_called_once()


@pytest.mark.parametrize('failure', [
    '超时', '服务器异常', '租户', '仓库', '拒绝', '错误消息', '明细错误', '空库存', '缺少数量', '重复条码',
])
def test_stock_upstream_fails_closed(db, client, stock_http, failure):
    before, audits = stock_rows(db), manual_audits(db)
    reply = stock_http.return_value
    payload = reply.json.return_value
    row = payload['datas'][0]
    if failure == '超时':
        stock_http.side_effect = requests.Timeout('内部异常信息')
    elif failure == '服务器异常':
        reply.status_code = 500
    elif failure == '租户':
        row.update(tenantCode='907-1')
    elif failure == '仓库':
        row.update(storehouseCode='CZ01')
    elif failure == '拒绝':
        payload.update(code='0', errorMsg='内部异常信息')
    elif failure == '错误消息':
        payload.update(errorMessage='内部异常信息')
    elif failure == '明细错误':
        row.update(failMessage='内部异常信息')
    elif failure == '空库存':
        payload.update(datas=[])
    elif failure == '缺少数量':
        del row['available_quantity']
    elif failure == '重复条码':
        payload['datas'].append(dict(row, product_sku_barcode='9k-sw'))
    response = client().post(BASE + 'sync-stock', json={})
    assert response.status_code == 503 and '跨速达' in response.json['error']
    assert '内部异常信息' not in response.json['error']
    assert stock_rows(db) == before and manual_audits(db) == audits
    stock_http.assert_called_once()


def test_stock_permissions_and_direct_database_guard(db, client, stock_http):
    import app
    db.execute("""
        INSERT INTO users(id,username,password_hash,role,can_ship,can_view_inventory,can_manage_inventory)
          VALUES(901,'只有波兰站','禁用','user',false,false,false),(902,'只有发货权限','禁用','user',true,false,false),
                (903,'库存查看','禁用','viewer',false,true,false),(904,'库存管理','禁用','user',false,false,true),
                (905,'单仓发货','禁用','user',true,false,false),(906,'合作方','禁用','user',true,false,false);
        INSERT INTO user_site_permissions(user_id,site_id) VALUES(901,2),(906,2);
        INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view) VALUES(905,11,true);
        INSERT INTO partners(id,name) VALUES(901,'外部合作方');
        INSERT INTO partner_users(partner_id,user_id) VALUES(901,906);
    """)
    for uid in (None, 10, 11, 18, 64, 901, 902, 906, 99999):
        c = client(uid) if uid else app.app.test_client()
        for response in (c.get(BASE + 'stock-status'), c.post(BASE + 'sync-stock', json={'operator_id': 2})):
            assert response.status_code == 403 and 'error' in response.json
            assert 'available_units' not in response.json
        with store.connect() as conn, pytest.raises(psycopg.errors.InsufficientPrivilege):
            conn.execute("SELECT phase1b.manual_refresh_stock(%s,'[]')", (uid,))
    assert not stock_http.called
    for uid in (63, 65, 903, 904, 905):
        assert client(uid).get(BASE + 'stock-status').status_code == 200
    html = client(63).get('/shipping').get_data(as_text=True)
    assert 'id="czStockSync"' in html and 'id="czBatch"' not in html and 'id="czDialog"' not in html
    assert 'id="czSelectAll"' not in html
    assert b'czStockSync' not in client(64).get('/shipping').data
    for uid in (10, 11, 18):
        assert b'czStockSync' not in client(uid).get('/shipping').data
    assert b'czStockSync' in client(903).get('/inventory/stock').data
    assert client(903).post(BASE + 'sync-stock').status_code == 200
    assert client(904).post(BASE + 'sync-stock').json['throttled'] is True
    stock_http.assert_called_once()
    with store.connect() as conn:
        assert not conn.execute("SELECT has_schema_privilege(current_user,'phase1a','USAGE') AS ok").fetchone()['ok']
        with pytest.raises(psycopg.errors.InsufficientPrivilege), conn.transaction():
            conn.execute("SELECT phase1a.refresh_stock('[]')")
    for role in ('phase1a_reader', 'phase1a_ingest', 'woo_cz02_sync'):
        for func in ('can_sync_stock(bigint)', 'stock_status()', 'manual_refresh_stock(bigint,jsonb,integer)'):
            assert not db.execute("SELECT has_function_privilege(%s,%s,'EXECUTE') AS ok",
                                  (role, 'phase1b.' + func)).fetchone()['ok']


def test_stock_replan_rolls_back_only_failed_order(db, client, seed, stock_http, monkeypatch):
    bad, good = [seed(n, sku='9K-SW') for n in (9302, 9303)]
    with closing(get_conn()) as conn:
        for oid in (bad, good):
            assert plan_order(conn, oid)['aggregate_status'] == 'stock_shortage'
    original = inventory_replan.handle_restocked_order

    def handle(conn, job, payload):
        if payload['order_id'] == bad:
            conn.execute("UPDATE orders SET status='cancelled' WHERE id=?", (bad,))
            raise ValueError('模拟单笔失败')
        return original(conn, job, payload)

    monkeypatch.setattr(inventory_replan, 'handle_restocked_order', handle)
    response = client().post(BASE + 'sync-stock')
    assert response.status_code == 200 and response.json['replanned_orders'] == 1
    assert '未能即时重排' in response.json['message']
    assert db.execute("SELECT status FROM orders WHERE id=%s", (bad,)).fetchone()['status'] == 'processing'
    states = db.execute('SELECT aggregate_status FROM oms_order_fulfillment_state '
                        'WHERE order_id=ANY(%s) ORDER BY order_id', ([bad, good],)).fetchall()
    assert [r['aggregate_status'] for r in states] == ['stock_shortage', 'allocated']
    db.execute("UPDATE orders SET status='cancelled' WHERE id=%s", (bad,))
