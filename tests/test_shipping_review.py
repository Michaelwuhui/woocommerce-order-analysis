"""发货核对的离线合成验收。复用独立临时库及应用真实登录，不读取本机业务配置。"""
from contextlib import ExitStack, closing
import csv
import gc
from datetime import datetime, timedelta, timezone
from io import StringIO
import json
from pathlib import Path
import shutil
from unittest.mock import Mock, patch

from flask import g, render_template
import pytest

import carrier_tracking
import shipping_review as review
from phase1c.lab import WAY, login, seed, sqlite_lab

API = '/api/shipping/review'
PAGE = '/shipping/review'
PROBE = API + '/probe-inpost'
CSV = API + '/export.csv'
NOW = datetime(2026, 12, 23, 10, tzinfo=timezone.utc)
A, B = 'https://a.invalid', 'https://b.invalid'
PRIVATE = '收件人 555665555 secret@test.invalid 私人街道 28 consumer_secret TOKEN_SHOULD_NOT_LEAK'
EXT = """
CREATE TABLE "phase1b.submissions"(order_id TEXT,status TEXT,remote_status TEXT,tracking_number TEXT,
    created_at TEXT,submitting_at TEXT,updated_at TEXT,message TEXT);
CREATE TABLE "phase1b.receipts"(order_id TEXT,tracking TEXT,shipped_at TEXT);
CREATE TABLE "phase1b.woo_backfill_jobs"(order_id TEXT,status TEXT,shipped_at TEXT,updated_at TEXT,tracking_number TEXT);
CREATE TABLE "phase1b.holds"(order_id TEXT);
CREATE TABLE "phase1b.allocations"(order_id TEXT,warehouse_id INTEGER);
CREATE TABLE "phase1b.sites"(site_id INTEGER,prefix TEXT);
CREATE TABLE "phase1b.all_prefixes"(site_id INTEGER,prefix TEXT);
CREATE TABLE "phase1b.customer_holds"(hold_key TEXT,hold_until TEXT,released INTEGER,reason TEXT);
CREATE TABLE external_operations(order_id TEXT,operation_type TEXT,status TEXT,updated_at TEXT);
INSERT INTO "phase1b.sites" VALUES (2,'pl');
INSERT INTO "phase1b.all_prefixes" VALUES (2,'aa');
"""
EXTRA_COLUMNS = ('delivery_confirmed INTEGER DEFAULT 0', 'carrier_status_at TEXT', 'meta_data TEXT',
                 'shipping_lines TEXT', 'date_modified TEXT', 'date_created_gmt TEXT')


def past(hours, extra=0):
    return (NOW - timedelta(hours=hours, seconds=extra)).isoformat()


def add(db, oid='case', hours=25, status='processing', way=None, **updates):
    values = dict(status=status, date_created=past(hours), warehouse_id=None, tracking_number=way,
                  shipped_at=None, billing=json.dumps({'phone': PRIVATE}), shipping=json.dumps({'address_1': PRIVATE}))
    seed(db, oid, **(values | updates))


def shipped(db, oid='case', way=WAY, **changes):
    add(db, oid, status='shipped', hours=130, way=way, **changes)


def submit(db, oid, status, hours=1, **kw):
    data = dict(order_id=oid, status=status, created_at=past(hours), message=PRIVATE) | kw
    db.execute(f"""INSERT INTO "phase1b.submissions"({','.join(data)})
               VALUES({','.join('?' for _ in data)})""", tuple(data.values()))
    db.commit()


def log(db, oid, way, time=None, status='shipped', partial=0):
    db.execute("""INSERT INTO shipping_logs(order_id,source,woo_order_id,tracking_number,shipped_at,status,is_partial)
                  VALUES(?,?,1,?,?,?,?)""", (oid, A, way, time, status, partial))
    db.commit()


def find(client, **kw):
    response = client.get(API, query_string=kw)
    assert response.status_code == 200, response.text[:100]
    data = response.get_json()
    assert sum(data['summary'].values()) == data['total_exceptions']
    return data


def reasons(client, **kw):
    return {o['order_id']: {r['code'] for r in o['reasons']} for o in find(client, **kw)['orders']}


def token(client):
    response = client.get(PAGE)
    assert response.status_code == 200, response.text[:120]
    assert response.headers['Cache-Control'] == 'no-store'
    with client.session_transaction() as s:
        return s['shipping_review_csrf']


def post(client, ids, **extra):
    return client.post(PROBE, headers={'X-CSRF-Token': token(client)}, json=dict(order_ids=ids, **extra))


def state(db):
    return [tuple(r) for r in db.execute('SELECT id,status,delivery_confirmed,is_undelivered,is_problem_return,'
                                         'carrier_status,carrier_status_at FROM orders ORDER BY id')]


@pytest.fixture(scope='module')
def base():
    with sqlite_lab() as (website, db):
        for field in EXTRA_COLUMNS:
            db.execute('ALTER TABLE orders ADD COLUMN ' + field)
        db.execute('UPDATE users SET can_ship=1 WHERE id IN (2,3,4,6,7)')
        db.execute("UPDATE users SET role='viewer',can_view_shipping=1 WHERE id=8")
        db.execute("UPDATE sites SET consumer_key='TOKEN_SHOULD_NOT_LEAK',consumer_secret='SECRET_SHOULD_NOT_LEAK'")
        db.commit()
        yield website, Path(website.DB_FILE)


@pytest.fixture(autouse=True)
def guard(monkeypatch):
    monkeypatch.setattr(review, 'now_utc', lambda: NOW)
    monkeypatch.setattr(carrier_tracking.requests, 'get', Mock(side_effect=AssertionError('禁止外部请求')))


@pytest.fixture
def case(base, tmp_path, monkeypatch):
    import inv_common
    website, source = base
    target = tmp_path / 'scoped.sqlite'
    shutil.copyfile(source, target)
    for module in (website, inv_common):
        monkeypatch.setattr(module, 'DB_FILE', str(target))
    db = website.get_db_connection()
    try:
        yield website, db, login(website)
    finally:
        db.close()


@pytest.fixture
def full(case):
    case[1].executescript(EXT)
    return case


def test_order_priority_and_privacy(full):
    _, db, client = full
    add(db, 'multi', status='partial-shipped', carrier_status='attention')
    submit(db, 'multi', 'unknown_outcome', message='预分配单号冲突 ' + PRIVATE)
    db.execute('INSERT INTO "phase1b.holds" VALUES(?)', ('multi',))
    add(db, 'stuck')
    submit(db, 'stuck', 'unknown_outcome')
    add(db, 'wait', status='offline')
    shipped(db, 'late')
    result = find(client)
    assert [o['primary_bucket'] for o in result['orders']] == list(review.PRIORITY)
    assert set(result['summary'].values()) == {1} and result['total_exceptions'] == 4
    assert reasons(client)['multi'] == {'tracking_conflict', 'hold', 'unknown_outcome', 'attention'}
    row = result['orders'][0]
    assert all(r['title'] and r['evidence'] and r['action'] for r in row['reasons'])
    assert '禁止盲目重推' in str(row) and '跨速达后台' in str(row)
    for output in (str(result), client.get(CSV).data.decode('utf-8-sig')):
        for secret in ('555665555', 'secret@test.invalid', '私人街道', 'TOKEN_SHOULD', 'SECRET_SHOULD',
                       'consumer_secret', 'consumer_key', '预分配单号冲突'):
            assert secret not in output


@pytest.mark.parametrize('status', ['processing', 'offline', 'partial-shipped'])
def test_unpushed_deadline(full, status):
    _, db, client = full
    add(db, 'eq', 24, status)
    add(db, 'past', status=status, date_created=past(24, 1))
    add(db, 'completed', status='completed')
    add(db, 'sent', status=status, way=WAY)
    assert reasons(client) == {'past': {'unpushed'}}


@pytest.mark.parametrize('flag', review.FLAGS)
def test_terminal_exceptions(full, flag):
    _, db, client = full
    for oid in ('dup', 'same', 'different', 'reconcile', 'ignored', 'stale'):
        shipped(db, oid, way='Dup' if oid in ('dup', 'same') else oid, carrier_status='returned', **{flag: 1})
        submit(db, oid, 'unknown_outcome')
    log(db, 'different', 'Other')
    db.executemany("INSERT INTO external_operations VALUES(?,'ship_order',?,?)",
                   [('reconcile', 'reconciliation_required', past(0)), ('stale', 'pending', past(3))])
    db.commit()
    assert reasons(client) == {'dup': {'duplicate_tracking'}, 'same': {'duplicate_tracking'},
                               'different': {'tracking_conflict'}, 'reconcile': {'reconciliation_required'}}
    assert not any(o['probe_eligible'] for o in find(client)['orders'])


@pytest.mark.parametrize('status', ['cancelled', 'refunded', 'failed', 'trash'])
def test_void(full, status):
    _, db, client = full
    for stage in ('queued', 'blocked', 'submitting', 'submitted', 'unknown_outcome', 'outbound'):
        add(db, stage, status=status)
        submit(db, stage, stage)
    add(db, 'void', status=status)
    add(db, 'sent', status=status, way=WAY)
    add(db, 'closed', status=status, way='done', is_undelivered=1)
    result = find(client)
    assert result['summary'][review.CONFLICT] == 5
    assert set(reasons(client)) == {'submitting', 'submitted', 'unknown_outcome', 'outbound', 'sent'}


@pytest.mark.parametrize('op', ['pending', 'external_success'])
def test_external_and_return(full, op):
    _, db, client = full
    for oid, typ, stage, seconds in [('eq', 'ship_order', op, 600), ('past', 'ship_order', op, 601),
                                     ('other', 'update_order', 'reconciliation_required', 601)]:
        add(db, oid, 1)
        db.execute('INSERT INTO external_operations VALUES(?,?,?,?)', (oid, typ, stage, past(0, seconds)))
    add(db, 'oms', 1)
    db.execute("INSERT INTO oms_fulfillments(id,order_id,warehouse_id) VALUES('f','oms',11)")
    db.execute("INSERT INTO oms_shipments(id,fulfillment_id,status) VALUES('p','f','returned')")
    add(db, 'ret', 1, carrier_status='returned', is_problem_return=None)
    assert reasons(client) == {'past': {'ship_operation_stale'}, 'oms': {'returned'}, 'ret': {'returned'}}
    assert '拆包费' in str(find(client))


@pytest.mark.parametrize('stage', ['submitted', 'submitting', 'remote'])
def test_warehouse_deadline_and_receipt(full, stage):
    _, db, client = full
    for oid, offset in [('eq', 0), ('past', 1), ('out', 1)]:
        add(db, oid, 50)
        submit(db, oid, stage, 58, submitting_at=past(48, offset), remote_status='5' if stage == 'remote' else None)
    db.execute('INSERT INTO "phase1b.receipts" VALUES(?,?,?)', ('out', WAY, past(2)))
    db.commit()
    assert reasons(client) == {'past': {'no_receipt'}}


@pytest.mark.parametrize('stage', ['pending', 'running', 'queued', 'pending_sync'])
def test_two_hours_exact_and_fallback(full, stage):
    _, db, client = full
    for oid, offset in [('eq', 0), ('past', 1)]:
        add(db, oid, 3)
        if stage == 'queued':
            submit(db, oid, stage, created_at=past(2, offset))
        elif stage == 'pending_sync':
            log(db, oid, oid, past(2, offset), stage)
        else:
            db.execute('INSERT INTO "phase1b.woo_backfill_jobs" VALUES(?,?,?,?,?)',
                       (oid, stage, past(2, offset) if stage == 'pending' else None, past(2, offset), oid))
    add(db, 'bad', 1)
    db.execute('INSERT INTO "phase1b.woo_backfill_jobs" VALUES(?,?,?,?,?)',
               ('bad', 'backfill_failed', past(0), None, 'bad'))
    db.commit()
    assert reasons(client) == {'past': {stage if stage in ('queued', 'pending_sync') else 'backfill_overdue'},
                               'bad': {'backfill_failed'}}


def test_locker_and_holds(full):
    _, db, client = full
    for num, flag in enumerate(('blocked', 'hold', 'bywoo', 'bydisplay', 'released', 'expired', 'absent',
                                'invalid', 'valid', 'delivery'), 1):
        options = {'invalid': 'NOTEXIST99', 'valid': 'WAW04A, ' + PRIVATE}
        locker = [dict(key='_paczkomat_id', value=options[flag])] if flag in options else []
        method = 'InPost Paczkomaty' if flag in ('absent', 'invalid', 'valid') else 'InPost Kurier'
        add(db, flag, 1, woo_id=num, shipping_lines=json.dumps([dict(method_title=method)]), meta_data=json.dumps(locker))
    submit(db, 'blocked', 'blocked')
    db.execute('INSERT INTO "phase1b.holds" VALUES(?)', ('hold',))
    db.executemany('INSERT INTO "phase1b.customer_holds" VALUES(?,?,?,?)', [
        ('AA3', '2026-12-23', 0, PRIVATE), ('plbydisplay', '2026-12-24', 0, PRIVATE),
        ('aa5', '2026-12-24', 1, PRIVATE), ('aa6', '2026-12-22', 0, PRIVATE)])
    db.commit()
    assert reasons(client) == {'blocked': {'blocked'}, 'hold': {'hold'}, 'bywoo': {'customer_hold'},
                               'bydisplay': {'customer_hold'}, 'invalid': {'missing_locker'}, 'absent': {'missing_locker'}}


@pytest.mark.parametrize('country,threshold', [('PL', 120), ('AU', 288), ('CZ', 192)])
@pytest.mark.parametrize('source', ['receipt', 'log', 'modified', 'created'])
def test_transit(full, country, threshold, source):
    _, db, client = full
    db.execute('UPDATE sites SET country=? WHERE id=2', (country,))
    for oid, seconds in [('equal', 0), ('past', 1)]:
        time = past(threshold, seconds)
        add(db, oid, 300, status='on-hold', way=oid,
            date_modified=time if source == 'modified' else None, date_created=time if source == 'created' else past(300),
            carrier_status={'receipt': '', 'log': 'unknown', 'modified': 'in_transit', 'created': None}[source])
        if source == 'receipt':
            db.execute('INSERT INTO "phase1b.receipts" VALUES(?,?,?)', (oid, oid, time))
        if source == 'log':
            log(db, oid, oid, time)
    db.commit()
    assert reasons(client) == {'past': {'overdue'}}


def test_delivered_and_attention(full):
    _, db, client = full
    for oid, seconds in [('equal', 0), ('past', 1)]:
        shipped(db, oid, oid, carrier_status='delivered', carrier_status_at=past(48, seconds))
        add(db, 'fallback' + oid, status='partial-shipped', carrier_status='delivered', date_created=past(48, seconds))
    add(db, 'attention', 1, carrier_status='attention')
    submit(db, 'attention', 'outbound')
    assert reasons(client) == {'past': {'delivered_unconfirmed'}, 'fallbackpast': {'delivered_unconfirmed', 'unpushed'},
                               'fallbackequal': {'unpushed'}, 'attention': {'attention'}}


@pytest.mark.parametrize('source', ['order', 'log', 'receipt', 'submission', 'oms', 'meta'])
def test_duplicate_invisible_outside_window(full, source):
    website, db, _ = full
    client = login(website, 2)
    shipped(db, 'visible', 'AbCD', date_created=past(2))
    add(db, 'hidden-private', 3000, site='b', number='secret-number')
    if source == 'order':
        db.execute("UPDATE orders SET tracking_number='  ABCD  ' WHERE id='hidden-private'")
    if source == 'log':
        log(db, 'hidden-private', 'abCd')
    if source == 'receipt':
        db.execute('INSERT INTO "phase1b.receipts" VALUES(?,?,?)', ('hidden-private', 'abcd', past(2000)))
    if source == 'submission':
        submit(db, 'hidden-private', 'submitted', 2000, tracking_number='abcd')
    if source == 'oms':
        db.execute("INSERT INTO oms_fulfillments(id,order_id,warehouse_id) VALUES('f','hidden-private',11)")
        db.execute("INSERT INTO oms_shipments(id,fulfillment_id,tracking_number) VALUES('p','f','abcD')")
    if source == 'meta':
        db.execute("UPDATE orders SET meta_data=? WHERE id='hidden-private'",
                   (json.dumps([{'key': '_tracking_number', 'value': 'aBcD'}]),))
    db.commit()
    assert reasons(client) == {'visible': {'duplicate_tracking'}}
    for text in (str(find(client, site=A, q='vis')), client.get(CSV).data.decode('utf-8-sig')):
        assert review.RESTRICTED in text
        assert not any(k in text for k in ('hidden-private', 'secret-number', 'b.invalid', '乙'))
    assert not find(client, q='secret-number')['orders']


def test_legal_parcels_and_conflicts(full):
    _, db, client = full
    for oid in ('same', 'split', 'sub', 'log', 'receipt', 'message'):
        shipped(db, oid, oid, date_created=past(2))
    log(db, 'same', ' SAME ')
    log(db, 'split', 'split', partial=1)
    log(db, 'split', 'split-2')
    submit(db, 'sub', 'submitted', tracking_number='other1')
    log(db, 'log', 'other2')
    db.execute('INSERT INTO "phase1b.receipts" VALUES(?,?,?)', ('receipt', 'other3', past(1)))
    submit(db, 'message', 'outbound', message='预分配单号冲突，请人工核对真实回执 ' + PRIVATE)
    assert reasons(client) == {oid: {'tracking_conflict'} for oid in ('sub', 'log', 'receipt', 'message')}


@pytest.mark.parametrize('uid', [4, 5, 6, 9, 10, 11, 18])
def test_denied_routes_and_navigation(case, uid):
    website, db, _ = case
    client = login(website, uid)
    for path in (PAGE, API, CSV):
        assert client.get(path).status_code == 403
    assert client.post(PROBE, json={}).status_code == 403
    with website.app.test_request_context('/'):
        g._login_user = website.load_user(uid)
        assert PAGE not in render_template('base.html')
    anonymous = login(website, None)
    assert anonymous.get(PAGE).status_code in (302, 401, 403)
    assert anonymous.get(API).status_code in (401, 403)
    assert anonymous.get(CSV).status_code in (401, 403)
    assert anonymous.post(PROBE, json={}).status_code in (401, 403)


@pytest.mark.parametrize('sql', [
    'DELETE FROM users WHERE id=3', "UPDATE users SET username='  ' WHERE id=3",
    "UPDATE users SET role='partner' WHERE id=3", 'UPDATE users SET can_ship=0,can_view_shipping=0 WHERE id=3',
    'DELETE FROM user_site_permissions WHERE user_id=3', 'INSERT INTO partner_users(user_id,partner_id) VALUES(3,2)',
    "INSERT INTO rec_user_parties VALUES(3,'x')", 'DROP TABLE partner_users', 'DROP TABLE user_site_exclusions',
])
def test_stale_identity_and_fail_closed(case, sql):
    website, db, _ = case
    client = login(website, 3)
    stale = website.load_user(3)
    stale.role = 'admin'
    assert client.get(PAGE).status_code == 200
    db.execute(sql)
    db.commit()
    with patch.object(website.login_manager, '_user_callback', return_value=stale):
        assert client.get(API).status_code == client.get(CSV).status_code == client.get(PAGE).status_code == 403
        assert client.post(PROBE, json={}).status_code == 403
        with website.app.test_request_context('/'):
            g._login_user = stale
            assert PAGE not in render_template('base.html')


def test_global_and_limited_admin_and_manager(case):
    website, db, admin = case
    add(db, 'one')
    add(db, 'two', site='b')
    db.execute('DELETE FROM partner_users WHERE user_id=5')
    db.execute('INSERT INTO user_site_permissions(user_id,site_id) VALUES(1,2)')
    db.commit()
    limited = login(website, 5)
    assert set(reasons(admin)) == {'one', 'two'}
    assert set(reasons(limited)) == {'one'}
    db.execute('DELETE FROM user_site_permissions WHERE user_id=5')
    db.commit()
    assert set(reasons(limited)) == {'one', 'two'}
    db.execute("UPDATE users SET name='乙' WHERE id=5")
    db.commit()
    assert set(reasons(limited)) == {'two'}
    db.execute('INSERT INTO user_site_exclusions(user_id,site_id) VALUES(1,3)')
    db.commit()
    assert set(reasons(admin)) == {'one'}
    assert admin.get(API, query_string={'site': B}).status_code == 403
    db.execute('ALTER TABLE sites RENAME TO original_sites')
    db.executescript("""CREATE TABLE sites AS SELECT * FROM original_sites;
        INSERT INTO sites(id,url,country,manager) VALUES(100,'https://a.invalid','AU','他人'),(101,'','PL','甲');""")
    assert login(website, 2).get(API).status_code == 403
    assert set(reasons(limited)) == {'two'}


def test_multi_warehouse_and_redaction(full):
    website, db, _ = full
    client = login(website, 7)
    add(db, 'empty')
    add(db, 'mine', warehouse_id=1)
    add(db, 'direct', warehouse_id=11)
    add(db, 'mixed', warehouse_id=1)
    db.execute("INSERT INTO oms_fulfillments(id,order_id,warehouse_id) VALUES('f','mixed',11),('k','mixed',1)")
    for name in review.PHASE:
        add(db, name, warehouse_id=1)
        db.execute(f'INSERT INTO "{name}"(order_id) VALUES(?)', (name,))
    add(db, 'holdbykey', number='held')
    db.execute('INSERT INTO "phase1b.customer_holds" VALUES(?,?,?,?)', ('plheld', '2026-12-23', 0, PRIVATE))
    shipped(db, 'left', way='Cross', warehouse_id=1)
    shipped(db, 'right', way=' cross ', warehouse_id=11)
    result = find(client)
    assert set(reasons(client)) == {'empty', 'mine', 'left'}
    assert review.RESTRICTED in str(result) and 'right' not in str(result)
    assert all(w['id'] == 1 for w in result['filters']['warehouses'])
    assert set(reasons(client, warehouse_id='unassigned')) == {'empty'}
    assert set(reasons(client, warehouse_id=1)) == {'mine', 'left'}
    assert not find(client, warehouse_id=11)['orders']
    assert 'right' not in client.get(CSV).data.decode('utf-8-sig')
    assert post(client, ['mine', 'mixed']).status_code == 403
    assert post(client, ['phase1b.receipts']).status_code == 403


def test_window_filters_sort_export_paging_and_search(full):
    _, db, client = full
    for i in range(25):
        add(db, str(i).zfill(3), hours=25 + i // 2, warehouse_id=11)
    add(db, 'old', 1000, number='PRE_01')
    add(db, 'updated', 1000, site='b')
    submit(db, 'updated', 'blocked', 900, updated_at=past(1))
    shipped(db, 'recentlog', 'only-recent', date_created=past(1500), carrier_status='attention')
    log(db, 'recentlog', 'ONLY-RECENT', past(0))
    add(db, 'jira', 1000, status='shipped', meta_data=json.dumps([{'key': '_tracking_number', 'value': 'QZZ-9'}]))
    assert set(reasons(client, q='pre_')) == {'old'}
    assert set(reasons(client, q='#OLD')) == {'old'}
    assert set(reasons(client, q='qzz')) == {'jira'}
    assert set(reasons(client, q='only-recent')) == {'recentlog'}
    assert not reasons(client, q='zz-9')
    assert not reasons(client, q='%')
    assert 'old' not in reasons(client) and 'old' in reasons(client, days=90)
    assert 'recentlog' in reasons(client, days=1) and 'updated' in reasons(client, days=1)
    assert set(reasons(client, site=B)) == {'updated'}
    params = dict(country='PL', manager='甲', warehouse_id=11, bucket=review.UNPUSHED, per_page=10)
    pages = [find(client, page=i, **params) for i in (1, 2, 3)]
    assert [len(p['orders']) for p in pages] == [10, 10, 5]
    expected = sorted((str(i).zfill(3) for i in range(25)), key=lambda x: (-(int(x) // 2), x))
    assert [r['order_id'] for p in pages for r in p['orders']] == expected
    assert pages[0]['filters']['countries'] == ['PL'] and set(pages[0]['filters']['managers']) == {'甲', '乙'}
    assert pages[0]['total'] == 25
    csv_data = client.get(CSV, query_string=dict(page=2, **params)).data
    assert [r['内部订单ID'] for r in csv.DictReader(StringIO(csv_data.decode('utf-8-sig')))] == expected


@pytest.mark.parametrize('bad', ['days=-1', 'days=91', 'days=0', 'days=2.0', 'days=1&days=2', 'page=0',
                                 'page=NaN', 'bucket=none', 'country=pl', 'country=POL', 'warehouse_id=0',
                                 'warehouse_id=-4', 'per_page=9', 'per_page=101', 'unknown=1', 'q=%00',
                                 'manager=x&manager=x', 'site=bad', 'q=' + 'q' * 130])
def test_bad_query(case, bad):
    client = case[2]
    assert client.get(API + '?' + bad).status_code == 400
    assert client.get(CSV + '?' + bad).status_code == 400


def test_csv_formula_precision(case):
    _, db, client = case
    prefixes = ['  =', '+', '-', ' @', ' |', '%', '\t', '\r', '\n']
    for i, prefix in enumerate(prefixes):
        add(db, str(i), number=prefix + 'test')
    shipped(db, 'inpost')
    response = client.get(CSV)
    assert response.data.startswith(b'\xef\xbb\xbf')
    entries = {r['内部订单ID']: r for r in csv.DictReader(StringIO(response.data.decode('utf-8-sig'), newline=''))}
    assert entries['inpost']['运单号'] == "'" + WAY
    for i, prefix in enumerate(prefixes):
        assert entries[str(i)]['订单号'] == "'" + prefix + 'test'


def test_no_optional_tables_and_query_limit(case, monkeypatch):
    _, db, client = case
    for name in (review.FUL, review.LINK, review.OMS, 'rec_user_parties', 'oms_warehouse_user_permissions'):
        db.execute(f'DROP TABLE {name}')
    add(db, 'test1')
    add(db, 'test2')
    assert find(client)['total_exceptions'] == 2
    monkeypatch.setattr(review, 'SEARCH_LIMIT', 1)
    assert client.get(API + '?q=test').status_code == 400


def test_csrf_read_only_and_batch_authorization(case, monkeypatch):
    website, db, _ = case
    shipped(db)
    shipped(db, 'outside', '9' * 24, site='b')
    view = login(website, 8)
    assert not find(view)['can_probe_inpost']
    assert 'id="srProbe"' not in view.get(PAGE).text
    assert view.post(PROBE, json={}).status_code == 403
    client = login(website, 2)
    assert find(client)['can_probe_inpost']
    secret = token(client)
    fake = Mock(return_value={'ok': True, 'outcome': 'attention'})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    before = state(db)
    for wrong in ('', '错误', secret + 'x', None, [], 12):
        assert client.post(PROBE, json={'csrf_token': wrong}).status_code == 403
    for ids in (['case', 'outside'], ['case', 'unknown']):
        assert client.post(PROBE, json={'csrf_token': secret, 'order_ids': ids}).status_code == 403
    assert fake.call_count == 0 and before == state(db)
    assert client.post(PROBE, json={'csrf_token': secret, 'order_ids': ['case']}).get_json()['persisted'] == 1
    assert post(client, ['case', 'case']).get_json()['probed'] == 1
    assert fake.call_count == 2
    print('越权整批 0 次请求、0 次写入，两种令牌来源成功各 1 次')


@pytest.mark.parametrize('body', ['[]', 'true', 'null', '123', '"x"', '{', '{"x":1}', '{"site":0}',
                                  '{"bucket":3}', '{"order_ids":null}', '{"order_ids":{}}', '{"order_ids":""}',
                                  '{"order_ids":[null]}', '{"order_ids":[1]}', '{"order_ids":["  "]}',
                                  '{"order_ids":["a",""]}', '{"order_ids":[],"order_ids":["x"]}'])
def test_bad_json(case, body):
    client = case[2]
    headers = {'X-CSRF-Token': token(client)}
    assert client.post(PROBE, data=body, headers=headers, content_type='application/json').status_code == 400
    assert client.post(PROBE, data='{}', headers=headers, content_type='text/plain').status_code == 400
    assert not carrier_tracking.requests.get.called


def test_batch_maximum_and_auto_order(case, monkeypatch):
    _, db, client = case
    ids = [str(i).zfill(2) for i in range(21)]
    for i, oid in enumerate(ids):
        shipped(db, oid, oid.zfill(24), carrier_status_at=past(i) if i else None)
    shipped(db, 'foreign', '8' * 24, site='b')
    shipped(db, 'closed', '7' * 24, is_problem_return=1)
    shipped(db, 'wrong', 'na')
    add(db, 'fresh', 1, status='shipped', way='5' * 24)
    fake = Mock(return_value={'ok': False, 'error': PRIVATE})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    before = state(db)
    assert post(client, ids).status_code == 400 and not fake.called
    assert post(client, ids[:20] + ids[:5]).get_json()['probed'] == 20
    fake.reset_mock()
    result = post(client, [], site=A, bucket=review.TRANSIT).get_json()
    assert [r['order_id'] for r in result['results']] == [ids[0], *reversed(ids[2:])]
    assert fake.call_count == 20 and result['persisted'] == 0 and state(db) == before
    assert post(client, ['fresh', 'closed']).get_json()['probed'] == 0
    assert client.post(PROBE, json={'csrf_token': token(client), 'bucket': review.UNPUSHED}).get_json()['results'] == []
    assert PRIVATE not in str(result)
    print('21 笔拒绝，重复去重为 20 笔，自动选择 20 笔，失败写入 0')


@pytest.mark.parametrize('value', ['9' * 23, '9' * 25, '２' * 24, '١' * 24, WAY + '\n', '\t' + WAY, ' ' + WAY, 'DPD'])
def test_strict_number_no_outbound(case, value):
    _, db, client = case
    shipped(db, 'raw', value)
    shipped(db, 'meta', None, meta_data=json.dumps([{'key': '_wc_shipment_tracking_items',
                                                    'value': [{'tracking_number': value}]}]))
    add(db, 'log', status='shipped', carrier_status='attention')
    log(db, 'log', value, past(7))
    result = post(client, ['raw', 'meta', 'log']).get_json()
    assert result['probed'] == 0
    assert all(r['skip_reason'] == 'skipped_non_inpost24' for r in result['results'])
    session = Mock()
    assert not carrier_tracking.inpost_status(value, session=session)['ok']
    assert not session.get.called and not carrier_tracking.requests.get.called


@pytest.mark.parametrize('country', ['AU', 'HU'])
def test_never_probe_another_country(case, country):
    _, db, client = case
    db.execute('UPDATE sites SET country=? WHERE id=2', (country,))
    shipped(db, carrier_status='attention')
    assert post(client, ['case']).get_json()['probed'] == 0
    assert not carrier_tracking.requests.get.called


@pytest.mark.parametrize('response', [{'ok': False, 'outcome': 'delivered'}, {'ok': 1, 'outcome': 'returned'},
                                      {'ok': True, 'outcome': 'wrong'}, {'ok': True, 'outcome': []}, None,
                                      ValueError(PRIVATE)])
def test_unsuccessful_probe_no_write(case, monkeypatch, response):
    _, db, client = case
    shipped(db)
    fake = Mock(side_effect=[response])
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    before = state(db)
    result = post(client, ['case'])
    assert result.get_json()['persisted'] == 0 and state(db) == before
    assert fake.call_count == 1 and '555665555' not in result.text


@pytest.mark.parametrize('http_status', [200, 302, 404, 503])
def test_official_http_only(case, http_status, monkeypatch):
    _, db, client = case
    shipped(db)
    reply = Mock(status_code=http_status)
    reply.json.return_value = {'status': 'delivered', 'detail': PRIVATE}
    fake = Mock(return_value=reply)
    monkeypatch.setattr(carrier_tracking.requests, 'get', fake)
    before = state(db)
    with patch.object(review.carrier_outcome_bridge, 'bridge_outcome') as bridge:
        result = post(client, ['case'])
        assert not bridge.called
    assert result.status_code == 200 and result.get_json()['persisted'] == int(http_status == 200)
    assert fake.call_count == 1
    args, kw = fake.call_args
    assert args == ('https://api-shipx-pl.easypack24.net/v1/tracking/' + WAY,)
    assert kw['allow_redirects'] is False and 0 < kw['timeout'] <= 8
    assert '555665555' not in result.text
    assert state(db)[0][:5] == before[0][:5]
    if http_status == 200:
        assert state(db)[0][5:] == ('delivered', '2026-12-23 10:00:00')
    else:
        assert before == state(db)
    print('模拟 HTTP', http_status, '调用', fake.call_count, args[0], kw['allow_redirects'], kw['timeout'], before, state(db))


@pytest.mark.parametrize('extra', ['non24', '9' * 24])
@pytest.mark.parametrize('table', ['meta', 'items', 'lines', 'receipt', 'submission', 'log', 'oms', 'job'])
def test_other_way_prevents_order_write(full, monkeypatch, extra, table):
    _, db, client = full
    meta = [{'key': 'tracking_number', 'value': extra}]
    shipped(db, meta_data=json.dumps(meta) if table == 'meta' else None,
            line_items=json.dumps([{'meta_data': meta}]) if table == 'items' else '[]',
            shipping_lines=json.dumps([{'meta_data': meta}]) if table == 'lines' else '[]')
    if table == 'log':
        log(db, 'case', extra, past(140))
    if table == 'receipt':
        db.execute('INSERT INTO "phase1b.receipts" VALUES(?,?,?)', ('case', extra, past(140)))
    if table == 'submission':
        submit(db, 'case', 'outbound', tracking_number=extra)
    if table == 'oms':
        db.execute("INSERT INTO oms_fulfillments(id,order_id,warehouse_id) VALUES('f','case',11)")
        db.execute("INSERT INTO oms_shipments(id,fulfillment_id,tracking_number) VALUES('s','f',?)", (extra,))
    if table == 'job':
        db.execute('INSERT INTO "phase1b.woo_backfill_jobs" VALUES(?,?,?,?,?)', ('case', 'synced', past(140), None, extra))
    db.commit()
    fake = Mock(return_value=dict(ok=True, outcome='returned'))
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    before = state(db)
    with patch.object(review.carrier_outcome_bridge, 'bridge_outcome') as bridge:
        result = post(client, ['case']).get_json()['results'][0]
        assert not bridge.called
    assert fake.call_count == len(result['parcel_results']) == (1 if extra == 'non24' else 2)
    assert result['skip_reason'] == 'multi_parcel' and not result['persisted'] and before == state(db)


@pytest.mark.parametrize('change', ['new_way', 'revoke', 'warehouse', 'close', 'new_cache'])
def test_recheck_after_network(case, change, monkeypatch):
    website, db, _ = case
    client = login(website, 7)
    shipped(db, warehouse_id=1)

    def change_during_call(*args, **kwargs):
        if change == 'new_way':
            log(db, 'case', 'DPD')
        else:
            db.execute({'revoke': 'UPDATE users SET can_ship=0 WHERE id=7',
                        'warehouse': 'UPDATE orders SET warehouse_id=11',
                        'close': 'UPDATE orders SET delivery_confirmed=1',
                        'new_cache': "UPDATE orders SET carrier_status='returned'"}[change])
        db.commit()
        return dict(ok=True, outcome='delivered')

    monkeypatch.setattr(carrier_tracking, 'inpost_status', change_during_call)
    result = post(client, ['case'])
    if change in ('revoke', 'warehouse'):
        assert result.status_code == 403
    else:
        assert result.get_json()['results'][0]['skip_reason'] == 'changed'
    assert state(db)[0][5] == ('returned' if change == 'new_cache' else None)


@pytest.mark.parametrize('outcome,shared', [('delivered', False), ('returned', False), ('attention', False),
                                            ('in_transit', False), ('returned', True)])
def test_real_bridge(case, outcome, shared, monkeypatch):
    from inv_migrations import up_001, up_006
    _, db, client = case
    for name in (review.FUL, review.LINK, review.OMS, 'oms_warehouse_user_permissions'):
        db.execute('DROP TABLE ' + name)
    up_001(db)
    up_006(db)
    shipped(db)
    db.execute("INSERT INTO oms_order_fulfillment_state(order_id,revision) VALUES('case',1)")
    db.execute("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
                  VALUES('f','case',11,'shipped','test')""")
    db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,shipped_at)
                  VALUES('p','f',?,'shipped',?)""", (WAY, past(130)))
    if shared:
        from inv_migrations import up_020
        up_020(db)
        add(db, 'other', site='b')
        db.execute("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
                      VALUES('f2','other',11,'shipped','shared')""")
        db.execute("INSERT INTO oms_shipment_fulfillments(shipment_id,fulfillment_id) VALUES('p','f2')")
    db.commit()
    before = state(db)
    monkeypatch.setattr(carrier_tracking, 'inpost_status', Mock(return_value=dict(ok=True, outcome=outcome)))
    result = post(client, ['case']).get_json()
    if shared:
        assert result['persisted'] == 0 and state(db) == before
        assert result['results'][0]['skip_reason'] == 'ownership_unverified'
    else:
        assert result['persisted'] == 1 and state(db)[0][:5] == before[0][:5] and state(db)[0][5] == outcome
    terminal = outcome in ('delivered', 'returned') and not shared
    assert state(db)[1:] == before[1:]
    assert db.execute('SELECT count(*) FROM oms_tracking_events').fetchone()[0] == int(terminal)
    assert db.execute('SELECT status FROM oms_shipments').fetchone()[0] == (outcome if terminal else 'shipped')
    jobs = db.execute('SELECT count(*) FROM oms_integration_jobs').fetchone()[0]
    assert jobs == 0
    print('真实桥接', outcome, '写前', before, '写后', state(db), '事件数', int(terminal), '新增任务', jobs)


def test_pg17_restricted_role(monkeypatch):
    """使用仓库已有的 PG17 一次性集群，为本功能另建合成数据和列级写权限。"""
    from phase1c.test_postgres import cluster, install, offline_postgres
    with cluster() as (env, db), ExitStack() as stack:
        install(env, db)
        for field in EXTRA_COLUMNS:
            db.execute('ALTER TABLE orders ADD COLUMN ' + field)
        db.execute("""
            ALTER TABLE phase1b.submissions ADD COLUMN remote_status TEXT, ADD COLUMN message TEXT,
                ADD COLUMN created_at timestamptz, ADD COLUMN submitting_at timestamptz;
            CREATE TABLE phase1b.audit(order_id TEXT);
            CREATE TABLE phase1b.holds(order_id TEXT);
            CREATE TABLE phase1b.allocations(order_id TEXT,warehouse_id INTEGER);
            CREATE TABLE phase1b.sites(site_id INTEGER,prefix TEXT);
            CREATE TABLE phase1b.all_prefixes(site_id INTEGER,prefix TEXT);
            CREATE TABLE phase1b.customer_holds(hold_key TEXT,hold_until DATE,released BOOLEAN);
            CREATE TABLE phase1b.woo_backfill_jobs(order_id TEXT,status TEXT,tracking_number TEXT,
                shipped_at timestamptz,updated_at timestamptz);
            CREATE TABLE external_operations(order_id TEXT,operation_type TEXT,status TEXT,updated_at timestamptz);
            GRANT SELECT ON phase1b.holds,phase1b.allocations,phase1b.sites,phase1b.all_prefixes,
                phase1b.customer_holds,phase1b.woo_backfill_jobs,public.external_operations TO woo_analysis_app;
            GRANT UPDATE(carrier_status,carrier_status_at) ON orders TO woo_analysis_app;
            INSERT INTO phase1b.all_prefixes VALUES(2,'aa');
            INSERT INTO phase1b.customer_holds VALUES('aa123','2026-12-23',false);
            INSERT INTO phase1b.holds VALUES('hold');
            INSERT INTO phase1b.woo_backfill_jobs VALUES('job','backfill_failed',NULL,NULL,NULL);
            INSERT INTO phase1b.submissions(order_id,status,created_at,updated_at)
                VALUES('sub','submitted','2026-12-20','2026-12-22');
            INSERT INTO external_operations VALUES('op','ship_order','pending','2026-12-20');
            UPDATE users SET can_ship=true WHERE id=2;
        """)
        for oid in ('sub', 'hold', 'job', 'op', 'customer'):
            add(db, oid, 1, woo_id=123 if oid == 'customer' else 1)
        shipped(db, '01')
        shipped(db, '02', 'pg-Dup', carrier_status='attention')
        add(db, 'outside', 1000, site='b', meta_data=json.dumps([dict(key='_tracking_number', value=' PG-DUP ')]))
        db.execute("""INSERT INTO shipping_logs(order_id,source,tracking_number,shipped_at,status)
                    VALUES('01','https://a.invalid',%s,%s,'shipped')""", (WAY, past(130)))
        db.execute("""INSERT INTO phase1a.receipts(order_id,tracking,reference,source,woo_id,log_id,log_image)
                    SELECT order_id,tracking_number,'PL001',source,1,id,to_jsonb(l) FROM shipping_logs l""")
        db.commit()
        website = offline_postgres(env, stack)
        client = login(website, 2)
        with closing(website.get_db_connection()) as app_db:
            privileges = tuple(app_db.execute("""SELECT current_user,
                has_schema_privilege('phase1a','USAGE'),has_table_privilege('phase1b.audit','SELECT'),
                has_table_privilege('phase1b.receipts','SELECT'),has_column_privilege('orders','status','UPDATE'),
                has_column_privilege('orders','carrier_status','UPDATE')""").fetchone())
            assert privileges == ('woo_analysis_app', False, False, True, False, True)
            schema = review.columns(app_db, (*review.TABLES, 'phase1b.audit'))
            assert 'phase1b.audit' not in schema and set(review.PHASE) <= schema.keys()
            assert app_db.execute('SELECT 42').fetchone()[0] == 42
            print('PG17 角色、一期 USAGE、审计读、回执读、订单状态写、物流写', privileges)
        assert reasons(client) == {'01': {'overdue'}, '02': {'attention', 'duplicate_tracking'},
                                   'sub': {'no_receipt'}, 'hold': {'hold'}, 'job': {'backfill_failed'},
                                   'op': {'ship_operation_stale'}, 'customer': {'customer_hold'}}
        assert review.RESTRICTED in str(find(client, q='PG-'))
        assert client.get(CSV).status_code == 200
        fake = Mock(return_value={'ok': True, 'outcome': 'returned'})
        monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
        sql = """SELECT status,delivery_confirmed,is_undelivered,is_problem_return,carrier_status,carrier_status_at
                 FROM orders WHERE id='01'"""
        before = db.execute(sql).fetchone()
        assert post(client, ['01', 'outside']).status_code == 403 and not fake.called
        assert post(client, ['01']).get_json()['persisted'] == 1
        assert fake.call_count == 1
        after = db.execute(sql).fetchone()
        assert before[:4] == after[:4] and after[4:] == ('returned', '2026-12-23 10:00:00')
        print('PG17 有表，模拟请求', fake.call_count, '写前', before, '写后', after)
        db.execute("""REVOKE SELECT ON phase1b.holds,phase1b.woo_backfill_jobs,external_operations FROM woo_analysis_app;
                      REVOKE USAGE ON SCHEMA phase1b FROM woo_analysis_app""")
        db.commit()
        assert reasons(client) == {'01': {'returned'}, '02': {'attention', 'duplicate_tracking'}}
        db.execute("""ALTER SCHEMA phase1b RENAME TO fixture_unavailable;
            DROP TABLE external_operations,oms_shipments,oms_shipment_fulfillments,oms_fulfillments,
                oms_warehouse_user_permissions CASCADE""")
        db.commit()
        assert reasons(client) == {'01': {'returned'}, '02': {'attention', 'duplicate_tracking'}}
        assert post(client, ['01']).get_json()['persisted'] == 1
        print('PG17 无权及缺表均正常，累计模拟请求', fake.call_count)
        db.execute('REVOKE SELECT ON user_site_exclusions FROM woo_analysis_app')
        db.commit()
        assert client.get(API).status_code == 403


def test_empty_tracking_and_shipping_window(full):
    _, db, client = full
    add(db, 'empty', way=' \t', meta_data=json.dumps([dict(key='_tracking_number', value=None)]))
    add(db, 'modified', 1000, date_modified=past(1))
    add(db, 'carrier', 1000, carrier_status_at=past(1))
    add(db, 'courier', 1, shipping_lines=json.dumps([dict(method_title='InPost Kurier')]),
        meta_data=json.dumps([dict(key='_billing_inpost', value='')]))
    shipped(db, 'tab', '\tVvtestV\r', date_created=past(1500), carrier_status='attention')
    assert set(reasons(client)) == {'empty'}
    assert set(reasons(client, q='vvtest')) == {'tab'}
    assert set(reasons(client, q='modi')) == {'modified'}


def test_local_day_hold_expiry(full, monkeypatch):
    _, db, client = full
    add(db, 'customer', 1, woo_id=314)
    db.execute('INSERT INTO "phase1b.customer_holds" VALUES(?,?,?,?)', ('aa314', '2026-12-23', 0, PRIVATE))
    db.commit()
    assert reasons(client)['customer'] == {'customer_hold'}
    monkeypatch.setattr(review, 'now_utc', lambda: NOW.replace(hour=16))
    assert not reasons(client)


@pytest.mark.parametrize('body', [{}, [], None, {'status': '  '}, {'status': 123}])
def test_malformed_http_evidence(case, monkeypatch, body):
    _, db, client = case
    shipped(db)
    before = state(db)
    reply = Mock(status_code=200)
    reply.json.return_value = body
    fake = Mock(return_value=reply)
    monkeypatch.setattr(carrier_tracking.requests, 'get', fake)
    assert post(client, ['case']).get_json()['persisted'] == 0
    assert state(db) == before and fake.call_count == 1


def test_secondary_priorities_and_invalid_parcels(full):
    _, db, client = full
    for oid in ('wait', 'stuck'):
        add(db, oid, 1, status='partial-shipped', carrier_status='attention')
        db.execute('INSERT INTO "phase1b.holds" VALUES(?)', (oid,))
    submit(db, 'stuck', 'unknown_outcome')
    shipped(db, 'invalid', way='not24')
    log(db, 'invalid', 'foreign', past(130))
    data = find(client)
    assert [r['primary_bucket'] for r in data['orders']] == [review.CONFLICT, review.STUCK, review.UNPUSHED]
    assert reasons(client)['stuck'] == {'hold', 'unknown_outcome', 'attention'}
    result = post(client, ['invalid']).get_json()
    assert result['results'][0]['skip_reason'] == 'multi_parcel'
    assert not result['probed'] and not carrier_tracking.requests.get.called


# 下列用例使用同一组业务样本分别经过 SQLite 与真实受限 PG17 的 Web 连接。
def _oms_tables(db):
    from inv_migrations import up_001, up_006, up_020
    for name in (review.LINK, review.OMS, review.FUL, 'oms_domain_events'):
        db.execute('DROP TABLE IF EXISTS ' + name)
    up_001(db)
    up_006(db)
    up_020(db)


def _pg_oms_ddl():
    from migrations.postgresql.migrate import Catalog, table_ddl
    with sqlite_lab() as (_, db):
        _oms_tables(db)
        catalog = Catalog(db)
        tables = {*review.BRIDGE, review.LINK}
        return ';\n'.join(table_ddl(catalog, t) for t in catalog.tables if t.name in tables)


@pytest.fixture(scope='module', params=['sqlite', 'postgres'])
def review_lab(request):
    """只在独立新库还原项目 OMS 空表。Web 角色不能改业务结局，也不能入队。"""
    with ExitStack() as stack:
        if request.param == 'postgres':
            import db_backend
            from phase1c import test_postgres as pg
            ddl = _pg_oms_ddl()
            env, raw = stack.enter_context(pg.cluster())
            pg.install(env, raw)
            for name in (review.LINK, review.OMS, review.FUL, 'oms_domain_events'):
                raw.execute(f'ALTER TABLE {name} RENAME TO fixture_{name}')
            raw.execute(ddl)
            raw.execute("""
                CREATE VIEW sqlite_master AS SELECT 'table'::text AS type,table_name AS name
                    FROM information_schema.tables WHERE table_schema='public';
                ALTER VIEW phase1b.receipts RENAME TO fixture_receipts;
                CREATE TABLE phase1b.receipts(order_id TEXT,tracking TEXT,shipped_at TEXT);
                CREATE TABLE phase1b.sites(site_id INTEGER,prefix TEXT);
                CREATE TABLE phase1b.all_prefixes(site_id INTEGER,prefix TEXT);
                CREATE TABLE phase1b.customer_holds(hold_key TEXT,hold_until DATE,released BOOLEAN);
                CREATE TABLE phase1b.woo_backfill_jobs(order_id TEXT,tracking_number TEXT);
                ALTER TABLE phase1b.submissions ADD COLUMN message TEXT;
                ALTER TABLE shipping_logs ADD COLUMN woo_order_id INTEGER;
                GRANT SELECT ON ALL TABLES IN SCHEMA public,phase1b TO woo_analysis_app;
                GRANT UPDATE ON oms_shipments,oms_fulfillments TO woo_analysis_app;
                GRANT INSERT ON oms_tracking_events,oms_domain_events TO woo_analysis_app;
                GRANT USAGE,SELECT ON ALL SEQUENCES IN SCHEMA public TO woo_analysis_app;
                UPDATE users SET can_ship=true WHERE id=7;
            """)
            for col in EXTRA_COLUMNS:
                raw.execute('ALTER TABLE orders ADD COLUMN ' + col)
            raw.execute('GRANT UPDATE(carrier_status,carrier_status_at) ON orders TO woo_analysis_app')
            raw.commit()
            website = pg.offline_postgres(env, stack)
            with closing(website.get_db_connection()) as web:
                assert tuple(web.execute("""SELECT current_user,
                    has_column_privilege('orders','status','UPDATE'),
                    has_table_privilege('oms_integration_jobs','INSERT'),
                    has_schema_privilege('phase1a','USAGE')""").fetchone()) == ('woo_analysis_app', False, False, False)
            # 仅自建夹具与模拟后续本地消费者使用独立管理连接，HTTP 请求始终使用受限角色。
            raw.row_factory = db_backend._compat_row_factory
            db = db_backend.PgCompatConnection(None, raw)
        else:
            website, db = stack.enter_context(sqlite_lab())
            # 先回收 Flask 请求与模拟回调形成的引用环，避免 Windows 删除临时库时仍有游标占用。
            stack.callback(gc.collect)
            _oms_tables(db)
            for col in EXTRA_COLUMNS:
                db.execute('ALTER TABLE orders ADD COLUMN ' + col)
            db.executescript(EXT)
            db.execute('UPDATE users SET can_ship=1 WHERE id=7')
            db.commit()
        yield website, db


@pytest.fixture
def audit_case(review_lab):
    website, db = review_lab
    for name in ('oms_tracking_events', 'oms_domain_events', 'oms_integration_jobs', review.LINK, review.OMS,
                 review.FUL, 'oms_order_fulfillment_state', review.CUSTOMER, review.RECEIPT, review.SUB,
                 review.JOB, 'shipping_logs', 'orders'):
        db.execute('DELETE FROM ' + review.relation(db, name))
    db.commit()
    return website, db, login(website, 7)


def _order(db, oid, way=None, **kw):
    values = dict(warehouse_id=1, status='shipped', way=way, hours=130)
    add(getattr(db, '_raw', db), oid, **(values | kw))


def _log(db, oid, number, hours=130, reship=False):
    db.execute("""INSERT INTO shipping_logs(order_id,source,tracking_number,shipped_at,status,is_reship,woo_order_id)
                  VALUES(?,?,?,?,'shipped',?,1)""", (oid, A, number, past(hours), reship))
    db.commit()


def _parcel(db, oid, number, warehouse=1, hours=130):
    db.execute('INSERT INTO oms_order_fulfillment_state(order_id,revision) VALUES(?,1)', (oid,))
    db.execute("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
                  VALUES(?,?,?,'shipped',?)""", ('f-' + oid, oid, warehouse, oid))
    if number:
        db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,shipped_at)
                      VALUES(?,?,?,'shipped',?)""", ('p-' + oid, 'f-' + oid, number, past(hours)))
    db.commit()


def _chain_snapshot(db, events='oms_tracking_events'):
    fields = {
        'orders': 'id,status,delivery_confirmed,is_undelivered,is_problem_return,carrier_status,carrier_status_at',
        'oms_fulfillments': 'id,order_id,status',
        'oms_shipments': 'id,fulfillment_id,status',
        'oms_shipment_fulfillments': 'shipment_id,fulfillment_id',
        'oms_order_fulfillment_state': 'order_id,aggregate_status,completion_sync_status',
        events: 'shipment_id,normalized_status',
        'oms_domain_events': 'aggregate_id,event_type',
        'oms_integration_jobs': 'aggregate_id,job_type',
    }
    return {name: [tuple(r) for r in db.execute(f'SELECT {cols} FROM {name} ORDER BY 1,2')]
            for name, cols in fields.items()}


@pytest.mark.parametrize('outcome', ['delivered', 'returned'])
@pytest.mark.parametrize('ownership', ['unique', 'shared', 'joined', 'detached', 'reassigned', 'other_ticket'])
def test_cached_outcome_chain(audit_case, monkeypatch, outcome, ownership):
    from carrier_outcome_bridge import reconcile_cached_outcomes
    from fulfillment_service import recompute_order_status
    _, db, client = audit_case
    _order(db, 'mine', WAY, meta_data=json.dumps([{'key': '_tracking_number', 'value': WAY}]))
    _log(db, 'mine', WAY)
    _parcel(db, 'mine', WAY)
    _order(db, 'outside', WAY if ownership == 'other_ticket' else None, site='b', warehouse_id=11)
    _parcel(db, 'outside', None, 11)

    def link():
        db.execute("""INSERT INTO oms_shipment_fulfillments(shipment_id,fulfillment_id)
                      VALUES('p-mine','f-outside')""")
        db.commit()

    if ownership in ('shared', 'detached'):
        link()

    def response(number, **kw):
        assert number == WAY
        if ownership == 'joined':
            link()
        if ownership == 'detached':
            db.execute("DELETE FROM oms_shipment_fulfillments WHERE fulfillment_id='f-outside'")
        if ownership == 'reassigned':
            db.execute("UPDATE oms_shipments SET fulfillment_id='f-outside' WHERE id='p-mine'")
        db.commit()
        return {'ok': True, 'outcome': outcome}

    fake = Mock(side_effect=response)
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    before = _chain_snapshot(db)
    reply = post(client, ['mine'])
    assert reply.status_code == 200 and fake.call_count == 1
    direct = _chain_snapshot(db)
    repaired = reconcile_cached_outcomes(db)
    later = _chain_snapshot(db)
    for oid, kind in later['oms_integration_jobs']:
        if kind == 'RECOMPUTE_ORDER_STATUS':
            recompute_order_status(db, oid)
    follow = _chain_snapshot(db)
    data = reply.get_json()
    print('补链实测', ownership, outcome, '模拟', fake.call_count, '持久化', data['persisted'],
          '补链数', repaired, '四阶段', json.dumps([before, direct, later, follow], ensure_ascii=False))
    assert 'outside' not in reply.text
    assert data['results'][0]['parcel_results'] == [{'tracking_number': WAY, 'outcome': outcome, 'ok': True}]
    assert data['persisted'] == int(ownership == 'unique')
    assert not repaired and direct == later == follow and not follow['oms_integration_jobs']
    assert direct['orders'][1] == before['orders'][1]
    assert direct['orders'][0][:5] == before['orders'][0][:5]
    assert direct['oms_fulfillments'][1] == before['oms_fulfillments'][1]
    if ownership == 'unique':
        assert direct['orders'][0][5:] == (outcome, '2026-12-23 10:00:00')
        assert direct['oms_shipments'][0][2] == outcome
        assert direct['oms_tracking_events'] == [('p-mine', outcome)]
    else:
        assert direct['orders'] == before['orders']
        assert direct['oms_fulfillments'] == before['oms_fulfillments']
        assert direct['oms_shipments'][0][2] == 'shipped'
        assert not direct['oms_tracking_events'] and not direct['oms_domain_events']


def test_projection_privileges(audit_case, monkeypatch):
    website, db, client = audit_case
    _order(db, 'gated-check', WAY, number='w999', warehouse_id=None, carrier_status='attention')
    _order(db, 'available', '3' * 24, warehouse_id=None)
    customer = review.relation(db, review.CUSTOMER)
    mapping = review.relation(db, 'phase1b.all_prefixes')
    db.execute(f"INSERT INTO {mapping} VALUES(2,'yy')")
    db.execute(f"INSERT INTO {customer}(hold_key,hold_until,released) VALUES('yyw999','2026-12-23',false)")
    db.commit()
    headers = {'X-CSRF-Token': token(client)}
    fake = Mock(return_value={'ok': True, 'outcome': 'delivered'})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)

    def restricted():
        data = find(client)
        assert data['total_exceptions'] == 1 and data['filters']['warehouses'] == []
        assert [r['order_id'] for r in data['orders']] == ['available']
        assert 'gated-check' not in client.get(CSV).text
        before = state(db)
        assert post(client, ['available', 'gated-check']).status_code == 403
        assert state(db) == before and not fake.called

    try:
        restricted()
        if customer.startswith('"'):
            db.execute(f'ALTER TABLE {customer} RENAME TO no_holds')
            db.commit()
            try:
                assert find(client, warehouse_id='unassigned')['total'] == 2
            finally:
                db.execute(f'ALTER TABLE no_holds RENAME TO {customer}')
                db.commit()
            restricted()
            return
        outcomes = []
        for table, projection in [(customer, ''), (mapping, ''), ('phase1b.sites', ''),
                                  (customer, 'hold_key,hold_until'), (mapping, 'site_id'),
                                  ('phase1b.sites', 'prefix')]:
            db.execute(f'REVOKE SELECT ON {table} FROM woo_analysis_app')
            if projection:
                db.execute(f'GRANT SELECT({projection}) ON {table} TO woo_analysis_app')
            db.commit()
            try:
                with closing(website.get_db_connection()) as web:
                    review.columns(web, review.TABLES)
                    assert web.execute('SELECT 42').fetchone()[0] == 42
                before = state(db)
                replies = [client.get(PAGE), client.get(API), client.get(CSV)]
                for ids in (['gated-check'], ['available', 'gated-check'], []):
                    replies.append(client.post(PROBE, headers=headers, json={'order_ids': ids}))
                outcomes.append(([r.status_code for r in replies], fake.call_count, state(db) == before,
                                 all('gated-check' not in r.text for r in replies)))
                print('撤权实测', table, projection or '整表', outcomes[-1])
            finally:
                db.execute(f'GRANT SELECT ON {table} TO woo_analysis_app')
                db.execute("UPDATE orders SET carrier_status=CASE WHEN id='gated-check' THEN 'attention' END,"
                           "carrier_status_at=NULL")
                db.commit()
                fake.reset_mock()
            restricted()
        assert outcomes == [([403] * 6, 0, True, True)] * 6
        result = post(client, []).get_json()
        assert [row['order_id'] for row in result['results']] == ['available']
        assert result['persisted'] == fake.call_count == 1
    finally:
        db.execute(f"DELETE FROM {mapping} WHERE prefix='yy'")
        db.commit()


@pytest.mark.parametrize('source', ['orders', 'log', 'receipt', 'submission', 'backfill', 'meta', 'items', 'lines', 'oms'])
def test_private_waybill_outputs(audit_case, monkeypatch, source):
    website, db, _ = audit_case
    client = login(website)
    phone = '+48555666777'
    value = {'orders': '555666777', 'receipt': '0048555666777', 'items': '+48-555-666-777'}.get(source, phone)
    meta = [{'key': '_tracking_number', 'value': value}]
    values = {'meta': {'meta_data': json.dumps(meta)}, 'items': {'line_items': json.dumps([{'meta_data': meta}])},
              'lines': {'shipping_lines': json.dumps([{'meta_data': meta}])}}
    _order(db, 'private', value if source == 'orders' else None, carrier_status='attention',
           billing=json.dumps({'phone': '+48 (555) 666 777'}), **values.get(source, {}))
    if source == 'log':
        _log(db, 'private', value)
    if source == 'oms':
        _parcel(db, 'private', value)
    for kind, table, field in [('receipt', review.RECEIPT, 'tracking'), ('submission', review.SUB, 'tracking_number'),
                                ('backfill', review.JOB, 'tracking_number')]:
        if source == kind:
            db.execute(f'INSERT INTO {review.relation(db, table)}(order_id,{field}) VALUES(?,?)', ('private', value))
    db.commit()
    fake = Mock(return_value={'ok': True, 'outcome': 'delivered'})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    listing = find(client, q='private')['orders'][0]
    exported = client.get(CSV).text
    probe = post(client, ['private']).get_json()
    assert not fake.called and probe['results'][0]['skip_reason'] == 'skipped_non_inpost24'
    _log(db, 'private', WAY, 5, True)
    row = find(client, q='private')['orders'][0]
    before = state(db)
    mixed = post(client, ['private']).get_json()
    assert fake.call_count == 1 and mixed['results'][0]['skip_reason'] == 'multi_parcel'
    assert mixed['persisted'] == 0 and before == state(db)
    assert len(row['tracking_numbers']) == 2 and WAY in row['tracking_numbers']
    parts = [str(listing), exported, str(probe), str(row), client.get(CSV).text, str(mixed)]
    leaked = [value in text or '555666777' in text for text in parts]
    print('误填运单来源', source, '单包及多包各三种输出泄露', leaked, '模拟次数', fake.call_count)
    assert not any(leaked)


def test_unicode_waybill_equivalence(audit_case):
    _, db, client = audit_case
    for oid, way in [('one', 'Uu33'), ('two', 'Mm77')]:
        _order(db, oid, way, hours=2)
    _order(db, 'not-visible-1', '\u3000uu33\u00a0', site='b', hours=2500, warehouse_id=11)
    _order(db, 'not-visible-2', site='b', hours=2500, warehouse_id=11,
           meta_data=r'[{"key":"_tracking_number","value":"\u006dm77"}]')
    _order(db, 'expired', hours=2100, carrier_status='attention',
           meta_data=r'[{"key":"_tracking_number","value":"\u004dk56781"}]')
    rows = find(client)
    data = [find(client, q=q) for q in ('Mk56781', 'mk56', 'expired')]
    print('跨窗查重与解码搜索', [r['order_id'] for r in rows['orders']], [v['total'] for v in data])
    assert rows['total_exceptions'] == 2 and rows['summary'][review.CONFLICT] == 2
    assert [r['order_id'] for r in rows['orders']] == ['one', 'two']
    assert all(row['reasons'][0]['evidence'] == review.RESTRICTED for row in rows['orders'])
    for body in (str(rows), client.get(CSV).text):
        assert 'not-visible' not in body and 'b.invalid' not in body
    assert all([row['order_id'] for row in d['orders']] == ['expired'] for d in data)
    assert 'Mk56781' in client.get(CSV, query_string={'q': 'Mk567'}).text


def test_scoped_search_budget(audit_case, monkeypatch):
    _, db, client = audit_case
    # 权限外订单先插入，让测试能检出先截断、后过滤导致的误拒绝。
    for i in range(2000):
        db.execute("""INSERT INTO orders(id,number,status,warehouse_id,source,date_created)
                      VALUES(?,?,'processing',11,?,?)""", (f'masked-{i}', f'ABC-{i}', A, past(31)))
    db.commit()
    for i in range(11):
        _order(db, f'ok-{i:02}', number=f'ABC-A{i}', carrier_status='attention')
    first = find(client, q='ABC-', per_page=10)
    second = find(client, q='ABC-', per_page=10, page=2)
    assert first['total'] == second['total'] == 11 and 'masked-' not in str(first)
    assert [r['order_id'] for r in first['orders'] + second['orders']] == [f'ok-{i:02}' for i in range(11)]
    monkeypatch.setattr(review, 'SEARCH_LIMIT', 10)
    assert client.get(API + '?q=ABC-').status_code == 400


def test_dispatch_fallback_precedence(audit_case):
    website, db, _ = audit_case
    client = login(website)
    for oid in ('order', 'oms', 'receipt', 'log', 'created', 'equal', 'later', 'delivered', 'signed'):
        kwargs = dict(hours=200, date_modified=past(126))
        if oid in ('order', 'created', 'delivered', 'signed', 'equal', 'later'):
            kwargs['shipped_at'] = past(1)
        if oid == 'created':
            kwargs['date_modified'] = None
        if oid in ('delivered', 'signed'):
            kwargs.update(carrier_status='delivered', date_modified=past(48, int(oid == 'delivered')))
        if oid in ('equal', 'later'):
            kwargs['date_modified'] = past(120, int(oid == 'later'))
        _order(db, oid, 'ticket-' + oid, **kwargs)
    _log(db, 'log', 'ticket-log', 1)
    _parcel(db, 'oms', 'ticket-oms', hours=1)
    db.execute(f"INSERT INTO {review.relation(db, review.RECEIPT)} VALUES('receipt','ticket-receipt',?)", (past(1),))
    db.commit()
    rows = find(client)['orders']
    actual = [(r['order_id'], r['wait_hours'], r['reasons'][0]['code']) for r in rows]
    print('出库时间排序与等待', actual)
    assert actual == [('created', 200, 'overdue'), ('oms', 126, 'overdue'), ('order', 126, 'overdue'),
                      ('later', 120, 'overdue'), ('delivered', 48, 'delivered_unconfirmed')]
    assert rows[2]['shipped_at'] == past(126)


@pytest.mark.parametrize('original', ['receipt', 'orders'])
def test_explicit_reshipment(audit_case, monkeypatch, original):
    website, db, _ = audit_case
    client = login(website)
    second = '3' * 24
    _order(db, 'replacement', WAY if original == 'orders' else None, hours=3, carrier_status='attention')
    if original == 'receipt':
        db.execute(f'INSERT INTO {review.relation(db, review.RECEIPT)} VALUES(?,?,?)', ('replacement', WAY, past(2)))
    _log(db, 'replacement', second, 1, True)
    row = find(client)['orders'][0]
    fake = Mock(return_value={'ok': True, 'outcome': 'returned'})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    before = state(db)
    result = post(client, ['replacement']).get_json()
    assert result['persisted'] == 0 and result['probed'] == fake.call_count == 2
    assert state(db) == before and set(row['tracking_numbers']) == {WAY, second}
    assert result['results'][0]['skip_reason'] == 'multi_parcel'
    _order(db, 'cross', second, hours=2)
    cross = reasons(client)['replacement']
    db.execute(f"""INSERT INTO {review.relation(db, review.SUB)}(order_id,message,tracking_number)
                   VALUES('replacement','单号冲突',?)""", (WAY,))
    db.commit()
    explicit = reasons(client)['replacement']
    db.execute(f"""UPDATE {review.relation(db, review.SUB)} SET message=NULL,tracking_number='third'""")
    db.commit()
    third = reasons(client)['replacement']
    _order(db, 'unexplained', 'AA', hours=3)
    _log(db, 'unexplained', 'BB', 1, False)
    assert reasons(client)['unexplained'] == {'tracking_conflict'}
    assert 'tracking_conflict' in explicit and 'tracking_conflict' in third
    assert 'duplicate_tracking' in cross
    print('有据补发', original, row['primary_bucket'], '跨单', sorted(cross), '消息', sorted(explicit),
          '第三票', sorted(third), '模拟', fake.call_count, '写入', result['persisted'])
    assert row['primary_bucket'] == review.TRANSIT and 'tracking_conflict' not in cross


def test_actual_inpost_locker_sources(audit_case):
    _, db, client = audit_case
    for oid, title in [('dpd', 'DPD Pickup Locker'), ('packeta', 'Packeta Locker'), ('orlen', 'ORLEN Locker'),
                       ('address', 'InPost Paczkomaty'), ('meta', 'InPost Paczkomaty'),
                       ('line', 'InPost Paczkomaty'), ('absent', 'InPost Paczkomaty'),
                       ('invalid', 'InPost Paczkomaty')]:
        option = {'key': '_paczkomat_id', 'value': 'WAW04A'}
        method = {'method_title': title, 'meta_data': [option] if oid == 'line' else []}
        ship = {'_paczkomat_id': 'WAW04A' if oid == 'address' else 'NOTEXIST99'}
        _order(db, oid, hours=1, status='processing', shipping_lines=json.dumps([method]),
               shipping=json.dumps(ship if oid in ('address', 'invalid') else {}),
               meta_data=json.dumps([option] if oid == 'meta' else []))
    got = reasons(client)
    print('需补柜号', sorted(got))
    assert got == {'absent': {'missing_locker'}, 'invalid': {'missing_locker'}}
    db.execute("UPDATE orders SET date_created=? WHERE id IN ('address','dpd')", (past(30),))
    db.commit()
    labels = {row['order_id']: row['shipping_method'] for row in find(client)['orders']}
    assert labels['address'] == 'InPost 自提柜 [WAW04A]' and 'InPost' not in labels['dpd']


@pytest.mark.parametrize('condition', ['absent', 'incomplete', 'no_link_access'])
def test_optional_ownership_evidence(audit_case, monkeypatch, condition):
    """真缺 OMS 的旧库可以写单包缓存，有包裹却看不全归属时只能返回即时结果。"""
    import sqlite3
    from carrier_outcome_bridge import reconcile_cached_outcomes
    _, db, client = audit_case
    _order(db, 'only', WAY, meta_data=json.dumps([{'key': '_tracking_number', 'value': WAY}]))
    _log(db, 'only', WAY)
    if condition != 'absent':
        _parcel(db, 'only', WAY)
    if condition == 'absent':
        change = 'ALTER TABLE oms_shipments RENAME TO offline_parcels'
        restore = 'ALTER TABLE offline_parcels RENAME TO oms_shipments'
    elif condition == 'no_link_access' and not isinstance(db, sqlite3.Connection):
        change = 'REVOKE SELECT ON oms_shipment_fulfillments FROM woo_analysis_app'
        restore = 'GRANT SELECT ON oms_shipment_fulfillments TO woo_analysis_app'
    else:
        column = 'shipment_id' if condition == 'incomplete' else 'fulfillment_id'
        change = f'ALTER TABLE oms_shipment_fulfillments RENAME COLUMN {column} TO unavailable'
        restore = f'ALTER TABLE oms_shipment_fulfillments RENAME COLUMN unavailable TO {column}'
    fake = Mock(return_value={'ok': True, 'outcome': 'returned'})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    before = _chain_snapshot(db)
    db.execute(change)
    db.commit()
    try:
        result = post(client, ['only']).get_json()
    finally:
        db.execute(restore)
        db.commit()
    direct = _chain_snapshot(db)
    assert reconcile_cached_outcomes(db) == 0
    later = _chain_snapshot(db)
    assert later == direct and not later['oms_integration_jobs']
    assert result['probed'] == fake.call_count == 1 and result['persisted'] == int(condition == 'absent')
    if condition == 'absent':
        assert direct['orders'][0][5] == 'returned'
    else:
        assert direct == before and result['results'][0]['skip_reason'] == 'ownership_unverified'
    print('可选归属', condition, '模拟', fake.call_count, '持久化', result['persisted'],
          '四阶段', json.dumps([before, direct, later, _chain_snapshot(db)], ensure_ascii=False))


def test_casefolded_candidates_and_secondary_contacts(audit_case):
    _, db, client = audit_case
    _order(db, 'first', 'STRASSE42', hours=2)
    _order(db, 'hidden', '\u00a0Straße42\u3000', hours=2200, site='b')
    _order(db, 'second', hours=2200, carrier_status='attention',
           meta_data=json.dumps([{'key': '_tracking_number', 'value': 'Straße43'}], ensure_ascii=False))
    _order(db, 'phone', '0048555777999', shipping=json.dumps({'phone': '555 777 999'}))
    _order(db, 'mobile', '555888999', meta_data=json.dumps([{'key': '_billing_phone', 'value': '+48-555888999'}]))
    assert reasons(client, q='strasse42') == {'first': {'duplicate_tracking'}}
    assert reasons(client, q='Strasse43') == {'second': {'attention'}}
    for text in (str(find(client)), client.get(CSV).text):
        assert '555777999' not in text and '555888999' not in text and text.count('联系方式已隐藏') == 2


# 第二次首审的故障样本。复用隔离双库和受限角色，模拟恢复后的本地补链，不消费任何任务。
def _with_main_link(db, oid='mine', way=WAY):
    _order(db, oid, way, carrier_status='attention', carrier_status_at=past(10),
           meta_data=json.dumps([{'key': '_tracking_number', 'value': way}]))
    _log(db, oid, way)
    _parcel(db, oid, way)
    db.execute('INSERT INTO oms_shipment_fulfillments(shipment_id,fulfillment_id) VALUES(?,?)',
               ('p-' + oid, 'f-' + oid))
    db.commit()


def _follow_up(db):
    from carrier_outcome_bridge import reconcile_cached_outcomes
    from fulfillment_service import recompute_order_status
    repaired = reconcile_cached_outcomes(db)
    after = _chain_snapshot(db)
    for oid, kind in after['oms_integration_jobs']:
        if kind == 'RECOMPUTE_ORDER_STATUS':
            recompute_order_status(db, oid)
    return repaired, after, _chain_snapshot(db)


def _bridge_outage(db, mode):
    if mode == 'event_write':
        if hasattr(db, '_raw'):
            return ('REVOKE INSERT ON oms_domain_events FROM woo_analysis_app',
                    'GRANT INSERT ON oms_domain_events TO woo_analysis_app')
        return ("""CREATE TRIGGER deny_event BEFORE INSERT ON oms_domain_events
                   BEGIN SELECT RAISE(ABORT,'合成事件中断'); END""", 'DROP TRIGGER deny_event')
    if mode == 'events_missing':
        return ('ALTER TABLE oms_tracking_events RENAME TO offline_events',
                'ALTER TABLE offline_events RENAME TO oms_tracking_events')
    if mode == 'column_missing':
        return ('ALTER TABLE oms_tracking_events RENAME COLUMN provider TO unavailable',
                'ALTER TABLE oms_tracking_events RENAME COLUMN unavailable TO provider')
    if mode == 'partial_read' and hasattr(db, '_raw'):
        return ('REVOKE SELECT ON oms_shipments FROM woo_analysis_app; '
                'GRANT SELECT(id,status,fulfillment_id,tracking_number,shipped_at,delivered_at,updated_at) '
                'ON oms_shipments TO woo_analysis_app', 'GRANT SELECT ON oms_shipments TO woo_analysis_app')
    if mode == 'partial_read':
        return ('ALTER TABLE oms_domain_events RENAME COLUMN aggregate_type TO hidden_type',
                'ALTER TABLE oms_domain_events RENAME COLUMN hidden_type TO aggregate_type')
    if mode == 'state_missing':
        return ('DELETE FROM oms_order_fulfillment_state WHERE order_id=\'mine\'',
                "INSERT INTO oms_order_fulfillment_state(order_id,revision) VALUES('mine',1)")
    return None, None


@pytest.mark.parametrize('outcome', ['delivered', 'returned'])
@pytest.mark.parametrize('mode,attach', [
    ('ok', False), ('event_write', False), ('event_write', True),
    ('events_missing', False), ('events_missing', True), ('column_missing', False),
    ('partial_read', False), ('state_missing', False), ('raise_after', False),
    ('no_op', False), ('false_success', False), ('missing_event', False),
])
def test_atomic_bridge_recovery(audit_case, monkeypatch, outcome, mode, attach):
    _, db, client = audit_case
    _with_main_link(db)
    _order(db, 'outside', site='b', warehouse_id=11)
    _parcel(db, 'outside', None, 11)
    fake = Mock(return_value={'ok': True, 'outcome': outcome})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    original = review.carrier_outcome_bridge.bridge_outcome

    def interrupted(*args):
        if mode == 'raise_after':
            original(*args)
            raise RuntimeError('合成桥接写后中断')
        if mode == 'missing_event':
            # 模拟插入被静默忽略，真实桥接仍会推进包裹，不能仅靠它的返回计数。
            execute = args[0].execute

            def suppress(sql, params=()):
                if sql.lstrip().startswith('INSERT INTO oms_tracking_events'):
                    return execute('SELECT 1 WHERE 1=0')
                return execute(sql, params)

            with patch.object(args[0], 'execute', suppress):
                return original(*args)
        if mode in ('no_op', 'false_success'):
            return int(mode == 'false_success')
        return original(*args)

    change, restore = _bridge_outage(db, mode)
    if change:
        db.execute(change)
        db.commit()
    try:
        events = 'offline_events' if mode == 'events_missing' else 'oms_tracking_events'
        before = _chain_snapshot(db, events)
        with patch.object(review.carrier_outcome_bridge, 'bridge_outcome', interrupted):
            response = post(client, ['mine'])
        direct = _chain_snapshot(db, events)
    finally:
        if restore:
            db.execute(restore)
            db.commit()
    if attach:
        db.execute("INSERT INTO oms_shipment_fulfillments(shipment_id,fulfillment_id) VALUES('p-mine','f-outside')")
        db.commit()
    restored = _chain_snapshot(db)
    repaired, later, end = _follow_up(db)
    result = response.get_json()
    print('原子桥接', mode, attach, outcome, '模拟', fake.call_count, '缓存', result.get('persisted'),
          '补链', repaired, '五阶段', json.dumps([before, direct, restored, later, end], ensure_ascii=False))
    assert response.status_code == 200 and fake.call_count == 1 and 'outside' not in response.text
    assert result['results'][0]['parcel_results'] == [{'tracking_number': WAY, 'ok': True, 'outcome': outcome}]
    assert result['persisted'] == int(mode == 'ok') and result['results'][0]['persisted'] is (mode == 'ok')
    assert repaired == 0 and restored == later == end and not end['oms_integration_jobs']
    assert direct['orders'][0][:5] == before['orders'][0][:5]
    assert direct['orders'][1] == before['orders'][1] and end['oms_fulfillments'][1][-1] == 'shipped'
    if mode == 'ok':
        assert direct['orders'][0][5:] == (outcome, '2026-12-23 10:00:00')
        assert direct['oms_tracking_events'] == [('p-mine', outcome)] and direct['oms_shipments'][0][2] == outcome
        assert direct['oms_fulfillments'][0][2] == ('delivered' if outcome == 'delivered' else 'shipped')
    else:
        assert before == direct and end['orders'] == before['orders']
        assert not end['oms_tracking_events'] and not end['oms_domain_events']


@pytest.mark.parametrize('outcome', ['delivered', 'returned'])
def test_mixed_probe_savepoints_and_idempotence(audit_case, monkeypatch, outcome):
    _, db, client = audit_case
    for i, oid in enumerate(['a', 'b', 'c']):
        _with_main_link(db, oid, str(i + 1) * 24)
    db.execute("UPDATE shipping_logs SET status='pending_sync'")
    db.commit()
    real = review.carrier_outcome_bridge.bridge_outcome

    def fail_middle(conn, oid, *args):
        count = real(conn, oid, *args)
        if oid == 'b':
            raise RuntimeError('合成中途失败')
        return count

    fake = Mock(return_value={'ok': True, 'outcome': outcome})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    before = _chain_snapshot(db)
    with patch.object(review.carrier_outcome_bridge, 'bridge_outcome', fail_middle):
        result = post(client, ['a', 'b', 'c']).get_json()
    direct = _chain_snapshot(db)
    repeat = post(client, ['a', 'c']).get_json()
    restored = _chain_snapshot(db)
    repaired, later, end = _follow_up(db)
    print('混批幂等', outcome, '模拟', fake.call_count, '缓存', result['persisted'], repeat['persisted'],
          '补链', repaired, '五阶段', json.dumps([before, direct, restored, later, end], ensure_ascii=False))
    assert [r['persisted'] for r in result['results']] == [True, False, True]
    assert result['persisted'] == repeat['persisted'] == 2 and fake.call_count == 5
    assert direct['orders'][1] == before['orders'][1] and direct['oms_shipments'][1][-1] == 'shipped'
    assert direct == restored == later == end and not repaired and not end['oms_integration_jobs']
    assert end['oms_tracking_events'] == [('p-a', outcome), ('p-c', outcome)]


@pytest.mark.parametrize('outcome', ['in_transit', 'attention'])
def test_non_terminal_cache_does_not_require_events(audit_case, monkeypatch, outcome):
    _, db, client = audit_case
    _with_main_link(db)
    fake = Mock(return_value={'ok': True, 'outcome': outcome})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    before = _chain_snapshot(db)
    change, restore = _bridge_outage(db, 'events_missing')
    db.execute(change)
    db.commit()
    try:
        result = post(client, ['mine']).get_json()
    finally:
        db.execute(restore)
        db.commit()
    assert result['persisted'] == fake.call_count == 1
    after = _chain_snapshot(db)
    assert after['orders'][0][5:] == (outcome, '2026-12-23 10:00:00')
    assert after['orders'][0][:5] == before['orders'][0][:5]
    assert after == {**before, 'orders': after['orders']}
    assert _follow_up(db) == (0, after, after)


@pytest.mark.parametrize('source,mode', [
    (review.LOG, 'complete'), (review.LOG, 'owner'), (review.LOG, 'number'), (review.LOG, 'partial'),
    (review.LOG, 'during'), (review.LOG, 'dropped_during'), (review.LOG, 'absent'),
    (review.SUB, 'owner'), (review.RECEIPT, 'owner'), (review.JOB, 'owner'),
    (review.SUB, 'number'), (review.RECEIPT, 'number'), (review.JOB, 'number'),
])
def test_incomplete_ticket_sources(audit_case, monkeypatch, source, mode):
    website, db, _ = audit_case
    client = login(website)
    _with_main_link(db)
    table = review.relation(db, source)
    number = 'tracking' if source == review.RECEIPT else 'tracking_number'
    if mode not in ('absent', 'during', 'dropped_during'):
        if source == review.LOG:
            _log(db, 'mine', 'SIDE', 1, True)
        else:
            db.execute(f"INSERT INTO {table}(order_id,{number}) VALUES('mine','SIDE')")
            db.commit()
    if mode in ('absent', 'dropped_during'):
        change = 'ALTER TABLE shipping_logs RENAME TO old_logs'
        restore = 'ALTER TABLE old_logs RENAME TO shipping_logs'
    elif mode == 'partial' and hasattr(db, '_raw'):
        change = ('REVOKE SELECT ON shipping_logs FROM woo_analysis_app; '
                  'GRANT SELECT(order_id,shipped_at,status) ON shipping_logs TO woo_analysis_app')
        restore = 'GRANT SELECT ON shipping_logs TO woo_analysis_app'
    else:
        field = number if mode in ('number', 'partial') else 'order_id'
        change = f'ALTER TABLE {table} RENAME COLUMN {field} TO legacy_field'
        restore = f'ALTER TABLE {table} RENAME COLUMN legacy_field TO {field}'

    def interrupt():
        db.execute(change)
        db.commit()

    def respond(ticket, **kw):
        if mode in ('during', 'dropped_during'):
            interrupt()
        return {'ok': True, 'outcome': 'delivered'}

    fake = Mock(side_effect=respond)
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    before = _chain_snapshot(db)
    if mode not in ('complete', 'during', 'dropped_during'):
        interrupt()
    try:
        response = post(client, ['mine'])
        direct = _chain_snapshot(db)
    finally:
        if mode != 'complete':
            db.execute(restore)
            db.commit()
    restored = _chain_snapshot(db)
    repaired, later, end = _follow_up(db)
    result = response.get_json()
    print('票源完整性', source, mode, '模拟', fake.call_count, '缓存', result.get('persisted'),
          '补链', repaired, '五阶段', json.dumps([before, direct, restored, later, end], ensure_ascii=False))
    assert response.status_code == 200 and fake.call_count == 1 and not repaired
    assert result['persisted'] == int(mode == 'absent') and direct == restored == later == end
    assert not end['oms_integration_jobs'] and direct['orders'][0][:5] == before['orders'][0][:5]
    if mode == 'absent':
        assert direct['orders'][0][5] == direct['oms_shipments'][0][-1] == 'delivered'
        assert direct['oms_tracking_events'] == [('p-mine', 'delivered')]
    else:
        assert direct == before
        if mode == 'complete':
            assert result['results'][0]['skip_reason'] == 'multi_parcel'


@pytest.mark.parametrize('slash', ['/', r'\/', r'\u002f', 'nested'])
def test_json_slash_lookup(audit_case, slash):
    _, db, client = audit_case

    def encoded(last):
        if slash == 'nested':
            inner = r'[{"tracking_number":"KK\/3' + last + '"}]'
            return json.dumps([{'key': '_wc_shipment_tracking_items', 'value': inner}])
        return r'[{"key":"_tracking_number","value":"kK' + slash + '3' + last + '"}]'

    _order(db, 'visible', 'KK/31', hours=2)
    _order(db, 'restricted-old', site='b', warehouse_id=11, hours=2500, meta_data=encoded('1'))
    _order(db, 'visible-old', hours=2100, carrier_status='attention', meta_data=encoded('9'))
    current = find(client)
    query = find(client, q='kk/3', per_page=10)
    exact = find(client, q='kK/39')
    by_id = find(client, q='visible-old')
    exported = client.get(CSV, query_string={'q': 'kk/3'}).text
    print('斜杠解码', slash, '时间窗、前缀、整票、订单号、导出',
          [v['total'] for v in (current, query, exact, by_id)], len(exported.splitlines()) - 1)
    assert [o['order_id'] for o in current['orders']] == ['visible']
    assert current['orders'][0]['reasons'][0]['evidence'] == review.RESTRICTED
    assert [o['order_id'] for o in query['orders']] == ['visible', 'visible-old']
    assert query['total'] == query['total_exceptions'] == 2 and not find(client, q='kk/3', page=2)['orders']
    assert exact['orders'] == by_id['orders'] == query['orders'][1:]
    assert [r[1] for r in list(csv.reader(StringIO(exported)))[1:]] == ['visible', 'visible-old']
    assert review.RESTRICTED in exported
    for body in (str(current), str(query), exported):
        assert 'restricted-old' not in body and 'b.invalid' not in body and PRIVATE not in body


@pytest.mark.parametrize('noise', ['Łódź', WAY])
def test_search_nonmatching_unicode(audit_case, noise):
    _, db, client = audit_case
    payload = json.dumps([{'key': '_tracking_number', 'value': 'Other'}, {'key': 'town', 'value': noise}],
                         ensure_ascii=False)
    db.executemany("""INSERT INTO orders(id,number,status,warehouse_id,source,date_created,meta_data)
                      VALUES(?,?,'shipped',1,?,?,?)""",
                   [(f'noise-{i}', str(i + 500), A, past(2100), payload) for i in range(2000)])
    db.commit()
    _order(db, 'exact-target', WAY, hours=2100, carrier_status='attention')
    for q in ('exact-target', WAY, WAY[:12]):
        replies = [client.get(API, query_string={'q': q, 'page': n}) for n in (1, 2)]
        exported = client.get(CSV, query_string={'q': q})
        print('无关元数据', noise, q, [r.status_code for r in (*replies, exported)],
              [r.get_json().get('total') for r in replies])
        assert all(r.status_code == 200 for r in (*replies, exported))
        first, second = (r.get_json() for r in replies)
        assert first['total'] == second['total'] == first['total_exceptions'] == 1
        assert [r['order_id'] for r in first['orders']] == ['exact-target'] and not second['orders']
        assert [r[1] for r in list(csv.reader(StringIO(exported.text)))[1:]] == ['exact-target']


@pytest.mark.parametrize('assigned', ['customer', 'fulfillment', 'direct'])
def test_search_hold_budget(audit_case, assigned):
    _, db, client = audit_case
    customer, mapping = (review.relation(db, name) for name in (review.CUSTOMER, review.PREFIXES[0]))
    db.executemany("""INSERT INTO orders(id,number,woo_id,status,warehouse_id,source,date_created)
                      VALUES(?,?,?,'processing',?,?,?)""",
                   [(f'private-{i}', f'FIND-{i}', i+7000, 11 if assigned == 'direct' else None, A, past(31))
                    for i in range(2000)])
    if assigned == 'customer':
        db.execute(f"INSERT INTO {mapping}(site_id,prefix) VALUES(2,'Yy')")
        db.executemany(f"INSERT INTO {customer}(hold_key,hold_until,released) VALUES(?,'2026-12-24',false)",
                       [(f'yyfind-{i}' if i % 2 else f'YY{i+7000}',) for i in range(2000)])
    if assigned == 'fulfillment':
        db.executemany("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
                          VALUES(?,?,11,'shipped',?)""",
                       [(f'fid-{i}', f'private-{i}', f'key-{i}') for i in range(2000)])
    db.commit()
    try:
        expected = [f'open-{i:02}' for i in range(13)]
        for oid in expected:
            _order(db, oid, status='processing', warehouse_id=None, hours=31, number='FIND-' + oid)
        args = dict(q='FIND-', per_page=10)
        pages = [client.get(API, query_string=dict(args, page=n)) for n in (1, 2)]
        exported = client.get(CSV, query_string=args)
        db.execute(f'UPDATE {customer} SET released=true')
        db.execute('DELETE FROM oms_fulfillments')
        db.execute('UPDATE orders SET warehouse_id=NULL')
        db.commit()
        if assigned == 'customer':
            # 恰好 2,000 笔真实命中仍完整计数，额外 13 笔一起命中才拒绝。
            at_limit = find(client, q='private-', page=20, per_page=100)
            assert at_limit['total'] == 2000 and len(at_limit['orders']) == 100
        over = [client.get(path, query_string=args).status_code for path in (API, CSV)]
        print('可见搜索预算', assigned, [p.status_code for p in (*pages, exported)],
              [len(p.get_json().get('orders', [])) for p in pages], '解除限制', over)
        assert over == [400, 400] and all(p.status_code == 200 for p in (*pages, exported))
        assert all(p.get_json()['total'] == p.get_json()['total_exceptions'] == 13 for p in pages)
        assert [len(p.get_json()['orders']) for p in pages] == [10, 3]
        assert [r['order_id'] for p in pages for r in p.get_json()['orders']] == expected
        assert [r[1] for r in list(csv.reader(StringIO(exported.text)))[1:]] == expected
        assert not any('private-' in p.text for p in (*pages, exported))
    finally:
        db.execute(f"DELETE FROM {mapping} WHERE prefix='Yy'")
        db.commit()


def test_search_deadline(audit_case, monkeypatch):
    _, db, client = audit_case
    _order(db, 'timed-order', WAY)
    assert find(client, q='timed')['total'] == 1
    ticking = iter((0, 6))
    monkeypatch.setattr(review, 'monotonic', lambda: next(ticking, 6))
    assert client.get(API, query_string={'q': 'timed'}).status_code == 400


# 第四轮的展示与检索对照只记录脱敏结论，不把样本号码写入输出。
@pytest.mark.parametrize('form', ['extension', 'wew', 'parallel', 'second', 'spaced', 'intl', 'trunk',
                                  'embedded', 'missing', 'restricted', 'shipping', 'metadata', 'mixed', 'width'])
def test_contact_display_boundaries(audit_case, monkeypatch, form):
    website, db, client = audit_case
    primary, other = '555832174', '555183264'
    billing = {
        'mixed': '555/832.174 内线 012 ; ' + other, 'width': '＋４８ ５５５ ８３２ １７４ # ２',
        'extension': '+48 (555) 832-174 ext. 43', 'wew': '0048 555 832 174 wew. 42',
        'parallel': '+48 555-832-174 / +48 555-183-264', 'second': other + '；' + primary + ' 分机 5',
        'spaced': primary + ' ' + other, 'intl': '555 832 174, 555 183 264',
        'trunk': '(+48) 555.832.174 x123', 'embedded': primary + ' | ' + other,
    }.get(form, primary)
    raw = {'intl': '0048' + primary, 'trunk': '0' + primary, 'wew': '+48-555-832-174',
           'embedded': 'TEL-' + primary}.get(form, primary)
    extra = {}
    if form == 'shipping':
        extra['shipping'] = json.dumps({'mobile': billing + ' x13'})
        billing = other
    if form == 'metadata':
        extra['meta_data'] = json.dumps([{'key': '_billing_phone', 'value': billing + '; ' + other}])
        billing = other
    _order(db, 'redact', WAY, billing=json.dumps({'phone': billing}), **extra)
    _log(db, 'redact', raw)
    _order(db, 'restricted-match', raw, site='b', warehouse_id=11, hours=2500)
    # 联系方式之外的常规票、长数字票和前导零票应可用；可核对时也不能整类遮挡数字票。
    valid = ['PL-123456789-K', '858102349876543210', 'KK/31']
    if form not in ('missing', 'restricted'):
        valid.append('831927624051')
    for i, number in enumerate(valid):
        _order(db, 'valid-' + str(i), number, billing=json.dumps({'phone': billing}))
    fake = Mock(return_value={'ok': True, 'outcome': 'delivered'})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    pg = hasattr(db, '_raw')
    restricted = form == 'restricted' and pg
    missing = form == 'missing'
    if restricted:
        projection = ','.join(sorted(review.columns(db, ('orders',))['orders'] - {'billing'}))
        db.execute('REVOKE SELECT ON orders FROM woo_analysis_app')
        db.execute(f'GRANT SELECT({projection}) ON orders TO woo_analysis_app')
    elif missing:
        db.execute('ALTER TABLE orders RENAME COLUMN billing TO unavailable_billing')
    elif form == 'restricted':
        db.execute('UPDATE orders SET billing=NULL')
    db.commit()
    try:
        with closing(website.get_db_connection()) as web:
            schema = review.columns(web, ('orders',))
            assert ('billing' in schema['orders']) == (not missing and not restricted)
            assert ('billing' in schema.hidden.get('orders', ())) == restricted
            assert web.execute('SELECT 42').fetchone()[0] == 42
        before = state(db)
        listed = find(client)
        item = find(client, q='redact')['orders'][0]
        exported = client.get(CSV, query_string={'q': 'redact'})
        probed = post(client, ['redact'])
        assert exported.status_code == probed.status_code == 200
        assert {r['code'] for r in item['reasons']} >= {'duplicate_tracking', 'tracking_conflict'}
        assert review.RESTRICTED in str(item) and 'restricted-match' not in str(listed)
        assert len(item['tracking_numbers']) == 2 and WAY in item['tracking_numbers']
        assert "'" + WAY in exported.text and exported.data.startswith(b'\xef\xbb\xbf')
        assert {n for r in listed['orders'] if r['order_id'].startswith('valid-')
                for n in r['tracking_numbers']} == set(valid)
        result = probed.get_json()['results'][0]
        fake.assert_called_once_with(WAY, timeout=8)
        assert result['skip_reason'] == 'multi_parcel' and not result['persisted'] and state(db) == before
        assert [r['tracking_number'] for r in result['parcel_results']] == [WAY]
        exposed = [any(p in part for p in (primary, raw)) for part in
                   (str(listed), str(item['reasons']), exported.text, probed.text)]
        print('联系字段', form, '缺列', missing, '失权', restricted, '列表/原因/导出/即时结果泄露', exposed,
              '有效票保留', len(valid) + 1, '模拟次数', fake.call_count, '写入', int(result['persisted']))
        assert not any(exposed)
        assert '（联系方式已隐藏）' in item['tracking_numbers'] and '联系方式已隐藏' in exported.text
    finally:
        if restricted:
            db.execute('GRANT SELECT ON orders TO woo_analysis_app')
            db.execute(f'REVOKE SELECT({projection}) ON orders FROM woo_analysis_app')
        elif missing:
            db.execute('ALTER TABLE orders RENAME COLUMN unavailable_billing TO billing')
        db.commit()
    assert find(client, q='redact')['total'] == 1


@pytest.mark.parametrize('path', [API, CSV], ids=['json', 'csv'])
@pytest.mark.parametrize('stage', ['facts', 'classify', 'serialize'])
def test_search_total_deadline(audit_case, monkeypatch, path, stage):
    _, db, client = audit_case
    for i in range(3):
        _order(db, 'budget-' + str(i), 'PL-WAY-' + str(i))
    clock, trace = [0.0], []
    original_rows, original_classify = review.rows, review.classify
    serialize = 'csv_cell' if path == CSV else 'public_order'
    original_render = getattr(review, serialize)

    def read(conn, sql, args=()):
        if ' AS oid' in sql:
            trace.append('证据')
            if stage == 'facts':
                clock[0] += 2.5
        return original_rows(conn, sql, args)

    def classify(*args):
        trace.append('归类')
        if stage == 'classify':
            clock[0] += 5
        return original_classify(*args)

    def render(*args):
        trace.append('输出')
        if stage == 'serialize':
            clock[0] += 5
        return original_render(*args)

    with monkeypatch.context() as changes:
        changes.setattr(review, 'monotonic', lambda: clock[0])
        changes.setattr(review, 'rows', read)
        changes.setattr(review, 'classify', classify)
        changes.setattr(review, serialize, render)
        response = client.get(path, query_string={'q': 'budget-'})
    print('累计截止', stage, path, '状态', response.status_code, '各阶段次数',
          [trace.count(name) for name in ('证据', '归类', '输出')])
    assert response.status_code == 400 and list(response.get_json()) == ['error']
    if stage == 'facts':
        assert trace == ['证据', '证据']
    if stage == 'classify':
        assert trace.count('归类') == 1 and '输出' not in trace
    if stage == 'serialize':
        assert trace.count('输出') == 1
    assert find(client, q='budget-')['total'] == 3
    assert len(list(csv.reader(StringIO(client.get(CSV, query_string={'q': 'budget-'}).text)))) == 4


def test_database_search_remaining_budget(audit_case, monkeypatch):
    """复用同一独立夹具，核验实际执行中的语句被中断，清理后能继续查询。"""
    import time
    import db_backend

    website, db, client = audit_case
    _order(db, 'budget-slow', WAY)
    if not hasattr(db, '_raw'):
        db.executescript("""
            ALTER TABLE "phase1b.customer_holds" RENAME TO saved_holds;
            CREATE VIEW "phase1b.customer_holds" AS
                WITH RECURSIVE sample(n) AS (SELECT 0 UNION ALL SELECT n+1 FROM sample WHERE n<100000)
                SELECT 'none' AS hold_key,'2026-12-23' AS hold_until,max(n) AS released FROM sample;
        """)
        try:
            for path in (API, CSV):
                ticks = iter([0] * 80)
                with monkeypatch.context() as changes:
                    changes.setattr(review, 'monotonic', lambda: next(ticks, 6))
                    error = client.get(path, query_string={'q': 'budget-slow'})
                    assert error.status_code == 400 and list(error.get_json()) == ['error']
        finally:
            db.executescript("""
                DROP VIEW "phase1b.customer_holds";
                ALTER TABLE saved_holds RENAME TO "phase1b.customer_holds";
            """)
        assert find(client, q='budget-slow')['total'] == 1
        return

    # 三次实际查询各需约三秒，第二次须用剩余时间中止，第三次不得启动。
    raw = db._raw
    raw.execute("""
            ALTER TABLE phase1b.customer_holds RENAME TO saved_holds;
            ALTER TABLE phase1b.all_prefixes RENAME TO saved_prefixes;
            ALTER TABLE phase1b.sites RENAME TO saved_sites;
            CREATE VIEW phase1b.customer_holds AS
                SELECT 'none'::text AS hold_key, CURRENT_DATE AS hold_until, false AS released FROM pg_sleep(3.1);
            CREATE VIEW phase1b.all_prefixes AS SELECT 2 AS site_id,'yy'::text AS prefix FROM pg_sleep(3.1);
            CREATE VIEW phase1b.sites AS SELECT 2 AS site_id,'zz'::text AS prefix FROM pg_sleep(3.1);
            GRANT SELECT ON phase1b.customer_holds,phase1b.all_prefixes,phase1b.sites TO woo_analysis_app;
        """)
    db.commit()
    try:
        # 仍执行原连接上的 SQL，只记录阶段和耗时，并在归还前核实事务及超时设置。
        cls = db_backend.PgCompatConnection
        execute, close = cls.execute, cls.close
        with closing(website.get_db_connection()) as web:
            assert int(web.execute('SHOW port').fetchone()[0]) == raw.info.port
            original = web.execute('SHOW statement_timeout').fetchone()[0]
            assert web.execute('SELECT current_user').fetchone()[0] == 'woo_analysis_app'
        observed, active, recovered = [], set(), []

        def measured(connection, sql, params=()):
            for name in (review.CUSTOMER, *review.PREFIXES):
                if sql.endswith('FROM ' + name):
                    active.add(connection)
                    observed.append((name, round(time.monotonic() - started, 3)))
            return execute(connection, sql, params)

        def inspect(connection):
            try:
                if connection in active:
                    active.remove(connection)
                    recovered.append((execute(connection, 'SELECT 42').fetchone()[0],
                                      execute(connection, 'SHOW statement_timeout').fetchone()[0]))
            finally:
                close(connection)

        trials = []
        with monkeypatch.context() as changes:
            changes.setattr(cls, 'execute', measured)
            changes.setattr(cls, 'close', inspect)
            for path in (API, CSV):
                observed.clear()
                started = time.monotonic()
                response = client.get(path, query_string={'q': 'budget-slow'})
                elapsed = time.monotonic() - started
                trials.append((response, elapsed, list(observed)))
                print('受限 PG17 累计时限', path, '状态', response.status_code, '实耗', round(elapsed, 3),
                      '已启动', observed, '同事务复核', recovered, flush=True)
    finally:
        raw.execute("""
            DROP VIEW phase1b.customer_holds,phase1b.all_prefixes,phase1b.sites;
            ALTER TABLE phase1b.saved_holds RENAME TO customer_holds;
            ALTER TABLE phase1b.saved_prefixes RENAME TO all_prefixes;
            ALTER TABLE phase1b.saved_sites RENAME TO sites;
        """)
        db.commit()
    assert find(client, q='budget-slow')['total'] == 1
    assert client.get(CSV, query_string={'q': 'budget-slow'}).status_code == 200
    assert recovered == [(42, original)] * 2 and not active
    for response, elapsed, measured_queries in trials:
        assert response.status_code == 400 and list(response.get_json()) == ['error']
        assert [name for name, _ in measured_queries] == [review.CUSTOMER, review.PREFIXES[0]]
        # 包含测试客户端的鉴权、事务恢复与响应时间；数据库只得到五秒内实际剩余的时间。
        assert 4.5 <= elapsed < 5.9


# 第五轮同时核对联系方式和可正常展示的运单，输出只记录场景及布尔结果。
@pytest.mark.parametrize('form', [
    'slash-extension', 'optional-prefix', 'spaces-first', 'spaces-second', 'full-width', 'unicode-prefix',
    'unbroken-second', 'local-trunk', 'shipping', 'meta', 'separators', 'country', 'bare-prefix',
    'plain', 'missing-column', 'no-projection',
])
def test_international_contact_formats(audit_case, monkeypatch, form):
    website, db, client = audit_case
    first, second = '555273861', '555914376'
    joined = '555 273 861 ' + second
    formats = {
        'slash-extension': ('555/273/861 wew. 17', '0048' + first),
        'optional-prefix': ('+48 (0) 555 273 861', '+48' + first),
        'spaces-first': (joined, '+48' + first),
        'spaces-second': (joined, '+48' + second),
        'full-width': ('５５５／２７３／８６１　ｗｅｗ．１７', '0048' + first),
        'unicode-prefix': ('＋４８（０）５５５‐２７３‑８６１', '+48' + first),
        'unbroken-second': (first + '\u00a0５５５\u202f９１４\u3000３７６', '0048' + second),
        'local-trunk': ('0' + first + ' / ' + second, '+48' + first),
        'shipping': ('+48 (0) 555 273 861 / ' + second, '0048' + first),
        'meta': (joined, '+48' + second),
        'separators': ('555-273-861 ; 555.914.376 x47', '+48' + second),
        'country': ('555 273 861 / ' + second, '+61' + second),
        'bare-prefix': (joined, '48' + first),
        'plain': ('+48-555-273-861', first),
    }
    phone, raw = formats.get(form, ('555/273/861 wew. 17', '0048' + first))
    extra = dict(billing=json.dumps({'phone': phone}), shipping=json.dumps({'mobile': '555360928'}))
    if form in ('shipping', 'meta'):
        extra['billing'] = json.dumps({'phone': '555360928'})
        if form == 'shipping':
            extra['shipping'] = json.dumps({'phone': phone})
        else:
            extra['meta_data'] = json.dumps([{'key': '_shipping_phone', 'value': phone}])
    on_order = form in ('optional-prefix', 'spaces-first', 'full-width', 'shipping', 'country', 'missing-column')
    ticket = '000023456789012345678901'
    _order(db, 'international', raw if on_order else ticket, carrier_status='attention', **extra)
    _log(db, 'international', ticket if on_order else raw)
    _order(db, 'outside-international', raw, site='b', warehouse_id=11, hours=2500)
    good = ['63120', 'PL-917362845', '984513760248156920']
    if form not in ('missing-column', 'no-projection'):
        good.extend(['983710246', '819072466280'])
    for i, way in enumerate(good):
        _order(db, 'valid-contact-' + str(i), way, **extra)
    missing = form == 'missing-column'
    revoked = form == 'no-projection' and hasattr(db, '_raw')
    if missing:
        db.execute('ALTER TABLE orders RENAME COLUMN billing TO hidden_billing')
    elif revoked:
        cols = ','.join(sorted(review.columns(db, ('orders',))['orders'] - {'billing'}))
        db.execute('REVOKE SELECT ON orders FROM woo_analysis_app')
        db.execute(f'GRANT SELECT({cols}) ON orders TO woo_analysis_app')
    elif form == 'no-projection':
        db.execute('UPDATE orders SET billing=NULL')
    db.commit()
    try:
        with closing(website.get_db_connection()) as web:
            schema = review.columns(web, ('orders',))
            assert ('billing' in schema['orders']) == (not missing and not revoked)
            assert ('billing' in schema.hidden.get('orders', ())) == revoked
        fake = Mock(return_value={'ok': True, 'outcome': 'delivered'})
        monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
        before = state(db)
        listed = find(client)
        visible = {n for row in listed['orders'] if row['order_id'].startswith('valid-contact-')
                   for n in row['tracking_numbers']}
        item = find(client, q='international')['orders'][0]
        exported = client.get(CSV, query_string={'q': 'international'})
        result = post(client, ['international'])
        again = find(client, q='international')['orders'][0]
        assert result.status_code == exported.status_code == 200 and exported.data.startswith(b'\xef\xbb\xbf')
        assert "'" + ticket in exported.text
        assert item == again and visible == set(good)
        assert {r['code'] for r in item['reasons']} >= {'duplicate_tracking', 'tracking_conflict'}
        assert review.RESTRICTED in str(item) and 'outside-international' not in str(listed)
        answer = result.get_json()
        row = answer['results'][0]
        assert not row['persisted'] and row['skip_reason'] == 'multi_parcel' and before == state(db)
        assert [p['tracking_number'] for p in row['parcel_results']] == [ticket]
        fake.assert_called_once_with(ticket, timeout=8)
        assert len(item['tracking_numbers']) == 2 and ticket in item['tracking_numbers']
        texts = (str(listed), str(item), str(item['reasons']), exported.text, result.text, str(again))
        leaks = [any(n in text for n in (first, second, raw)) for text in texts]
        print('国际格式', form, '来源', '订单' if on_order else '日志', '缺列', missing, '失权', revoked,
              '列表/明细/证据/导出/即时/刷新泄露', leaks, '正常票', len(good) + 1,
              '模拟', fake.call_count, '写入', answer['persisted'])
        assert not any(leaks)
        assert '（联系方式已隐藏）' in item['tracking_numbers'] and '联系方式已隐藏' in exported.text
    finally:
        if revoked:
            db.execute('GRANT SELECT ON orders TO woo_analysis_app')
            db.execute(f'REVOKE SELECT({cols}) ON orders FROM woo_analysis_app')
        if missing:
            db.execute('ALTER TABLE orders RENAME COLUMN hidden_billing TO billing')
        db.commit()
    assert find(client, q='international')['total'] == 1


@pytest.fixture
def lock_case():
    # 使用独立 SQLite 应用和请求生命周期。前面的模块级 PG 夹具可能仍在作用域内，
    # 不能让其请求收尾逻辑先关掉要在解锁后检查的连接。
    with sqlite_lab() as (website, db):
        for field in EXTRA_COLUMNS:
            db.execute('ALTER TABLE orders ADD COLUMN ' + field)
        db.commit()
        yield website, db, login(website)


@pytest.mark.parametrize('path', [API, CSV], ids=['json', 'csv'])
@pytest.mark.parametrize('scenario,original,spent,duration', [
    ('short', 30000, 0, 0.12), ('long', 30000, 0, 6.15), ('remaining', 30000, 1.75, 6.15),
    ('shorter-setting', 180, 0, 0.75), ('zero', 0, 0, 0.75)
])
def test_sqlite_file_lock_budget(lock_case, monkeypatch, path, scenario, original, spent, duration):
    """只在鉴权完成后用独立连接锁住合成库。保留请求连接到解锁后再复核，响应不等待解锁。"""
    from concurrent.futures import ThreadPoolExecutor
    from contextlib import nullcontext
    import sqlite3
    from threading import Event
    import time

    website, db, client = lock_case
    shipped(db, 'budget-file')
    assert db.execute('PRAGMA journal_mode=DELETE').fetchone()[0] == 'delete'
    ready = Event()
    seen = {}
    authorize = review.authorize

    def hold():
        with closing(sqlite3.connect(website.DB_FILE, timeout=0)) as writer:
            assert writer.execute('PRAGMA journal_mode').fetchone()[0] == 'delete'
            writer.execute('BEGIN EXCLUSIVE')
            try:
                seen['locked'] = time.monotonic()
                ready.set()
                time.sleep(duration)
            finally:
                writer.rollback()
                seen['released'] = time.monotonic()

    def retain(conn):
        seen['conn'] = stack.enter_context(closing(conn))
        conn.execute(f'PRAGMA busy_timeout={original}')
        assert conn.execute('PRAGMA busy_timeout').fetchone()[0] == original
        return nullcontext(conn)

    def authorized(conn, *args):
        result = authorize(conn, *args)
        assert conn is seen['conn'] and review.SEARCH_WINDOW.get() is not None
        if spent:
            time.sleep(spent)
        seen['future'] = pool.submit(hold)
        assert ready.wait(2)
        return result

    with ExitStack() as stack, ThreadPoolExecutor(max_workers=1) as pool:
        with monkeypatch.context() as changes:
            changes.setattr(review, 'closing', retain)
            changes.setattr(review, 'authorize', authorized)
            start = time.monotonic()
            response = client.get(path, query_string={'q': 'budget-file'})
            end = time.monotonic()
        conn = seen['conn']
        restored = conn.execute('PRAGMA busy_timeout').fetchone()[0]
        seen['future'].result(timeout=9)
        elapsed, waited = end - start, end - seen['locked']
        assert seen['released'] - seen['locked'] >= duration - 0.01
        assert not conn.in_transaction and review.SEARCH_WINDOW.get() is None
        assert conn.execute("SELECT count(*) FROM orders WHERE id='budget-file'").fetchone()[0] == 1
        assert restored == original
        follow = client.get(path, query_string={'q': 'budget-file'})
        assert follow.status_code == 200 and 'budget-file' in follow.text
        print('SQLite 文件锁', scenario, path, '预耗/锁定/等待/总计',
              [round(t, 3) for t in (seen['locked'] - start, seen['released'] - seen['locked'], waited, elapsed)],
              '等待毫秒原值/恢复', original, restored, '状态', response.status_code,
              '仅错误', response.is_json and list(response.get_json()) == ['error'],
              '同连接读取成功，下一请求', follow.status_code, flush=True)
        if scenario == 'short':
            assert 0.10 <= waited < 1.5 and response.status_code == 200 and 'budget-file' in response.text
            assert response.data == follow.data
        else:
            assert response.status_code == 400 and list(response.get_json()) == ['error']
            assert end < seen['released']
            if scenario in ('long', 'remaining'):
                assert 4.5 <= elapsed < 5.8 and waited < 5.8 - spent
            else:
                assert original / 1000 - 0.02 <= waited < (0.55 if original else 0.25)


def test_sqlite_search_setting_and_transaction(lock_case):
    """检索失败、成功及普通读取都不应提交调用方事务或吞掉无关的 SQLite 异常。"""
    import sqlite3

    website, db, _ = lock_case
    db.execute('PRAGMA busy_timeout=23000')
    db.execute('BEGIN')
    try:
        db.execute("UPDATE users SET name='未提交' WHERE id=7")
        for enabled in (True, False):
            with review.search_window(db, enabled):
                assert review.read_query(db, 'SELECT 42').fetchone()[0] == 42
                current = db.execute('PRAGMA busy_timeout').fetchone()[0]
                assert current == (0 if enabled else 23000)
                if enabled:
                    assert 0 < review.remaining_ms() <= 5000
            with pytest.raises(sqlite3.OperationalError, match='integer overflow'):
                with review.search_window(db, enabled):
                    review.read_query(db, 'SELECT abs(-9223372036854775808)').fetchone()
            assert db.in_transaction and db.execute('PRAGMA busy_timeout').fetchone()[0] == 23000
            assert db.execute("SELECT name FROM users WHERE id=7").fetchone()[0] == '未提交'
            assert review.SEARCH_WINDOW.get() is None
    finally:
        db.rollback()
    with closing(website.get_db_connection()) as follow:
        assert follow.execute('PRAGMA busy_timeout').fetchone()[0] == 30000
        assert follow.execute('SELECT name FROM users WHERE id=7').fetchone()[0] != '未提交'


def test_search_preserves_short_database_limit(audit_case):
    """原有短时限继续生效，取消语句后同一事务可用，查询外的等待配置不变。"""
    import time
    website, db, _ = audit_case
    with closing(website.get_db_connection()) as web:
        if hasattr(db, '_raw'):
            import psycopg
            assert int(web.execute('SHOW port').fetchone()[0]) == db._raw.info.port
            web.execute("SET LOCAL statement_timeout='250ms'")
            start = time.monotonic()
            with pytest.raises(psycopg.errors.QueryCanceled):
                with review.search_window(web, True):
                    review.read_query(web, 'SELECT pg_sleep(2)')
            elapsed = time.monotonic() - start
            restored = web.execute('SHOW statement_timeout').fetchone()[0]
            print('受限 PG17 原短时限 250ms，实际耗时', round(elapsed, 3), '恢复', restored)
            assert 0.18 <= elapsed < 1.5 and restored == '250ms'
        else:
            web.execute('PRAGMA busy_timeout=250')
            with review.search_window(web, True):
                assert review.remaining_ms() == 250
                assert review.read_query(web, 'PRAGMA busy_timeout').fetchone()[0] == 0
            assert web.execute('PRAGMA busy_timeout').fetchone()[0] == 250
        assert web.execute('SELECT 42').fetchone()[0] == 42


# 第六轮只比较同一订单的展示值。参数名和失败信息不包含合成联系方式。
_DISPLAY_MASK = '（联系方式已隐藏）'
_DISPLAY_GROUPS = {
    'sources': ('shipping-meta', 'item-meta', 'order-mobile', 'recipient', 'fax', 'alternate',
                'whatsapp', 'komork', 'tel', 'map', 'multi', 'top'),
    'international': ('au-bill', 'au-ship', 'au-bare', 'au-spacing', 'pl-trunk', 'uk', 'three-code',
                      'one-code', 'local', 'wide', 'seven'),
    'address': ('street', 'compact', 'pair', 'billing-pair', 'order-address', 'line-street', 'item-address',
                'meta-pair', 'house', 'unicode', 'second', 'locker-and-street'),
}


def _display_sample(group, name):
    """模拟不同存储位置、号码写法和地址字段，主联系方式都非空。"""
    billing = {'phone': '555107642'}
    shipping = {'phone': '555308427', '_paczkomat_id': 'WAW04A'}
    data = {}
    raw = '555769824'

    def meta(place, entries):
        if place == 'meta_data':
            data[place] = json.dumps(entries)
        else:
            data[place] = json.dumps([{'meta_data': []}, {'meta_data': entries}])

    if group == 'sources':
        key = {'shipping-meta': 'phone', 'item-meta': '_SHIPPING_PHONE', 'order-mobile': '_shipping_mobile',
               'recipient': 'recipient_phone', 'fax': 'office_FaX', 'alternate': 'TELEFON_dodatkowy',
               'whatsapp': '_backup_WhatsApp', 'komork': 'telefon_komórkowy', 'tel': 'contact_tel',
               'map': 'komorka', 'multi': '_recipient_mobile', 'top': 'recipient_phone'}[name]
        if name in ('fax', 'alternate', 'tel'):
            billing[key] = [None, '', '+48 ' + raw]
        elif name == 'recipient':
            shipping[key] = raw
        elif name == 'top':
            data[key] = raw
        elif name == 'map':
            meta('meta_data', {key: raw})
        else:
            value = {'alternates': [None, '', raw]} if name == 'multi' else raw
            entries = [{'key': key, 'value': ''}, {'key': key, 'value': value}]
            place = {'shipping-meta': 'shipping_lines', 'item-meta': 'line_items',
                     'whatsapp': 'line_items', 'multi': 'shipping_lines'}.get(name, 'meta_data')
            meta(place, json.dumps(entries) if name == 'whatsapp' else entries)
    elif group == 'international':
        au = '415239876'
        phone, raw = {
            'au-bill': ('+61 (0) 415 239 876', '61' + au),
            'au-ship': ('+61 (0) 415 239 876', '61' + au),
            'au-bare': ('0415 239 876', '61' + au),
            'au-spacing': ('0061 0 415 239 876 ext 2', '+61' + au),
            'pl-trunk': ('+48 (0) 555 769 824', '48' + raw),
            'uk': ('+44 0 7700 900 354', '447700900354'),
            'three-code': ('+353 (0) 81 555 7014', '353815557014'),
            'one-code': ('+1 (0) 202 555 0187', '12025550187'),
            'local': ('+61 (0) 415 239 876', '0' + au),
            'wide': ('＋６１（０）４１５\u202f２３９\u00a0８７６', '0061' + au),
            'seven': ('+358 (0) 555 8071', '3585558071'),
        }[name]
        (shipping if name == 'au-ship' else billing)['phone'] = phone
    else:
        street, unit = 'Velora. Lane-17', 'B/42'
        raw = 'Velora.Lane-17/B42'
        if name == 'street':
            shipping['address_1'] = raw
        elif name == 'compact':
            shipping['address_1'] = '  VELORA, Lane 17 / B-42 '
            raw = 'veloralane17b42'
        elif name in ('pair', 'billing-pair'):
            (billing if name.startswith('billing') else shipping).update(address_1=street, address_2=unit)
        elif name == 'second':
            billing['address_2'] = raw.lower()
        elif name == 'unicode':
            shipping['address_1'] = 'Ｖｅｌｏｒａ　Ｌａｎｅ １７／Ｂ４２'
        elif name == 'house':
            meta('line_items', [{'key': 'street', 'value': 'Velora Lane'},
                                {'key': 'house_number', 'value': '17/B42'}])
        elif name == 'meta-pair':
            meta('shipping_lines', [{'key': '_shipping_address_1', 'value': street},
                                    {'key': '_shipping_address_2', 'value': unit}])
        else:
            where, key = {'order-address': ('meta_data', '_billing_address_1'),
                          'line-street': ('shipping_lines', 'delivery_STREET'),
                          'item-address': ('line_items', 'recipient_address'),
                          'locker-and-street': ('meta_data', 'shipping_address_1')}[name]
            meta(where, [{'key': 'locker_code', 'value': 'WAW04A'}, {'key': key, 'value': raw}])
    return raw, dict(billing=json.dumps(billing), shipping=json.dumps(shipping), **data)


@pytest.mark.parametrize('group', list(_DISPLAY_GROUPS))
@pytest.mark.parametrize('source', ['orders', 'shipping_logs'])
def test_display_contact_sources(audit_case, monkeypatch, group, source):
    website, db, client = audit_case
    original = tuple(db.execute('SELECT role,can_view_shipping FROM users WHERE id=8').fetchone())
    db.execute("UPDATE users SET role='viewer',can_view_shipping=true WHERE id=8")
    top = group == 'sources'
    if top:
        db.execute('ALTER TABLE orders ADD COLUMN recipient_phone TEXT')
    db.commit()
    try:
        reader = login(website, 8)
        way = {}
        private = {}
        for i, name in enumerate(_DISPLAY_GROUPS[group]):
            raw, fields = _display_sample(group, name)
            oid = f'visible-{i:02}'
            way[oid] = f'{800 + i:024}'
            private[oid] = raw
            _order(db, oid, raw if source == 'orders' else way[oid], carrier_status='attention', **fields)
            _log(db, oid, way[oid] if source == 'orders' else raw)
            _order(db, 'outside-' + name, raw.swapcase(), site='b', warehouse_id=11, hours=2500)
        good = ['WAW04A', '41350', 'LK-00059287-X', '421370094329118372', '61415239877',
                '555769825', 'B200/TT.93', 'PL9271649531AB']
        _, fields = _display_sample(group, _DISPLAY_GROUPS[group][0])
        for i, value in enumerate(good):
            _order(db, 'control-' + str(i), value, carrier_status='attention', **fields)
        fake = Mock(return_value={'ok': True, 'outcome': 'delivered'})
        monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
        before = _chain_snapshot(db)
        leaks = []
        failures = []
        for actor, login_client in (('ship', client), ('viewer', reader)):
            listing = find(login_client)
            assert listing['can_probe_inpost'] == (actor == 'ship')
            assert listing['total'] == len(way) + len(good)
            valid = {n for row in listing['orders'] if row['order_id'].startswith('control-')
                     for n in row['tracking_numbers']}
            assert valid == set(good)
            selection = find(login_client, q='visible-')
            exported = login_client.get(CSV, query_string={'q': 'visible-'})
            assert exported.status_code == 200 and exported.data.startswith(b'\xef\xbb\xbf')
            records = list(csv.reader(StringIO(exported.data.decode('utf-8-sig'))))
            assert [r[1] for r in records[1:]] == [r['order_id'] for r in selection['orders']]
            assert selection['total'] == len(way) and not any(
                'outside-' in part for part in (str(listing), str(selection), exported.text))
            for row, record in zip(selection['orders'], records[1:]):
                oid = row['order_id']
                assert len(row['tracking_numbers']) == 2 and way[oid] in row['tracking_numbers']
                assert "'" + way[oid] in record[12]
                assert review.RESTRICTED in str(row['reasons']) and review.RESTRICTED in record[-1]
                assert {'duplicate_tracking', 'tracking_conflict'} <= {r['code'] for r in row['reasons']}
                parts = (str(listing), str(row), str(row['reasons']), exported.text)
                leaks.append([private[oid] in part for part in parts])
                if _DISPLAY_MASK not in row['tracking_numbers'] or _DISPLAY_MASK not in record[12]:
                    failures.append((actor, _DISPLAY_GROUPS[group][int(oid[-2:])]))
        # 仍按原值检索，不将展示替代词用于查询、查重或外部请求。
        first = private['visible-00']
        assert find(client, q=first)['total'] == sum(v.casefold().startswith(first.casefold())
                                                    for v in private.values())
        assert reader.post(PROBE, json={'order_ids': list(way)}).status_code == 403 and not fake.called
        response = post(client, list(way))
        assert response.status_code == 200
        result = response.get_json()
        assert result['persisted'] == 0 and result['probed'] == len(way)
        assert all(r['skip_reason'] == 'multi_parcel' and not r['persisted']
                   and [p['tracking_number'] for p in r['parcel_results']] == [way[r['order_id']]]
                   for r in result['results'])
        assert sorted(c.args[0] for c in fake.call_args_list) == sorted(way.values())
        assert all(c.kwargs == {'timeout': 8} for c in fake.call_args_list)
        fresh = find(client, q='visible-')
        assert fresh['orders'] == selection['orders'] and _chain_snapshot(db) == before
        exposed = [sum(values) for values in zip(*leaks)]
        exposed += [sum(v in part for v in private.values()) for part in (response.text, str(fresh))]
        print('六轮展示', group, source, '订单数', len(way), '两角色列表/明细/证据/CSV及即时/刷新',
              exposed, '正常票', len(good), '跨单冲突', len(way), '模拟', fake.call_count,
              '写入', result['persisted'], '未遮盖标签', failures, flush=True)
        assert not failures and not any(exposed)
    finally:
        if top:
            db.execute('ALTER TABLE orders DROP COLUMN recipient_phone')
        db.execute('UPDATE users SET role=?,can_view_shipping=? WHERE id=8', original)
        db.commit()


@pytest.mark.parametrize('mode', ['missing-billing', 'missing-shipping', 'hidden-billing', 'hidden-shipping',
                                  'hidden-lines', 'hidden-items', 'explicit'])
def test_display_legacy_projection(audit_case, mode):
    website, db, client = audit_case
    pg = hasattr(db, '_raw')
    field = {'lines': 'shipping_lines', 'items': 'line_items'}.get(mode.split('-')[-1], mode.split('-')[-1])
    if mode == 'explicit':
        field = 'meta_data'
    restricted = pg and mode.startswith('hidden-')
    missing = mode.startswith('missing-')
    street = 'ul.Velora-19/27'
    phone = '555769824'
    for i, value in enumerate([street, phone, 'WAW04A', 'TRK-0004379135', '8246', WAY]):
        _order(db, f'legacy-{i}', value, carrier_status='attention',
               shipping=json.dumps({'phone': '555993216'}), billing=json.dumps({'phone': '555619725'}))
    if missing:
        db.execute(f'ALTER TABLE orders RENAME COLUMN {field} TO fixture_hidden')
    elif restricted:
        projection = ','.join(sorted(review.columns(db, ('orders',))['orders'] - {field}))
        db.execute('REVOKE SELECT ON orders FROM woo_analysis_app')
        db.execute(f'GRANT SELECT({projection}) ON orders TO woo_analysis_app')
    elif mode == 'explicit' or field in ('shipping_lines', 'line_items'):
        # SQLite 没有列授权。分别用可读的完整数据和真实缺少联系列的订单核对。
        db.execute("UPDATE orders SET shipping=NULL")
    else:
        db.execute(f'UPDATE orders SET {field}=NULL')
    db.commit()
    try:
        with closing(website.get_db_connection()) as web:
            schema = review.columns(web, ('orders',))
            assert (field in schema.hidden.get('orders', ())) == restricted
            assert (field in schema['orders']) == (not missing and not restricted)
            assert web.execute('SELECT 42').fetchone()[0] == 42
        listing = find(client, q='legacy-')
        exported = client.get(CSV, query_string={'q': 'legacy-'})
        assert listing['total'] == 6 and exported.status_code == 200
        controls = [r['tracking_numbers'][0] for r in listing['orders'] if r['order_id'] > 'legacy-1']
        assert set(controls) == {'WAW04A', 'TRK-0004379135', '8246', WAY} and "'" + WAY in exported.text
        leaks = [sum(v in x for v in (street, phone)) for x in (str(listing), exported.text)]
        print('六轮权限', mode, '缺列', missing, '失权', restricted, '列表/导出', leaks, flush=True)
        assert not any(leaks)
        assert str(listing).count(_DISPLAY_MASK) == exported.text.count(_DISPLAY_MASK) == 2
    finally:
        if missing:
            db.execute(f'ALTER TABLE orders RENAME COLUMN fixture_hidden TO {field}')
        if restricted:
            db.execute('GRANT SELECT ON orders TO woo_analysis_app')
            db.execute(f'REVOKE SELECT({projection}) ON orders FROM woo_analysis_app')
        db.commit()
    assert find(client, q='legacy-')['total'] == 6


@pytest.mark.parametrize('source', ['orders', 'shipping_logs'])
def test_display_au_destination(audit_case, monkeypatch, source):
    _, db, client = audit_case
    original = db.execute('SELECT country FROM sites WHERE id=2').fetchone()[0]
    db.execute("UPDATE sites SET country='AU' WHERE id=2")
    db.commit()
    fake = Mock(side_effect=AssertionError('澳洲订单不应发起波兰探测'))
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    try:
        for i, name in enumerate(('au-bill', 'au-ship', 'au-spacing', 'au-bare')):
            raw, fields = _display_sample('international', name)
            key, good = f'au-{i}', f'{i + 13:024}'
            _order(db, key, raw if source == 'orders' else good, hours=320, **fields)
            _log(db, key, good if source == 'orders' else raw, hours=320)
        before = state(db)
        listing = find(client, country='AU')
        exported = client.get(CSV, query_string={'country': 'AU'})
        assert listing['total'] == 4 and exported.status_code == 200
        assert all(r['country'] == 'AU' and not r['probe_eligible'] for r in listing['orders'])
        assert all(len(r['tracking_numbers']) == 2 for r in listing['orders'])
        response = post(client, [r['order_id'] for r in listing['orders']])
        assert response.status_code == 200 and response.get_json()['probed'] == 0
        assert not fake.called and state(db) == before
        counts = [s.count(_DISPLAY_MASK) for s in (str(listing), exported.text)]
        print('六轮澳洲', source, '四单遮盖数', counts, '模拟与写入均为零', flush=True)
        assert counts == [4, 4]
    finally:
        db.execute('UPDATE sites SET country=? WHERE id=2', (original,))
        db.commit()


@pytest.mark.parametrize('outcome', ['delivered', 'returned'])
@pytest.mark.parametrize('mode', ['ok', 'event_write'])
def test_display_unchanged_outcome_chain(audit_case, monkeypatch, outcome, mode):
    """同批既有可写单包，也有混入误填值的多包。比较五阶段业务数据，日志不含联系方式。"""
    _, db, client = audit_case
    _with_main_link(db)
    tickets = [WAY]
    order_ids = ['mine']
    for i, (group, name) in enumerate([('sources', 'item-meta'), ('international', 'au-bill'),
                                       ('address', 'meta-pair')]):
        oid, ticket = f'mixed-{i}', f'{i + 50:024}'
        raw, fields = _display_sample(group, name)
        tickets.append(ticket)
        order_ids.append(oid)
        _order(db, oid, ticket, carrier_status='attention', **fields)
        _log(db, oid, raw)
        _parcel(db, oid, ticket)
    fake = Mock(return_value={'ok': True, 'outcome': outcome})
    monkeypatch.setattr(carrier_tracking, 'inpost_status', fake)
    down, restore = _bridge_outage(db, mode)
    if down:
        db.execute(down)
        db.commit()
    try:
        before = _chain_snapshot(db)
        response = post(client, order_ids)
        direct = _chain_snapshot(db)
    finally:
        if restore:
            db.execute(restore)
            db.commit()
    restored = _chain_snapshot(db)
    repaired, later, end = _follow_up(db)
    result = response.get_json()
    assert response.status_code == 200 and result['probed'] == 4 and fake.call_count == 4
    assert sorted(call.args[0] for call in fake.call_args_list) == sorted(tickets)
    assert result['persisted'] == int(mode == 'ok')
    for row in result['results']:
        if row['order_id'] == 'mine':
            assert row['persisted'] is (mode == 'ok')
        else:
            assert not row['persisted'] and row['skip_reason'] == 'multi_parcel'
    assert repaired == 0 and direct == restored == later == end and not end['oms_integration_jobs']
    assert [r[:5] for r in before['orders']] == [r[:5] for r in end['orders']]
    for table in ('orders', 'oms_fulfillments', 'oms_shipments'):
        assert [r for r in before[table] if 'mixed-' in r[0]] == [r for r in end[table] if 'mixed-' in r[0]]
    if mode == 'ok':
        assert end['orders'][0][5:] == (outcome, '2026-12-23 10:00:00')
        assert end['oms_tracking_events'] == [('p-mine', outcome)] and end['oms_shipments'][0][2] == outcome
        assert end['oms_fulfillments'][0][2] == ('delivered' if outcome == 'delivered' else 'shipped')
    else:
        assert end == before
    print('六轮判定', mode, outcome, '模拟', fake.call_count, '写入', result['persisted'],
          '五阶段', json.dumps([before, direct, restored, later, end], ensure_ascii=False), flush=True)
    assert str(find(client, q='mixed-')).count(_DISPLAY_MASK) == 3


def test_display_equivalence_boundaries():
    """直接评估原生 JSON、多号码、核心长度下限和已知柜码，不访问真实接口。"""
    rows = [
        {'key': '_billing_inpost', 'value': 'WAW04A'},
        {'key': 'delivery_point_name', 'value': 'AU-POST-L21'},
        {'key': 'ip_address', 'value': 'LOCAL-34567'},
        {'key': 'receiver_komorka', 'value': ['', None, '555 128 734']},
        {'key': 'recipientAddress1', 'value': 'Nerola, Straße 12'},
        {'key': 'recipientAddress2', 'value': 'C/45'},
    ]
    order = dict(mobile_backup=['', '555178349'], billing={'PHONE': '+61 (0) 415 239 876'},
                 shipping={'tel': '555204963', 'address_1': 'ZB-2'}, line_items=[{'meta_data': rows}],
                 shipping_lines=[{'meta_data': {'_shipping_MOBILE': '555317624'}}])
    private = ['555178349', '+48555128734', '555317624', '0061415239876', '0415239876',
               'NerolaStrasse12C45', 'nerola-strasse-12', 'C/45', 'ZB-2']
    valid = ['WAW04A', 'AU-POST-L21', 'LOCAL-34567', 'ZB2', 'AP613806221954PL',
             '239876', '555128735', '61515239876', '515239876', '61415239877', '000055517834900000000000']
    assert all(review.safe_number(v, order) == _DISPLAY_MASK for v in private)
    assert all(review.safe_number(v, order) == v for v in valid)
    assert review.safe_number('5558071', {'billing': {'phone': '+358 (0) 555 8071'},
                                         'shipping': {'phone': '555792134'}}) == _DISPLAY_MASK


def test_display_top_level_column_access(audit_case):
    """真实新增可选别名列，验证可读、部分失权和恢复三个阶段。"""
    web, db, client = audit_case
    pg = hasattr(db, '_raw')
    db.execute('ALTER TABLE orders ADD COLUMN _shipping_mobile TEXT')
    db.commit()
    try:
        for i, value in enumerate(['555267913', 'ul.Selora12A', 'WAW04A', 'GLS-12345678-PL', '7614', WAY]):
            _order(db, f'column-{i}', value, carrier_status='attention',
                   _shipping_mobile='555 267 913', billing=json.dumps({'tel': '555390867'}),
                   shipping=json.dumps({'phone': '555278402', 'address_1': 'ul. Selora 12 A'}))
        projection = ','.join(sorted(review.columns(db, ('orders',))['orders'] - {'_shipping_mobile'}))
        for stage in ('readable', 'unavailable', 'restored'):
            if stage == 'unavailable':
                if pg:
                    db.execute('REVOKE SELECT ON orders FROM woo_analysis_app')
                    db.execute(f'GRANT SELECT({projection}) ON orders TO woo_analysis_app')
                else:
                    db.execute('ALTER TABLE orders RENAME COLUMN _shipping_mobile TO fixture_alias')
                    db.execute("UPDATE orders SET billing=NULL")
            if stage == 'restored':
                if pg:
                    db.execute('GRANT SELECT ON orders TO woo_analysis_app')
                    db.execute(f'REVOKE SELECT({projection}) ON orders FROM woo_analysis_app')
                else:
                    db.execute('ALTER TABLE orders RENAME COLUMN fixture_alias TO _shipping_mobile')
                    db.execute("UPDATE orders SET billing=?", (json.dumps({'tel': '555390867'}),))
            db.commit()
            with closing(web.get_db_connection()) as conn:
                schema = review.columns(conn, ('orders',))
                assert ('_shipping_mobile' in schema['orders']) == (stage != 'unavailable')
                assert ('_shipping_mobile' in schema.hidden.get('orders', ())) == (pg and stage == 'unavailable')
                assert conn.execute('SELECT 1').fetchone()[0] == 1
            listing = find(client, q='column-')
            exported = client.get(CSV, query_string={'q': 'column-'})
            assert listing['total'] == 6 and exported.status_code == 200
            assert set(r['tracking_numbers'][0] for r in listing['orders'][2:]) == {
                'WAW04A', 'GLS-12345678-PL', '7614', WAY}
            counts = [str(listing).count(_DISPLAY_MASK), exported.text.count(_DISPLAY_MASK)]
            print('六轮备用列', stage, counts, flush=True)
            assert counts == [2, 2]
    finally:
        if pg:
            db.execute('GRANT SELECT ON orders TO woo_analysis_app')
            db.execute(f'REVOKE SELECT({projection}) ON orders FROM woo_analysis_app')
        name = '_shipping_mobile' if '_shipping_mobile' in review.columns(db, ('orders',))['orders'] else 'fixture_alias'
        db.execute(f'ALTER TABLE orders DROP COLUMN {name}')
        db.commit()


def test_display_restricted_street_boundaries():
    order = dict(billing={'tel': '555289039'}, shipping={'phone': '555925761'}, _contact_restricted=True)
    private = ['ul.Selora12A', 'VioletStreet17B', '42WillowRoad', 'Kwiatowa-15/3', 'Miodowa17A',
               'Łąkowa45/7', '12GrandRd', '555289039x83', 'Velora.Street-17/3']
    codes = ['WAW04A', 'BGT01C', 'DPD-4532', 'ROAD-EXP-123456789', 'PL_STREET_AB-93026487', 'LR3/729',
             'ABCD123456', '6675', '000000000000000000000008']
    assert all(review.safe_number(x, order) == _DISPLAY_MASK for x in private)
    assert all(review.safe_number(x, order) == x for x in codes)
