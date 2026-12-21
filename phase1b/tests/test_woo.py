"""通过回环模拟服务器检验真实 HTTP 方法、插件分流、回读与通知次数。"""

from datetime import datetime, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
from threading import Thread
from urllib.parse import urlsplit

import pytest
import requests
from phase1b import store, worker
from phase1b.woo import Woo, WooFailure


class LocalSession(requests.Session):
    def __init__(self, port):
        super().__init__()
        self.port = port

    def request(self, method, url, **kwargs):
        assert url.startswith('https://') and not kwargs['allow_redirects']
        return super().request(method, f'http://127.0.0.1:{self.port}' + urlsplit(url).path, **kwargs)


@pytest.fixture
def mock():
    class Remote:
        plugin = 'pro'
        hook = True
        notified = 0
        errors = 0
        lost_reply = False
        persist = True
        order = dict(id=4100, status='processing', payment_method='cod', meta_data=[], line_items=[dict(id=91)])
        calls = []

        def use(self, site, job):
            self.order['id'] = job['woo_id']
            return Woo(site, job, LocalSession(server.server_port))

    remote = Remote()

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def reply(self, code, payload):
            body = json.dumps(payload).encode()
            self.send_response(code)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Content-Length', str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def route(self):
            size = int(self.headers.get('Content-Length', 0))
            data = json.loads(self.rfile.read(size)) if size else None
            remote.calls.append((self.command, self.path, data))
            if not self.headers.get('Authorization'):
                return self.reply(401, {})
            if remote.errors:
                remote.errors -= 1
                return self.reply(502, {})
            if 'email-logs' in self.path:
                if remote.hook is None:
                    return self.reply(504, {})
                return self.reply(200, dict(logs=[dict(subject='Zamówienie wysłane')] if remote.hook else []))
            if 'trigger-shipment-email' in self.path:
                if remote.plugin == 'none':
                    return self.reply(200, dict(plugin='none', email_sent=False))
                remote.notified += 1
                return self.reply(200, dict(email_sent=True))
            if self.path.endswith('/notes'):
                remote.notified += 1
                return self.reply(201, dict(id=99))
            if self.command == 'GET':
                return self.reply(200, remote.order)
            if self.command == 'POST':
                if ('wc-ast-pro' in self.path and remote.plugin != 'pro') or (
                    'wc-ast/' in self.path and remote.plugin != 'free'
                ):
                    return self.reply(404, {})
                if remote.persist:
                    remote.order.update(meta_data=[dict(value=[data])])
                if remote.plugin == 'pro':
                    remote.order['status'] = 'shipped'
                    remote.notified += 1
            if self.command == 'PUT':
                if remote.persist:
                    remote.order.update(data)
                if remote.hook:
                    remote.notified += 1
            self.reply(504 if remote.lost_reply else 200, dict(success=True))

        do_GET = do_POST = do_PUT = route

    server = ThreadingHTTPServer(('127.0.0.1', 0), Handler)
    thread = Thread(target=server.serve_forever, args=(0.02,), daemon=True)
    thread.start()
    try:
        yield remote
    finally:
        server.shutdown()
        thread.join()
        server.server_close()


def woo(mock, tracking='620' + '4' * 21, flag=1):
    return mock.use(
        dict(
            url='https://fixture.test',
            domain='fixture.test',
            consumer_key='test',
            consumer_secret='test',
            cod_on_hold_is_shipped=flag,
        ),
        dict(woo_id=4100, tracking_number=tracking, shipped_at=datetime.now(timezone.utc)),
    )


@pytest.mark.parametrize(
    'plugin,hook,method,verbs',
    [
        ('pro', True, 'ast_pro', 'GET POST GET'),
        ('free', True, 'ast_free', 'GET POST POST PUT GET'),
        ('villa', True, 'villatheme', 'GET POST POST PUT GET GET'),
        ('villa', False, 'villatheme', 'GET POST POST PUT GET GET POST'),
    ],
)
def test_plugin_http_idempotence(mock, plugin, hook, method, verbs):
    mock.plugin, mock.hook = plugin, hook
    runner = woo(mock)
    result = runner.run()
    assert (result[0], result[2]) == ('synced', method)
    assert [r[0] for r in mock.calls] == verbs.split()
    assert mock.calls[0][1] == '/wp-json/wc/v3/orders/4100'
    assert mock.calls[1][1] == '/wp-json/wc-ast-pro/v3/orders/4100/shipment-trackings'
    pro = mock.calls[1][2]
    assert pro['tracking_provider'] == 'inpost-paczkomaty' and pro['status_shipped'] == 1
    assert pro['custom_tracking_link'] == 'https://inpost.pl/sledzenie-przesylek?number=' + runner.tracking
    if plugin != 'pro':
        assert 'wc-ast/v3' in mock.calls[2][1] and mock.order['status'] == 'on-hold'
    if plugin == 'villa':
        assert {f['key'] for f in mock.order['meta_data']} == {
            '_tracking_number',
            '_tracking_provider',
            '_date_shipped',
            '_wc_shipment_tracking_items',
        }
        entry = mock.order['line_items'][0]['meta_data'][0]
        assert entry['key'] == '_vi_wot_order_item_tracking_data'
        assert json.loads(entry['value'])[0]['carrier_name'] == 'InPost Paczkomaty'
    assert runner.run()[0] == 'already_synced'
    assert len(mock.calls) == len(verbs.split()) + 1 and mock.notified == 1


@pytest.mark.parametrize('payment,flag', [('other', 1), ('cod', 0)])
def test_courier_online_and_site_policy(mock, payment, flag):
    mock.plugin = 'villa'
    mock.order['payment_method'] = payment
    mock.hook = None
    outcome = woo(mock, '523' + '7' * 21, flag).run()
    assert '人工核对' in outcome[1]
    assert mock.order['status'] == 'completed' and not mock.notified
    assert 'InPost Kurier' in mock.order['line_items'][0]['meta_data'][0]['value']


@pytest.mark.parametrize('status', ['cancelled', 'failed', 'refunded', 'trash'])
def test_terminal(mock, status):
    mock.order['status'] = status
    assert woo(mock).run()[0] == 'skipped_terminal_status'
    assert len(mock.calls) == 1 and not mock.notified


@pytest.mark.parametrize('field', ['meta_data', 'line_items'])
def test_existing_tracking_nested(mock, field):
    mock.order[field] = [dict(value=dict(deep=[dict(note='单号 ' + '620' + '4' * 21)]))]
    assert woo(mock).run()[0] == 'already_synced' and len(mock.calls) == 1 and not mock.notified


def test_missing_readback_and_lost_response(mock):
    mock.persist = False
    with pytest.raises(WooFailure, match='回读'):
        woo(mock).run()
    mock.persist = True
    mock.lost_reply = True
    with pytest.raises(WooFailure, match='504'):
        woo(mock).run()
    writes = mock.notified
    assert woo(mock).run()[0] == 'already_synced' and mock.notified == writes


def test_backoff_and_retry_button(db, seed, record, client, mock, provider):
    oid = seed(4200)
    assert record(oid, '523' + '7' * 21) == 'inserted'
    mock.errors = 4
    for attempt in range(1, 5):
        db.execute("UPDATE phase1b.woo_backfill_jobs SET next_attempt_at=now() WHERE order_id=%s", (oid,))
        with store.connect() as conn:
            assert worker.tick(conn, provider, mock.use)
        job = db.execute(
            """SELECT *,extract(epoch FROM next_attempt_at-updated_at) AS delay
                          FROM phase1b.woo_backfill_jobs WHERE order_id=%s""",
            (oid,),
        ).fetchone()
        assert job['attempts'] == attempt and mock.calls[-1][0] == 'GET'
        if attempt < 4:
            assert job['status'] == 'pending' and job['delay'] == 30 * 2 ** (attempt - 1)
    assert job['status'] == 'backfill_failed' and not mock.notified
    c = client()
    rows = c.get('/api/shipping/pending').get_json()
    assert any(row['id'] == oid and row['cz02']['job'] == 'backfill_failed' for row in rows)
    assert client(16).post('/api/shipping/cz02/retry', json=dict(order_id=oid)).status_code == 403
    assert c.post('/api/shipping/cz02/retry', json=dict(order_id=oid)).status_code == 200
    assert c.post('/api/shipping/cz02/retry', json=dict(order_id=oid)).status_code == 403
    with store.connect() as conn:
        assert worker.tick(conn, provider, mock.use)
    assert mock.notified == 1 and mock.calls[4][0] == 'GET'
    assert db.execute('SELECT status FROM orders WHERE id=%s', (oid,)).fetchone()['status'] == 'on-hold'
    assert not any(row['id'] == oid for row in c.get('/api/shipping/pending').get_json())
    assert (
        db.execute('SELECT status FROM phase1b.woo_backfill_jobs WHERE order_id=%s', (oid,)).fetchone()['status']
        == 'synced'
    )
    assert not provider.creates


def test_502_recovers_and_uses_final_waybill(db, seed, queue, provider, record, mock, run_worker):
    oid = seed(4201)
    provider.insert('strefa4201', '5' * 24)
    assert queue([oid]).status_code == 200
    assert not run_worker(mock.use) and not mock.calls
    final = '520' + '8' * 21
    assert record(oid, final) == 'inserted'
    mock.errors = 1
    assert run_worker(mock.use)
    assert not run_worker(mock.use)
    db.execute('UPDATE phase1b.woo_backfill_jobs SET next_attempt_at=now() WHERE order_id=%s', (oid,))
    assert run_worker(mock.use)
    assert [call[0] for call in mock.calls] == ['GET', 'GET', 'POST', 'GET']
    assert mock.calls[2][2]['tracking_number'] == final and mock.notified == 1
    assert (
        db.execute('SELECT tracking_number FROM phase1b.submissions WHERE order_id=%s', (oid,)).fetchone()[
            'tracking_number'
        ]
        == final
    )
    assert not run_worker(mock.use)


def test_native_notice_only_on_explicit_absence(mock):
    mock.plugin = 'none'
    mock.hook = False
    runner = woo(mock)
    assert runner.run()[0] == 'synced' and mock.notified == 1
    assert mock.calls[-1][1].endswith('/notes') and mock.calls[-1][2]['customer_note'] is True
    assert runner.run()[0] == 'already_synced' and mock.notified == 1


def test_inconclusive_write_retries_read_only(seed, db, record, mock, run_worker, client):
    oid = seed(4202)
    assert record(oid, '523' + '9' * 21) == 'inserted'
    mock.persist = False
    for _ in range(4):
        db.execute('UPDATE phase1b.woo_backfill_jobs SET next_attempt_at=now() WHERE order_id=%s', (oid,))
        assert run_worker(mock.use)
    assert mock.notified == 1 and [verb for verb, _, _ in mock.calls].count('POST') == 1
    assert db.execute('SELECT status FROM orders WHERE id=%s', (oid,)).fetchone()['status'] == 'processing'
    assert client().post('/api/shipping/cz02/retry', json=dict(order_id=oid)).status_code == 403


@pytest.mark.parametrize('number,payment,state', [(4251, 'other', 'completed'), (4252, 'cod', 'on-hold')])
def test_real_shipped_view(seed, db, record, mock, run_worker, client, number, payment, state):
    oid = seed(number, method=payment, amount='0.00' if payment == 'other' else '91.20')
    tracking = '520' + str(number).zfill(21)
    mock.plugin = 'villa'
    mock.order['payment_method'] = payment
    assert record(oid, tracking) == 'inserted'
    assert run_worker(mock.use) and mock.notified == 1
    assert db.execute('SELECT status FROM orders WHERE id=%s', (oid,)).fetchone()['status'] == state
    assert not any(row['id'] == oid for row in client().get('/api/shipping/pending').get_json())
    path = '/api/shipping/shipped?search=' + tracking
    result = client().get(path).get_json()
    assert result['pagination']['total'] == 1 and [o['id'] for o in result['orders']] == [oid]
    for uid in (16, 10, 11, 18):
        response = client(uid).get(path)
        assert (
            response.status_code == 200
            and tracking.encode() not in response.data
            and oid.encode() not in response.data
        )
