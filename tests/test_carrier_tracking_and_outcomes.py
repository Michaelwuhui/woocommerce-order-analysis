"""在回环 Flask 与真实 Chromium 中验证发货异常核对的 InPost 结局。

使用本机 Playwright Chromium 和项目模板所用的离线 npm 包。仅拦截外部静态资源
与承运商 HTTP，所有页面、站内请求、缓存、桥接和 CSV 均走实际应用。
"""
from contextlib import contextmanager
import csv
from datetime import datetime, timedelta, timezone
from hashlib import sha512
from io import BytesIO, StringIO
import json
import os
from pathlib import Path
import re
import tarfile
from threading import Thread
from unittest.mock import patch
from urllib.parse import parse_qs, quote, urlsplit

from playwright.sync_api import expect, sync_playwright
import pytest
from werkzeug.serving import make_server

import carrier_tracking
from inv_migrations import up_001, up_005, up_006, up_020
from phase1c.lab import login, seed, sqlite_lab
import shipping_review


PAGE = '/shipping/review'
API = '/api/shipping/review'
PROBE = API + '/probe-inpost'
SHIPX = 'https://api-shipx-pl.easypack24.net/v1/tracking/'
SITE = 'https://a.invalid'
NOW = datetime(2026, 12, 23, 10, tzinfo=timezone.utc)
OLD = (NOW - timedelta(hours=130)).isoformat()
OBSERVED = '2026-12-23 10:00:00'
LONG_NUMBER = '长订单/中文 +#&?' + 'X' * 108
FIRST, SECOND = '6' * 24, '7' * 24
OTHER = 'PARCEL' + 'Z' * 124

# 以固定内容摘要读取 npm 的本地缓存，不运行安装命令，不向注册表发请求。
PACKAGES = {
    'bootstrap': ('5.3.2', '0f7da798d5a2407a3de012872e63ab76394bd39ab573ca316ed06985015bf59e'
                           '6da3a7864430a6d1081e699e331411f37e0dbefaba9ad8992a09cc43cb4b07d2'),
    'bootstrap-icons': ('1.11.1', '1740c3a7b9ca517fb1fd0b697d167e5c71726bad2783d9df769752e7dbc30dfb'
                                  '38521bb1a7bcf29bf41abccb2eff1c79d6dc64a0cf5e566a44ec3d3c377e5b97'),
    'chart.js': ('4.4.1', '0bbe103756f1c15d6fd8f12e8e198a8ce67b894338c3a056b36dcc77fe9a3996'
                          '529703337822031ae65acbefab0600a162bbbbffe4057a8416d1f4283f9df80e'),
    'flatpickr': ('4.6.13', 'f7b3cc1bf6b2c2862907822f6ef5098b44508bcbde6abbd4d28a2fd565b79345'
                            '993c132b4d056a7a4497e428d21bf3384378ba03fd052970bb4720280145123f'),
}


@pytest.fixture(scope='module')
def offline_assets():
    """优先使用项目已安装的同版本依赖，否则读取标准 npm 内容缓存中的指定成员。"""
    cache = Path(os.environ.get('NPM_CONFIG_CACHE') or (
        Path(os.environ['LOCALAPPDATA']) / 'npm-cache' if os.name == 'nt' else Path.home() / '.npm'))
    files = {
        'bootstrap': ['dist/css/bootstrap.min.css', 'dist/js/bootstrap.bundle.min.js'],
        'bootstrap-icons': ['font/bootstrap-icons.css', 'font/fonts/bootstrap-icons.woff2',
                            'font/fonts/bootstrap-icons.woff'],
        'chart.js': ['dist/chart.umd.js'],
        'flatpickr': ['dist/flatpickr.min.js', 'dist/flatpickr.min.css', 'dist/themes/dark.css', 'dist/l10n/zh.js'],
    }
    assets = {}
    for name, members in files.items():
        version, digest = PACKAGES[name]
        local = Path(__file__).resolve().parents[1] / 'node_modules' / name
        info = local / 'package.json'
        if info.is_file() and json.loads(info.read_text('utf8'))['version'] == version:
            data = {key: (local / key).read_bytes() for key in members}
        else:
            archive = cache / '_cacache/content-v2/sha512' / digest[:2] / digest[2:4] / digest[4:]
            assert archive.is_file(), f'缺少本机离线依赖 {name}@{version}，请核对项目 node_modules 或 npm 缓存'
            raw = archive.read_bytes()
            assert sha512(raw).hexdigest() == digest
            with tarfile.open(fileobj=BytesIO(raw), mode='r:gz') as tar:
                data = {key: tar.extractfile('package/' + key).read() for key in members}
        for key, payload in data.items():
            head = name if name == 'flatpickr' else f'{name}@{version}'
            path = head + '/' + key
            if key == 'dist/flatpickr.min.js':
                path = 'flatpickr'
            if key == 'dist/chart.umd.js':
                path = head + '/dist/chart.umd.min.js'
            mime = {'.js': 'application/javascript', '.css': 'text/css',
                    '.woff': 'font/woff', '.woff2': 'font/woff2'}[Path(key).suffix]
            assets['/npm/' + path] = (mime, payload)
    return assets


def order_id(i):
    return f'T-{i:03}'


def way(i):
    return f'{i + 1:024}'


def prepare(db):
    """合成 54 笔单包、1 笔三包、1 笔未推仓订单，启用项目真实履约表。"""
    for table in ('oms_shipment_fulfillments', 'oms_shipments', 'oms_fulfillments',
                  'oms_warehouse_user_permissions'):
        db.execute('DROP TABLE ' + table)
    up_001(db)
    up_005(db)
    up_006(db)
    up_020(db)
    for column in ('delivery_confirmed INTEGER DEFAULT 0', 'carrier_status_at TEXT', 'meta_data TEXT',
                   'shipping_lines TEXT', 'date_modified TEXT', 'date_created_gmt TEXT', 'shipping_total TEXT'):
        db.execute('ALTER TABLE orders ADD COLUMN ' + column)
    db.executescript("""
        UPDATE users SET can_view_shipping=1,role='viewer' WHERE id=8;
        CREATE TABLE "phase1b.submissions"(order_id TEXT,status TEXT,created_at TEXT,tracking_number TEXT);
        INSERT INTO "phase1b.submissions" VALUES('MULTI','unknown_outcome','2026-12-18 03:00:00',NULL);
    """)
    for i in range(54):
        seed(db, order_id(i), number=f'T-{i}', tracking_number=way(i), shipped_at=OLD, date_created=OLD)
    seed(db, 'MULTI', number=LONG_NUMBER, tracking_number=FIRST, shipped_at=OLD, date_created=OLD,
         carrier_status='returned', carrier_status_at=OLD)
    seed(db, 'waiting', status='processing', tracking_number=None, warehouse_id=None, shipped_at=None,
         date_created=(NOW - timedelta(hours=25)).isoformat())
    for oid, numbers in ((order_id(0), [way(0)]), (order_id(1), [way(1)]), ('MULTI', [FIRST, SECOND, OTHER])):
        db.execute('INSERT INTO oms_order_fulfillment_state(order_id,revision) VALUES(?,1)', (oid,))
        db.execute("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
                      VALUES(?,?,11,'shipped',?)""", (oid, oid, oid))
        for n in numbers:
            db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,shipped_at)
                          VALUES(?,?,?,'shipped',?)""", (n, oid, n, OLD))
            db.execute('INSERT INTO oms_shipment_fulfillments(shipment_id,fulfillment_id) VALUES(?,?)', (n, oid))
    db.commit()


def snapshot(db):
    return {
        'orders': {row[0]: list(row[1:]) for row in db.execute(
            """SELECT id,status,delivery_confirmed,is_undelivered,is_problem_return,carrier_status,
                      carrier_status_at FROM orders ORDER BY id""")},
        'parcels': dict(db.execute('SELECT tracking_number,status FROM oms_shipments')),
        'events': dict(db.execute('SELECT shipment_id,normalized_status FROM oms_tracking_events')),
        'jobs': db.execute('SELECT count(*) FROM oms_integration_jobs').fetchone()[0],
    }


@contextmanager
def serve(app):
    # Chromium 会并发预连静态资源，单连接服务可能被尚未发出请求的套接字阻塞。
    server = make_server('127.0.0.1', 0, app, threaded=True)
    thread = Thread(target=server.serve_forever, daemon=True)
    try:
        thread.start()
        yield f'http://127.0.0.1:{server.server_port}'
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=5)
        assert not thread.is_alive()


def measure(page, viewport, stage, folder, audit):
    result = page.evaluate("""() => ({
        width: innerWidth, height: innerHeight, scrollWidth: document.documentElement.scrollWidth,
        buttons: Math.max(...Array.from(document.querySelectorAll('#shippingReview .btn'),
                        node => node.getBoundingClientRect().right)),
        rows: document.querySelectorAll('#srList details').length
    })""")
    assert (result['width'], result['height']) == viewport
    assert result['scrollWidth'] <= result['width'] and result['buttons'] <= result['width']
    audit['layout'][stage] = result
    page.screenshot(path=folder / f'shipping-{viewport[0]}-{stage}.png')


def open_review(browser, origin, website, uid, viewport, assets, audit):
    context = browser.new_context(viewport=dict(zip(('width', 'height'), viewport)), locale='zh-CN',
                                  service_workers='block', accept_downloads=True)
    client = login(website, uid)
    cookie = client.get_cookie(website.app.config['SESSION_COOKIE_NAME'])
    context.add_cookies([{'name': cookie.key, 'value': cookie.value, 'url': origin}])
    page = context.new_page()
    page.set_default_timeout(10000)

    def dispatch(route):
        url = urlsplit(route.request.url)
        if route.request.url.startswith(origin + '/'):
            return route.continue_()
        if url.scheme == 'https' and url.netloc == 'cdn.jsdelivr.net' and url.path in assets:
            mime, data = assets[url.path]
            return route.fulfill(body=data, content_type=mime, headers={'Access-Control-Allow-Origin': '*'})
        audit['unexpected'].append(route.request.url)
        return route.abort()

    def observe(response):
        url = urlsplit(response.url)
        if url.path.startswith(API):
            audit.setdefault('responses', []).append([uid, response.request.method, url.path, response.status])
        if response.status >= 400:
            audit['unexpected'].append([url.path, response.status])
        if url.path in ('/static/js/shipping_review.js', '/static/css/shipping_review.css'):
            audit['resources'].append([uid, url.path, response.status])

    context.route('**/*', dispatch)
    page.on('pageerror', lambda error: audit['unexpected'].append(str(error)))
    page.on('response', observe)
    with page.expect_response(lambda r: urlsplit(r.url).path == API) as listing:
        response = page.goto(origin + PAGE)
    assert response.status == 200 and response.headers['cache-control'] == 'no-store'
    data = listing.value.json()
    expect(page.locator('#srList details').first).to_be_visible()
    expect(page.locator('#srList')).to_have_attribute('aria-busy', 'false')
    for path in ('/static/js/shipping_review.js', '/static/css/shipping_review.css'):
        assert [uid, path, 200] in audit['resources']
    nav = page.locator('nav a[href="/shipping/review"]')
    if viewport[0] < 992:
        page.locator('.navbar-toggler').click()
        expect(page.locator('#navbarNav.collapse.show')).to_be_visible()
    expect(nav).to_be_visible()
    nav.scroll_into_view_if_needed()
    expect(page.locator('#shippingReview a[href="/shipping"]')).to_have_count(1)
    expect(page.locator('#srExport')).to_be_visible()
    return page, data


def close_menu(page, width):
    if width < 992:
        page.locator('.navbar-toggler').click()
        expect(page.locator('#navbarNav')).to_be_hidden()


def refresh_after(page, action):
    with page.expect_response(lambda r: urlsplit(r.url).path == API and r.request.method == 'GET') as response:
        action()
    assert response.value.status == 200
    data = response.value.json()
    expect(page.locator('#srList')).to_have_attribute('aria-busy', 'false')
    expect(page.locator('#srList details')).to_have_count(len(data['orders']))
    assert sum(data['summary'].values()) == data['total_exceptions']
    return data


def expand(page):
    page.locator('#srList summary').first.click()
    detail = page.locator('#srList details[open]')
    expect(detail).to_contain_text('内部 ID · MULTI')
    expect(detail.locator('code')).to_have_count(3)
    expect(detail).to_contain_text(OTHER)
    assert detail.locator('li').count() >= 2
    assert detail.locator('a').get_attribute('href') == '/shipping?search=' + quote(LONG_NUMBER, safe="~!*'()")
    return detail


def filters_and_export(page, viewport, folder, audit):
    listing = refresh_after(page, lambda: page.locator('#srSize').select_option('10'))
    assert (listing['per_page'], listing['page'], len(listing['orders'])) == (10, 1, 10)
    for bucket, count in [('unpushed_blocked', 1), ('pushed_stuck', 0), ('in_transit_overdue', 54),
                          ('conflict_or_return', 1), ('all', 56)]:
        card = page.locator(f'button[data-bucket="{bucket}"]')
        data = refresh_after(page, card.click)
        assert data['total'] == count
        expect(card).to_have_attribute('aria-pressed', 'true')
        if bucket in ('unpushed_blocked', 'pushed_stuck'):
            expect(page.locator('#srProbe')).to_be_disabled()
    filters = dict(site=SITE, country='PL', manager='甲', warehouse_id='11', days='7', q='T-')
    for key, value in filters.items():
        field = page.locator(f'#srForm [name="{key}"]')
        if key in ('days', 'q'):
            field.fill(value)
        else:
            field.select_option(value)
    data = refresh_after(page, page.locator('#srForm button').first.click)
    assert data['total'] == 54 and len(data['orders']) == 10
    expect(page.locator('#srStatus')).to_contain_text('当前筛选 54 笔')
    with page.expect_download() as download:
        page.locator('#srExport').click()
    url = urlsplit(download.value.url)
    assert url.path == API + '/export.csv'
    params = parse_qs(url.query)
    assert all(params[k] == [v] for k, v in filters.items())
    payload = download.value.path().read_bytes()
    assert payload.startswith(b'\xef\xbb\xbf')
    rows = list(csv.DictReader(StringIO(payload.decode('utf-8-sig'))))
    assert [row['内部订单ID'] for row in rows] == [order_id(i) for i in range(54)]
    assert rows[0]['运单号'] == "'" + way(0)
    audit['export'] = dict(filters=filters, rows=len(rows))
    measure(page, viewport, '筛选', folder, audit)
    return refresh_after(page, page.locator('#srReset').click)


def probe(page, orders, expected_ids, calls, audit):
    """同步捕获页面真实 POST 以及收到结局之后的下一次 GET。"""
    assert [r['order_id'] for r in orders if r['probe_eligible']][:20] == expected_ids
    start = len(calls)
    with page.expect_response(lambda r: urlsplit(r.url).path == PROBE) as status:
        updated = refresh_after(page, page.locator('#srProbe').click)
    response = status.value
    req = response.request
    assert response.status == 200 and req.method == 'POST'
    assert req.headers['x-csrf-token'] == page.locator('#shippingReview').get_attribute('data-csrf')
    assert req.post_data_json == {'order_ids': expected_ids}
    body = response.json()
    assert [row['order_id'] for row in body['results']] == expected_ids
    expected = [num for oid in expected_ids for num in (
        [FIRST, SECOND] if oid == 'MULTI' else [way(int(oid[2:]))])]
    batch = calls[start:]
    assert [rec['url'] for rec in batch] == [SHIPX + value for value in expected]
    for rec in batch:
        assert re.fullmatch(re.escape(SHIPX) + '[0-9]{24}', rec['url'])
        assert rec['allow_redirects'] is False and 0 < rec['timeout'] <= 8
    assert body['probed'] == len(expected)
    audit['probes'].append(dict(ids=expected_ids, response=body, refresh_count=updated['total']))
    return body, updated


def check_scope_and_privacy(db, website, browser, origin, viewport, assets, folder, audit, provider):
    """用受限账号复查共享票、仓库暂缓、隐私、转义查重、时长、补发和自提柜。"""
    way, extra = '4' * 24, '5' * 24
    provider.update({way: 'delivered', extra: 'returned_to_sender'})
    db.executescript("""
        UPDATE users SET can_ship=1 WHERE id=7;
        INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view) VALUES(7,1,1);
        CREATE TABLE "phase1b.customer_holds"(hold_key TEXT,hold_until TEXT,released INTEGER);
        CREATE TABLE "phase1b.all_prefixes"(site_id INTEGER,prefix TEXT);
        INSERT INTO "phase1b.all_prefixes" VALUES(2,'yy');
        INSERT INTO "phase1b.customer_holds" VALUES('yyw999','2026-12-23',0);
    """)

    def add(oid, tracking=None, **params):
        values = dict(number=oid, tracking_number=tracking, warehouse_id=1, date_created=OLD, shipped_at=None)
        seed(db, oid, **(values | params))

    recent = (NOW - timedelta(hours=1)).isoformat()
    add('R2-shared', way)
    add('R2-outside', site='b', warehouse_id=11, meta_data=r'[{"key":"_tracking_number","value":"\u006dm77"}]',
        date_created=(NOW - timedelta(hours=2500)).isoformat())
    for oid, wh in [('R2-shared', 1), ('R2-outside', 11)]:
        db.execute('INSERT INTO oms_order_fulfillment_state(order_id,revision) VALUES(?,1)', (oid,))
        db.execute("""INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
                      VALUES(?,?,?,'shipped',?)""", (oid, oid, wh, oid))
    db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,shipped_at)
                  VALUES('shared','R2-shared',?,'shipped',?)""", (way, OLD))
    db.execute("INSERT INTO oms_shipment_fulfillments(shipment_id,fulfillment_id) VALUES('shared','R2-outside')")
    add('R2-gated', '2' * 24, warehouse_id=None, number='w999')
    add('R2-phone', '+48555666777', billing=json.dumps({'phone': '0048 555 666 777'}), carrier_status='attention')
    add('R2-unicode', 'Mm77', date_created=recent)
    add('R2-age', 'old-one', date_modified=(NOW - timedelta(hours=126)).isoformat(), shipped_at=recent)
    add('R2-split', 'original', carrier_status='attention')
    for oid, ticket in [('R2-phone', extra), ('R2-split', 'replacement')]:
        db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,status,is_reship)
                      VALUES(?,1,?,?,?,'shipped',1)""", (oid, SITE, ticket, recent))
    for oid, method in [('R2-absent', 'InPost Paczkomaty'), ('R2-valid', 'InPost Paczkomaty'), ('R2-dpd', 'DPD Pickup Locker')]:
        add(oid, status='processing', date_created=recent, shipping_lines=json.dumps([{'method_title': method}]),
            shipping=json.dumps({'_paczkomat_id': 'WAW04A'} if oid == 'R2-valid' else {}))
    db.commit()
    before = snapshot(db)
    page, _ = open_review(browser, origin, website, 7, viewport, assets, audit)
    close_menu(page, viewport[0])
    page.locator('#srForm [name="q"]').fill('R2-')
    data = refresh_after(page, page.locator('#srForm button').first.click)
    rows = {r['order_id']: r for r in data['orders']}
    assert set(rows) == {'R2-shared', 'R2-phone', 'R2-unicode', 'R2-age', 'R2-split', 'R2-absent'}
    assert rows['R2-age']['wait_hours'] == 126
    assert rows['R2-absent']['reasons'][0]['code'] == 'missing_locker'
    assert rows['R2-unicode']['reasons'][0]['evidence'] == shipping_review.RESTRICTED
    assert rows['R2-split']['primary_bucket'] == shipping_review.TRANSIT
    phone = page.locator('details').filter(has=page.get_by_text('#R2-phone', exact=True))
    phone.locator('summary').click()
    expect(phone.locator('code')).to_have_count(2)
    expect(phone).to_contain_text('联系方式已隐藏')
    expect(phone).to_contain_text(extra)
    measure(page, viewport, '联系方式', folder, audit)
    with page.expect_download() as download:
        page.locator('#srExport').click()
    exported = download.value.path().read_bytes().decode('utf-8-sig')
    assert '联系方式已隐藏' in exported and extra in exported
    with page.expect_response(lambda r: urlsplit(r.url).path == PROBE) as response:
        fresh = refresh_after(page, page.locator('#srProbe').click)
    result = response.value.json()
    ids = response.value.request.post_data_json['order_ids']
    assert ids == ['R2-shared', 'R2-phone']
    assert result['probed'] == 2 and result['persisted'] == 0
    assert [r['skip_reason'] for r in result['results']] == ['ownership_unverified', 'multi_parcel']
    assert [r['url'] for r in audit['http'][27:]] == [SHIPX + way, SHIPX + extra]
    assert all(not r['allow_redirects'] and 0 < r['timeout'] <= 8 for r in audit['http'][27:])
    shared = page.locator('details').filter(has=page.get_by_text('#R2-shared', exact=True))
    shared.locator('summary').click()
    expect(shared).to_contain_text('即时探测 已妥投')
    expect(shared).to_contain_text('运单归属待核实')
    phone.locator('summary').click()
    expect(phone).to_contain_text('联系方式已隐藏')
    expect(phone).to_contain_text('即时探测 已退回')
    expect(page.locator('#srStatus')).to_contain_text('已探测 2 票，更新 0 笔，未写入 2 笔')
    for text in (str(data), exported, str(result), str(fresh), page.locator('#srList').inner_text()):
        assert not any(secret in text for secret in ('555666777', 'R2-outside', 'R2-gated', 'b.invalid'))
    assert snapshot(db) == before and not audit['unexpected']
    audit['scope'] = dict(orders=list(rows), ids=ids, probe=result, before=before, after=snapshot(db))
    measure(page, viewport, '共享票', folder, audit)

    # 单独触发一次真实的本地事件写入中断，回到页面核对即时结果、摘要、刷新和旧缓存。
    ticket = '8' * 24
    assert ticket not in provider
    provider[ticket] = 'delivered'
    add('R3-fault', ticket, carrier_status='attention', carrier_status_at=OLD)
    db.executescript("""
        INSERT INTO oms_order_fulfillment_state(order_id,revision) VALUES('R3-fault',1);
        INSERT INTO oms_fulfillments(id,order_id,warehouse_id,status,idempotency_key)
            VALUES('fault','R3-fault',1,'shipped','fault');
        CREATE TRIGGER refuse_event BEFORE INSERT ON oms_domain_events
            BEGIN SELECT RAISE(ABORT,'合成中断'); END;
    """)
    db.execute("""INSERT INTO oms_shipments(id,fulfillment_id,tracking_number,status,shipped_at)
                  VALUES('fault','fault',?,'shipped',?)""", (ticket, OLD))
    db.commit()
    original = snapshot(db)
    page.locator('#srForm [name="q"]').fill(ticket)
    filtered = refresh_after(page, page.locator('#srForm button').first.click)
    assert [r['order_id'] for r in filtered['orders']] == ['R3-fault']
    with page.expect_response(lambda r: urlsplit(r.url).path == PROBE) as status:
        refreshed = refresh_after(page, page.locator('#srProbe').click)
    response = status.value.json()
    assert status.value.request.post_data_json == {'order_ids': ['R3-fault']}
    assert response['persisted'] == 0 and response['probed'] == 1
    assert response['results'][0]['skip_reason'] == 'bridge_unavailable'
    assert audit['http'][29:] == [dict(url=SHIPX + ticket, allow_redirects=False, timeout=8)]
    assert refreshed['orders'] == filtered['orders'] and snapshot(db) == original
    detail = page.locator('details').filter(has=page.get_by_text('#R3-fault', exact=True))
    detail.locator('summary').click()
    expect(detail).to_contain_text('即时探测 已妥投')
    expect(detail).to_contain_text('包裹同步未完成')
    expect(page.locator('#srStatus')).to_contain_text('已探测 1 票，更新 0 笔，未写入 1 笔')
    assert not audit['unexpected']
    audit['fault'] = dict(probe=response, before=original, after=snapshot(db))
    measure(page, viewport, '桥接回滚', folder, audit)

    # 同一联系栏的两个号码分别误入日志，逐票展开、下载、探测和刷新均须只显示安全值。
    primary, other = '555832174', '555183264'
    valid = '010203' * 4
    assert valid not in provider
    provider[valid] = 'delivered'
    add('R4-display', valid, carrier_status='attention',
        billing=json.dumps({'phone': '+48 555 832 174 wew. 4 / 0048 555-183-264 ext. 12'}))
    for number in (primary, other):
        db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,status)
                      VALUES('R4-display',1,?,?,?,'shipped')""", (SITE, number, OLD))
    db.commit()
    before = snapshot(db)
    page.locator('#srForm [name="q"]').fill('R4-display')
    listed = refresh_after(page, page.locator('#srForm button').first.click)
    assert listed['total'] == 1 and listed['orders'][0]['tracking_numbers'].count('（联系方式已隐藏）') == 2
    display = page.locator('#srList details')
    display.locator('summary').click()
    expect(display.locator('code')).to_have_count(3)
    expect(display).to_contain_text(valid)
    expanded = display.inner_text()
    measure(page, viewport, '分机与并列号码', folder, audit)
    with page.expect_download() as download:
        page.locator('#srExport').click()
    exported = download.value.path().read_bytes().decode('utf-8-sig')
    assert "'" + valid in exported and exported.count('联系方式已隐藏') == 2
    expect(page.locator('#srProbe')).to_be_enabled()
    with page.expect_response(lambda r: urlsplit(r.url).path == PROBE) as status:
        fresh = refresh_after(page, page.locator('#srProbe').click)
    result = status.value.json()
    assert status.value.request.post_data_json == {'order_ids': ['R4-display']}
    assert result['persisted'] == 0 and result['probed'] == 1
    assert result['results'][0]['skip_reason'] == 'multi_parcel' and before == snapshot(db)
    assert audit['http'][30:] == [dict(url=SHIPX + valid, allow_redirects=False, timeout=8)]
    display.locator('summary').click()
    expect(display).to_contain_text('即时探测 已妥投')
    expect(display.locator('code').filter(has_text='联系方式已隐藏')).to_have_count(2)
    expect(page.locator('#srStatus')).to_contain_text('已探测 1 票，更新 0 笔，未写入 1 笔')
    texts = (str(listed), expanded, exported, str(result), str(fresh), display.inner_text())
    assert all(primary not in text and other not in text for text in texts)
    assert all(row[-1] == 200 for row in audit['responses']) and not audit['unexpected']
    audit['contacts'] = dict(masked=2, outputs=len(texts), persisted=result['persisted'], probed=result['probed'])
    measure(page, viewport, '分机探测后', folder, audit)

    # 误填号码分别来自订单和日志。两地址及元数据都非空，不能依赖缺列时的保守隐藏。
    local = ('555273861', '555438192', '555706283', '555914376')
    ticket, short, alpha = '000023456789012345678901', '983710246', 'PL-917362845'
    assert ticket not in provider
    provider[ticket] = 'delivered'
    add('R5-display', '0048' + local[0], carrier_status='attention',
        billing=json.dumps({'phone': '555/273/861 wew. 17'}),
        shipping=json.dumps({'phone': '+48 (0) 555 438 192'}),
        meta_data=json.dumps([{'key': '_billing_phone', 'value': '555 706 283 ' + local[3]}]))
    for number in (ticket, short, alpha, *('+48' + n for n in local[1:])):
        db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,status)
                      VALUES('R5-display',1,?,?,?,'shipped')""", (SITE, number, OLD))
    db.commit()
    before = snapshot(db)
    page.locator('#srForm [name="q"]').fill('R5-display')
    rows = refresh_after(page, page.locator('#srForm button').first.click)
    leaks = []

    def verify_display(data, stage):
        assert data['total'] == 1 and data['orders'][0]['order_id'] == 'R5-display'
        display.locator('summary').click()
        numbers = display.locator('code')
        expect(numbers).to_have_count(7)
        numbers.last.scroll_into_view_if_needed()
        with page.expect_download() as download:
            page.locator('#srExport').click()
        csv_data = download.value.path().read_bytes()
        assert csv_data.startswith(b'\xef\xbb\xbf')
        text = csv_data.decode('utf-8-sig')
        outputs = (str(data), str(data['orders'][0]['reasons']), display.inner_text(), text)
        exposed = [any(n in part for n in local) for part in outputs]
        leaks.extend(exposed)
        assert all(all(n in part for n in (ticket, short, alpha)) for part in (outputs[0], outputs[2], text))
        assert "'" + ticket in text
        # 先核对文本，再留图。修前对照也不在截图中保留误填内容。
        if not any(exposed):
            assert all(part.count('联系方式已隐藏') == 4 for part in (outputs[0], outputs[2], text))
            measure(page, viewport, stage, folder, audit)

    verify_display(rows, '国际格式展开')
    with page.expect_response(lambda r: urlsplit(r.url).path == PROBE) as status:
        fresh = refresh_after(page, page.locator('#srProbe').click)
    assert status.value.request.post_data_json == {'order_ids': ['R5-display']}
    result = status.value.json()
    leaks.append(any(n in str(result) for n in local))
    assert result['probed'] == 1 and result['persisted'] == 0 and before == snapshot(db)
    assert result['results'][0]['skip_reason'] == 'multi_parcel'
    assert [p['tracking_number'] for p in result['results'][0]['parcel_results']] == [ticket]
    assert audit['http'][31:] == [dict(url=SHIPX + ticket, allow_redirects=False, timeout=8)]
    verify_display(fresh, '国际格式探测后')
    audit['international'] = dict(exposed=leaks, probed=result['probed'], persisted=result['persisted'])
    print('国际格式双视口', viewport, '列表/证据/展开/导出、探测、刷新后四项泄露', leaks)
    assert not any(leaks)
    expect(display).to_contain_text('即时探测 已妥投')
    expect(display.locator('code').filter(has_text='联系方式已隐藏')).to_have_count(4)
    expect(page.locator('#srStatus')).to_contain_text('已探测 1 票，更新 0 笔，未写入 1 笔')
    assert all(row[-1] == 200 for row in audit['responses']) and not audit['unexpected']
    page.context.close()


@pytest.mark.parametrize('viewport', [(1440, 900), (390, 844)], ids=['desktop-1440x900', 'mobile-390x844'])
def test_inpost_page_outcomes(viewport, offline_assets, tmp_path):
    """每个视口新建库和会话，用同一批次同时证明单包联动、多包不写和页外隔离。"""
    calls = []
    audit = dict(layout={}, probes=[], http=calls, unexpected=[], resources=[])
    provider = {FIRST: 'delivered', SECOND: 'returned_to_sender',
                way(0): 'delivered', way(1): 'rejected_by_receiver'}

    def external_get(url, **kwargs):
        calls.append(dict(url=url, allow_redirects=kwargs.get('allow_redirects'), timeout=kwargs.get('timeout')))
        raw = provider.get(url.rsplit('/', 1)[-1], 'in_transit')
        response = carrier_tracking.requests.Response()
        response.status_code = 200
        response._content = json.dumps({'status': raw, 'tracking_details': [{'status': raw}]}).encode()
        return response

    width, _ = viewport
    with sqlite_lab() as (website, db), patch.object(shipping_review, 'now_utc', return_value=NOW), \
            patch.object(carrier_tracking.requests, 'get', side_effect=external_get):
        prepare(db)
        before = audit['before'] = snapshot(db)
        assert before['jobs'] == 0 and not before['events']
        assert len(before['orders']) == 56
        with serve(website.app) as origin, sync_playwright() as pw:
            browser = pw.chromium.launch(headless=True, args=[
                '--disable-background-networking', '--disable-sync', '--disable-component-update',
                '--no-first-run', '--no-proxy-server', '--host-resolver-rules=MAP * ~NOTFOUND, EXCLUDE 127.0.0.1',
            ])
            try:
                page, data = open_review(browser, origin, website, 1, viewport, offline_assets, audit)
                assert data['can_probe_inpost'] and data['total_exceptions'] == 56
                expect(page.locator('#shippingReview a[href="/cz02-reconciliation"]')).to_have_count(1)
                expect(page.locator('#srProbe')).to_be_enabled()
                measure(page, viewport, '导航', tmp_path, audit)
                close_menu(page, width)
                expect(page.locator('#srList details')).to_have_count(50)
                measure(page, viewport, '明细', tmp_path, audit)
                expand(page)
                measure(page, viewport, '展开', tmp_path, audit)

                second = refresh_after(page, page.locator('#srNext').click)
                expect(page.locator('#srPage')).to_contain_text('第 2')
                assert second['page'] == 2 and len(second['orders']) == 6
                assert not calls
                last_ids = [order_id(i) for i in range(48, 54)]
                body, fresh = probe(page, second['orders'], last_ids, calls, audit)
                assert body['persisted'] == 6 and fresh['page'] == 2
                expect(page.locator('#srStatus')).to_contain_text('已探测 6 票，更新 6 笔，未写入 0 笔')
                middle = audit['second_page'] = snapshot(db)
                assert {k for k, v in middle['orders'].items() if v != before['orders'][k]} == set(last_ids)
                assert not middle['events'] and middle['parcels'] == before['parcels']
                current = filters_and_export(page, viewport, tmp_path, audit)
                assert current['page'] == 1 and len(current['orders']) == 50
                ids = ['MULTI'] + [order_id(i) for i in range(19)]
                result, updated = probe(page, current['orders'], ids, calls, audit)
                assert result['persisted'] == 19 and updated['total'] == 55 and updated['page'] == 1
                assert updated['summary']['conflict_or_return'] == 2
                expect(page.locator('#srStatus')).to_contain_text('已探测 21 票，更新 19 笔，未写入 1 笔')
                multi = result['results'][0]
                assert multi['persisted'] is False and multi['skip_reason'] == 'multi_parcel'
                assert multi['parcel_results'] == [
                    {'tracking_number': FIRST, 'outcome': 'delivered', 'ok': True},
                    {'tracking_number': SECOND, 'outcome': 'returned', 'ok': True},
                ]
                assert all(row['persisted'] is True for row in result['results'][1:])
                refreshed = {row['order_id']: row for row in updated['orders']}
                assert order_id(0) not in refreshed and refreshed[order_id(1)]['carrier_status'] == 'returned'
                assert any(r['code'] == 'returned' for r in refreshed[order_id(1)]['reasons'])
                expect(page.get_by_text('#T-0', exact=True)).to_have_count(0)
                expect(page.locator('summary').filter(has=page.get_by_text('#T-1', exact=True))).to_contain_text('已退回')
                detail = expand(page)
                expect(detail).to_contain_text(FIRST + ' · 即时探测 已妥投')
                expect(detail).to_contain_text(SECOND + ' · 即时探测 已退回')
                expect(detail).to_contain_text('多包裹订单，未修改整单物流状态')
                measure(page, viewport, '刷新', tmp_path, audit)

                after = audit['after'] = snapshot(db)
                assert after['orders']['MULTI'] == before['orders']['MULTI']
                for oid, original in before['orders'].items():
                    row = after['orders'][oid]
                    assert row[:4] == original[:4]
                    if oid in ids[1:] + last_ids:
                        status = {order_id(0): 'delivered', order_id(1): 'returned'}.get(oid, 'in_transit')
                        assert row[4:] == [status, OBSERVED]
                    else:
                        assert row == original
                assert after['events'] == {way(0): 'delivered', way(1): 'returned'}
                assert db.execute('SELECT COUNT(*) FROM oms_tracking_events').fetchone()[0] == 2
                assert after['parcels'] == {**before['parcels'], **after['events']}
                assert after['jobs'] == 0
                toolbar = login(website).get('/shipping')
                assert toolbar.status_code == 200 and toolbar.text.count('href="/shipping/review"') >= 2
                page.context.close()

                reader, result = open_review(browser, origin, website, 8, viewport, offline_assets, audit)
                close_menu(reader, width)
                assert not result['can_probe_inpost']
                expect(reader.locator('#srProbe')).to_have_count(0)
                expect(reader.locator('#shippingReview a[href="/cz02-reconciliation"]')).to_have_count(0)
                measure(reader, viewport, '只读', tmp_path, audit)
                assert snapshot(db) == after and len(calls) == 27
                assert not audit['unexpected']
                reader.context.close()
                check_scope_and_privacy(db, website, browser, origin, viewport, offline_assets, tmp_path, audit, provider)
            finally:
                browser.close()
                (tmp_path / f'shipping-{width}.json').write_text(json.dumps(audit, ensure_ascii=False, indent=2), 'utf8')
    print('视口', viewport, '测量', audit['layout'], '模拟承运商请求', len(calls), '后台任务', after['jobs'])
