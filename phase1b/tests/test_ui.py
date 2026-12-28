"""真实模板和 Flask 接口驱动，浏览器所有请求由本地路由接管。"""

import os
from contextlib import closing
from pathlib import Path
from urllib.parse import urlsplit

import pytest
from playwright.sync_api import expect, sync_playwright
from fulfillment_common import get_conn
from fulfillment_service import plan_order


def offline_routes(page, client, assets, errors):
    paths = {
        'bootstrap@5.3.2/dist/css/bootstrap.min.css': 'css/bootstrap.min.css',
        'bootstrap@5.3.2/dist/js/bootstrap.bundle.min.js': 'js/bootstrap.bundle.min.js',
        'chart.js@4.4.1/dist/chart.umd.min.js': 'chart.js-4.4.1/dist/chart.umd.js',
        'flatpickr': 'flatpickr-4.6.13/dist/flatpickr.min.js',
    }

    def route(handler):
        req = handler.request
        loc = urlsplit(req.url)
        if loc.hostname == 'cdn.jsdelivr.net':
            key = loc.path.removeprefix('/npm/')
            path = paths.get(
                key,
                key.replace('flatpickr/', 'flatpickr-4.6.13/').replace(
                    'bootstrap-icons@1.11.1/', 'bootstrap-icons-1.11.1/'
                ),
            )
            dest = (assets / path).resolve()
            if assets in dest.parents and dest.is_file():
                return handler.fulfill(path=str(dest))
            return handler.abort()
        if loc.hostname != '127.0.0.1':
            return handler.abort()
        if loc.path in ('/shipping', '/api/shipping/pending', '/inventory/stock',
                        '/api/inv/stock', '/api/inv/overview') or loc.path.startswith(
            ('/static/', '/api/shipping/cz02/')
        ):
            response = client.open(
                loc.path + ('?' + loc.query if loc.query else ''),
                method=req.method,
                json=req.post_data_json if req.post_data else None,
            )
            if response.status_code >= 400:
                errors.append((loc.path, response.status_code))
            return handler.fulfill(
                status=response.status_code, body=response.get_data(), content_type=response.content_type
            )
        return handler.fulfill(json={})

    page.route('**/*', route)


@pytest.mark.parametrize('width,height', [(1440, 900), (390, 844)])
def test_shipping_page(width, height, db, client, seed, provider, queue, run_worker, record):
    assets = Path(os.environ['CZ02_ASSETS']).resolve()
    assert (assets / 'js/bootstrap.bundle.min.js').is_file()
    index = 5000 if width > 400 else 6000
    ids = [
        seed(
            index + i,
            minutes=15 if i == 1 else 125 + i,
            locker='NEW989M' if i == 2 else '',
            sku='旧仓' if i == 3 else '40K-BOI',
        )
        for i in range(6)
    ]
    provider.insert(f'strefa{index+4}', str(index + 4).zfill(24))
    provider.insert(f'strefa{index+5}', str(index + 5).zfill(24))
    assert queue([ids[5]]).status_code == 200
    errors = []
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        page = browser.new_page(viewport=dict(width=width, height=height), locale='zh-CN')
        page.set_default_timeout(6500)
        page.on('pageerror', lambda error: errors.append(str(error)))
        offline_routes(page, client(), assets, errors)
        page.goto('http://127.0.0.1/shipping', wait_until='load')

        def panel(i):
            return page.locator(f'[data-oid="{ids[i]}"]')

        def shot(label):
            if os.environ.get('CZ02_EVIDENCE'):
                page.screenshot(path=str(Path(os.environ['CZ02_EVIDENCE']) / f'{width}-{label}.png'))

        try:
            expect(page.locator('#czBar')).to_be_visible()
            expect(panel(5)).to_contain_text('已推捷克02仓')
            expect(panel(5).locator('.cz-copy')).to_have_text(str(index + 5).zfill(24))
            expect(panel(5).locator('[data-cz=preview]')).to_be_disabled()
            expect(panel(5).locator('xpath=ancestor::tr').locator('button.ship-action')).to_be_disabled()
            page.locator('#czFilter').select_option('waiting')
            expect(panel(0)).to_have_count(0)
            panel(5).scroll_into_view_if_needed()
            shot('waiting')
            page.locator('#czFilter').select_option('')
            panel(0).locator('[data-cz=preview]').click()
            expect(page.locator('#czBody')).to_contain_text('可立即推送（1 笔）')
            page.locator('#czClose').click()
            for i in range(5):
                panel(i).locator('.cz-choice').check()
            page.locator('#czBatch').click()
            expect(page.locator('#czBody section')).to_have_count(4)
            expect(page.locator('#czBody')).to_contain_text('改选推荐柜号（2 笔）')
            expect(page.locator('#czBody')).to_contain_text('拦截不可推送（1 笔）')
            expect(page.locator('#czBody')).to_contain_text('远端已存在将直接认领（1 笔）')
            expect(page.locator('#czSubmit')).to_be_disabled()
            expect(page.locator(f'input[data-select="{ids[1]}"]')).not_to_be_checked()
            assert page.locator('#czDialog').evaluate(
                '(d)=>d.scrollWidth <= d.clientWidth && d.offsetHeight <= innerHeight'
            )
            shot('preview')
            page.locator('[data-fix]').select_option(index=1)
            expect(page.locator('[data-undo]')).to_be_visible()
            page.locator(f'input[data-select="{ids[1]}"]').check()
            page.locator('#czReviewed').check()
            expect(page.locator('#czSubmit')).to_be_enabled()
            page.locator('#czSubmit').click()
            expect(page.locator('#czBody progress')).to_be_visible()
            expect(page.locator('#czTitle')).to_contain_text('1/4')
            # 模拟本机在提交后抢先录入，执行器只能认领。
            for i in (0, 1, 2):
                provider.insert(f'strefa{index+i}', str(index + i).zfill(24))
            for _ in range(3):
                assert run_worker()
            expect(page.locator('#czTitle')).to_contain_text('4/4', timeout=10000)
            assert not provider.creates
            expect(page.locator('#czBody')).to_contain_text(str(index + 1).zfill(24))
            shot('progress')
            page.locator('#czClose').click()
            expect(panel(0)).to_contain_text('待打包出库')
            db.execute("UPDATE phase1b.submissions SET status='unknown_outcome' WHERE order_id=%s", (ids[0],))
            assert record(ids[1], str(index + 1).zfill(24)) == 'inserted'
            db.execute(
                "UPDATE phase1b.woo_backfill_jobs SET status='backfill_failed' WHERE order_id=%s", (ids[1],)
            )
            page.reload(wait_until='load')
            page.locator('#czFilter').select_option('issue')
            expect(panel(0)).to_contain_text('待回读核实')
            expect(panel(1)).to_contain_text('源站回填失败')
            panel(1).evaluate("node => node.scrollIntoView({block:'center', behavior:'instant'})")
            expect(panel(1).locator('[data-cz=retry]')).to_be_in_viewport()
            expect(panel(0).locator('[data-cz=reread]')).to_be_in_viewport()
            shot('issue')
            panel(0).locator('[data-cz=reread]').click()
            expect(panel(0)).to_have_count(0)
            page.once('dialog', lambda d: d.accept())
            panel(1).locator('[data-cz=retry]').click()
            expect(panel(1)).to_contain_text('等待回填')
            db.execute(
                "UPDATE phase1b.woo_backfill_jobs SET next_attempt_at=now()+interval '1 day' WHERE order_id=%s",
                (ids[1],),
            )
            assert not errors, errors
        except BaseException:
            print('浏览器异常', errors, page.locator('#czError').text_content())
            shot('failure')
            raise
        finally:
            browser.close()


@pytest.mark.parametrize('width,height', [(1440, 900), (390, 844)])
def test_select_all_on_pending_page(width, height, client, seed, provider):
    """按真实模板和分页筛选，只把当前可选的订单交给预检。"""
    oid = seed(17100 if width > 400 else 17101)
    user = client()
    sample = next(o for o in user.get('/api/shipping/pending').json if o['id'] == oid)
    orders = [dict(sample, id=f'2-{18000+i}', number=str(18000+i), cz02=sample['cz02'].copy()) for i in range(160)]
    orders[0]['has_shortage'] = True
    orders[1]['manual_review'] = True
    orders[2]['cz02']['status'] = 'submitted'
    orders[3]['cz02']['ready'] = False
    orders[4]['cz02']['warehouse_id'] = 12
    orders[5]['cz02']['web_push_enabled'] = False
    orders[6].pop('cz02')
    orders[7]['cz02']['status'] = 'blocked'
    errors, previews = [], []

    def preview(route):
        previews.append(route.request.post_data_json['order_ids'])
        route.fulfill(json=dict(rows=[], payload_hash='测试'))

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        page = browser.new_page(viewport=dict(width=width, height=height), locale='zh-CN')
        page.set_default_timeout(6500)
        page.on('pageerror', lambda error: errors.append(str(error)))
        offline_routes(page, user, Path(os.environ['CZ02_ASSETS']).resolve(), errors)
        # 模拟浏览器仍缓存着没有全选功能的旧地址，页面必须加载新版脚本。
        page.route('**/static/js/shipping_cz02.js', lambda route: route.fulfill(
            content_type='application/javascript', body='const Cz02 = {reset() {}, filter: rows => rows, row: () => ""};'
        ))
        page.route('**/api/shipping/pending?*', lambda route: route.fulfill(json=orders))
        page.route('**/api/shipping/cz02/preview', preview)
        master = page.get_by_role('checkbox', name='全选本页')
        batch = page.locator('#czBatch')
        count = page.locator('#czCount')
        checked = page.locator('#pendingOrdersBody .cz-choice:checked')
        pages = page.locator('#pendingPageButtons')

        try:
            page.goto('http://127.0.0.1/shipping')
            expect(master).to_be_enabled()
            expect(batch).to_be_disabled()
            page.locator('.cz-choice').first.check()
            expect(master).to_have_js_property('indeterminate', True)
            page.locator('.cz-select-page').click()
            expect(master).to_be_checked()
            expect(checked).to_have_count(43)
            expect(count).to_have_text('已选 43 笔')
            expect(batch).to_be_enabled()
            bar = page.locator('#czBar')
            assert bar.evaluate('(el) => el.scrollWidth <= el.clientWidth && el.getBoundingClientRect().right <= innerWidth')
            if os.environ.get('CZ02_EVIDENCE'):
                bar.screenshot(path=str(Path(os.environ['CZ02_EVIDENCE']) / f'{width}-全选本页.png'))
            pages.get_by_text('2', exact=True).click()
            expect(master).not_to_be_checked()
            expect(master).to_have_js_property('indeterminate', False)
            expect(checked).to_have_count(0)
            master.check()
            expect(count).to_have_text('已选 93 笔（本页 50 笔）')
            master.uncheck()
            expect(count).to_have_text('已选 43 笔（本页 0 笔）')
            pages.get_by_text('1', exact=True).click()
            expect(master).to_be_checked()
            expect(checked).to_have_count(43)
            page.locator('.cz-choice').last.uncheck()
            expect(master).to_have_js_property('indeterminate', True)
            assert not previews
            batch.click()
            expect(page.locator('#czBody section')).to_have_count(4)
            assert previews == [[o['id'] for o in orders[7:49]]]
            page.locator('#czClose').click()
            page.locator('#czFilter').select_option('waiting')
            expect(master).to_be_disabled()
            expect(master).not_to_be_checked()
            expect(batch).to_be_disabled()
            expect(count).to_have_text('已选 0 笔')

            page.locator('#czFilter').select_option('')
            for number in ('1', '2', '3'):
                pages.get_by_text(number, exact=True).click()
                master.check()
            pages.get_by_text('4', exact=True).click()
            master.click()
            expect(page.locator('#czNotice')).to_contain_text('最多推送 150 笔')
            expect(master).not_to_be_checked()
            expect(master).to_have_js_property('indeterminate', False)
            expect(checked).to_have_count(0)
            expect(count).to_have_text('已选 143 笔（本页 0 笔）')
            for i in range(8):
                page.locator('.cz-choice').nth(i).click()
            master.click()
            expect(master).to_have_js_property('indeterminate', True)
            expect(count).to_have_text('已选 150 笔（本页 7 笔）')
            expect(checked).to_have_count(7)
            page.locator('#pendingProductFilter').fill('不存在的测试商品')
            page.locator('#applyPendingProductBtn').click()
            expect(page.locator('#pendingOrdersBody')).to_contain_text('没有符合')
            expect(master).to_be_disabled()
            expect(batch).to_be_disabled()
            expect(count).to_have_text('已选 0 笔')
            assert not provider.reads and not provider.creates and not errors, errors
        finally:
            browser.close()


@pytest.mark.parametrize('width,height', [(1440, 900), (390, 844)])
def test_manual_locker_dialog(width, height, db, client, seed, provider, run_worker):
    index = 15600 if width > 400 else 15610
    oid, other = seed(index), seed(index + 1, locker='NEW999ZZ')
    db.execute("""UPDATE orders SET shipping_lines='[{"method_id":"inpost_paczkomaty:4"}]',
               billing=(billing::jsonb || '{"postcode":"63-200"}'::jsonb)::text,
               customer_note='Proszę wysłać do paczkomatu JRC01M, dziękuję!' WHERE id=%s""", (oid,))
    db.execute("UPDATE orders SET billing=(billing::jsonb - 'postcode')::text WHERE id=%s", (other,))
    errors = []
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        page = browser.new_page(viewport=dict(width=width, height=height), locale='zh-CN')
        page.set_default_timeout(7500)
        page.on('pageerror', lambda error: errors.append(str(error)))
        offline_routes(page, client(), Path(os.environ['CZ02_ASSETS']).resolve(), errors)
        dialog = page.locator('#czDialog')
        button = dialog.locator('[data-use]')
        field = dialog.locator(f'[data-code="{oid}"]')
        submit = dialog.locator('#czSubmit')

        def shot(label):
            for box in (dialog, dialog.locator('#czBody')):
                assert box.evaluate('(d) => d.scrollWidth <= d.clientWidth && d.offsetHeight <= innerHeight')
            if os.environ.get('CZ02_EVIDENCE'):
                dialog.screenshot(path=str(Path(os.environ['CZ02_EVIDENCE']) / f'{width}-{label}.png'))

        try:
            page.goto('http://127.0.0.1/shipping')
            page.locator(f'[data-oid="{oid}"] [data-cz=preview]').click()
            expect(dialog.locator('[data-note-code]')).to_contain_text('填入 JRC01M')
            expect(dialog.locator('[data-fix] option')).to_have_count(5)
            expect(field).to_be_hidden()
            expect(submit).to_be_disabled()
            dialog.locator('[data-fix]').select_option('manual')
            expect(field).to_be_focused()
            field.fill('ZZ999X')
            expect(dialog.locator('.cz-manual small')).to_contain_text('不在白名单')
            expect(button).to_be_disabled()
            shot('柜号不在白名单')
            dialog.locator('[data-note-code]').click()
            expect(field).to_have_value('JRC01M')
            expect(button).to_be_enabled()
            expect(dialog.locator('.cz-manual small')).to_contain_text('63-200 Jarocin')
            field.fill('JRC01M!')
            expect(button).to_be_disabled()
            field.fill('  jrc01m  ')
            expect(button).to_be_enabled()
            expect(dialog.locator('.cz-manual small')).to_contain_text('在白名单中')
            assert not provider.reads and not provider.creates
            shot('手输柜号校验')
            button.click()
            expect(dialog.locator('[data-undo]')).to_be_visible()
            expect(dialog.locator('[data-select]')).not_to_be_checked()
            expect(dialog).to_contain_text('白名单柜址')
            dialog.locator('[data-undo]').click()
            expect(field).to_have_value('  jrc01m  ')
            expect(button).to_be_enabled()
            expect(submit).to_be_disabled()
            dialog.locator('#czClose').click()

            for key in (oid, other):
                page.locator(f'[data-oid="{key}"] .cz-choice').check()
            page.locator('#czBatch').click()
            expect(field).to_be_hidden()
            second = dialog.locator(f'[data-code="{other}"]')
            expect(second).to_be_visible()
            second.fill('pop-waw640')
            expect(second.locator('..').locator('[data-use]')).to_be_enabled()
            dialog.locator('[data-note-code]').click()
            first_use = field.locator('..').locator('[data-use]')
            expect(first_use).to_be_enabled()
            first_use.click()
            expect(dialog.locator('[data-undo]')).to_be_visible()
            expect(second).to_have_value('pop-waw640')
            expect(second.locator('..').locator('[data-use]')).to_be_enabled()
            expect(dialog.locator('[data-select]')).to_have_count(1)
            dialog.locator('#czReviewed').check()
            expect(submit).to_be_disabled()
            dialog.locator(f'[data-select="{oid}"]').check()
            expect(submit).to_be_enabled()
            shot('手输柜号复核')
            submit.click()
            expect(dialog.locator('progress')).to_be_visible()
            assert run_worker()
            expect(dialog.locator('#czTitle')).to_contain_text('1/1', timeout=10000)
            assert len(provider.creates) == 1 and provider.creates[0]['polandParcelLocker'] == 'JRC01M'
            assert not db.execute('SELECT FROM phase1b.submissions WHERE order_id=%s', (other,)).fetchone()
            assert not errors, errors
        finally:
            browser.close()


@pytest.mark.parametrize('width,height', [(1440, 900), (390, 844)])
def test_stock_pages(width, height, db, client, seed, stock_http):
    assets = Path(os.environ['CZ02_ASSETS']).resolve()
    oid = seed(9401 if width > 400 else 9402, sku='9K-SW', minutes=1)
    with closing(get_conn()) as conn:
        assert plan_order(conn, oid)['aggregate_status'] == 'stock_shortage'
    db.execute("UPDATE users SET can_view_inventory=true WHERE id=2")
    db.execute("INSERT INTO warehouses(id,code,name,country) VALUES(911,'OTHER','其他仓','CZ') ON CONFLICT DO NOTHING")
    errors = []
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        page = browser.new_page(viewport=dict(width=width, height=height), locale='zh-CN')
        page.set_default_timeout(7000)
        page.on('pageerror', lambda error: errors.append(str(error)))
        offline_routes(page, client(), assets, errors)
        bar = page.locator('#czBar')
        button = page.locator('#czStockSync')
        status = page.locator('#czStockStatus')
        notice = page.locator('#czNotice')

        def layout(label):
            expect(button).to_be_enabled()
            assert bar.evaluate('''bar => bar.scrollWidth <= bar.clientWidth &&
                bar.getBoundingClientRect().right <= innerWidth && bar.getBoundingClientRect().left >= 0 &&
                document.documentElement.scrollWidth <= innerWidth''')
            if os.environ.get('CZ02_EVIDENCE'):
                bar.screenshot(path=str(Path(os.environ['CZ02_EVIDENCE']) / f'{width}-{label}.png'))

        try:
            page.goto('http://127.0.0.1/shipping')
            expect(page.locator('#czBatch + #czStockSync')).to_have_text('🔄 同步捷克仓库存')
            expect(status).to_contain_text('46 分钟前更新')
            expect(page.locator('#czStockStatus.text-warning')).to_be_visible()
            panel = page.locator(f'[data-oid="{oid}"]')
            expect(panel.locator('[data-cz=preview]')).to_be_disabled()
            expect(panel.locator('xpath=ancestor::tr')).to_contain_text('缺货')
            layout('发货同步前')
            with page.expect_response('**/api/shipping/pending?*'):
                button.click()
            expect(notice).to_contain_text('已自动恢复 1 笔缺货订单')
            expect(status).to_contain_text('刚刚更新（1 款有货 / 5,990 支）')
            expect(panel.locator('[data-cz=preview]')).to_be_enabled()
            expect(panel.locator('xpath=ancestor::tr')).not_to_contain_text('缺货')
            layout('发货同步后')

            page.goto('http://127.0.0.1/inventory/stock')
            expect(status).to_contain_text('5,990 支')
            expect(page.locator('#overviewCards')).to_contain_text('5995 / 5990')
            expect(page.locator('#stockTbody')).to_contain_text('5990')
            page.locator('#stockWh').select_option('911')
            expect(bar).to_be_hidden()
            page.locator('#stockWh').select_option('11')
            expect(bar).to_be_visible()
            button.click()
            expect(notice).to_contain_text('1 分钟内刚同步过')
            stock_http.assert_called_once()
            layout('台账冷却')
            stock_http.return_value.json.return_value['datas'][0].update(quantity=125, available_quantity=120)
            db.execute("""UPDATE oms_external_stock SET synced_at=to_char(clock_timestamp() AT TIME ZONE 'UTC'
                        - interval '60 seconds','YYYY-MM-DD HH24:MI:SS') WHERE warehouse_id=11""")
            with page.expect_response('**/api/inv/overview'), page.expect_response('**/api/inv/stock?*'):
                button.click()
            expect(status).to_contain_text('1 款有货 / 120 支')
            expect(page.locator('#overviewCards')).to_contain_text('125 / 120')
            expect(page.locator('#stockTbody')).to_contain_text('120')
            expect(page.locator('#stockWh')).to_have_value('11')
            assert stock_http.call_count == 2
            layout('台账同步后')
            assert not errors, errors
        finally:
            browser.close()
            db.execute("UPDATE users SET can_view_inventory=false WHERE id=2")
