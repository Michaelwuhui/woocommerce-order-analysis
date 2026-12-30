"""运行 python -m phase1c.verify_browser。隔离 Chromium 离线请求直接交给合成 Flask 测试客户端。"""
from urllib.parse import urlsplit

from playwright.sync_api import expect, sync_playwright
from phase1c.lab import API, MONTH, PAGE, WAY, check_partial_cost, csrf, login, partial_cost_order, seed, sqlite_lab
from phase1c.migration import DEFAULT

BASE = 'http://127.0.0.1:17881'


def verify():
    with sqlite_lab() as (website, db), sync_playwright() as pw:
        seed(db)
        seed(db, 'b-2', site='b', is_undelivered=1, tracking_number='9' * 24)
        seed(db, 'a-3', lines=[dict(id=2, name='无映射', sku='X' * 80, quantity=1)])
        client = login(website)
        browser = pw.chromium.launch(headless=True, args=[
            '--disable-background-networking', '--disable-component-update', '--disable-sync',
            '--no-proxy-server', '--host-resolver-rules=MAP * ~NOTFOUND'])
        try:
            context = browser.new_context(offline=True, service_workers='block')
            writes = []

            def serve(route):
                request = route.request
                url = urlsplit(request.url)
                if not request.url.startswith(BASE + '/'):
                    return route.abort()
                path = url.path
                if path not in (PAGE, API, API + '/rules', '/settings', '/api/exchange-rates/auto-config') \
                        and not path.startswith('/static/'):
                    return route.fulfill(status=200, json=[])
                if request.method != 'GET':
                    writes.append((request.method, path))
                    assert path in (API + '/rules', '/api/exchange-rates/auto-config')
                response = client.open(path + '?' + url.query, method=request.method, data=request.post_data_buffer,
                                       content_type=request.headers.get('content-type'),
                                       headers={'X-Rec-CSRF': request.headers.get('x-rec-csrf', '')})
                try:
                    return route.fulfill(status=response.status_code, body=response.get_data(),
                                         content_type=response.content_type)
                finally:
                    response.close()

            context.route('**/*', serve)
            page = context.new_page()
            page.set_default_timeout(5000)
            errors = []
            page.on('pageerror', lambda err: errors.append(str(err)))
            for width in (1440, 390):
                page.set_viewport_size(dict(width=width, height=900))
                page.goto(BASE + PAGE + '?month=' + MONTH)
                expect(page.locator('#state')).to_contain_text('共 3 单')
                expect(page.locator('#cards')).to_contain_text('17.20')
                order = page.locator('[data-order="2-1"]')
                order.locator('summary').click()
                expect(order.locator('.ticket')).to_be_visible()
                expect(order.locator('.ticket')).to_contain_text(WAY)
                expect(order).to_contain_text('122.00')
                page.select_option('[name=site]', '2')
                expect(page.locator('#state')).to_contain_text('共 2 单')
                page.select_option('[name=status]', 'incomplete')
                expect(page.locator('#state')).to_contain_text('共 1 单')
                expect(page.locator('[data-order="a-3"]')).to_contain_text('缺商品映射')
                page.select_option('[name=status]', 'all')
                expect(page.locator('#state')).to_contain_text('共 2 单')
                page.select_option('#filters [name=include_shelving_fee]', 'true')
                expect(page.locator('#cards')).to_contain_text('118.00')
                expect(page.locator('#csv')).to_have_attribute('href', API + '/export.csv' + urlsplit(page.url)._replace(
                    scheme='', netloc='', path='').geturl())
                page.select_option('#filters [name=include_shelving_fee]', 'false')
                expect(page.locator('#cards')).to_contain_text('122.00')
                order.locator('summary').click()
                expect(order.locator('.ticket')).to_be_visible()
                page.locator('#rules > summary').click()
                expect(page.locator('#versions')).to_contain_text('2026-12-01')
                widths = page.evaluate("""() => [innerWidth,document.documentElement.scrollWidth,
                    document.body.scrollWidth,document.querySelector('#cz02').getBoundingClientRect().width]""")
                assert widths[0] == width and max(widths[1:]) <= width, widths
                assert not errors, errors
                print('视口 / 文档 / 正文 / 对账区', widths, '运单、展开、站点、待补筛选、上架切换通过')
            page.fill('#ruleForm [name=effective_date]', '2027-02-01')
            page.fill('#ruleForm [name=operation_eur]', '3.25')
            page.locator('#ruleForm [type=submit]').click()
            expect(page.locator('#saveState')).to_contain_text('已保存')
            page.get_by_text('编辑最新版本').click()
            page.fill('#ruleForm [name=operation_eur]', '3.35')
            page.locator('#ruleForm [type=submit]').click()
            expect(page.locator('#versions')).to_contain_text('3.35')
            assert not errors, errors
            page.goto(BASE + '/settings')
            check = page.locator('#wiseIncludeEUR')
            expect(check).to_be_checked()
            for state in (False, True):
                check.set_checked(state)
                with page.expect_response(BASE + '/api/exchange-rates/auto-config') as pending:
                    page.locator('#saveWiseAutoConfigBtn').click()
                assert pending.value.ok
                page.reload()
                expect(check).to_be_checked(checked=state)
                for field in ('#wiseAutoRateCurrencies', '#wiseSyncCurrencies'):
                    assert ('EUR' in page.input_value(field)) == state
            assert writes == [('POST', API + '/rules'), ('PUT', API + '/rules'),
                              ('POST', '/api/exchange-rates/auto-config'), ('POST', '/api/exchange-rates/auto-config')]
            print('费率新增编辑、EUR 取消与恢复、自动与手动字段回读通过，外部网络禁用')
            rule = dict(DEFAULT, destination_country='HU', effective_date='2026-12-20')
            assert client.post(API + '/rules', json=rule, headers=csrf(client)).status_code == 200
            seed(db, 'hu-1', shipping='{"country":"HU"}')
            db.execute("""INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,shipped_at,is_reship,status)
                VALUES('hu-1',1,'https://a.invalid',?,'2026-12-21',1,'shipped')""", ('8' * 24,))
            db.commit()
            for width in (1440, 390):
                page.set_viewport_size(dict(width=width, height=900))
                page.goto(BASE + PAGE + '?month=' + MONTH + '&destination_country=HU')
                expect(page.locator('#state')).to_contain_text('共 1 单')
                for title, value in [('操作 EUR', '2.50'), ('派送 EUR', '3.90'), ('履约 EUR', '8.50')]:
                    expect(page.locator('#known > span').filter(has_text=title).locator('b')).to_have_text(value)
                order = page.locator('[data-order="hu-1"]')
                order.locator('summary').click()
                expect(order.locator('.ticket')).to_have_count(2)
                expect(order).to_contain_text('2026-12-19 缺有效履约费率')
                expect(order).to_contain_text('已知履约 8.50 EUR')
                expect(page.locator('#skus td').last).to_have_text('—')
                expect(page.locator('#cards .metric').filter(has_text='核实毛利 CNY').locator('strong')).to_have_text('—')
                assert page.evaluate('document.documentElement.scrollWidth') == width and not errors
                print(width, '原票缺费率、补发已知分项和整单待补显示通过')
            db.execute("UPDATE exchange_rates SET rate_to_cny=1.75 WHERE currency='PLN'")
            db.execute("UPDATE exchange_rates SET rate_to_cny=7.75 WHERE currency='EUR'")
            partial_cost_order(db)
            for width in (1440, 390):
                page.set_viewport_size(dict(width=width, height=900))
                page.goto(BASE + PAGE + '?month=' + MONTH + '&site=3&status=incomplete')
                expect(page.locator('#state')).to_contain_text('共 1 单')
                order = page.locator('[data-order="partial"]')
                order.locator('summary').click()
                expect(order).to_contain_text('已知采购 3.85 CNY')
                expect(page.locator('#known > span').filter(has_text='已知采购').locator('b')).to_have_text('3.85')
                expect(page.locator('#skus td:nth-child(6)')).to_have_text(['1.93', '1.92', '—'])
                expect(page.locator('#skus td:last-child')).to_have_text(['—', '—', '—'])
                assert page.evaluate('document.documentElement.scrollWidth') == width and not errors
                print(width, '按单已知采购 3.85、SKU 尾差、缺失行和毛利留空通过')
            check_partial_cost(db, client)
            page.reload()
            expect(page.locator('#state')).to_contain_text('共 0 单')
            page.select_option('[name=status]', 'normal')
            expect(page.locator('[data-order="partial"]')).to_contain_text('36.85')
            assert not errors
            context.close()
        finally:
            browser.close()


if __name__ == '__main__':
    verify()
