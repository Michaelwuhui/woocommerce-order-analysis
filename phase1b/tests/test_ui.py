"""真实模板和 Flask 接口驱动，浏览器所有请求由本地路由接管。"""

import os
from pathlib import Path
from urllib.parse import urlsplit

import pytest
from playwright.sync_api import expect, sync_playwright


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
        if loc.path in ('/shipping', '/api/shipping/pending') or loc.path.startswith(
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
