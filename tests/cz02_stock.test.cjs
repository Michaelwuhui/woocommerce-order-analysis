const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const script = name => fs.readFileSync(path.join(__dirname, '..', 'static', 'js', name), 'utf8');

function setup() {
    const classes = new Set();
    const elements = {
        czStockSync: {textContent: '🔄 同步捷克仓库存'},
        czStockStatus: {classList: {toggle: (name, on) => on ? classes.add(name) : classes.delete(name)}},
        czNotice: {}, czBar: {hidden: false},
    };
    const requests = [];
    let loads = 0;
    const context = vm.createContext({
        document: {getElementById: id => elements[id], addEventListener() {}},
        setInterval: fn => { context.read = fn; },
        fetch: (url, options) => new Promise((resolve, reject) => {
            requests.push({url, options, reject, reply: (data, ok = true) => resolve({ok, json: async () => data})});
        }),
        loadOrders: () => { loads++; },
    });
    vm.runInContext(script('cz02_stock.js') + '\n' + script('shipping_cz02.js'), context);
    return {...elements, requests, classes, loads: () => loads, read: context.read,
        reset: country => vm.runInContext('Cz02', context).reset(country)};
}

const next = () => new Promise(resolve => setImmediate(resolve));
const snapshot = {seconds_since_sync: 480, last_synced_at: '2026-12-23T01:00:00Z',
    in_stock_skus: 79, available_units: 5990};

test('仅有查看权限时展示库存，切换非波兰市场后暂停状态查询', async () => {
    const page = setup();
    const {requests, czStockStatus, classes} = page;
    assert.equal(requests[0].url, '/api/shipping/cz02/stock-status');
    requests[0].reply(snapshot);
    await next();
    assert.equal(czStockStatus.textContent, '捷克仓库存：8 分钟前更新（79 款有货 / 5,990 支）');
    assert.ok(!classes.has('text-warning'));
    page.reset('HU');
    await page.read();
    assert.equal(page.czBar.hidden, true);
    assert.equal(requests.length, 1);
    page.reset('PL');
    requests[1].reply({...snapshot, seconds_since_sync: 2701});
    await next();
    assert.ok(classes.has('text-warning'));
    const read = page.read();
    requests[2].reply({last_synced_at: null, seconds_since_sync: null});
    await read;
    assert.equal(czStockStatus.textContent, '捷克仓库存：尚未同步');
});

test('同步中禁止连点，较早的查询回包不会覆盖新库存，冷却仍刷新列表', async () => {
    const {czStockSync, czStockStatus, czNotice, requests, loads} = setup();
    const first = czStockSync.onclick();
    await czStockSync.onclick();
    assert.equal(czStockSync.disabled, true);
    assert.equal(czStockSync.textContent, '同步中…');
    assert.equal(requests.length, 2);
    assert.equal(requests[1].url, '/api/shipping/cz02/sync-stock');
    assert.equal(requests[1].options.method, 'POST');
    requests[1].reply({...snapshot, seconds_since_sync: 0, message: '已自动恢复 1 笔缺货订单'});
    await first;
    requests[0].reply(snapshot);
    await next();
    assert.equal(czStockSync.disabled, false);
    assert.equal(czStockSync.textContent, '🔄 同步捷克仓库存');
    assert.match(czStockStatus.textContent, /刚刚更新/);
    assert.match(czNotice.textContent, /恢复 1 笔/);
    assert.equal(loads(), 1);
    const second = czStockSync.onclick();
    requests[2].reply({...snapshot, throttled: true, seconds_since_sync: 4, message: '1 分钟内刚同步过'});
    await second;
    assert.equal(czNotice.textContent, '1 分钟内刚同步过');
    assert.equal(loads(), 2);
});

test('同步异常时保留上次统计，恢复按钮且不展示底层网络错误', async () => {
    const {czStockSync, czStockStatus, czNotice, requests, loads} = setup();
    requests[0].reply(snapshot);
    await next();
    const first = czStockSync.onclick();
    requests[1].reply({error: '跨速达应答异常'}, false);
    await first;
    assert.equal(czNotice.textContent, '跨速达应答异常');
    const second = czStockSync.onclick();
    requests[2].reject(new TypeError('内部异常信息'));
    await second;
    assert.match(czNotice.textContent, /请刷新页面核对/);
    assert.match(czStockStatus.textContent, /5,990 支/);
    assert.equal(czStockSync.disabled, false);
    assert.equal(loads(), 0);
});

test('同步前发出的旧请求晚到时，台账及概览仍显示最新值', async () => {
    const template = fs.readFileSync(path.join(__dirname, '..', 'templates', 'inv_inventory.html'), 'utf8');
    const elements = {stockWh: {value: '11'}, stockQ: {value: '9K-SW'}, stockNonzero: {checked: true},
        stockTbody: {}, overviewCards: {}};
    const pending = [];
    const context = vm.createContext({
        URLSearchParams, qs: id => elements[id], esc: String,
        fetch: url => new Promise(resolve => pending.push(value => {
            const data = {on_hand: value, available: value};
            resolve({ok: true, json: async () => url.endsWith('/overview') ? data : [data]});
        })),
    });
    vm.runInContext(template.slice(template.indexOf('function invCard'), template.indexOf('async function loadMovements')), context);
    const reload = () => Promise.all([context.loadStock(), context.loadOverview()]);
    const first = reload(), second = reload();
    pending[2](5990);
    pending[3](5990);
    await second;
    pending[0](12);
    pending[1](12);
    await first;
    assert.match(elements.stockTbody.innerHTML, />5990</);
    assert.match(elements.overviewCards.innerHTML, /5990 \/ 5990/);
});
