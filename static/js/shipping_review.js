(() => {
    'use strict';
    const root = document.getElementById('shippingReview');
    const byId = id => document.getElementById('sr' + id);
    const form = byId('Form'), list = byId('List'), status = byId('Status');
    const probe = byId('Probe'), download = byId('Export'), size = byId('Size');
    const api = '/api/shipping/review';
    const cards = root.querySelectorAll('button[data-bucket]');
    const params = new URLSearchParams(location.search);
    let page = Number(params.get('page') || 1), bucket = params.get('bucket') || 'all';
    let batch = [], busy = false, pages = 1;
    const recent = new Map();
    const names = {
        unknown: '暂无物流结局', delivered: '已妥投', returned: '已退回', attention: '需关注',
        in_transit: '运输中', blocked: '阻塞', queued: '排队中', submitting: '推仓中',
        submitted: '已推仓', outbound: '已出库', unknown_outcome: '推仓结果未知',
        pending: '等待回填', running: '回填中', pending_sync: '待同步', backfill_failed: '回填失败',
        synced: '已同步', already_synced: '此前已同步', skipped_terminal_status: '终态跳过'
    };
    function el(tag, text, className) {
        const node = document.createElement(tag);
        if (text != null) node.textContent = text;
        if (className) node.className = className;
        return node;
    }
    function option(select, value, title) {
        const node = el('option', title);
        node.value = value;
        select.append(node);
    }
    if (params.has('per_page') && !Array.from(size.options).some(o => o.value === params.get('per_page'))) {
        option(size, params.get('per_page'), params.get('per_page'));
    }
    size.value = params.get('per_page') || '50';
    function choices(key, values) {
        const select = form.elements[key];
        const value = params.get(key) || '';
        select.replaceChildren(select.options[0]);
        for (const [id, title] of values) option(select, id, title);
        if (value && !Array.from(select.options).some(o => o.value === value)) option(select, value, '当前筛选');
        select.value = value;
    }
    function options(data) {
        choices('site', data.sites.map(s => [s.url, s.domain]));
        choices('country', data.countries.map(v => [v, v]));
        choices('manager', data.managers.map(v => [v, v]));
        choices('warehouse_id', [['unassigned', '未分仓'], ...data.warehouses.map(w => [w.id, w.name])]);
        form.elements.days.value = params.get('days') || 14;
        form.elements.q.value = params.get('q') || '';
    }
    const states = array => array.map(v => names[v] || '待核对').join('、') || '暂无记录';
    const time = value => value ? new Date(value).toLocaleString('zh-CN', {
        timeZone: 'Asia/Shanghai', hour12: false, dateStyle: 'short', timeStyle: 'short'
    }) : '—';
    function column(first, second) {
        const node = el('span', null, 'sr-col');
        node.append(el('strong', first), el('small', second));
        return node;
    }
    function order(row) {
        const item = el('details'), head = el('summary');
        const title = column(row.reasons[0].title, row.reasons.length + ' 项原因');
        title.dataset.bucket = row.primary_bucket;
        head.append(column('#' + row.number, row.site + ' · ' + (row.country || '—')),
            column(row.warehouses.join('、') || '未分仓', row.manager || '未指定负责人'),
            title, column(names[row.carrier_status], row.tracking_numbers.length + ' 个运单'),
            column(row.wait_hours + ' h', '已等待'));
        const details = el('div', null, 'sr-detail'), info = el('div'), reasons = el('ul');
        info.append(el('p', '内部 ID · ' + row.order_id),
            el('p', [row.shipping_method, row.payment, row.total + ' ' + row.currency].join(' · ')),
            el('p', '推仓 · ' + states(row.push_status) + '　回填 · ' + states(row.backfill_status)),
            el('p', '下单 ' + time(row.date_created) + '　推仓 ' + time(row.pushed_at) +
                '　出库 ' + time(row.shipped_at) + '（北京时间）'));
        const latest = recent.get(row.order_id);
        row.tracking_numbers.forEach((number, index) => {
            const result = latest?.parcel_results.find(p => p.tracking_number === number);
            const detail = result ? ' · 即时探测 ' + (names[result.outcome] || '未取得结果') : '';
            info.append(el('code', '包裹 ' + (index + 1) + ' · ' + number + detail));
        });
        if (latest?.skip_reason === 'multi_parcel') info.append(el('small', '多包裹订单，未修改整单物流状态'));
        if (latest?.skip_reason === 'bridge_unavailable') info.append(el('small', '包裹同步未完成，仅显示即时结果，未写入物流状态'));
        if (latest?.skip_reason === 'ownership_unverified') info.append(el('small', '运单归属待核实，仅显示即时结果，未写入物流状态'));
        const link = el('a', '前往发货页核销 ↗');
        link.href = '/shipping?search=' + encodeURIComponent(row.number);
        info.append(link);
        for (const reason of row.reasons) {
            const li = el('li');
            li.append(el('strong', reason.title), el('p', reason.evidence), el('div', reason.action));
            reasons.append(li);
        }
        details.append(info, reasons);
        item.append(head, details);
        return item;
    }
    function lock(value) {
        busy = value;
        list.setAttribute('aria-busy', String(value));
        for (const field of [...form.elements, ...cards, size]) field.disabled = value;
        byId('Prev').disabled = value || page <= 1;
        byId('Next').disabled = value || page >= pages;
        if (probe) probe.disabled = value || !batch.length;
        download.classList.toggle('disabled', value || !download.hasAttribute('href'));
        download.setAttribute('aria-disabled', String(value || !download.hasAttribute('href')));
    }
    async function get(url, init = {}) {
        const response = await fetch(url, { ...init, cache: 'no-store' });
        if (!response.ok) throw new Error(response.status === 403 || response.status === 401
            ? '权限已变化，请重新登录核实。' : '操作未完成，请核对筛选条件或稍后重试。');
        return response.json();
    }
    async function refresh(note = '') {
        lock(true);
        batch = [];
        download.removeAttribute('href');
        status.textContent = '正在核对…';
        params.set('bucket', bucket);
        params.set('page', page);
        params.set('per_page', size.value);
        try {
            const data = await get(api + '?' + params);
            pages = Math.max(1, Math.ceil(data.total / data.per_page));
            if (page > pages) {
                page = pages;
                return await refresh(note);
            }
            options(data.filters);
            byId('All').textContent = '全部异常 ' + data.total_exceptions;
            for (const card of cards) {
                card.setAttribute('aria-pressed', String(card.dataset.bucket === bucket));
                if (card.dataset.bucket !== 'all') card.querySelector('strong').textContent = data.summary[card.dataset.bucket];
            }
            list.replaceChildren(...data.orders.map(order));
            if (!data.orders.length) list.append(el('p', '当前筛选范围内没有异常订单。'));
            byId('Page').textContent = '第 ' + page + ' / ' + pages + ' 页';
            download.href = api + '/export.csv?' + params;
            if (probe) {
                probe.hidden = byId('Limit').hidden = !data.can_probe_inpost;
                if (data.can_probe_inpost) batch = data.orders.filter(r => r.probe_eligible).slice(0, 20).map(r => r.order_id);
                probe.title = '本次将探测本页 ' + batch.length + ' 笔合格订单';
            }
            status.textContent = note + ' 当前筛选 ' + data.total + ' 笔';
            history.replaceState(null, '', '?' + params);
        } catch (error) {
            list.replaceChildren();
            recent.clear();
            byId('All').textContent = '全部异常';
            for (const card of cards) {
                if (card.dataset.bucket !== 'all') card.querySelector('strong').textContent = '—';
            }
            for (const select of form.querySelectorAll('select')) select.replaceChildren(select.options[0]);
            if (probe) probe.hidden = byId('Limit').hidden = true;
            byId('Page').textContent = '';
            status.textContent = error.message;
        } finally {
            lock(false);
        }
    }
    function firstPage() {
        page = 1;
        refresh();
    }
    form.addEventListener('submit', event => {
        event.preventDefault();
        if (busy) return;
        for (const [key, value] of new FormData(form)) {
            if (value.trim()) params.set(key, value);
            else params.delete(key);
        }
        firstPage();
    });
    byId('Reset').onclick = () => {
        for (const key of Array.from(params.keys())) params.delete(key);
        bucket = 'all';
        size.value = '50';
        firstPage();
    };
    for (const card of cards) card.onclick = () => {
        bucket = bucket === card.dataset.bucket ? 'all' : card.dataset.bucket;
        firstPage();
    };
    byId('Prev').onclick = () => { page--; refresh(); };
    byId('Next').onclick = () => { page++; refresh(); };
    size.onchange = firstPage;
    if (probe) probe.onclick = async () => {
        if (busy || !batch.length) return;
        lock(true);
        status.textContent = '正在探测本页 ' + batch.length + ' 笔订单…';
        try {
            const data = await get(api + '/probe-inpost', {
                method: 'POST', headers: { 'Content-Type': 'application/json', 'X-CSRF-Token': root.dataset.csrf },
                body: JSON.stringify({ order_ids: batch })
            });
            recent.clear();
            for (const row of data.results) recent.set(row.order_id, row);
            await refresh('已探测 ' + data.probed + ' 票，更新 ' + data.persisted + ' 笔，未写入 ' +
                (data.results.length - data.persisted) + ' 笔。');
        } catch (error) {
            await refresh(error.message);
        }
    };
    refresh();
})();
