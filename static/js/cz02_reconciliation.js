(() => {
    'use strict';
    const byId = id => document.getElementById(id);
    const show = value => value == null ? '—' : String(value);
    function add(parent, tag, text, cls) {
        const node = document.createElement(tag);
        if (text !== undefined) node.textContent = show(text);
        if (cls) node.className = cls;
        parent.append(node);
        return node;
    }

    // 系统设置继续用已有的保存、补拉接口及币种文本框，允许任意自定义币种。
    const auto = byId('wiseAutoRateCurrencies');
    if (auto) {
        const manual = byId('wiseSyncCurrencies');
        const codes = input => input.value.toUpperCase().split(/[,，\s;；]+/).filter(Boolean);
        const label = document.createElement('label');
        label.className = 'text-white small';
        const check = add(label, 'input');
        check.type = 'checkbox';
        check.id = 'wiseIncludeEUR';
        label.append(' EUR 欧元');
        auto.parentElement.after(label);
        auto.placeholder = 'PLN, AUD, CZK, HUF, EUR';
        if (manual) manual.placeholder = auto.placeholder;
        const reflect = () => { check.checked = codes(auto).includes('EUR'); };
        reflect();
        auto.addEventListener('input', reflect);
        check.addEventListener('change', () => {
            for (const field of [auto, manual].filter(Boolean)) {
                const list = codes(field).filter(code => code !== 'EUR');
                if (check.checked) list.push('EUR');
                field.value = list.join(', ');
            }
        });
    }

    const app = byId('cz02');
    if (!app) return;
    const api = '/api/cz02-reconciliation';
    const labels = JSON.parse(byId('labels').textContent);
    const form = byId('filters');
    const editor = byId('ruleForm');
    const tone = n => n == null || String(n).startsWith('-') ? 'bad' : 'good';
    const percent = n => n == null ? '—' : n + '%';
    const stat = (parent, label, value) => add(add(parent, 'span', label), 'b', value);
    function stats(parent, fields, data) {
        const box = add(parent, 'div', undefined, 'stats');
        for (const [key, title] of Object.entries(fields)) stat(box, title, data[key]);
        return box;
    }
    async function fetchData(url, options) {
        const response = await fetch(url, options);
        const data = await response.json().catch(() => ({}));
        if (!response.ok) throw new Error(data.error || '读取失败，请检查登录状态与权限');
        return data;
    }

    function renderTicket(detail, ticket, cls) {
        const box = add(detail, 'div', undefined, cls);
        add(box, 'b', (ticket.is_reship ? '补发' : '原单') + (ticket.time_confirmed ? '' : ' · 未定日')
            + (ticket.return_pending ? ' · 退件归属待核' : ticket.returned ? ' · 拒收退回' : '')
            + ' · 运单 ' + (ticket.tracking || '—') + ' · 仓单 ' + (ticket.reference || '—'));
        if (ticket.is_problem_return) {
            add(box, 'p', '本票货损 ' + show(ticket.loss_cny) + ' CNY' + (ticket.loss_cny == null ? ' · 待核' : ''));
        }
        const weight = show(ticket.weight_kg) + ' kg · ' + show(ticket.weight_source);
        if (ticket.time_confirmed) {
            add(box, 'p', '定日出库 ' + ticket.shipped_at + ' · ' + ticket.time_source + ' · '
                + show(ticket.quantity) + ' 支 · ' + weight + ' · 费率 ' + show(ticket.effective_date)
                + (ticket.include_shelving_fee ? ' · 含上架' : ' · 不含上架'));
        } else {
            let hint = '缺出库时间，待核实';
            if (ticket.shipped_at) hint = '仅供定位 ' + ticket.shipped_at + ' · ' + ticket.time_source;
            else if (ticket.candidate_dates?.length) {
                hint = (ticket.reliable_candidates ? '出库时间冲突，候选日期 ' : '替代时间冲突，仅供定位 ')
                    + ticket.candidate_dates.join('、');
            }
            add(box, 'p', hint + ' · 原始商品 ' + show(ticket.quantity) + ' 支 · 不计出库票数和支数', 'bad');
            const fees = Object.keys(labels.fees);
            const missing = fees.filter(key => ticket[key] == null);
            let note = '已计入已知履约和分项小计';
            if (ticket.fulfillment_eur == null) {
                note = missing.length === fees.length ? '费用待核，未计入已知履约和分项小计'
                    : missing.map(key => labels.fees[key] + '待核').join('、') + '，仅累计已知分项，未计入已知履约';
            }
            add(box, 'p', weight + ' · ' + note);
        }
        // 跨月待核票可能没有费用字段，缺项和显式空值均显示为横线。
        const fields = {...labels.fees, fulfillment_eur: '小计 EUR'};
        stats(box, fields, Object.fromEntries(Object.keys(fields).map(key => [key, ticket[key] ?? null])));
    }

    function render(data) {
        const t = data.summary;
        const cards = byId('cards');
        cards.replaceChildren();
        for (const [title, value, style] of [
            ['对账订单 / 定日出库票', t.orders + ' / ' + t.parcels],
            ['拒收退回', t.returned], ['待补订单', t.incomplete, t.incomplete ? 'bad' : ''],
            ['已核实订单', t.verified], ['核实毛利 CNY', t.profit_cny, tone(t.profit_cny)],
            ['核实毛利 PLN', t.profit_pln, tone(t.profit_pln)], ['净利率', percent(t.margin_pct)]
        ]) {
            const card = add(cards, 'div', undefined, 'metric');
            add(card, 'small', title);
            add(card, 'strong', value, style);
        }
        const known = byId('known');
        known.replaceChildren();
        stat(known, '缺商品或成本', t.missing_cost);
        stat(known, '缺汇率', t.missing_rate);
        stat(known, '缺费率', t.missing_rule);
        stat(known, '收入 CNY', t.revenue_cny);
        stat(known, '已知采购 CNY', t.known_purchase_cny);
        stat(known, '货损 CNY', t.loss_cny);
        for (const [key, label] of Object.entries(labels.fees)) stat(known, label + ' EUR', t[key]);
        for (const key of ['fulfillment_eur', 'fulfillment_cny', 'fulfillment_pln']) stat(known, labels.totals[key], t[key]);
        const skus = byId('skus');
        skus.replaceChildren();
        for (const sku of data.skus) {
            const row = add(skus, 'tr');
            for (const key of ['sku', 'orders', 'quantity', 'incomplete', 'revenue_cny', 'purchase_cny',
                'loss_cny', 'fulfillment_eur', 'fulfillment_cny', 'profit_cny']) add(row, 'td', sku[key]);
        }
        const orders = byId('orders');
        const expanded = new Set([...orders.querySelectorAll('details[open]')].map(el => el.dataset.order));
        orders.replaceChildren();
        for (const row of data.orders) {
            const detail = add(orders, 'details', undefined, 'order');
            detail.dataset.order = row.order_id;
            detail.open = expanded.has(row.order_id);
            const line = add(add(detail, 'summary'), 'span', undefined, 'line');
            add(line, 'b', '#' + row.number + ' · ' + (row.shipped_at.slice(0, 10) || '出库日待核'));
            add(line, 'span', row.site + ' · ' + row.manager);
            add(line, 'span', (row.return_pending ? '退件归属待核' : row.returned ? '拒收退回' : row.reship_only ? '补发' : '正常履约') +
                (row.incomplete ? ' · 待补' : ''), row.incomplete ? 'bad' : '');
            add(line, 'span', show(row.fulfillment_eur) + ' EUR / ' + row.confirmed_parcel_count + ' 票（定日）');
            add(line, 'b', show(row.profit_cny) + ' CNY · ' + percent(row.margin_pct), tone(row.profit_cny));
            if (row.incomplete) add(detail, 'p', row.reasons.join(' · '), 'bad');
            add(detail, 'p', '原单应收 ' + show(row.total) + ' ' + row.currency + ' · ' + show(row.payment_method)
                + (row.loss_source ? ' · 货损依据 ' + row.loss_source : ''));
            stats(detail, labels.totals, row);
            if (row.purchase_cny == null && row.known_purchase_cny != null) {
                add(detail, 'p', '已知采购 ' + row.known_purchase_cny + ' CNY · 其余商品待补');
            }
            if (row.fulfillment_eur == null && row.known_fulfillment_eur != null) {
                add(detail, 'p', '费用齐全的票已知履约 ' + row.known_fulfillment_eur + ' EUR · '
                    + show(row.known_fulfillment_cny) + ' CNY · ' + show(row.known_fulfillment_pln) + ' PLN');
            }
            // 原逐票列表含仅供定位的包裹。时间冲突的票另列，不重复计入定日出库。
            const undated = row.parcels.filter(ticket => !ticket.time_confirmed).length + row.pending_parcels.length;
            if (undated) {
                add(detail, 'p', '定日出库 ' + row.confirmed_parcel_count + ' 票 · ' + show(row.quantity)
                    + ' 支 · 未定日 ' + undated + ' 票');
            }
            for (const ticket of row.parcels) renderTicket(detail, ticket, 'ticket');
            for (const ticket of row.pending_parcels) renderTicket(detail, ticket, 'panel pending-ticket');
            for (const item of row.items) {
                add(detail, 'p', item.sku + ' · ' + item.name + ' · 本月出库 ' + show(item.dispatched_units) + ' 支 · 采购单价 '
                    + show(item.unit_price) + ' ' + item.cost_currency + ' · 生效 ' + show(item.cost_date)
                    + ' · 消耗 ' + show(item.purchase_cny) + ' CNY');
            }
            add(detail, 'p', '兑 CNY　' + Object.entries(row.rates).map(([code, r]) =>
                code + ' ' + show(r.rate) + '（' + r.source + ' ' + show(r.month) + '）').join('　'));
        }
        if (!data.orders.length) add(orders, 'p', '筛选范围内没有出库记录');
    }

    let sequence = 0;
    async function refresh() {
        const token = ++sequence;
        byId('files').hidden = byId('result').hidden = true;
        if (!form.reportValidity()) return;
        const query = '?' + new URLSearchParams(new FormData(form));
        byId('state').textContent = '正在核对出库记录…';
        try {
            const data = await fetchData(api + query);
            if (token !== sequence) return;
            render(data);
            for (const fmt of ['csv', 'xlsx']) byId(fmt).href = api + '/export.' + fmt + query;
            byId('files').hidden = byId('result').hidden = false;
            byId('state').textContent = data.filters.month + ' · ' + data.filters.destination_country + ' · 共 ' + data.summary.orders + ' 单';
            history.replaceState(null, '', query);
        } catch (error) {
            if (token === sequence) byId('state').textContent = error.message;
        }
    }
    form.addEventListener('submit', event => { event.preventDefault(); refresh(); });
    form.addEventListener('change', refresh);

    let editRevision = null;
    function fill(rule, editing) {
        editRevision = editing ? rule.revision : null;
        for (const key of ['destination_country', 'effective_date', ...Object.keys(labels.params)]) {
            editor.elements[key].value = key === 'effective_date' && !editing ? '' : rule[key];
        }
        editor.elements.include_shelving_fee.checked = rule.include_shelving_fee;
        editor.elements.destination_country.readOnly = editor.elements.effective_date.readOnly = editing;
        editor.querySelector('[type=submit]').textContent = editing ? '保存修改' : '新增版本';
        byId('saveState').textContent = '';
    }
    function versions(rules) {
        const list = byId('versions');
        list.replaceChildren();
        const seen = new Set();
        for (const r of rules) {
            const box = add(list, 'div', undefined, 'ticket');
            const bar = add(box, 'div', undefined, 'bar');
            const country = r.destination_country;
            add(bar, 'b', country + ' · ' + r.effective_date + (r.include_shelving_fee ? ' · 含上架' : ' · 不含上架'));
            stats(box, labels.params, r);
            if (editor) {
                add(bar, 'button', '复制为新版本').onclick = () => fill(r, false);
                if (!seen.has(country) && !(country === 'PL' && r.effective_date === '2026-12-01')) {
                    add(bar, 'button', '编辑最新版本').onclick = () => fill(r, true);
                }
            }
            seen.add(country);
        }
        if (editor && rules.length) fill(rules[0], false);
    }
    if (editor) editor.addEventListener('submit', async event => {
        event.preventDefault();
        const data = Object.fromEntries(new FormData(editor));
        data.warehouse_id = 11;
        data.included_units = Number(data.included_units);
        data.include_shelving_fee = editor.elements.include_shelving_fee.checked;
        if (editRevision) data.revision = editRevision;
        const button = editor.querySelector('[type=submit]');
        button.disabled = true;
        try {
            const result = await fetchData(api + '/rules', {
                method: editRevision ? 'PUT' : 'POST',
                headers: {'Content-Type': 'application/json', 'X-Rec-CSRF': app.dataset.csrf},
                body: JSON.stringify(data)
            });
            versions(result.rules);
            byId('saveState').textContent = '已保存 ' + data.destination_country + ' · ' + data.effective_date;
            refresh();
        } catch (error) { byId('saveState').textContent = error.message; }
        finally { button.disabled = false; }
    });
    fetchData(api + '/rules').then(result => versions(result.rules))
        .catch(error => { byId('versions').textContent = error.message; });
    refresh();
})();
