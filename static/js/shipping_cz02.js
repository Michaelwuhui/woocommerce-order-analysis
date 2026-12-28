/* 同步库存与推仓分别授权。预览与提交都由服务端重新取数。 */
const Cz02 = (() => {
    const el = id => document.getElementById(id);
    const dialog = el('czDialog'), body = el('czBody'), error = el('czError');
    const readStock = el('czStockSync') ? initCz02Stock(() => loadOrders()) : null;
    if (!dialog) return {reset, row: () => '', filter: orders => orders};
    const selectAll = el('czSelectAll');
    const limitMessage = '每批最多推送 150 笔，请减少勾选或分批处理。';
    let selected = new Set(), pageIds = new Set();
    let ids = [], replacements = {}, manualLockers = {}, preview = null, generation = 0, submitting = false;
    const drafts = new Map();
    const labels = {
        queued: '等待推仓', submitting: '正在推送', submitted: '📦 已推捷克02仓 · 待打包出库',
        blocked: '执行前拦截', unknown_outcome: '⚠️ 待回读核实', outbound: '已出库',
        pending: '出库已确认 · 等待回填', running: '正在回填网站', backfill_failed: '⚠️ 源站回填失败',
        skipped_terminal_status: '⚠️ 源站已终止，需核对', synced: '已回填', already_synced: '源站已有运单'
    };
    const esc = value => String(value ?? '').replace(/[&<>"']/g, ch =>
        ({'&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;'}[ch]));
    const state = c => c.job || c.status;
    function category(c) {
        const status = state(c);
        if (!status) return 'new';
        return ['queued','submitting','submitted'].includes(status) ? 'waiting' : 'issue';
    }
    function eligible(o) {
        const c = o.cz02;
        return c?.web_push_enabled && c.ready && c.warehouse_id === 11 && !o.has_shortage &&
            !o.manual_review && (!state(c) || state(c) === 'blocked');
    }
    function count() {
        if (!selectAll) {
            el('czCount').textContent = '仅查看已接管订单';
            return;
        }
        const onPage = [...pageIds].filter(id => selected.has(id)).length;
        selectAll.disabled = !pageIds.size;
        selectAll.checked = onPage > 0 && onPage === pageIds.size;
        selectAll.indeterminate = onPage > 0 && onPage < pageIds.size;
        el('czBatch').disabled = !selected.size;
        el('czCount').textContent = '已选 ' + selected.size + ' 笔' +
            (selected.size > onPage ? '（本页 ' + onPage + ' 笔）' : '');
    }
    function setPage(orders) {
        pageIds = new Set(orders.filter(eligible).map(o => o.id));
        if (el('czNotice').textContent === limitMessage) el('czNotice').textContent = '';
        count();
    }
    function choose(orderIds, checked) {
        const next = new Set(selected);
        for (const id of orderIds) {
            if (!pageIds.has(id)) continue;
            if (checked) next.add(id);
            else next.delete(id);
        }
        // 与预检接口的批次上限一致，超限时保留原选择，不截取部分订单。
        if (next.size > 150) el('czNotice').textContent = limitMessage;
        else {
            selected = next;
            if (el('czNotice').textContent === limitMessage) el('czNotice').textContent = '';
        }
        el('pendingOrdersBody').querySelectorAll('.cz-choice').forEach(box => {
            box.checked = selected.has(box.closest('[data-oid]').dataset.oid);
        });
        count();
    }
    function reset(country) {
        const wasHidden = el('czBar').hidden;
        el('czBar').hidden = !!country && country !== 'PL';
        if (wasHidden && !el('czBar').hidden) readStock?.();
        if (!dialog) return;
        if (el('czBar').hidden) el('czFilter').value = '';
        selected.clear();
        setPage([]);
    }
    function filter(orders) {
        const value = el('czFilter').value;
        return !value ? orders : orders.filter(o => o.cz02 && category(o.cz02) === value);
    }
    function row(o) {
        const c = o.cz02;
        if (!c) return '';
        const id = esc(o.id), current = state(c);
        const selectable = eligible(o);
        let html = '<div class="cz-actions" data-oid="' + id + '">';
        if (selectable) html += '<input type="checkbox" class="cz-choice" aria-label="勾选订单 ' +
            esc(o.number) + '" ' + (selected.has(o.id) ? 'checked' : '') + '>';
        if (current) html += '<span class="badge ' + (category(c) === 'issue' ? 'bg-warning text-dark' : 'bg-primary') +
            '">' + esc(labels[current] || '请核对') + '</span>';
        if (c.tracking) html += '<button type="button" class="cz-copy" title="复制运单号">' + esc(c.tracking) + '</button>';
        if (c.message && category(c) === 'issue') html += '<small class="text-warning text-wrap">' + esc(c.message) + '</small>';
        if (current === 'unknown_outcome') html += '<button class="btn btn-sm btn-warning" data-cz="reread">回读跨速达状态</button>';
        if (current === 'backfill_failed' && c.auto_woo_backfill_enabled)
            html += '<button class="btn btn-sm btn-warning" data-cz="retry">重试回填网站</button>';
        html += '<button type="button" class="btn btn-sm btn-outline-info" data-cz="preview" ' +
            (selectable ? '' : 'disabled') + '>推捷克02仓</button>';
        return html + '</div>';
    }
    async function api(path, payload) {
        const response = await fetch('/api/shipping/cz02/' + path, payload ? {
            method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(payload)
        } : {cache:'no-store'});
        const data = await response.json();
        if (!response.ok) throw new Error(data.error || '操作未完成，请刷新核对');
        return data;
    }
    const choices = () => [...body.querySelectorAll('input[data-select]:checked')].map(n => n.dataset.select);
    function validate() {
        el('czSubmit').disabled = submitting || !preview || !el('czReviewed').checked || !choices().length;
    }
    function lockerEditor(row) {
        const id = esc(row.order_id), visible = !row.suggestions.length || drafts.has(row.order_id);
        let html = '';
        if (row.note_lockers?.length) {
            html += '<div class="cz-hints">留言中识别到白名单柜号，请核对买家原意' +
                row.note_lockers.map(point => '<button type="button" class="btn btn-sm btn-outline-info" data-note-code="' +
                    esc(point.code) + '">填入 ' + esc(point.code) + ' · ' + esc(point.address) + '</button>').join('') + '</div>';
        }
        if (row.suggestions.length) {
            html += '<select class="form-select form-select-sm" data-fix="' + id +
                '" aria-label="改选推荐柜号"><option value="">原柜 ' + esc(row.original || '缺失') +
                ' · 请选择替换柜号</option>' + row.suggestions.map(s => '<option value="' + esc(s.code) +
                '">' + esc(s.code + ' · ' + s.address) + '</option>').join('') +
                '<option value="manual"' + (visible ? ' selected' : '') + '>手动输入柜号…</option></select>';
        }
        return html + '<div class="cz-manual"' + (visible ? '' : ' hidden') + '>' +
            '<input type="text" class="form-control form-control-sm" placeholder="手动输入柜号" aria-label="手动输入柜号" ' +
            'autocomplete="off" autocapitalize="characters" spellcheck="false" data-code="' + id +
            '" value="' + esc(drafts.get(row.order_id)) + '">' +
            '<button type="button" class="btn btn-sm btn-outline-info" data-use disabled>使用此柜</button>' +
            '<small role="status">输入完整柜号后自动核对白名单</small></div>';
    }
    function checkCode(input, delay = 300) {
        const box = input.closest('.cz-manual'), button = box.querySelector('[data-use]');
        const hint = box.querySelector('small'), id = input.dataset.code, code = input.value.trim();
        drafts.set(id, input.value);
        button.disabled = true;
        clearTimeout(input.checkTimer);
        const version = input.checkVersion = (input.checkVersion || 0) + 1;
        const current = () => input.isConnected && dialog.open && !box.hidden && version === input.checkVersion;
        function report(message, style = '') {
            hint.className = style;
            hint.textContent = message;
        }
        if (!code) return report('输入完整柜号后自动核对白名单');
        if (!/^[a-zA-Z0-9-]{2,32}$/.test(code)) return report('请输入完整柜号，仅限英文字母、数字和短横线', 'text-warning');
        report('正在核对白名单…');
        input.checkTimer = setTimeout(async () => {
            if (!current()) return;
            try {
                const point = await api('check-locker', {order_id:id, code});
                if (!current()) return;
                if (!point.valid || point.code !== code.toUpperCase())
                    return report(point.message || '柜号未通过校验，请重新输入', 'text-warning');
                report('✓ 在白名单中 · ' + point.code + ' · ' + point.address, 'text-success');
                button.dataset.use = point.code;
                button.disabled = false;
            } catch (err) {
                if (current()) report(err.name === 'Error' ? err.message : '校验失败，请重新输入柜号', 'text-warning');
            }
        }, delay);
    }
    function draw(result) {
        const groups = [
            ['✅ 可立即推送', ['ready']], ['🟡 需人工确认冷静期或改选推荐柜号', ['warning','needs_locker_fix']],
            ['🔴 拦截不可推送', ['blocked']], ['🔵 远端已存在将直接认领', ['adopted_remote']]
        ];
        body.innerHTML = groups.map(([title, kinds]) => {
            const rows = result.rows.filter(r => kinds.includes(r.group));
            return '<section><h6>' + title + '（' + rows.length + ' 笔）</h6>' + rows.map(r => {
                const id = esc(r.order_id), warn = r.warnings.length > 0;
                const selectable = !['blocked','needs_locker_fix'].includes(r.group);
                const checkbox = selectable ? '<input type="checkbox" data-select="' + id + '" ' +
                    (warn ? '' : 'checked') + '>' : '';
                let html = '<article><label>' + checkbox + '<b>#' + esc(r.number) + '</b>　' +
                    esc(r.invoice_code || r.order_id) + (warn ? ' · 核对撤单邮件后勾选确认' : '') + '</label>';
                if (r.channel) html += '<p>' + esc(r.channel) + ' ' + esc(r.locker) + ' · ' + r.units +
                    ' 支 · 代收 ' + esc(r.amount) + ' 兹罗提</p>';
                if (r.locker_address) html += '<p class="text-success">✓ 白名单柜址 · ' + esc(r.locker_address) + '</p>';
                if (r.message) html += '<p>' + esc(r.message) + ' ' + esc(r.tracking_number) + '</p>';
                if (r.locker_note) html += '<p class="cz-note">客户留言　' + esc(r.locker_note) + '</p>';
                if (warn) html += '<div class="text-warning">' + esc(r.warnings.join(' · ')) + '</div>';
                if (r.group === 'needs_locker_fix') html += lockerEditor(r);
                if (replacements[r.order_id] || manualLockers[r.order_id])
                    html += '<button class="btn btn-sm btn-link" data-undo="' + id + '">撤销换柜</button>';
                return html + '</article>';
            }).join('') + '</section>';
        }).join('');
        body.querySelectorAll('[data-code]').forEach(input => { if (input.value) checkCode(input); });
        el('czReview').hidden = el('czSubmit').hidden = false;
        validate();
    }
    async function preflight() {
        const token = ++generation;
        preview = null;
        error.textContent = '';
        el('czTitle').textContent = '捷克 02 仓防错预检';
        body.textContent = '正在核对商品、库存、收件信息与跨速达仓单…';
        el('czReviewed').checked = false;
        el('czReview').hidden = el('czSubmit').hidden = true;
        if (!dialog.open) dialog.showModal();
        try {
            const result = await api('preview', {order_ids:ids, replacements, manual_lockers:manualLockers});
            if (generation !== token) return;
            preview = result;
            draw(result);
        } catch (e) {
            if (generation !== token) return;
            body.textContent = '未提交任何订单，请关闭后重新预检。';
            error.textContent = e.message;
        }
    }
    function start(orderIds) {
        ids = orderIds;
        replacements = {};
        manualLockers = {};
        drafts.clear();
        preflight();
    }
    async function poll(batch, token) {
        if (token !== generation) return;
        try {
            const data = await api('batch/' + encodeURIComponent(batch));
            if (token !== generation) return;
            const finished = data.done === data.total;
            el('czTitle').textContent = (finished ? '本批处理结束 ' : '正在推送 ') + data.done + '/' + data.total;
            body.innerHTML = '<progress max="' + data.total + '" value="' + data.done + '"></progress>' +
                data.rows.map(r => '<article>' + esc(r.order_id) + '　' + esc(labels[r.status]) +
                    '<p>' + esc(r.tracking_number || r.message) + '</p></article>').join('');
            error.textContent = '';
            if (finished) loadOrders();
            else setTimeout(() => poll(batch, token), 1000);
        } catch (e) {
            if (token !== generation) return;
            error.textContent = '进度查询中断，请刷新核对，切勿重复提交。' + e.message;
        }
    }
    el('czSubmit').onclick = async () => {
        if (submitting || el('czSubmit').disabled) return;
        const picked = choices();
        const confirmed = preview.rows.filter(r => r.warnings.length && picked.includes(r.order_id)).map(r => r.order_id);
        submitting = true;
        el('czClose').disabled = true;
        el('czReview').hidden = el('czSubmit').hidden = true;
        body.textContent = '正在锁定订单并复核…';
        try {
            const data = await api('submit', {order_ids:ids, replacements, manual_lockers:manualLockers,
                selected:picked, confirmed_warnings:confirmed,
                reviewed:true, payload_hash:preview.payload_hash});
            preview = null;
            poll(data.batch_id, generation);
        } catch (e) {
            error.textContent = e.message;
            body.textContent = '请关闭并刷新核对订单状态，再决定是否重新预检。';
        } finally {
            submitting = false;
            el('czClose').disabled = false;
        }
    };
    dialog.oncancel = e => { if (submitting) e.preventDefault(); };
    el('czClose').onclick = () => dialog.close();
    dialog.onclose = () => { ++generation; if (!preview) loadOrders(); };
    el('czReviewed').onchange = validate;
    body.oninput = e => {
        if (e.target.dataset.code) checkCode(e.target);
    };
    body.onchange = e => {
        const id = e.target.dataset.fix;
        if (!id) return validate();
        const box = e.target.closest('article').querySelector('.cz-manual');
        const input = box.querySelector('input');
        box.hidden = e.target.value !== 'manual';
        if (!box.hidden) {
            input.focus();
            checkCode(input);
        } else if (e.target.value) {
            replacements[id] = e.target.value;
            drafts.delete(id);
            preflight();
        } else {
            input.value = '';
            drafts.delete(id);
        }
    };
    body.onclick = e => {
        const {undo, noteCode, use} = e.target.dataset;
        if (undo) {
            delete replacements[undo];
            delete manualLockers[undo];
            return preflight();
        }
        if (!noteCode && !use) return;
        const article = e.target.closest('article'), input = article.querySelector('[data-code]');
        if (noteCode) {
            const select = article.querySelector('[data-fix]');
            if (select) select.value = 'manual';
            input.closest('.cz-manual').hidden = false;
            input.value = noteCode;
            input.focus();
            checkCode(input, 0);
        } else if (!e.target.disabled && use === input.value.trim().toUpperCase()) {
            manualLockers[input.dataset.code] = use;
            preflight();
        }
    };
    if (el('czBatch')) el('czBatch').onclick = () => start([...selected]);
    if (selectAll) selectAll.onchange = () => choose(pageIds, selectAll.checked);
    el('czFilter').onchange = () => { selected.clear(); renderPendingOrders(pendingOrdersCache); };
    el('pendingOrdersBody').addEventListener('change', e => {
        if (!e.target.matches('.cz-choice')) return;
        const id = e.target.closest('[data-oid]').dataset.oid;
        choose([id], e.target.checked);
    });
    el('pendingOrdersBody').addEventListener('click', async e => {
        const btn = e.target.closest('[data-cz],.cz-copy');
        if (!btn || btn.disabled) return;
        const id = btn.closest('[data-oid]').dataset.oid;
        if (btn.dataset.cz === 'preview') return start([id]);
        if (btn.dataset.cz === 'retry' && !confirm('请先核对源站运单和发货邮件。确认未重复发货、未发送通知后再重试。')) return;
        btn.disabled = true;
        try {
            if (btn.matches('.cz-copy')) {
                await navigator.clipboard.writeText(btn.textContent);
                el('czNotice').textContent = '运单号已复制';
            } else {
                await api(btn.dataset.cz, {order_id:id, checked:btn.dataset.cz === 'retry'});
                el('czNotice').textContent = '操作已受理';
                loadOrders();
            }
        } catch (e) { el('czNotice').textContent = e.message || '操作未完成，请刷新核对'; }
        finally { btn.disabled = false; }
    });
    return {row, filter, reset, setPage};
})();
