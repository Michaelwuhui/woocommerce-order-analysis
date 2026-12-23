/* 同步库存与推仓分别授权。预览与提交都由服务端重新取数。 */
const Cz02 = (() => {
    const el = id => document.getElementById(id);
    const dialog = el('czDialog'), body = el('czBody'), error = el('czError');
    const readStock = el('czStockSync') ? initCz02Stock(() => loadOrders()) : null;
    if (!dialog) return {reset, row: () => '', filter: orders => orders};
    const selected = new Set();
    let ids = [], replacements = {}, preview = null, generation = 0, submitting = false;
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
    function count() {
        if (el('czBatch')) el('czBatch').disabled = !selected.size;
        el('czCount').textContent = el('czBatch') ? '已选 ' + selected.size + ' 笔' : '仅查看已接管订单';
    }
    function reset(country) {
        const wasHidden = el('czBar').hidden;
        el('czBar').hidden = !!country && country !== 'PL';
        if (wasHidden && !el('czBar').hidden) readStock?.();
        if (!dialog) return;
        if (el('czBar').hidden) el('czFilter').value = '';
        selected.clear();
        count();
    }
    function filter(orders) {
        const value = el('czFilter').value;
        return !value ? orders : orders.filter(o => o.cz02 && category(o.cz02) === value);
    }
    function row(o) {
        const c = o.cz02;
        if (!c) return '';
        const id = esc(o.id), current = state(c);
        const eligible = c.web_push_enabled && c.ready && c.warehouse_id === 11 && !o.has_shortage &&
            !o.manual_review && (!current || current === 'blocked');
        let html = '<div class="cz-actions" data-oid="' + id + '">';
        if (eligible) html += '<input type="checkbox" class="cz-choice" aria-label="勾选订单 ' +
            esc(o.number) + '" ' + (selected.has(o.id) ? 'checked' : '') + '>';
        if (current) html += '<span class="badge ' + (category(c) === 'issue' ? 'bg-warning text-dark' : 'bg-primary') +
            '">' + esc(labels[current] || '请核对') + '</span>';
        if (c.tracking) html += '<button type="button" class="cz-copy" title="复制运单号">' + esc(c.tracking) + '</button>';
        if (c.message && category(c) === 'issue') html += '<small class="text-warning text-wrap">' + esc(c.message) + '</small>';
        if (current === 'unknown_outcome') html += '<button class="btn btn-sm btn-warning" data-cz="reread">回读跨速达状态</button>';
        if (current === 'backfill_failed' && c.auto_woo_backfill_enabled)
            html += '<button class="btn btn-sm btn-warning" data-cz="retry">重试回填网站</button>';
        html += '<button type="button" class="btn btn-sm btn-outline-info" data-cz="preview" ' +
            (eligible ? '' : 'disabled') + '>推捷克02仓</button>';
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
                if (r.message) html += '<p>' + esc(r.message) + ' ' + esc(r.tracking_number) + '</p>';
                if (warn) html += '<div class="text-warning">' + esc(r.warnings.join(' · ')) + '</div>';
                if (r.suggestions?.length) html += '<select class="form-select form-select-sm" data-fix="' + id +
                    '" aria-label="改选推荐柜号"><option value="">原柜 ' + esc(r.original || '缺失') +
                    ' · 请选择替换柜号</option>' + r.suggestions.map(s => '<option value="' + esc(s.code) +
                    '">' + esc(s.code + ' · ' + s.address) + '</option>').join('') + '</select>';
                if (replacements[r.order_id]) html += '<button class="btn btn-sm btn-link" data-undo="' + id + '">撤销换柜</button>';
                return html + '</article>';
            }).join('') + '</section>';
        }).join('');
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
            const result = await api('preview', {order_ids:ids, replacements});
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
            const data = await api('submit', {order_ids:ids, replacements, selected:picked, confirmed_warnings:confirmed,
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
    body.onchange = e => {
        if (e.target.dataset.fix && e.target.value) {
            replacements[e.target.dataset.fix] = e.target.value;
            preflight();
        } else validate();
    };
    body.onclick = e => {
        if (e.target.dataset.undo) { delete replacements[e.target.dataset.undo]; preflight(); }
    };
    if (el('czBatch')) el('czBatch').onclick = () => start([...selected]);
    el('czFilter').onchange = () => { selected.clear(); count(); renderPendingOrders(pendingOrdersCache); };
    el('pendingOrdersBody').addEventListener('change', e => {
        if (!e.target.matches('.cz-choice')) return;
        const id = e.target.closest('[data-oid]').dataset.oid;
        if (e.target.checked) selected.add(id);
        else selected.delete(id);
        count();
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
    return {row, filter, reset};
})();
