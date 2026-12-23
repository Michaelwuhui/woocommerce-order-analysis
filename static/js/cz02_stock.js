// 发货与台账共用库存状态。只读查询以服务端时钟为准，不触发仓库同步。
function initCz02Stock(reload) {
    const button = document.getElementById('czStockSync');
    const status = document.getElementById('czStockStatus');
    const notice = document.getElementById('czNotice');
    const label = button.textContent;
    const base = '/api/shipping/cz02/';
    let version = 0;

    function draw(data) {
        const age = data.seconds_since_sync;
        const stale = age === null || age > 45 * 60;
        status.classList.toggle('text-warning', stale);
        status.classList.toggle('text-light', !stale);
        status.title = data.last_synced_at
            ? '上次同步时间：' + new Date(data.last_synced_at).toLocaleString('zh-CN') : '';
        if (!data.last_synced_at) {
            status.textContent = '捷克仓库存：尚未同步';
            return;
        }
        const time = age < 60 ? '刚刚' : age < 3600 ? Math.floor(age / 60) + ' 分钟前'
            : age < 86400 ? Math.floor(age / 3600) + ' 小时前' : Math.floor(age / 86400) + ' 天前';
        status.textContent = '捷克仓库存：' + time + '更新（' + data.in_stock_skus.toLocaleString('zh-CN') +
            ' 款有货 / ' + data.available_units.toLocaleString('zh-CN') + ' 支）';
    }

    async function read() {
        if (button.disabled || document.hidden || document.getElementById('czBar').hidden) return;
        const token = ++version;
        try {
            const response = await fetch(base + 'stock-status', {cache: 'no-store'});
            const data = await response.json();
            if (token !== version) return;
            if (!response.ok) throw new Error();
            draw(data);
        } catch {
            if (token !== version) return;
            status.textContent = '捷克仓库存：暂时无法读取';
            status.title = '';
        }
    }

    button.onclick = async () => {
        if (button.disabled) return;
        ++version;
        button.disabled = true;
        button.textContent = '同步中…';
        notice.textContent = '';
        try {
            const response = await fetch(base + 'sync-stock', {
                method: 'POST', headers: {'Content-Type': 'application/json'}, body: '{}'
            });
            const data = await response.json();
            if (!response.ok) {
                notice.textContent = data.error || '同步失败，请稍后重试';
                return;
            }
            draw(data);
            notice.textContent = data.message;
            await reload();
        } catch {
            notice.textContent = '未能确认最新库存，请刷新页面核对';
        } finally {
            button.textContent = label;
            button.disabled = false;
        }
    };
    read();
    setInterval(read, 60000);
    document.addEventListener('visibilitychange', read);
    return read;
}
