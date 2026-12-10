#!/usr/bin/env python3
"""HK 订单系统与 CZ1 Umami 总览服务之间的源站 HTTPS 安全桥接客户端。"""
import datetime as dt
import os
import pathlib
import re
import ssl
from zoneinfo import ZoneInfo

import requests
from requests.adapters import HTTPAdapter
from urllib3.poolmanager import PoolManager

ENV_PATH = pathlib.Path('/etc/woo-analysis/umami-sync.env')

TIMEZONES = ('Asia/Shanghai', 'Europe/Prague', 'Australia/Sydney', 'UTC')
TZ_OBJS = {name: ZoneInfo(name) for name in TIMEZONES}

COUNTRY_TO_REGION = {
    'PL': '波兰',
    'CZ': '捷克',
    'HU': '匈牙利',
    'AU': '澳大利亚',
}
REGION_TO_COUNTRY = {
    '波兰': 'PL',
    '捷克': 'CZ',
    '匈牙利': 'HU',
    '澳大利亚': 'AU',
    '其他': 'OTHER',
}
UUID_RE = re.compile(r'^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$', re.I)
ISO_TS_RE = re.compile(r'^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})')
EXCLUDED_VALID_STATUSES = {'failed', 'cancelled', 'checkout-draft', 'trash', 'cheat', 'refunded'}
CANCELLED_STATUSES = {'failed', 'cancelled', 'refunded'}


def _load_env():
    if not os.environ.get('UMAMI_BRIDGE_TOKEN') and ENV_PATH.is_file():
        for line in ENV_PATH.read_text(encoding='utf-8').splitlines():
            line = line.strip()
            if not line or line.startswith('#') or '=' not in line:
                continue
            k, v = line.split('=', 1)
            os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def normalize_domain(url: str) -> str:
    if not url:
        return ''
    u = str(url).strip().lower()
    u = re.sub(r'^https?://', '', u)
    u = u.split('/')[0].split('?')[0].split('#')[0].split(':')[0].rstrip('.')
    if u.startswith('www.'):
        u = u[4:]
    return u


def country_to_region(code: str) -> str:
    c = str(code or '').strip().upper()
    if not c:
        return ''
    return COUNTRY_TO_REGION.get(c, '其他')


def region_to_country(region: str) -> str:
    return REGION_TO_COUNTRY.get(str(region or '').strip(), '')


class _OriginSNIAdapter(HTTPAdapter):
    """直连 CZ1 源站 IP 同时使用真实域名 SNI 并严格校验 Let's Encrypt 证书。"""

    def __init__(self, server_hostname: str, **kwargs):
        self._server_hostname = server_hostname
        super().__init__(**kwargs)

    def init_poolmanager(self, connections, maxsize, block=False, **pool_kwargs):
        ctx = ssl.create_default_context()
        pool_kwargs['ssl_context'] = ctx
        pool_kwargs['server_hostname'] = self._server_hostname
        pool_kwargs['assert_hostname'] = self._server_hostname
        self.poolmanager = PoolManager(num_pools=connections, maxsize=maxsize, block=block, **pool_kwargs)


def _client():
    _load_env()
    token = os.environ.get('UMAMI_BRIDGE_TOKEN', '').strip()
    host = os.environ.get('UMAMI_BRIDGE_HOST', '').strip()
    sni = os.environ.get('UMAMI_BRIDGE_SNI', '').strip()
    if not token or not host or not sni:
        raise RuntimeError('未完整配置 UMAMI_BRIDGE_TOKEN / UMAMI_BRIDGE_HOST / UMAMI_BRIDGE_SNI')
    session = requests.Session()
    session.mount(f'https://{host}', _OriginSNIAdapter(sni))
    headers = {
        'Host': sni,
        'Authorization': f'Bearer {token}',
        'Content-Type': 'application/json',
    }
    base_url = f'https://{host}'
    return session, base_url, headers


def _request(method: str, path: str, params=None, json_body=None, timeout: int = 20) -> dict:
    session, base_url, headers = _client()
    try:
        resp = session.request(
            method,
            base_url + path,
            params=params,
            json=json_body,
            headers=headers,
            timeout=timeout,
            verify=True,
        )
        data = resp.json()
        if resp.status_code >= 400 or not data.get('ok'):
            raise RuntimeError(data.get('error') or f'CZ1 桥接请求失败 HTTP {resp.status_code}')
        return data
    finally:
        session.close()


def lookup_site(url_or_domain: str) -> dict:
    dom = normalize_domain(url_or_domain)
    if not dom:
        return {'ok': False, 'found': False, 'error': '域名格式无效'}
    return _request('GET', '/api/overview/internal/site-lookup', params={'domain': dom}, timeout=12)


def provision_site(url_or_domain: str, manager: str = '', country: str = '',
                   umami_website_id: str = '', has_orders: bool = None,
                   order_count: int = None, in_order_system: bool = True) -> dict:
    dom = normalize_domain(url_or_domain)
    if not dom:
        return {'ok': False, 'error': '域名格式无效'}
    payload = {
        'domain': dom,
        'name': dom,
        'manager': (manager or '').strip(),
        'country': (country or '').strip().upper(),
        'umami_website_id': (umami_website_id or '').strip(),
        'in_order_system': bool(in_order_system),
    }
    if has_orders is not None:
        payload['has_orders'] = bool(has_orders)
    if order_count is not None:
        payload['order_count'] = int(order_count)
    return _request('POST', '/api/overview/internal/site-provision', json_body=payload, timeout=55)


def _is_truthy(value) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    if isinstance(value, (int, float)):
        return value != 0
    return str(value).strip().lower() in ('1', 'true', 't', 'yes')


def _is_valid_order(status: str, payment_method: str, is_undelivered: bool,
                    is_problem_return: bool, on_hold_is_shipped: bool) -> bool:
    """与 app.py._revenue_status_cond 完全一致的有效单口径。"""
    st = (status or '').strip().lower()
    pm = (payment_method or '').strip().lower() or 'cod'
    if st in EXCLUDED_VALID_STATUSES:
        return False
    if st == 'pending' and pm != 'cod':
        return False
    if st == 'on-hold' and pm == 'bacs':
        return False
    if st == 'on-hold' and not on_hold_is_shipped:
        return False
    if is_undelivered or is_problem_return:
        return False
    return True


def _utc_dates_for_ts(ts_str: str, cache: dict) -> dict | None:
    if not ts_str:
        return None
    key = ts_str[:16]
    hit = cache.get(key)
    if hit is not None:
        return hit
    m = ISO_TS_RE.match(ts_str)
    if not m:
        return None
    try:
        utc_dt = dt.datetime(
            int(m.group(1)), int(m.group(2)), int(m.group(3)),
            int(m.group(4)), int(m.group(5)), tzinfo=dt.timezone.utc,
        )
    except ValueError:
        return None
    dates = {tz_name: utc_dt.astimezone(tz_obj).strftime('%Y-%m-%d') for tz_name, tz_obj in TZ_OBJS.items()}
    cache[key] = dates
    return dates


def collect_hk_order_daily(conn, sites_rows=None) -> tuple:
    """按 4 个时区 × 域名 × 日期 聚合订单统计，同时返回各站累计有效单与总单数。

    返回:
      (daily_by_tz, total_by_dom, valid_by_dom)
      其中 daily_by_tz[tz][domain][YYYY-MM-DD] = [valid, total, cancelled, undelivered]
    """
    if sites_rows is None:
        sites_rows = conn.execute('''
            SELECT url, COALESCE(cod_on_hold_is_shipped, 0) AS cod_on_hold_is_shipped
            FROM sites
        ''').fetchall()
    on_hold_urls = set()
    on_hold_doms = set()
    for row in sites_rows:
        if _is_truthy(row['cod_on_hold_is_shipped']):
            u = (row['url'] or '').strip()
            if u:
                on_hold_urls.add(u)
            d = normalize_domain(u)
            if d:
                on_hold_doms.add(d)

    order_rows = conn.execute('''
        SELECT source,
               date_created_gmt,
               date_created,
               status,
               payment_method,
               is_undelivered,
               is_problem_return
        FROM orders
        WHERE source IS NOT NULL AND source != ''
          AND status NOT IN ('checkout-draft', 'trash')
    ''').fetchall()

    daily_by_tz = {tz: {} for tz in TIMEZONES}
    total_by_dom = {}
    valid_by_dom = {}
    ts_cache = {}

    for row in order_rows:
        src = (row['source'] or '').strip()
        dom = normalize_domain(src)
        if not dom:
            continue
        st = (row['status'] or '').strip().lower()
        pm = (row['payment_method'] or '').strip().lower()
        undel = _is_truthy(row['is_undelivered'])
        prob = _is_truthy(row['is_problem_return'])
        on_hold_ok = (src in on_hold_urls) or (dom in on_hold_doms)
        valid = _is_valid_order(st, pm, undel, prob, on_hold_ok)
        cancelled = st in CANCELLED_STATUSES
        returned = undel or prob

        total_by_dom[dom] = total_by_dom.get(dom, 0) + 1
        if valid:
            valid_by_dom[dom] = valid_by_dom.get(dom, 0) + 1

        ts_raw = (row['date_created_gmt'] or row['date_created'] or '').strip()
        dates = _utc_dates_for_ts(ts_raw, ts_cache)
        if not dates:
            continue
        for tz_name in TIMEZONES:
            day = dates[tz_name]
            dom_map = daily_by_tz[tz_name].setdefault(dom, {})
            bucket = dom_map.get(day)
            if bucket is None:
                bucket = [0, 0, 0, 0]
                dom_map[day] = bucket
            if valid:
                bucket[0] += 1
            bucket[1] += 1
            if cancelled:
                bucket[2] += 1
            if returned:
                bucket[3] += 1

    return daily_by_tz, total_by_dom, valid_by_dom


def collect_hk_sites_payload(conn, include_daily: bool = False) -> tuple:
    """从 woo_analysis 收集所有活跃站点的负责人、国家、Umami ID 及真实出单数。"""
    sites_rows = conn.execute('''
        SELECT id, url, COALESCE(manager, '') AS manager, COALESCE(country, '') AS country,
               COALESCE(umami_website_id, '') AS umami_website_id,
               COALESCE(cod_on_hold_is_shipped, 0) AS cod_on_hold_is_shipped
        FROM sites
        WHERE COALESCE(api_status, '') != 'archived'
        ORDER BY id
    ''').fetchall()

    all_sites_for_flags = conn.execute('''
        SELECT url, COALESCE(cod_on_hold_is_shipped, 0) AS cod_on_hold_is_shipped
        FROM sites
    ''').fetchall()
    daily_by_tz, total_by_dom, valid_by_dom = collect_hk_order_daily(conn, sites_rows=all_sites_for_flags)

    payload_sites = []
    managers = set()
    for row in sites_rows:
        dom = normalize_domain(row['url'])
        if not dom:
            continue
        mgr = (row['manager'] or '').strip()
        if mgr:
            managers.add(mgr)
        total_cnt = total_by_dom.get(dom, 0)
        valid_cnt = valid_by_dom.get(dom, 0)
        payload_sites.append({
            'id': int(row['id']),
            'domain': dom,
            'url': row['url'],
            'manager': mgr,
            'country': (row['country'] or '').strip().upper(),
            'umami_website_id': (row['umami_website_id'] or '').strip(),
            'has_orders': valid_cnt > 0,
            'order_count': total_cnt,
            'valid_order_count': valid_cnt,
        })
    if include_daily:
        return payload_sites, sorted(managers), daily_by_tz
    return payload_sites, sorted(managers)


def sync_all_sites_state(conn, force_meta: bool = False, only_domain: str = None) -> dict:
    """将香港站点状态、负责人、出单情况及每日订单聚合同步到 CZ1，并自动回填缺失的 umami_website_id。"""
    include_daily = not bool(only_domain)
    if include_daily:
        payload_sites, known_managers, daily_by_tz = collect_hk_sites_payload(conn, include_daily=True)
    else:
        payload_sites, known_managers = collect_hk_sites_payload(conn, include_daily=False)
        daily_by_tz = None

    target_sites = payload_sites
    if only_domain:
        nd = normalize_domain(only_domain)
        target_sites = [s for s in payload_sites if s['domain'] == nd]

    body = {
        'sites': target_sites,
        'known_managers': known_managers,
        'force_meta': bool(force_meta),
        'partial': bool(only_domain),
    }
    if daily_by_tz is not None:
        body['order_daily'] = daily_by_tz
        body['order_daily_updated_at'] = int(dt.datetime.now(dt.timezone.utc).timestamp() * 1000)

    res = _request(
        'POST',
        '/api/overview/internal/sync-state',
        json_body=body,
        timeout=35,
    )
    matched = res.get('matched') or {}
    backfilled = 0
    for s in target_sites:
        info = matched.get(s['domain'])
        if not info:
            continue
        wid = (info.get('website_id') or '').strip()
        if wid and UUID_RE.fullmatch(wid) and wid != s['umami_website_id']:
            conn.execute('UPDATE sites SET umami_website_id = ? WHERE id = ?', (wid, s['id']))
            backfilled += 1
    if backfilled:
        conn.commit()
    return {
        'ok': True,
        'matched_count': len(matched),
        'backfilled_ids': backfilled,
        'total_umami': res.get('total_umami', 0),
        'matched': matched,
    }


def fetch_umami_daily_traffic(website_ids: list, start_date: str, end_date: str, timezone: str = 'Asia/Shanghai') -> dict:
    clean_ids = [str(w).strip().lower() for w in (website_ids or []) if UUID_RE.fullmatch(str(w or '').strip())]
    if not clean_ids:
        return {'ok': True, 'first_dates': {}, 'daily': {}}
    return _request(
        'POST',
        '/api/overview/internal/traffic-daily',
        json_body={
            'website_ids': sorted(set(clean_ids)),
            'start_date': str(start_date)[:10],
            'end_date': str(end_date)[:10],
            'timezone': timezone,
        },
        timeout=45,
    )