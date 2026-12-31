"""Webhook 和分页写入共用的订单版本判断。事务边界由调用方管理。"""

from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
import json
import logging
import os
import re

from oid_utils import make_oid
from site_connection_service import archived_site_ids, lock_active_sites, SiteConnectionError


REASONS = {
    'stale': '旧版本未覆盖现有订单',
    'repeat': '同一版本订单已处理',
    'conflict': '同一修改时间的订单内容冲突，需回源核实',
    'missing': '缺少可信修改时间，需回源核实',
    'identity': '本地订单来源不符，需核实站点身份',
}


@dataclass(frozen=True)
class VersionSites:
    """None 表示所有正整数站点，空集表示关闭。"""

    ids: frozenset[int] | None

    def __contains__(self, site_id):
        return (type(site_id) is int and site_id > 0
                and (self.ids is None or site_id in self.ids))

    def __bool__(self):
        return self.ids is None or bool(self.ids)


def pilot_sites():
    config = os.getenv('WOO_SYNC_VERSION_SITES', '').strip().lower()
    if config in ('', 'all', '*'):
        return VersionSites(None)
    if config not in ('off', '0', 'none', 'false'):
        parts = [item.strip() for item in config.split(',')]
        if all(re.fullmatch(r'[1-9][0-9]*', item) for item in parts):
            try:
                return VersionSites(frozenset(map(int, parts)))
            except ValueError:
                # Python 对超长十进制整数有转换限制。
                pass
        logging.getLogger(__name__).error('WOO_SYNC_VERSION_SITES 配置无效，已关闭全部站点的版本保护')
    return VersionSites(frozenset())


def delivery_limit(site_id, delivery_ids):
    """已认领的任务只结算本批仍在 fetching 的记录，旧任务没有认领凭证。"""
    if delivery_ids is None:
        return (' AND 1=0' if site_id in pilot_sites() else ''), ()
    if not isinstance(delivery_ids, list) or any(type(i) is not int or i <= 0 for i in delivery_ids):
        raise ValueError('无效的投递编号')
    if not delivery_ids:
        return ' AND 1=0', ()
    marks = ','.join('?' for _ in delivery_ids)
    return f" AND status='fetching' AND id IN ({marks})", tuple(delivery_ids)


def revision(row):
    """源站 GMT 可省略零偏移。本地墙上时间在夏令时切换时可能有歧义。"""
    gmt = row.get('date_modified_gmt')
    value = row.get('date_modified') if gmt is None else gmt
    if not isinstance(value, str) or not re.fullmatch(
        r'[0-9]{4}-[0-9]{2}-[0-9]{2}[T ][0-9]{2}:[0-9]{2}:[0-9]{2}'
        r'(?:\.[0-9]{1,6})?(?:Z|[+-](?:[01][0-9]|2[0-3]):[0-5][0-9])?', value
    ):
        return None
    try:
        instant = datetime.fromisoformat(value.replace('Z', '+00:00'))
        if instant.tzinfo is None:
            return instant.replace(tzinfo=timezone.utc) if gmt is not None else None
        if gmt is not None and instant.utcoffset().total_seconds() != 0:
            return None
        return instant.astimezone(timezone.utc)
    except (ValueError, OverflowError):
        return None


_JSON_FIELDS = ('shipping', 'billing', 'line_items', 'shipping_lines', 'meta_data',
                'refunds', 'fee_lines', 'tax_lines', 'coupon_lines')
_AMOUNTS = ('total', 'total_tax', 'shipping_total', 'shipping_tax', 'cart_tax',
            'discount_total', 'discount_tax')
_TEXT_FIELDS = ('status', 'number', 'currency', 'payment_method', 'payment_method_title',
                'transaction_id', 'customer_note', 'order_key', 'customer_id', 'parent_id',
                'date_created', 'date_created_gmt', 'created_via', 'cart_hash',
                'date_paid', 'date_paid_gmt', 'date_completed', 'date_completed_gmt')
_VERSION_COLUMNS = ('id', 'source', 'woo_id', 'date_modified_gmt', 'date_modified',
                    'prices_include_tax', 'set_paid', *_JSON_FIELDS, *_AMOUNTS, *_TEXT_FIELDS)


def _json_fact(value):
    # Python 的布尔值可与 0、1 相等，JSON 中二者类型不同。元组不会与 JSON 数组相等。
    if isinstance(value, bool):
        return ('bool', value)
    if isinstance(value, dict):
        return {k: _json_fact(v) for k, v in value.items()}
    if isinstance(value, list):
        return [_json_fact(v) for v in value]
    return value


def facts(row):
    """还原数据库存储形式后比较业务事实，日志中不输出载荷或客户信息。"""
    data = {}
    for key in _JSON_FIELDS:
        value = row.get(key)
        if isinstance(value, str):
            try:
                value = json.loads(value)
            except ValueError:
                pass
        data[key] = _json_fact(value)
    for key in _AMOUNTS:
        raw = row.get(key)
        try:
            data[key] = Decimal(str(raw)) if raw is not None else None
        except InvalidOperation:
            data[key] = str(raw)
    for key in _TEXT_FIELDS:
        data[key] = '' if row.get(key) is None else str(row[key])
    for key in ('prices_include_tax', 'set_paid'):
        value = row.get(key)
        data[key] = False if isinstance(value, dict) else value not in (None, '', False, '0', 'false')
    return data


def decide(batch, current):
    """只比较最高版本的并列候选，禁止按输入顺序裁决同一时刻的冲突。"""
    versions = [(revision(row), row) for row in batch]
    if any(stamp is None for stamp, _ in versions):
        return None, 'missing'
    newest = max(stamp for stamp, _ in versions)
    leaders = [row for stamp, row in versions if stamp == newest]
    previous = revision(current) if current is not None else None
    if current is not None:
        if previous is None:
            return None, 'missing'
        if newest < previous:
            return None, 'stale'
        if newest == previous:
            leaders.append(current)
    if len(leaders) > 1:
        first = facts(leaders[0])
        if any(facts(row) != first for row in leaders[1:]):
            return None, 'conflict'
    if newest == previous:
        return None, 'repeat'
    return leaders[0], None


def _lock_sites(conn, urls, pg):
    ids = sorted(urls)
    if pg:
        lock_active_sites(conn, ids)
        # 首次写入还没有可锁的订单行，按站点有序互斥，覆盖两个入口。
        for sid in ids:
            conn.execute('SELECT pg_advisory_xact_lock(47823,hashtext(?))', (str(sid),))
        # 等锁期间来源网址可能已被修改，持有行锁后再核对一次。
        marks = ','.join('?' for _ in ids)
        rows = conn.execute(
            f'SELECT id,url,api_status FROM sites WHERE id IN ({marks}) ORDER BY id FOR NO KEY UPDATE',
            tuple(ids),
        ).fetchall()
        if {r[0]: r[1] for r in rows if r[2] != 'archived'} != urls:
            raise ValueError('站点状态或来源已变化')
    elif archived_site_ids(conn).intersection(ids):
        raise SiteConnectionError('站点已归档', code='SITE_ARCHIVED')


def _current_orders(conn, ids, pg):
    current = {}
    for pos in range(0, len(ids), 250):
        part = ids[pos:pos + 250]
        marks = ','.join('?' for _ in part)
        sql = f"SELECT {','.join(_VERSION_COLUMNS)} FROM orders WHERE id IN ({marks}) ORDER BY id"
        for row in conn.execute(sql + (' FOR UPDATE' if pg else ''), part):
            current[row[0]] = dict(zip(_VERSION_COLUMNS, row))
    return current


def select_orders(conn, orders, sites, expected_site=None, expected_woo=None, *, preview=False):
    """在调用方的事务内解析复合身份、锁定站点及订单，返回允许写入的订单和备注范围。"""
    pg = hasattr(conn, '_raw')
    # 预读只用于减少远端备注请求，写入时必须在锁内重新判定。
    if not preview and not pg and orders:
        if not conn.in_transaction:
            conn.execute('BEGIN IMMEDIATE')
        else:
            # 已有事务不能嵌套 BEGIN。先升级为写事务，旧快照升级失败时由外层回滚。
            conn.execute('UPDATE sites SET id=id WHERE 0')

    selected, mapping, batches, urls = [], {}, defaultdict(list), {}
    note_ids = []
    for order in orders:
        url = order.get('source')
        if url not in mapping:
            matches = conn.execute('SELECT id FROM sites WHERE url=?', (url,)).fetchall()
            if len(matches) != 1:
                raise ValueError('订单来源未唯一匹配站点')
            mapping[url] = int(matches[0][0])
        sid = mapping[url]
        woo = str(order.get('id', ''))
        if sid not in sites and expected_site not in sites:
            selected.append(order)
            note_ids.append(make_oid(sid, woo))
            continue
        if ((expected_site is not None and expected_site != sid)
                or not re.fullmatch(r'[1-9][0-9]{0,18}', woo)
                or (expected_woo is not None and str(expected_woo) != woo)):
            raise ValueError('站点或订单身份不一致')
        urls[sid] = url
        batches[make_oid(sid, woo)].append(order)

    if not batches and expected_site not in sites:
        return selected, mapping, {}
    if batches and not preview:
        _lock_sites(conn, urls, pg)
    current = _current_orders(conn, sorted(batches), pg and not preview)
    skipped = {}
    for oid, batch in batches.items():
        old = current.get(oid)
        if old is not None and (old['source'] != batch[0]['source']
                                or str(old['woo_id']) != str(batch[0]['id'])):
            skipped[oid] = 'identity'
            continue
        winner, reason = decide(batch, old)
        if reason:
            skipped[oid] = reason
        else:
            selected.append(winner)
        # 同单多条载荷的备注无法归属到某一个版本。
        if len(batch) == 1 and reason in (None, 'repeat'):
            note_ids.append(oid)
    return selected, mapping, {'version_skips': skipped, 'version_note_ids': note_ids}
