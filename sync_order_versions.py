"""Opt-in source revision protection shared by both Woo order writers.

Run in the caller's write transaction. This module neither commits nor publishes
anything. Only composite IDs and reason codes may enter the operational log.
"""

from collections import defaultdict
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
import json
import logging
import os
import re

from oid_utils import make_oid

REASONS = {
    'stale': '旧版本未覆盖现有订单',
    'repeat': '同一版本订单已处理',
    'conflict': '同一修改时间的订单内容冲突，需回源核实',
    'missing': '缺少可信修改时间，需回源核实',
    'identity': '本地订单来源不符，需核实站点身份',
    'history': '历史补录单有新版本，需人工复核',
}


def pilot_sites():
    config = os.getenv('WOO_SYNC_VERSION_SITES', '').strip()
    if not config:
        return set()
    parts = [item.strip() for item in config.split(',')]
    if not all(re.fullmatch(r'[1-9][0-9]{0,15}', part) for part in parts):
        logging.getLogger(__name__).error('Invalid WOO_SYNC_VERSION_SITES. Version pilot disabled.')
        return set()
    return {int(item) for item in parts}


def delivery_limit(site_id, delivery_ids):
    """Limit success, rejection and error receipts to the same fetch generation."""
    if delivery_ids is None:
        return (" AND 1=0" if site_id in pilot_sites() else ""), ()
    if not isinstance(delivery_ids, list) or any(type(v) is not int or v <= 0 for v in delivery_ids):
        raise ValueError("Invalid delivery references")
    if not delivery_ids:
        return " AND 1=0", ()
    marks = ','.join('?' for _ in delivery_ids)
    return f" AND status='fetching' AND id IN ({marks})", tuple(delivery_ids)


def revision(row):
    # Woo GMT fields are UTC even without a suffix. Naked site wall time is
    # ambiguous (notably at the autumn clock change) and must not be compared.
    gmt = row.get('date_modified_gmt')
    value = gmt or row.get('date_modified')
    if not isinstance(value, str) or not re.fullmatch(
        r'\d{4}-\d\d-\d\d[T ]\d\d:\d\d:\d\d(?:\.\d{1,6})?(?:Z|[+-]\d\d:\d\d)?', value
    ):
        return None
    try:
        instant = datetime.fromisoformat(value.replace('Z', '+00:00'))
        if instant.tzinfo is None:
            return instant.replace(tzinfo=timezone.utc) if gmt else None
        if gmt and instant.utcoffset().total_seconds() != 0:
            return None
        return instant.astimezone(timezone.utc)
    except (ValueError, OverflowError):
        return None


def facts(row):
    """Compare operational fields, including decoded JSON, without logging PII."""
    value = {}
    for key in (
        'shipping',
        'billing',
        'line_items',
        'shipping_lines',
        'meta_data',
        'refunds',
        'fee_lines',
        'tax_lines',
        'coupon_lines',
    ):
        field = row.get(key)
        if isinstance(field, str):
            try:
                field = json.loads(field)
            except ValueError:
                pass
        value[key] = field
    for key in ('total', 'total_tax', 'shipping_total', 'shipping_tax', 'discount_total', 'discount_tax'):
        raw = row.get(key)
        try:
            value[key] = Decimal(str(raw)) if raw is not None else None
        except InvalidOperation:
            value[key] = str(raw)
    for key in (
        'status',
        'number',
        'currency',
        'payment_method',
        'transaction_id',
        'customer_note',
        'order_key',
    ):
        value[key] = str(row.get(key) or '')
    return value


def decide(batch, current):
    """Choose at most one newest version, never break an equal-time tie by arrival."""
    stamps = [revision(row) for row in batch]
    if None in stamps:
        return None, 'missing'
    newest = max(stamps)
    candidates = [row for stamp, row in zip(stamps, batch) if stamp == newest]
    chosen = candidates[0]
    if current:
        previous = revision(current)
        if previous is None:
            return None, 'missing'
        if newest < previous:
            return None, 'stale'
        if newest == previous:
            candidates.append(current)
    if len(candidates) > 1:
        data = facts(chosen)
        if any(facts(row) != data for row in candidates[1:]):
            return None, 'conflict'
    if current and newest == previous:
        return None, 'repeat'
    return chosen, None


def select_orders(conn, orders, sites, expected_site=None, expected_woo=None):
    """Read current site identity, serialize concurrent page/webhook arrivals.

    A per-site transaction lock also covers the first INSERT where SELECT FOR
    UPDATE alone would find no row. Only the selected sites take this lock.
    """
    selected, mapping, batches = [], {}, defaultdict(list)
    for order in orders:
        url = order.get('source')
        if url not in mapping:
            matches = conn.execute("SELECT id FROM sites WHERE url=?", (url,)).fetchall()
            if len(matches) != 1:
                raise ValueError('Unresolved source identity')
            mapping[url] = int(matches[0][0])
        sid = mapping[url]
        if sid not in sites and expected_site not in sites:
            selected.append(order)
            continue
        woo = str(order.get('id', ''))
        if (
            (expected_site is not None and sid != expected_site)
            or not re.fullmatch(r'[1-9][0-9]{0,18}', woo)
            or (expected_woo is not None and woo != str(expected_woo))
        ):
            raise ValueError('Mismatched site or order identity')
        batches[make_oid(sid, woo)].append(order)

    if not batches:
        return selected, mapping, {}, []
    pg = hasattr(conn, '_raw')
    if pg:
        from site_connection_service import lock_active_sites

        guarded_ids = sorted({mapping[batch[0]['source']] for batch in batches.values()})
        lock_active_sites(conn, guarded_ids)
        for sid in guarded_ids:
            conn.execute("SELECT pg_advisory_xact_lock(47823,hashtext(?))", (str(sid),))
    elif not conn.in_transaction:
        conn.execute('BEGIN IMMEDIATE')

    current = {}
    ids = sorted(batches)
    for pos in range(0, len(ids), 250):
        part = ids[pos : pos + 250]
        placeholders = ','.join('?' for _ in part)
        sql = f"""SELECT id,source,woo_id,date_modified_gmt,date_modified,status,number,currency,total,
                  total_tax,shipping_total,shipping_tax,discount_total,discount_tax,
                  payment_method,transaction_id,customer_note,order_key,
                  shipping,billing,line_items,shipping_lines,meta_data,refunds,fee_lines,tax_lines,coupon_lines
                  FROM orders WHERE id IN ({placeholders}) ORDER BY id"""
        for row in conn.execute(sql + (' FOR UPDATE' if pg else ''), part):
            current[row['id']] = dict(row)

    history = set()
    if os.getenv('WOO_PARCEL_HISTORY_GUARD') == 'lab':
        from parcel_store import lab
        lab(conn)
        history = {row[0] for row in conn.execute(
            "SELECT order_id FROM parcel_history WHERE order_id=ANY(?)", (ids,)
        )}
    skipped, note_ids = {}, []
    for oid, batch in batches.items():
        old = current.get(oid)
        if old and (old['source'] != batch[0]['source'] or str(old['woo_id']) != str(batch[0]['id'])):
            skipped[oid] = 'identity'
            continue
        winner, reason = decide(batch, old)
        if oid in history:
            skipped[oid] = reason or 'history'
            continue
        if reason:
            skipped[oid] = reason
        else:
            selected.append(winner)
        # Notes have their own IDs and can arrive without a new order version.
        # Multi-version pages cannot unambiguously attribute their notes.
        if reason in (None, 'repeat') and len(batch) == 1:
            note_ids.append(oid)
    return selected, mapping, skipped, note_ids
