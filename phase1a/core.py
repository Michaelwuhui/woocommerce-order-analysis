"""CZ02 / 907-2. No application imports, transport credentials or writes."""
import datetime as dt
from collections import Counter, defaultdict
import json
import re
import ssl
import http.client
from hashlib import sha256
from uuid import uuid4
from zoneinfo import ZoneInfo

STATUS = '/api/open/v2/invoice/invoiceStatus'
STOCK = '/api/open/v2/inventory/inventoryList'
TRACKS = '/api/open/v2/logistics/tracks'
BJ = dt.timezone(dt.timedelta(hours=8))
SOURCE_ZONE = 'Asia/Shanghai'
START = dt.date(2026, 12, 17)
TENANT = '907-2'
CODE = 'CZ02'
OUT = '已发货'
NUMBER = re.compile('[0-9]{1,20}')
WAYBILL = re.compile('[0-9]{24}')
PREFIX = re.compile('[a-z][a-z0-9]{0,39}|[0-9]+[a-z][a-z0-9]{0,35}')


def envelope(data, salt):
    """Wire-compatible with cz02_v2.envelope at 6cd0b336, fixed tenant."""
    fields = dict(appKey=TENANT, requestId=str(uuid4()),
                  timestamp=dt.datetime.now(BJ).strftime('%Y%m%d%H%M%S'),
                  data=json.dumps(data, ensure_ascii=False, separators=(',', ':'), allow_nan=False))
    text = ''.join(f'{k}={fields[k]}&' for k in sorted(fields))
    fields['sign'] = sha256((text + 'key=' + salt).encode()).hexdigest().upper()
    return fields


def body(path, refs):
    if path == STOCK and not refs:
        return dict(storehouseCode=CODE)
    if path not in (STATUS, TRACKS) or not 1 <= len(refs) <= 100 or len(set(refs)) != len(refs):
        raise ValueError('bad read operation')
    if any(not re.fullmatch('[a-z0-9]{2,60}', k) for k in refs):
        raise ValueError('bad reference')
    return dict(invoiceCodes=refs) if path == STATUS else dict(queryType=1, queryNo=refs)


def request(path, refs, salt):
    payload = envelope(body(path, refs), salt)
    conn = http.client.HTTPSConnection('cod.wy-spd.com', timeout=20, context=ssl.create_default_context())
    try:
        conn.request('POST', '/apicall' + path, json.dumps(payload).encode('utf8'),
                     {'Content-Type': 'application/json', 'Accept': 'application/json'})
        rsp = conn.getresponse()
        if rsp.status != 200:
            raise RuntimeError('unexpected HTTP status')
        raw = rsp.read(4000001)
        if len(raw) > 4000000:
            raise RuntimeError('oversize')
        data = json.loads(raw)
        if str(data.get('code')) != '1' or any(data.get(k) for k in ('failMessage','errorMsg','errorMessage')):
            raise RuntimeError('supplier rejected query')
        rows = data.get('datas')
        if not isinstance(rows, list) or any(not isinstance(x, dict) for x in rows):
            raise ValueError('invalid response')
        return rows
    finally:
        conn.close()


def prefixes(rows, sites, *, preview=False):
    """Return exact prefix -> site. Reject aliases that can consume order digits."""
    keys = {}
    for r in rows:
        if r['approved'] != 'YES' and not preview:
            continue
        p, sid = r['prefix'], int(r['site_id'])
        if not p and r['approved'] != 'YES':
            continue
        if not PREFIX.fullmatch(p) or sites.get(sid) != r['domain']:
            raise ValueError('unverified site or prefix')
        for prev in keys:
            short, long = sorted((p, prev), key=len)
            if p == prev or (long.startswith(short) and long[len(short):].isdigit()):
                raise ValueError('ambiguous prefix')
        keys[p] = sid
    return keys


def split_ref(keys, key):
    candidates = [(sid, key[len(p):]) for p, sid in keys.items()
                  if key.startswith(p) and NUMBER.fullmatch(key[len(p):])]
    if len(candidates) != 1:
        raise ValueError('unmapped reference')
    return candidates[0]


def identifiers(o):
    return {str(v) for v in (o['woo_id'], o['number']) if NUMBER.fullmatch(str(v))}


def references(keys, orders):
    return {k + n for o in orders for k, site in keys.items() if site == o['site_id']
            for n in identifiers(o)}


def when(raw, tz):
    if not isinstance(raw, str) or not re.fullmatch(
            r'\d{4}-\d\d-\d\d[ T]\d\d:\d\d:\d\d(?:\.\d{1,6})?(?:Z|[+-]\d\d:\d\d)?', raw):
        return None
    try:
        value = dt.datetime.fromisoformat(raw)
        if value.tzinfo is None:
            if not tz:
                return None
            zone = ZoneInfo(tz)
            value = value.replace(tzinfo=zone)
            if value.utcoffset() != value.replace(fold=1).utcoffset():
                return None
        return value.astimezone(dt.timezone.utc)
    except (ValueError, OverflowError, KeyError):
        return None


def group(rows, field, requested):
    result = defaultdict(list)
    for r in rows:
        ref = r.get(field)
        if ref not in requested:
            raise ValueError('unrequested response')
        result[ref].append(r)
    return result


def invalid(row):
    return (row.get('tenantCode', TENANT) != TENANT or row.get('storehouseCode', CODE) != CODE
            or any(row.get(k) for k in ('errorMessage','failMessage','errorMsg','row_error')))


def decide(refs, keys, orders, invoices, tracks, *, now, tz=None, allow_name=False):
    """Use all matching rows including older orders. Never infer shipment from a label alone."""
    by_id = defaultdict(list)
    for o in orders:
        for n in identifiers(o):
            by_id[(o['site_id'], n)].append(o)
    bills = group(invoices, 'invoiceCode', refs)
    traces = group(tracks, 'orderNo', refs)
    decisions = []
    for ref in sorted(refs):
        sid, n = split_ref(keys, ref)
        found = by_id[(sid, n)]
        o = found[0] if len(found) == 1 else {}
        inv = bills[ref][0] if len(bills[ref]) == 1 else {}
        track = traces[ref][0] if len(traces[ref]) == 1 else {}
        way = inv.get('pickCode') if isinstance(inv.get('pickCode'), str) else None
        name = inv.get('statusName')
        status = str(inv.get('status', ''))
        raw = inv.get('outboundTime')
        at = when(raw, tz or SOURCE_ZONE)
        d = dict(ref=ref, site=sid, order=o, found=len(found), inv=inv, track=track, way=way, at=at)
        reasons = []
        if len(bills[ref]) != 1:
            reasons.append('invoice_duplicate' if bills[ref] else 'no_invoice')
        elif invalid(inv):
            reasons.append('invoice_scope')
        elif (status and status != '60') or (name and name != OUT) or not raw:
            reasons.append('not_outbound')
        else:
            if status != '60' and not (allow_name and 'status' not in inv and name == OUT
                                       and isinstance(raw, str) and re.fullmatch(
                                           '[0-9]{4}-[0-9]{2}-[0-9]{2} [0-9]{2}:[0-9]{2}:[0-9]{2}', raw)
                                       and tz in (None, SOURCE_ZONE)):
                reasons.append('no_numeric_60')
            if not at or at > now or at.astimezone(BJ).date() < START:
                reasons.append('time_unverified')
            if not isinstance(way, str) or not WAYBILL.fullmatch(way):
                reasons.append('invalid_waybill')
            if (not track or invalid(track) or track.get('expressNo') != way
                    or track.get('invoiceCode',ref) != ref or str(inv.get('isOut',1)) != '1'):
                reasons.append('track_conflict')
        if len(found) != 1:
            reasons.append('ambiguous_order' if found else 'no_order')
        elif not o.get('woo_id') or o['status'] not in ('processing','on-hold','shipped','completed'):
            reasons.append('order_hold')
        elif o.get('warehouse_id') not in (None, o.get('cz_id')) or o.get('financial_hold'):
            reasons.append('owned_elsewhere')
        elif o.get('has_log') and not o.get('ours'):
            reasons.append('manual_log')
        d['reasons'] = reasons
        decisions.append(d)
    seen = [d for d in decisions if d['inv']]
    counts = Counter(d['order'].get('id') for d in seen)
    used = Counter(d['way'] for d in seen if isinstance(d['way'], str))
    for d in seen:
        if (d['order'] and counts[d['order']['id']] > 1) or (
                isinstance(d['way'], str) and d['way'] and used[d['way']] > 1):
            d['reasons'].append('duplicate_claim')
    return decisions
