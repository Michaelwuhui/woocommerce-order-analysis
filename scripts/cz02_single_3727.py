"""One HK-relayed V2 pilot. Default is read-only. No other site/order or Woo writes."""

import argparse
from datetime import datetime
import gzip
import hmac
import json
import os
from pathlib import Path
import re
import subprocess
import sys

if __name__ == '__main__':
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from cz02_api import BEIJING, STATES, Cz02Client
from cz02_invoice import invoice, stock_check
from cz02_v2 import BASE_URL, INVOICE, STATUS, STOCK
from inpost_export import normalize_polish_phone
from parcel_promise import Hold, minor, require

SITE = 'hifancypolska.pl'
REF = 'hifancypl3727'
DISPLAY = '3101'
ALIAS = 'hifancypl' + DISPLAY
CONFIRM = '确认推送 ' + REF
GOODS = {'W50K-WI': 3, 'W50K-LI': 2}
LOCKER = 'CWI02M'
POINT = ['Długa 531', 'Czarnochowice', '32-020']
ROOT = Path.home() / '.agents/skills/cz02-order-uploader'
STATE = Path.home() / '.woo-cz02'
ATTEMPT = STATE / (REF + '.attempt')
SSH = [
    'ssh',
    '-T',
    '-o',
    'BatchMode=yes',
    '-o',
    'StrictHostKeyChecking=yes',
    '-o',
    'UpdateHostKeys=no',
    '-o',
    'ClearAllForwardings=yes',
    '-o',
    'ControlMaster=no',
    '-o',
    'ControlPath=none',
    '-o',
    'ConnectTimeout=10',
    'cangfu_hk',
    'env PYTHONDONTWRITEBYTECODE=1 python3 -I -B -',
]

# Exact primary key, never a display-only lookup. Only contact fields needed by the carrier.
SQL = r"""
BEGIN ISOLATION LEVEL REPEATABLE READ READ ONLY;
SELECT json_agg(t) FROM (
 SELECT o.id,o.woo_id,o.number,o.date_created_gmt,o.date_modified_gmt,o.currency,o.payment_method,
        o.total::text AS total,o.status,o.refunds::jsonb AS refunds,o.warehouse_id,
        (o.date_paid IS NOT NULL AND o.date_paid<>'') AS paid,
        (coalesce(o.is_undelivered,false) OR coalesce(o.is_problem_return,false)) AS problem,
        jsonb_build_object('first_name',o.billing::jsonb->>'first_name','last_name',o.billing::jsonb->>'last_name',
            'phone',o.billing::jsonb->>'phone','email',o.billing::jsonb->>'email') AS billing,
        jsonb_build_object('first_name',o.shipping::jsonb->>'first_name','last_name',o.shipping::jsonb->>'last_name',
            'country',o.shipping::jsonb->>'country') AS shipping,
        (SELECT json_agg(json_build_object('method_id',l->>'method_id','id',l->>'id'))
            FROM jsonb_array_elements(o.shipping_lines::jsonb) l) AS shipping_lines,
        (SELECT json_agg(json_build_object('id',l->>'id','sku',l->>'sku','quantity',l->'quantity'))
            FROM jsonb_array_elements(o.line_items::jsonb) l) AS line_items,
        (SELECT json_agg(m->>'value') FROM jsonb_array_elements(o.meta_data::jsonb) m
            WHERE m->>'key' IN ('_paczkomat_id','paczkomat_key','Wybrany paczkomat')) AS points,
        (EXISTS(SELECT FROM shipping_logs l WHERE l.order_id=o.id)
         OR EXISTS(SELECT FROM oms_fulfillments f WHERE f.order_id=o.id)
         OR EXISTS(SELECT FROM external_operations e WHERE e.order_id=o.id AND e.operation_type='ship_order')
         OR EXISTS(SELECT FROM jsonb_array_elements(o.meta_data::jsonb) m
                   WHERE m->>'key' ~* 'tracking|waybill' AND m->>'value' NOT IN ('','[]','{}'))
         OR EXISTS(SELECT FROM orders x WHERE x.source=o.source AND x.id<>o.id AND x.number='3727')
         OR EXISTS(SELECT FROM orders x WHERE x.source=o.source AND x.id<>o.id
            AND x.status IN ('processing','on-hold','shipped','completed')
            AND left(x.date_created_gmt,10) BETWEEN '2026-12-17' AND '2026-12-21'
            AND abs(extract(epoch FROM x.date_created_gmt::timestamp-o.date_created_gmt::timestamp))<=172800
            AND (lower(x.billing::jsonb->>'email')=lower(o.billing::jsonb->>'email')
            OR right(regexp_replace(x.billing::jsonb->>'phone','[^0-9]','','g'),9)
              =right(regexp_replace(o.billing::jsonb->>'phone','[^0-9]','','g'),9)))) AS conflict
 FROM orders o JOIN sites s ON s.url=o.source
 WHERE s.id=39 AND s.url='https://hifancypolska.pl' AND s.country='PL' AND s.api_status='ok'
   AND o.id='39-3727' AND o.woo_id=3727
) t;
ROLLBACK;
"""


def hk(program, timeout=45):
    try:
        proc = subprocess.run(SSH, input=program.encode('utf8'), capture_output=True, timeout=timeout)
        require(proc.returncode == 0, 'relay')
        return json.loads(proc.stdout)
    except (OSError, subprocess.SubprocessError, ValueError):
        raise Hold('relay') from None


def read_order():
    program = (
        """import subprocess,sys
cmd=['sudo','-n','-u','postgres','env','PGOPTIONS=-c default_transaction_read_only=on -c lock_timeout=1200 -c statement_timeout=12000',
'psql','-qAt','-X','-v','ON_ERROR_STOP=1','-d','woo_analysis']
p=subprocess.run(cmd,input="""
        + repr(SQL.encode())
        + """,capture_output=True,timeout=18,check=True)
sys.stdout.buffer.write(p.stdout)
"""
    )
    rows = hk(program)
    require(isinstance(rows, list) and len(rows) == 1, 'source')
    return rows[0]


WIRE = """import json,ssl,http.client
def query(path, body, enabled):
    if path not in ('/api/open/v2/invoice/invoiceStatus','/api/open/v2/inventory/inventoryList',
                    '/api/open/v2/invoice/create') or body.get('appKey')!='907-2': raise ValueError()
    args=json.loads(body['data'])
    if path.endswith('/create'):
        if not enabled or len(args)!=1 or args[0]['invoiceCode']!='hifancypl3727' or args[0]['storehouseCode']!='CZ02':
            raise ValueError()
    elif path.endswith('/invoiceStatus'):
        if args['invoiceCodes'] not in (['hifancypl3727'],['hifancypl3101']): raise ValueError()
    elif args!={'storehouseCode':'CZ02'}: raise ValueError()
    c=http.client.HTTPSConnection('cod.wy-spd.com',context=ssl.create_default_context(),timeout=15)
    try:
        c.request('POST','/apicall'+path,json.dumps(body,ensure_ascii=False,separators=(',',':')).encode('utf8'),
                  {'Content-Type':'application/json','Accept':'application/json'})
        response=c.getresponse()
        if response.status!=200: raise ValueError()
        doc=json.loads(response.read(2000001))
        if str(doc.get('code'))!='1' or any(doc.get(k) for k in ('errorMsg','failMessage','errorMessage')):
            raise ValueError()
        rows=doc['datas']
        if not isinstance(rows,list): raise ValueError()
        allowed={'storehouseCode','tenantCode','invoiceCode','pickCode','status','statusName','channelCode',
                 'currency','invoicePrice','polandParcelLocker','product_sku_barcode','quantity','lock_quantity','available_quantity'}
        safe=[]
        for row in rows:
            if not isinstance(row,dict) or any(row.get(k) for k in ('errorMsg','errorMessage','failMessage')):
                raise ValueError()
            safe.append({k:v for k,v in row.items() if k in allowed})
        return {'code':1,'datas':safe}
    finally:
        c.close()
"""


class Reply:
    status_code = 200

    def __init__(self, data):
        self.data = data

    def json(self):
        return self.data


class Relay:
    def __init__(self):
        self.authorized = None

    def close(self):
        self.authorized = None

    def post(self, url, *, json, **kwargs):
        path = url.removeprefix(BASE_URL)
        require(url == BASE_URL + path and path in (STATUS, STOCK, INVOICE), 'endpoint')
        write = path == INVOICE
        if write:
            require(
                self.authorized is not None
                and hmac.compare_digest(self.authorized, json['data'].encode('utf8')),
                'approval',
            )
            self.authorized = None
            check_ledger()
            # Claim BEFORE I/O. Timeouts, errors and crashes never reopen a write path.
            STATE.mkdir(mode=0o700, exist_ok=True)
            try:
                with ATTEMPT.open('x', encoding='ascii') as f:
                    f.write(datetime.now(BEIJING).isoformat())
                    f.flush()
                    os.fsync(f.fileno())
            except OSError:
                raise Hold('prior_attempt') from None
        try:
            return Reply(
                hk(
                    WIRE
                    + '\nprint(json.dumps(query('
                    + repr(path)
                    + ','
                    + repr(json)
                    + ','
                    + repr(write)
                    + ')))\n'
                )
            )
        except Hold:
            raise Hold('outcome_unknown' if write else 'unavailable') from None


def check_ledger():
    ledger = json.loads((ROOT / 'state/uploaded_orders.json').read_text('utf-8-sig'))
    require(
        not any(
            x['cust_order_no'].casefold() in (REF, ALIAS)
            or (x.get('domain') == SITE and str(x.get('wc_order_id')) == '3727')
            for x in ledger.values()
        ),
        'local_duplicate',
    )


def resolved_assets():
    sites = json.loads((ROOT / 'config/my_sites.json').read_text('utf-8-sig'))['sites']
    require(
        [
            (r['domain'], r['prefix'])
            for r in sites
            if r.get('enabled') and (r['domain'] == SITE or r['prefix'].casefold() == 'hifancypl')
        ]
        == [(SITE, 'hifancypl')],
        'prefix',
    )
    check_ledger()
    points = json.loads(gzip.decompress((ROOT / 'data/inpost_points_pl.json.gz').read_bytes()))
    require(points[LOCKER][:3] == POINT, 'locker')
    catalog = json.loads((ROOT / 'data/cz02_skus.json').read_text('utf-8-sig'))
    for sku in GOODS:
        row = catalog[sku]
        require(row['sku'] == sku and row.get('series') and row.get('flavor'), 'mapping')
        row['productSkuName'] = row['series'] + ' - ' + row['flavor']
    return catalog, points


def build(order, catalog, points, include_ids=False):
    require(
        order['id'] == '39-3727' and order['woo_id'] == 3727 and str(order['number']) == DISPLAY, 'identity'
    )
    require(
        order['date_created_gmt'] == '2026-12-19T05:25:33'
        and not order['conflict']
        and not order['problem']
        and not order['paid']
        and order['warehouse_id'] is None,
        'review',
    )
    require(order['payment_method'] == 'cod' and minor(order['total']) == 37240, 'amount')
    require(
        len(order['shipping_lines']) == 1
        and order['shipping_lines'][0]['method_id'] == 'inpost_paczkomaty'
        and order['shipping']['country'] == 'PL',
        'service',
    )
    require(
        order['points']
        and all(re.search(r'\bCWI02M\b', v) for v in order['points'])
        and any(POINT[1] in v and POINT[2] in v for v in order['points']),
        'locker',
    )
    lines = order['line_items']
    require(len(lines) == 2 and {row['sku']: row['quantity'] for row in lines} == GOODS, 'mapping')
    party = order['billing']
    parcel = dict(
        service='inpost_locker',
        warehouse='CZ02',
        pool='907-2',
        cod=37240,
        items={str(x['id']): x['quantity'] for x in lines},
        target=dict(locker_code=LOCKER, phone=normalize_polish_phone(party['phone']), email=party['email']),
    )
    rule = {'cz02': dict(warehouse='CZ02', pool='907-2', include_stock_ids=include_ids)}
    p = invoice(order, parcel, rule, prefixes={'39': 'hifancypl'}, catalog=catalog, points=points)
    require(
        p['invoiceCode'] == REF
        and p['channelCode'] == '欧洲备货-55ZTG'
        and p['polandParcelLocker'] == LOCKER
        and p['province'] == 'Małopolskie'
        and [p['detail'], p['city'], p['zipCode']] == POINT
        and p['invoicePrice'] == '372.40'
        and p['productType'] == 'S'
        and p['packType'] == '0'
        and p['addressExt1'] == ''
        and len(p['invoiceDetailsCreateRequests']) == 2
        and {x['productSkuBarcode']: x['quantity'] for x in p['invoiceDetailsCreateRequests']} == GOODS,
        'review',
    )
    return p


def redacted(p):
    keep = (
        'storehouseCode',
        'invoiceCode',
        'packType',
        'contry',
        'currency',
        'invoicePrice',
        'channelCode',
        'productType',
        'polandParcelLocker',
        'province',
        'city',
        'detail',
        'zipCode',
        'addressExt1',
        'invoiceDetailsCreateRequests',
    )
    return [{**{k: p[k] for k in keep}, 'consignee': '***', 'tel': '***', 'email': '***'}]


def get_salt():
    text = (ROOT / 'config/.env').read_text('utf-8-sig')
    salts = re.findall(r'(?m)^KUASUDA_API_SECRET=([!-~]+)\s*$', text)
    require(len(salts) == 1, 'credential')
    return salts[0].strip("'\"")


def run(args):
    sending = args.confirm is not None
    require(not sending or (args.confirm == CONFIRM and args.review and not args.status_only), 'approval')
    relay = Relay()
    salt = get_salt()
    client = Cz02Client(account='907-2', base_url=BASE_URL, salt=salt, session=relay)
    if args.status_only:
        row = client.invoice_status(REF)
        if row is None:
            return dict(invoiceCode=REF, found=False)
        pick = row.get('pickCode')
        require(not pick or (isinstance(pick, str) and re.fullmatch('[0-9]{24}', pick)), 'tracking')
        require(row.get('statusName') in STATES, 'conflict')
        return dict(invoiceCode=REF, found=True, statusName=row['statusName'], pickCode=pick)
    require(not ATTEMPT.exists(), 'prior_attempt')
    order = read_order()
    catalog, points = resolved_assets()
    payload = build(order, catalog, points, args.include_stock_ids)
    stock = client.inventory()
    stock_check(payload, stock)
    require(client.invoice_status(ALIAS) is None and client.invoice_status(REF) is None, 'duplicate')
    data = json.dumps([payload], ensure_ascii=False, separators=(',', ':'), allow_nan=False).encode('utf8')
    review = hmac.digest(salt.encode(), order['date_modified_gmt'].encode() + b'\0' + data, 'sha256').hex()
    if not sending:
        return dict(
            mode='preview',
            as_of=datetime.now(BEIJING).isoformat(timespec='seconds'),
            woo_id=3727,
            number=DISPLAY,
            orders_status=order['status'],
            duplicate=False,
            stock_rows=len(stock),
            available={k: stock[k] for k in GOODS},
            review=review,
            data=redacted(payload),
        )
    require(hmac.compare_digest(review, args.review), 'changed')

    def recheck(candidate):
        # This callback runs inside the process + OS lock after the throttle delay.
        require(not ATTEMPT.exists(), 'prior_attempt')
        require(client.invoice_status(ALIAS) is None, 'duplicate')
        latest = read_order()
        require(latest == order, 'changed')
        require(build(latest, *resolved_assets(), args.include_stock_ids) == candidate, 'changed')
        relay.authorized = data
        return True

    client.before_create = recheck
    client.allow_create = True
    try:
        client.create(payload)
        return dict(mode='verified_readback', **client.last_verified)
    finally:
        client.allow_create = False
        client.before_create = None
        client.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--confirm')
    parser.add_argument('--review')
    parser.add_argument('--status-only', action='store_true')
    parser.add_argument('--include-stock-ids', action='store_true')
    try:
        result = run(parser.parse_args())
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0
    except Hold as exc:
        print('blocked:', str(exc), 'attempt_reserved:', ATTEMPT.exists(), file=sys.stderr)
    except Exception as exc:
        print('blocked:', type(exc).__name__, 'attempt_reserved:', ATTEMPT.exists(), file=sys.stderr)
    return 1


if __name__ == '__main__':
    raise SystemExit(main())
