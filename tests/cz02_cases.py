"""Fictitious stationery and an offline double of the supplier's published API."""

from datetime import datetime
from hashlib import sha256
import json
import re

from cz02_api import Cz02Client, INVOICE, STOCK, STATUS, TRACKS
from shipping_review import BEIJING

BASE = 'https://warehouse.invalid/apicall'
DEFAULT_CREATE = object()
PREFIXES = {'1': 'ONE', '2': 'TWO'}
POINTS = {'LAB90K': ['Locker road 9', 'Sample', '00-002']}
NOW = datetime(2026, 12, 17, 14, 10, tzinfo=BEIJING)


def catalogue():
    return {
        'NOTEBOOK': dict(
            productName='测试本',
            productSkuName='Notebook',
            productSkuBarcode='BOOK01',
            hsCode='482010',
            mPid='NOTEBOOK',
            nsPid='LAB01',
            productType='P',
        )
    }


class Reply:
    def __init__(self, body, status=200):
        self.body = body
        self.status_code = status

    def json(self):
        if isinstance(self.body, Exception):
            raise self.body
        return self.body


class Portal:
    def __init__(self):
        self.calls = []
        self.request_ids = set()
        self.responses = {
            STOCK: [dict(product_sku_barcode='BOOK01', quantity=3, lock_quantity=1, available_quantity=2)],
            INVOICE: DEFAULT_CREATE,
            STATUS: [],
            TRACKS: [],
        }

    def client(self, write=True):
        return Cz02Client(
            account='lab-account',
            base_url=BASE,
            salt='example-fixture',
            clock_zone=BEIJING,
            allow_create=write,
            session=self,
        )

    def post(self, url, **kwargs):
        assert url.startswith(BASE + '/') and not self.trust_env
        assert 'salt' not in kwargs['headers'] and kwargs['headers']['Content-Type'] == 'application/json'
        assert not kwargs['allow_redirects'] and kwargs['verify'] and kwargs['timeout'] == (4, 15)
        path = url[len(BASE) :]
        data = kwargs['json']
        assert set(data) == {'appKey', 'data', 'timestamp', 'requestId', 'sign'}
        assert data['requestId'] not in self.request_ids
        self.request_ids.add(data['requestId'])
        assert re.fullmatch('[0-9]{14}', data['timestamp'])
        expected = (
            f"appKey={data['appKey']}&data={data['data']}&requestId={data['requestId']}"
            f"&timestamp={data['timestamp']}&key=example-fixture"
        )
        assert sha256(expected.encode('utf-8')).hexdigest().upper() == data['sign']
        inner = json.loads(data['data'])
        self.calls.append((path, inner))
        result = self.responses[path]
        if result is DEFAULT_CREATE:
            result = [
                {
                    'invoiceCode': inner[0]['invoiceCode'],
                    'pickCode': '6' * 24,
                    'labelUrl': 'https://private.invalid',
                }
            ]
        if callable(result):
            result = result()
        if isinstance(result, Exception):
            raise result
        if (
            path == INVOICE
            and isinstance(result, list)
            and len(result) == 1
            and isinstance(result[0], dict)
        ):
            if result[0].get('pickCode'):
                self.responses[STATUS] = [dict(result[0], statusName='已关联物流号')]
        return result if isinstance(result, Reply) else Reply({'code': 1, 'datas': result})

    def status(self, code, name='已发货', pick='TRACK01', sent=True):
        info = dict(invoiceCode=code, statusName=name, pickCode=pick, createTime='2026-12-17 14:11:00')
        if sent:
            info.update(outboundTime='2026-12-17 15:10:00')
        self.responses[STATUS] = [info]
        self.responses[TRACKS] = [dict(orderNo=code, expressNo=pick, statusName=name, tracks=[])]
        return info
