"""CZ02 supplier API. No implicit configuration, web session, redirects or write retries."""

from datetime import datetime, timezone
import re

import requests

from parcel_promise import Hold, require

WAREHOUSE = 'CZ02'
INVOICE = '/invoice/create'
STATUS = '/api/last/invoice/invoiceStatus'
STOCK = '/api/last/inventory/inventoryList'
TRACKS = '/api/logistics/tracks'

STATES = {
    '已创建': 'accepted',
    '已下单': 'accepted',
    '待发货': 'accepted',
    '已关联物流号': 'label_ready',
    '开始拣货': 'picking',
    '拣货中': 'picking',
    '待复核': 'picking',
    '已打包': 'packed',
    '已发货': 'shipped',
    '配送中': 'in_transit',
    '已签收': 'delivered',
    '拒收': 'refused',
    '已拒收': 'refused',
    '退回中': 'returning',
    '已退回': 'returned',
}
OUTBOUND = {'shipped', 'in_transit', 'delivered', 'refused', 'returning', 'returned'}
NUMERIC = {
    '5': {'accepted', 'picking'},
    '10': {'accepted', 'picking', 'packed', 'label_ready'},
    '60': {'shipped'},
    '70': {'in_transit'},
    '80': {'delivered'},
    '90': {'refused', 'returned', 'returning'},
}


def identifier(value):
    require(isinstance(value, str) and re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9_.-]{0,95}', value), 'identity')
    return value


def timestamp(value, zone):
    require(
        isinstance(value, str)
        and re.fullmatch(r'\d{4}-\d\d-\d\d[T ]\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)?', value),
        'time',
    )
    try:
        when = datetime.fromisoformat(value.replace('Z', '+00:00'))
        if when.tzinfo is None:
            require(zone is not None, 'timezone')
            when = when.replace(tzinfo=zone)
            require(
                when.utcoffset() is not None and when.replace(fold=1).utcoffset() == when.utcoffset(), 'time'
            )
        return when.astimezone(timezone.utc).isoformat()
    except Hold:
        raise
    except (TypeError, ValueError, OverflowError):
        raise Hold('time') from None


def valid_row(row, account):
    require(isinstance(row, dict), 'protocol')
    require(
        row.get('storehouseCode', WAREHOUSE) == WAREHOUSE and row.get('tenantCode', account) == account,
        'identity',
    )
    require(not any(row.get(k) for k in ('errorMsg', 'failMessage', 'errorMessage')), 'provider_error')


def single(data, account):
    require(isinstance(data, list) and len(data) <= 1, 'ambiguous')
    if not data:
        return None
    valid_row(data[0], account)
    return data[0]


class Cz02Client:
    """Use a separately provisioned API secret. No fallback to the HU or portal credential."""

    def __init__(self, *, account, base_url, salt, clock_zone=None, allow_create=False, session=None):
        self.account = identifier(account)
        require(
            isinstance(base_url, str)
            and re.fullmatch(r'https://(?:cod\.kuasuda\.com|[a-z0-9-]+\.invalid)/apicall/?', base_url),
            'endpoint',
        )
        require(isinstance(salt, str) and re.fullmatch(r'[!-~]{1,512}', salt), 'credential')
        self.base_url = base_url.rstrip('/')
        self._salt = salt
        self.clock_zone = clock_zone
        self.allow_create = allow_create is True
        self._session = session if session is not None else requests.Session()
        self._session.trust_env = False

    def close(self):
        self._session.close()

    def _post(self, path, body):
        create = path == INVOICE
        require(path in (STOCK, STATUS, TRACKS, INVOICE) and (not create or self.allow_create), 'disabled')
        error = 'outcome_unknown' if create else 'unavailable'
        try:
            response = self._session.post(
                self.base_url + path,
                headers={'salt': self._salt, 'Accept': 'application/json'},
                json=body,
                timeout=(4, 15),
                allow_redirects=False,
                verify=True,
            )
            require(response.status_code == 200, error)
            obj = response.json()
        except (requests.RequestException, ValueError, TypeError):
            raise Hold(error) from None
        require(isinstance(obj, dict) and str(obj.get('code')) == '1' and 'datas' in obj, error)
        require(not obj.get('errorMsg') and not obj.get('failMessage'), error)
        return obj['datas']

    def inventory(self):
        data = self._post(STOCK, {'storehouseCode': WAREHOUSE})
        require(isinstance(data, list), 'protocol')
        available = {}
        for row in data:
            valid_row(row, self.account)
            code = row.get('product_sku_barcode')
            require(
                isinstance(code, str) and code.strip() == code and code and code not in available, 'mapping'
            )
            total, locked, qty = (row.get(k) for k in ('quantity', 'lock_quantity', 'available_quantity'))
            require(
                all(type(x) is int and x >= 0 for x in (total, locked, qty)) and qty <= total - locked,
                'stock',
            )
            available[code] = qty
        return available

    def lookup(self, code):
        """The documented status example has no invoiceCode. Never correlate batch rows by order."""
        identifier(code)
        row = single(self._post(STATUS, {'invoiceCodes': [code]}), self.account)
        proof = single(self._post(TRACKS, {'queryType': 1, 'queryNo': [code]}), self.account)
        if row is None and proof is None:
            return None
        require(row is not None, 'unavailable')
        require(row.get('invoiceCode', code) == code, 'identity')
        pick = row.get('pickCode') or None
        if pick is not None:
            identifier(pick)
        if proof is not None:
            require(proof.get('orderNo') == code and proof.get('expressNo') == pick and pick, 'identity')
            require(proof.get('invoiceCode', code) == code, 'identity')
        else:
            require(row.get('invoiceCode') == code, 'unavailable')
        state = STATES.get(str(row.get('statusName')))
        require(state, 'conflict')
        if 'status' in row:
            require(state in NUMERIC.get(str(row['status']), ()), 'conflict')
        if proof and proof.get('statusName'):
            require(STATES.get(str(proof['statusName'])) == state, 'conflict')
        created = timestamp(row.get('createTime'), self.clock_zone)
        result = dict(status=state, tracking=pick, accepted_at=created)
        if row.get('uploadTime'):
            result['uploaded_at'] = timestamp(row['uploadTime'], self.clock_zone)
        if state in OUTBOUND:
            require(pick and row.get('outboundTime'), 'proof')
            require(proof, 'unavailable')
            require(str(proof.get('isOut', 1)) == '1' and str(row.get('isOut', 1)) == '1', 'conflict')
            result['dispatched_at'] = timestamp(row['outboundTime'], self.clock_zone)
            require(
                datetime.fromisoformat(result['dispatched_at']) >= datetime.fromisoformat(created), 'time'
            )
        else:
            require(
                not row.get('outboundTime')
                and not row.get('deliverTime')
                and str(row.get('isOut', 0)) == '0'
                and (not proof or str(proof.get('isOut', 0)) == '0'),
                'conflict',
            )
            require(state != 'label_ready' or pick, 'tracking')
        for key in ('currency', 'invoicePrice', 'channelCode', 'polandParcelLocker'):
            for source in (row, proof or {}):
                if key in source:
                    require(key not in result or result[key] == source[key], 'conflict')
                    result[key] = source[key]
        return result

    def create(self, invoice):
        """One reviewed invoice per call. A returned waybill is not proof of dispatch."""
        require(isinstance(invoice, dict) and invoice.get('storehouseCode') == WAREHOUSE, 'warehouse')
        code = identifier(invoice.get('invoiceCode'))
        require(
            invoice.get('currency') == 'PLN'
            and invoice.get('contry') == '波兰'
            and invoice.get('channelCode') in ('欧洲备货-55HU', '欧洲备货-55ZTG')
            and invoice.get('invoiceDetailsCreateRequests')
            and 'tenantCode' not in invoice,
            'scope',
        )
        data = self._post(INVOICE, [invoice])
        # Even code=1 can carry a per-row rejection. Don't persist messages or recipient data.
        if isinstance(data, list) and len(data) == 1 and isinstance(data[0], dict):
            if data[0].get('errorMsg') and data[0].get('invoiceCode') == code:
                raise Hold('provider_error')
        require(isinstance(data, dict) and data.get('invoiceCode', code) == code, 'outcome_unknown')
        valid_row(data, self.account)
        require(data.get('pickCode'), 'outcome_unknown')
        return identifier(data['pickCode'])
