"""CZ02 supplier API. No implicit configuration, web session, redirects or write retries."""

from datetime import datetime, timezone
import re

import requests

from cz02_v2 import BASE_URL, INVOICE, STATUS, STOCK, TRACKS, envelope
from parcel_promise import Hold, require

WAREHOUSE = 'CZ02'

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


def index_rows(rows, field, codes, account):
    require(isinstance(rows, list), 'protocol')
    found = {}
    for row in rows:
        valid_row(row, account)
        key = identifier(row.get(field))
        require(key in codes, 'identity')
        require(key not in found, 'ambiguous')
        found[key] = row
    return found


class Cz02Client:
    """Use a separately provisioned API secret. No fallback to the HU or portal credential."""

    def __init__(
        self,
        *,
        account,
        base_url,
        salt,
        app_key=None,
        owner_code=None,
        clock_zone=None,
        allow_create=False,
        session=None
    ):
        self.account = identifier(account)
        self.app_key = self.account if app_key is None else identifier(app_key)
        self.owner_code = identifier(owner_code) if owner_code is not None else None
        require(
            isinstance(base_url, str)
            and (
                base_url in (BASE_URL, BASE_URL + '/')
                or (session is not None and re.fullmatch(r'https://[a-z0-9-]+\.invalid/apicall/?', base_url))
            ),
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
                headers={'Accept': 'application/json', 'Content-Type': 'application/json'},
                json=envelope(body, app_key=self.app_key, api_salt=self._salt, owner_code=self.owner_code),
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
        return self.lookup_many([code])[code]

    def lookup_many(self, codes):
        """Two signed reads. V2 can omit pre-dispatch parcels from the logistics response."""
        require(isinstance(codes, list) and 1 <= len(codes) <= 100, 'batch')
        requested = {identifier(code) for code in codes}
        require(len(requested) == len(codes), 'duplicate')
        status = index_rows(
            self._post(STATUS, {'invoiceCodes': codes}), 'invoiceCode', requested, self.account
        )
        tracks = index_rows(
            self._post(TRACKS, {'queryType': 1, 'queryNo': codes}), 'orderNo', requested, self.account
        )
        results = {code: self._combine(code, status.get(code), tracks.get(code)) for code in codes}
        labels = [r['tracking'] for r in results.values() if r and r['tracking']]
        require(len(labels) == len(set(labels)), 'ambiguous')
        return results

    def _combine(self, code, row, proof):
        if row is None and proof is None:
            return None
        require(row is not None, 'unavailable')
        require(row.get('invoiceCode') == code, 'identity')
        pick = row.get('pickCode') or None
        if pick is not None:
            identifier(pick)
        if proof is not None:
            require(proof.get('orderNo') == code and proof.get('expressNo') == pick and pick, 'identity')
            require(proof.get('invoiceCode', code) == code, 'identity')
        state = STATES.get(str(row.get('statusName')))
        require(state, 'conflict')
        if 'status' in row:
            require(state in NUMERIC.get(str(row['status']), ()), 'conflict')
        created = timestamp(row.get('createTime'), self.clock_zone)
        result = dict(status=state, tracking=pick, accepted_at=created)
        if proof:
            logistics = str(proof.get('statusName'))
            if logistics == '未上线':
                require(state == 'shipped', 'conflict')
                result['carrier_phase'] = 'awaiting_scan'
            elif logistics == '配送中' and state in ('shipped', 'in_transit'):
                result['carrier_phase'] = 'in_transit'
            else:
                require(STATES.get(logistics) == state, 'conflict')
        if row.get('uploadTime'):
            result['uploaded_at'] = timestamp(row['uploadTime'], self.clock_zone)
            require(datetime.fromisoformat(result['uploaded_at']) <= datetime.fromisoformat(created), 'time')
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
        # V2 acknowledges each invoice separately, even on top-level success.
        require(
            isinstance(data, list)
            and len(data) == 1
            and isinstance(data[0], dict)
            and data[0].get('invoiceCode') == code,
            'outcome_unknown',
        )
        row = data[0]
        valid_row(row, self.account)
        require(row.get('pickCode'), 'outcome_unknown')
        return identifier(row['pickCode'])
