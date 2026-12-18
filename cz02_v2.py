"""Wire format from the supplier's indexV2 documentation. Pure standard library."""

from datetime import datetime, timedelta, timezone
from hashlib import sha256
import json
from uuid import uuid4

BASE_URL = 'https://cod.wy-spd.com/apicall'
INVOICE = '/api/open/v2/invoice/create'
STATUS = '/api/open/v2/invoice/invoiceStatus'
STOCK = '/api/open/v2/inventory/inventoryList'
TRACKS = '/api/open/v2/logistics/tracks'


def signed_fields(fields, api_salt):
    """Sign the exact nonempty UTF-8 values. Never return the canonical string."""
    text = ''.join(f'{k}={fields[k]}&' for k in sorted(fields) if k != 'sign' and fields[k] not in (None, ''))
    return sha256((text + 'key=' + api_salt).encode('utf-8')).hexdigest().upper()


def envelope(data, *, app_key, api_salt, owner_code=None):
    # The documentation's JSON examples use a 14-digit local time, not an ISO string.
    fields = {
        'appKey': app_key,
        'requestId': str(uuid4()),
        'timestamp': datetime.now(timezone(timedelta(hours=8))).strftime('%Y%m%d%H%M%S'),
        'data': json.dumps(data, ensure_ascii=False, separators=(',', ':'), allow_nan=False),
    }
    if owner_code:
        fields['ownerCode'] = owner_code
    fields['sign'] = signed_fields(fields, api_salt)
    return fields
