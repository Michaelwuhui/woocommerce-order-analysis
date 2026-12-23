"""固定接口与租户。只读查询分组发送，建单不重试也不跟随重定向。"""

from concurrent.futures import ThreadPoolExecutor, wait
import os
from pathlib import Path
import re
from time import monotonic

import requests
from phase1a.core import STATUS, STOCK, body, envelope, invalid

CREATE = '/api/open/v2/invoice/create'
BASE = 'https://cod.wy-spd.com/apicall'
_READERS = ThreadPoolExecutor(max_workers=6, thread_name_prefix='cz02-read')


class Unavailable(RuntimeError):
    """不向调用方泄露上游报文、密钥及收件人信息。"""


class Rejected(RuntimeError):
    """跨速达在明细回执中明确拒绝建单。"""


class Provider:
    def __init__(self, secret=None, session=None):
        self.session = session or requests.Session()
        self.session.trust_env = False
        if secret is None:
            folder = os.environ.get('CREDENTIALS_DIRECTORY')
            path = os.environ.get('CZ02_SALT_FILE') or (
                Path(folder) / 'cz02-salt' if folder else Path('/etc/woo-cz02-1a/salt')
            )
            try:
                if not Path(path).is_absolute():
                    raise Unavailable('签名凭据必须使用绝对路径')
                secret = Path(path).read_text('utf8').strip()
            except (OSError, UnicodeError):
                raise Unavailable('跨速达签名凭据不可用') from None
        if not secret:
            raise Unavailable('跨速达签名凭据为空')
        self.secret = secret

    def _post(self, path, data, timeout):
        try:
            response = self.session.post(
                BASE + path, json=envelope(data, self.secret), allow_redirects=False, timeout=timeout
            )
            if response.status_code != 200 or len(response.content) > 4000000:
                raise Unavailable('跨速达应答异常')
            result = response.json()
        except (requests.RequestException, ValueError, OSError):
            raise Unavailable('跨速达连接超时或应答无效') from None
        if (
            not isinstance(result, dict)
            or isinstance(result.get('code'), bool)
            or str(result.get('code')) != '1'
            or any(result.get(k) for k in ('errorMsg', 'errorMessage', 'failMessage'))
        ):
            raise Unavailable('跨速达未确认请求结果')
        if path == STOCK and (invalid(result) or result.get('error')):
            raise Unavailable('跨速达库存应答异常，已保留原库存')
        return result.get('datas')

    def fetch_inventory(self, deadline=None):
        """只取捷克仓完整快照。缺失行会被一期归零，任何异常都必须整批拒收。"""
        if deadline is None:
            deadline = monotonic() + 8
        budget = deadline - monotonic()
        if budget <= 0:
            raise Unavailable('捷克仓库存查询超时，请稍后重试')
        # 连接和分段读取的超时各自计时，另限整次请求的等待时间。迟到的只读结果不参与入账。
        call = _READERS.submit(self._post, STOCK, body(STOCK, []), (min(3, budget), min(8, budget)))
        try:
            rows = call.result(timeout=max(0, deadline - monotonic()))
        except TimeoutError:
            call.cancel()
            raise Unavailable('捷克仓库存查询超时，请稍后重试') from None
        if not isinstance(rows, list) or not rows:
            raise Unavailable('跨速达未返回有效库存，已保留原库存')
        seen = set()
        for row in rows:
            if not isinstance(row, dict) or invalid(row) or row.get('error'):
                raise Unavailable('跨速达库存明细异常或仓库不符，已保留原库存')
            barcode = row.get('product_sku_barcode', row.get('productSkuBarcode'))
            code = barcode.strip().upper() if isinstance(barcode, str) else ''
            if not re.fullmatch('[A-Z0-9][A-Z0-9_-]{1,63}', code) or code in seen:
                raise Unavailable('跨速达库存条码无效或重复，已保留原库存')
            seen.add(code)
            for field in ('quantity', 'available_quantity', 'lock_quantity'):
                value = row.get(field, 0 if field == 'lock_quantity' else None)
                if isinstance(value, bool) or not re.fullmatch('[0-9]{1,19}', str(value)) or int(value) > 9223372036854775807:
                    raise Unavailable('跨速达库存数量缺失或无效，已保留原库存')
        return rows

    def _lookup(self, refs, timeout):
        rows = self._post(STATUS, body(STATUS, refs), timeout)
        if not isinstance(rows, list):
            raise Unavailable('查重结果缺失，已停止推仓')
        found = {}
        for row in rows:
            if not isinstance(row, dict) or row.get('invoiceCode') not in refs or row['invoiceCode'] in found:
                raise Unavailable('跨速达返回单号异常，请人工核对')
            found[row['invoiceCode']] = row
        return found

    def lookup(self, refs, deadline=None):
        refs = sorted(set(refs))
        chunks = [refs[i : i + 75] for i in range(0, len(refs), 75)]
        if deadline is None:
            return {k: v for chunk in chunks for k, v in self._lookup(chunk, (3, 12)).items()}
        budget = deadline - monotonic()
        if budget <= 0:
            raise Unavailable('预检超时，请重新预检')
        calls = [_READERS.submit(self._lookup, chunk, min(budget, 1.4)) for chunk in chunks]
        done, pending = wait(calls, timeout=budget)
        if pending:
            for call in pending:
                call.cancel()
            raise Unavailable('查重超时，未推仓，请重新预检')
        return {k: v for call in done for k, v in call.result().items()}

    def create(self, payload):
        datas = self._post(CREATE, [payload], (5, 45))
        if isinstance(datas, list) and datas and isinstance(datas[0], dict):
            ack = datas[0]
            reason = next(
                (
                    str(ack.get(k)).strip()
                    for k in ('errorMsg', 'failMessage', 'errorMessage')
                    if ack.get(k) and str(ack.get(k)).strip()
                ),
                '',
            )
            if reason:
                raise Rejected('跨速达拒单：' + reason[:120])
        return datas
