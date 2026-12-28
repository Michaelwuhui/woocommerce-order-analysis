"""无网络、无数据库副作用的波兰报文校验。"""

from collections import Counter, defaultdict
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from functools import lru_cache
import gzip
import hashlib
import json
from pathlib import Path
import re
import unicodedata
from zoneinfo import ZoneInfo

from inpost_export import extract_inpost_locker_code
from phase1a.core import WAYBILL, NUMBER, invalid

HERE = Path(__file__).resolve().parent
LOCKER_KEYS = {
    '_billing_inpost',
    '_paczkomat_id',
    'paczkomat_key',
    'delivery_point_name',
    '_inpost_locker_id',
    'inpost_locker',
    'paczkomat_id',
    '_easypack_parcel_machine_id',
    'parcel_machine_id',
    'inpost_pl_locker_id',
    'wybrany paczkomat',
    'delivery_point',
    'locker_code',
    'locker_id',
}


class Blocked(ValueError):
    """可以直接给操作人看的单笔拦截原因。"""


class LockerFix(Blocked):
    def __init__(self, code, candidates):
        issue = '原柜号不在白名单' if code else '订单缺少柜号'
        super().__init__(issue + ('，请改选推荐柜或手动输入柜号' if candidates else '，暂无推荐柜，请核对后手动输入柜号'))
        self.code = code
        self.candidates = candidates


def require(ok, text):
    if not ok:
        raise Blocked(text)


def digest(value):
    data = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(',', ':'), default=str)
    return hashlib.sha256(data.encode()).hexdigest()


@lru_cache(maxsize=1)
def catalog():
    rows = json.loads((HERE.parent / 'phase1a/cz02_catalog.json').read_text('utf8'))
    result = {r['sku'].upper(): r['sku'] for r in rows}
    require(len(result) == len(rows) == 80, '捷克仓商品目录不完整')
    return result


@lru_cache(maxsize=1)
def lockers():
    with gzip.open(HERE / 'data/inpost_points_pl.json.gz', 'rt', encoding='utf8') as stream:
        data = json.load(stream)
    require(len(data) == 33378, '快递柜白名单不完整')
    areas = defaultdict(list)
    for code, (street, city, postal, *_) in data.items():
        for key in (postal, postal[:4]):
            areas[key].append(dict(code=code, address=f'{street}, {postal} {city}'))
    return data, areas


def suggestions(postcode):
    _, areas = lockers()
    return (areas.get(postcode) or areas.get(postcode[:4], []))[:3]


def locker_info(code):
    point = lockers()[0].get(code)
    if point:
        street, city, postal = point[:3]
        return dict(code=code, address=f'{street}, {postal} {city}')


def note_lockers(note):
    """只展示留言中完整命中的柜号，禁止据此自动选柜或变更配送方式。"""
    result = {}
    for match in re.finditer(r'(?<![\w@-])[a-zA-Z0-9-]{2,32}(?![\w@-])', note or ''):
        code = match[0].upper()
        point = locker_info(code)
        if point:
            result[code] = point
            if len(result) == 5:
                break
    return list(result.values())


def province_for(postcode):
    require(re.fullmatch(r'[0-9]{2}-[0-9]{3}', postcode), '邮编须为波兰五位邮编')
    p, three = int(postcode[:2]), int(postcode.replace('-', '')[:3])
    if 95 <= three <= 99 or p >= 90:
        return 'Łódzkie'
    if p < 10 or 266 <= three <= 269 or p == 69:
        return 'Mazowieckie'
    if 762 <= three < 770:
        return 'Pomorskie'
    for end, name in (
        (14, 'Warmińsko-mazurskie'),
        (19, 'Podlaskie'),
        (24, 'Lubelskie'),
        (29, 'Świętokrzyskie'),
        (34, 'Małopolskie'),
        (39, 'Podkarpackie'),
        (44, 'Śląskie'),
        (49, 'Opolskie'),
        (59, 'Dolnośląskie'),
        (64, 'Wielkopolskie'),
        (68, 'Lubuskie'),
        (76, 'Zachodniopomorskie'),
        (84, 'Pomorskie'),
        (89, 'Kujawsko-pomorskie'),
    ):
        if p <= end:
            return name
    raise Blocked('邮编无法识别')


def detail(address, city, province):
    value = unicodedata.normalize('NFC', address)
    for place in sorted((city, province), key=len, reverse=True):
        key = re.escape(unicodedata.normalize('NFC', place.strip()))
        value = re.sub(r'(?<!\w)' + key + r'(?!\w)', ' ', value, flags=re.I)
    value = ' '.join(value.strip(' ,.-/').split())
    return '1' if value.casefold() in ('', 'ul', 'al', 'os', 'pl') else value


def parse(value, kind):
    if isinstance(value, str):
        try:
            value = json.loads(value)
        except ValueError:
            raise Blocked('订单字段格式错误') from None
    require(isinstance(value, kind), '订单必要字段缺失')
    if kind is list:
        require(all(isinstance(item, dict) for item in value), '订单明细格式错误')
    return value


def phone(raw):
    value = re.sub(r'[\s()-]', '', str(raw or ''))
    value = re.sub(r'^(?:\+|00)48', '48', value)
    if len(value) == 9:
        value = '48' + value
    require(re.fullmatch('48[0-9]{9}', value), '波兰电话无效，请核对国家码和九位号码')
    return value


def created(order):
    try:
        gmt = order.get('date_created_gmt')
        stamp = datetime.fromisoformat(gmt or order['date_created'])
        if stamp.tzinfo is None:
            stamp = stamp.replace(tzinfo=timezone.utc if gmt else ZoneInfo('Europe/Warsaw'))
        return stamp.astimezone(timezone.utc)
    except (TypeError, KeyError, ValueError):
        raise Blocked('无法确定下单时间') from None


def codes(order):
    key = str(order['woo_id'])
    number = str(order.get('number') or key)
    require(NUMBER.fullmatch(key) and int(key) > 0 and NUMBER.fullmatch(number), '订单编号异常，无法双向查重')
    return list(dict.fromkeys(order['prefix'] + value for value in (key, number)))


def identify_remote(refs, found):
    rows = [found[ref] for ref in refs if ref in found]
    if not rows:
        return None
    require(len(rows) == 1, '两个候选单号均已存在，须人工核对')
    row = rows[0]
    require(
        not invalid(row)
        and row.get('invoiceCode') in refs
        and row.get('appKey', '907-2') == '907-2'
        and row.get('warehouseCode', 'CZ02') == 'CZ02',
        '远端订单仓库、租户或状态异常',
    )
    require(
        isinstance(row.get('pickCode'), str) and WAYBILL.fullmatch(row['pickCode']),
        '远端已存在但运单未确认，禁止重发',
    )
    status = str(row.get('status') or row.get('statusName') or '')
    require(
        status
        and not any(
            w in status + str(row.get('statusName') or '') for w in ('取消', '失败', '作废', '退回', '拒收')
        ),
        '远端订单状态需人工核对',
    )
    return dict(remote_code=row['invoiceCode'], tracking_number=row['pickCode'], remote_status=status)


def destination(order, replacement, *, allow_manual=False):
    bill = parse(order['billing'], dict)
    ship = parse(order['shipping'] or {}, dict)
    lines = parse(order['shipping_lines'] or [], list)
    meta = parse(order['meta_data'] or [], list)
    require(len(lines) <= 1, '多包裹配送请人工核对')
    require((ship.get('country') or bill.get('country') or 'PL') == 'PL', '收件国家不是波兰')
    require(
        not any(
            m.get('value') and m.get('key') in ('_tracking_number', '_wc_shipment_tracking_items') for m in meta
        ),
        '订单已含运单，请先核对',
    )
    methods = ' '.join(str(line.get(k) or '') for line in lines for k in ('method_title', 'method_id')).casefold()
    options = [m.get('value') for m in meta if str(m.get('key')).casefold() in LOCKER_KEYS]
    options += [v for k, v in ship.items() if k.casefold() in LOCKER_KEYS]
    for line in lines:
        options.extend(
            m.get('value')
            for m in parse(line.get('meta_data') or [], list)
            if re.search('paczkomat|locker|machine|point', str(m.get('key')), re.I)
        )
    values = set(filter(None, (extract_inpost_locker_code(v) for v in options if v)))
    require(len(values) <= 1, '订单含多个不同柜号，请核对')
    original = next(iter(values), '')
    locker = original
    pickup = bool(locker or any(options) or re.search('paczkomat|locker|parcel_machine', methods))
    require(not re.search(r'\bdpd\b|packeta|orlen', methods), '配送方式与捷克仓渠道不匹配')
    addr = ship if ship.get('address_1') else bill
    postal = (
        next(
            (
                m.get('value')
                for m in meta
                if m.get('key') == 'delivery_point_postcode' and m.get('value') and pickup
            ),
            None,
        )
        or ship.get('postcode')
        or bill.get('postcode')
    )
    postal = re.sub(r'^([0-9]{2})[ -]?([0-9]{3})$', r'\1-\2', str(postal or '').strip())
    if pickup:
        points, _ = lockers()
        if original not in points:
            choices = suggestions(postal) if re.fullmatch(r'[0-9]{2}-[0-9]{3}', postal) else []
            if not replacement:
                raise LockerFix(original, choices)
            require(replacement in points, '输入的柜号不在白名单，请核对后重新输入')
            require(allow_manual or replacement in {item['code'] for item in choices}, '替换柜号不在本单推荐范围内')
            locker = replacement
        else:
            require(not replacement, '原柜号已有效，禁止替换')
        street, city, postal = points[locker][:3]
    else:
        require(not replacement, '上门订单不能改为快递柜')
        street = ' '.join(str(addr.get(k) or '').strip() for k in ('address_1', 'address_2')).strip()
        city = str(addr.get('city') or '').strip()
        require(re.search('[0-9]', street), '上门地址必须包含门牌号')
    province = province_for(postal)
    recipient = ship if ship.get('first_name') or ship.get('last_name') else bill
    name = ' '.join(str(recipient.get(k) or '').strip() for k in ('first_name', 'last_name')).strip()
    email = str(bill.get('email') or '').strip()
    require(city and street and name, '收件人、城市或地址不完整')
    require(re.fullmatch(r'[^@\s]+@[^@\s.]+(?:\.[^@\s.]+)+', email), '收件邮箱无效')
    result = dict(
        consignee=name,
        tel=phone(ship.get('phone') or bill.get('phone')),
        email=email,
        city=city,
        province=province,
        detail=detail(street, city, province),
        zipCode=postal,
        channelCode='欧洲备货-55ZTG' if locker else '欧洲备货-55HU',
        addressExt1='' if locker else '.',
    )
    if locker:
        result['polandParcelLocker'] = locker
    return result, original


def build(order, *, now, duplicate=False, replacement=None, allow_manual=False):
    require(
        order['country'] == 'PL' and order['web_push_enabled'] and order['ready'], '站点未开放推仓或同步未就绪'
    )
    require(order['status'] == 'processing' and parse(order['refunds'], list) == [], '订单非处理中或已退款')
    require(order['warehouse_id'] == 11 and not order['held'], '非捷克仓、已发货或订单处于冻结状态')
    require(
        order['currency'] == 'PLN' and str(order['payment_method'] or '').strip(),
        '仅支持已确认付款方式的波兰兹罗提订单',
    )
    try:
        amount = Decimal(str(order['total']))
        require(amount.is_finite() and amount >= 0 and amount == amount.quantize(Decimal('0.01')), '订单金额异常')
    except InvalidOperation:
        raise Blocked('订单金额格式错误') from None
    cod = order['payment_method'] == 'cod'
    require(not cod or amount > 0, '货到付款金额必须大于零')
    demand = Counter()
    for item in parse(order['line_items'], list):
        sku = catalog().get(str(item.get('sku') or '').strip().upper())
        qty = item.get('quantity')
        require(sku and type(qty) is int and qty > 0, '商品不在捷克仓标准目录内或数量无效')
        demand[sku] += qty
    require(demand, '订单无商品明细')
    dest, original = destination(order, replacement, allow_manual=allow_manual)
    warnings = []
    if now - created(order) < timedelta(hours=2):
        warnings.append('距下单未满 2 小时冷静期')
    if duplicate:
        warnings.append('72 小时内疑似同客重复下单')
    if sum(demand.values()) > 10 or amount >= 800:
        warnings.append('超过 10 支或金额达到 800 兹罗提')
    payload = dict(
        invoiceCode=codes(order)[0],
        storehouseCode='CZ02',
        packType='0',
        contry='波兰',
        currency='PLN',
        invoicePrice=f'{amount:.2f}' if cod else '0.00',
        productType='S',
        invoiceDetailsCreateRequests=[
            dict(productName='电子配件', productSkuName=sku, productSkuBarcode=sku, quantity=qty)
            for sku, qty in sorted(demand.items())
        ],
        **dest,
    )
    return payload, demand, original, warnings
