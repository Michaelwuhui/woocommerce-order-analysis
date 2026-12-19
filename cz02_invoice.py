"""Build one CZ02 invoice from a frozen, authorized parcel. No HTTP or database writes."""

from collections import Counter
from datetime import time
from decimal import Decimal
import re
import unicodedata

from cz02_api import WAREHOUSE, identifier
from parcel_promise import Hold, clean, positive, require
from shipping_review import BEIJING, parse
from sync_order_versions import revision

CHANNELS = {'inpost_home': '欧洲备货-55HU', 'inpost_locker': '欧洲备货-55ZTG'}


def province_for(postcode):
    """Use the same PL routing convention as the reviewed local uploader."""
    require(re.fullmatch(r'[0-9]{2}-[0-9]{3}', postcode), 'address')
    p, three = int(postcode[:2]), int(postcode.replace('-', '')[:3])
    if 95 <= three <= 99 or p >= 90:
        return 'Łódzkie'
    if p < 10 or 266 <= three <= 269:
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
        (69, 'Mazowieckie'),
        (76, 'Zachodniopomorskie'),
        (84, 'Pomorskie'),
        (89, 'Kujawsko-pomorskie'),
    ):
        if p <= end:
            return name
    raise Hold('address')


def shipping_detail(address, city, province):
    """Strip full repeated place names, never substrings of a different street."""
    text = unicodedata.normalize('NFC', address).strip()
    places = sorted(
        {unicodedata.normalize('NFC', v).strip() for v in (city, province)}, key=len, reverse=True
    )
    for place in places:
        require(bool(place), 'address')
        text = re.sub(r'(?<!\w)' + re.escape(place) + r'(?!\w)', ' ', text, flags=re.I)
    text = ' '.join(text.strip(' ,.-/').split())
    if text.casefold() in ('', 'ul', 'al', 'os', 'pl'):
        return '1'
    require(not any(p.casefold() in text.casefold() for p in places), 'address')
    return text


def manual_reference(prefixes, oid):
    """Keep the uploader's site prefix + Woo primary key. Never use display numbers."""
    require(
        isinstance(prefixes, dict)
        and isinstance(oid, str)
        and re.fullmatch('[1-9][0-9]{0,15}-[1-9][0-9]{0,17}', oid),
        'identity',
    )
    site, woo = oid.split('-')
    require(
        site in prefixes
        and all(isinstance(v, str) and re.fullmatch('[A-Za-z]+', v) for v in prefixes.values()),
        'prefix',
    )
    require(len({p.casefold() for p in prefixes.values()}) == len(prefixes), 'prefix')
    return identifier(prefixes[site] + woo)


def batch_day(order, now):
    require(now.tzinfo is not None and now.utcoffset() is not None, 'time')
    local = now.astimezone(BEIJING)
    require(time(14) <= local.time() < time(14, 21), 'window')
    created = revision({'date_modified_gmt': order.get('date_created_gmt')})
    require(created and created <= local.replace(hour=12, minute=0, second=0, microsecond=0), 'cooling')
    return local.date().isoformat()


def destination(order, parcel, points):
    target = parcel['target']
    require(re.fullmatch(r'\+48[0-9]{9}', target['phone']), 'contact')
    require(re.fullmatch(r'[^@\s]+@[^@\s]+\.[^@\s]+', target['email']), 'contact')
    if parcel['service'] == 'inpost_locker':
        locker = target['locker_code']
        point = points.get(locker)
        require(isinstance(point, (list, tuple)) and len(point) >= 3, 'locker')
        address, city, postcode = point[:3]
        shipping = parse(order.get('shipping'), dict) or {}
        billing = parse(order.get('billing'), dict) or {}
        lines = parse(order.get('shipping_lines'), list)
        if len(lines) > 1:
            selected = [x for x in lines if str(x['id']) == parcel['line']]
            require(len(selected) == 1, 'service')
            shipping = parse(selected[0]['v2_promise']['shipping'], dict) or {}
        # A different package's home address must not enter this request.
        names = shipping if shipping.get('first_name') or shipping.get('last_name') else billing
        require(clean(names.get('first_name')) and clean(names.get('last_name')), 'contact')
        recipient = names['first_name'] + ' ' + names['last_name']
    else:
        require(not target.get('locker_code') and re.search('[0-9]', target['address']), 'address')
        address, city, postcode = target['address'], target['city'], target['postcode']
        recipient = target['recipient_name']
        locker = None
    require(
        all(clean(t) and t.strip() == t for t in (address, city, postcode, recipient))
        and re.fullmatch('[0-9]{2}-[0-9]{3}', postcode),
        'address',
    )
    province = province_for(postcode)
    data = dict(
        consignee=recipient,
        tel=target['phone'][1:],
        email=target['email'],
        city=city,
        province=province,
        detail=shipping_detail(address, city, province),
        zipCode=postcode,
        addressExt1='' if locker else '.',
    )
    if locker:
        data['polandParcelLocker'] = locker
    return data


def products(order, parcel, catalog, *, product_name='电子配件', include_ids=False):
    lines = parse(order.get('line_items'), list)
    require(lines and isinstance(catalog, dict), 'mapping')
    by_id = {str(line['id']): line for line in lines}
    require(len(by_id) == len(lines), 'mapping')
    by_barcode = {}
    require(type(include_ids) is bool, 'configuration')
    for key, qty in sorted(parcel['items'].items()):
        line = by_id[key]
        require(positive(qty) and qty <= line['quantity'], 'quantity')
        sku = line['sku']
        product = catalog.get(sku)
        require(isinstance(product, dict) and clean(sku), 'mapping')
        barcode = product.get('productSkuBarcode') or product.get('sku') or sku
        detail = dict(
            productName=product.get('productName') or product_name,
            productSkuName=product.get('productSkuName') or barcode,
            productSkuBarcode=barcode,
        )
        require(all(clean(v) and v.strip() == v for v in detail.values()), 'mapping')
        # Only change the wire format before a fresh review. No blind POST retry.
        if include_ids:
            detail.update(mPid=barcode, nsPid=barcode)
        existing = by_barcode.setdefault(barcode, dict(detail, quantity=0))
        require(
            all(existing.get(k) == detail.get(k) for k in set(existing) | set(detail) if k != 'quantity'),
            'mapping',
        )
        existing['quantity'] += qty
    require(by_barcode, 'mapping')
    return 'S', list(by_barcode.values())


def invoice(order, parcel, rule, *, prefixes, catalog, points):
    try:
        cz = rule['cz02']
        require(
            parcel['warehouse'] == cz['warehouse']
            and parcel['pool'] == cz['pool']
            and parcel['service'] in CHANNELS,
            'scope',
        )
        require(
            order['status'] == 'processing'
            and order['currency'] == 'PLN'
            and parse(order['refunds'], list) == [],
            'status',
        )
        cod = parcel['cod']
        require(type(cod) is int and cod >= 0 and (cod > 0) == (order['payment_method'] == 'cod'), 'amount')
        product_type, details = products(
            order,
            parcel,
            catalog,
            product_name=cz.get('productName', '电子配件'),
            include_ids=cz.get('include_stock_ids', False),
        )
        return dict(
            storehouseCode=WAREHOUSE,
            invoiceCode=manual_reference(prefixes, order['id']),
            packType='0',
            contry='波兰',
            currency='PLN',
            invoicePrice=f"{Decimal(cod)/100:.2f}",
            channelCode=CHANNELS[parcel['service']],
            productType=product_type,
            invoiceDetailsCreateRequests=details,
            **destination(order, parcel, points),
        )
    except (KeyError, IndexError, TypeError, AttributeError) as error:
        raise Hold('configuration') from error


def stock_check(payload, available):
    quantities = Counter()
    for row in payload['invoiceDetailsCreateRequests']:
        quantities[row['productSkuBarcode']] += row['quantity']
    for sku, n in quantities.items():
        require(sku in available and positive(available[sku]) and available[sku] >= n, 'stock')
