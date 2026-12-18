"""Site-scoped, synthetic checkout. Prices are integer grosz, stock is never published."""

from collections import Counter

from parcel_allocation import REASONS
from parcel_inventory import batch_report, mapped_lines
from parcel_promise import Hold, digest, positive, promises, require
from shipping_review import SERVICES

FIELDS = ('layout', 'payment', 'destination')
DESTINATIONS = {
    'both': '上门地址及已选柜号',
    'home': '仅上门地址',
    'locker': '仅自提柜',
    'neither': '缺少收件资料',
}
LAYOUTS = {'classic': '经典结账', 'blocks': '区块结账'}
PAYMENTS = {'cod': '货到付款', 'card': '已预付'}


def money(cents):
    require(type(cents) is int and cents >= 0, 'amount')
    return f'{cents//100}.{cents%100:02}'


def inputs(shop, fields):
    catalog = shop['catalog']
    require(0 < len(catalog) <= 24, 'catalog')
    keys = {f'q{i}' for i in range(len(catalog))}
    require(set(fields) <= keys | set(FIELDS), 'fields')
    result = {}
    for key, choices in zip(FIELDS, (LAYOUTS, PAYMENTS, DESTINATIONS)):
        value = fields.get(key, next(iter(choices)))
        require(value in choices, 'fields')
        result[key] = value
    for key in keys:
        value = fields.get(key, '1' if key == 'q0' else '0')
        require(
            isinstance(value, str) and value.isascii() and value.isdecimal() and len(value) <= 3, 'quantity'
        )
        result[key] = int(value)
    return result


def checkout_profile(shop, rule, layout):
    profile = shop['layouts'].get(layout, {})
    channels = profile.get('rates', {})
    require(
        isinstance(channels, dict)
        and 0 < len(channels) <= 12
        and profile.get('verified') is True
        and all(
            isinstance(profile.get(field), str) and profile[field].strip()
            for field in ('version', 'delivery', 'gateway', 'delivery_version', 'gateway_version')
        ),
        'profile',
    )
    for rate, fee in channels.items():
        require(rate in rule['methods'] and type(fee) is int and fee >= 0, 'profile')
    methods = profile.get('pay_by_rate')
    require(
        isinstance(methods, dict)
        and set(methods) == set(channels)
        and all(
            isinstance(m, list) and m and set(m) <= set(PAYMENTS) and len(set(m)) == len(m)
            for m in methods.values()
        ),
        'profile',
    )
    return profile


def quote_inputs(shop, rule, raw):
    """Only consume the explicitly bound delivery address. Billing is never a fallback."""
    layout = raw['layout']
    require(layout in LAYOUTS, 'fields')
    profile = checkout_profile(shop, rule, layout)
    if layout == 'classic':
        require('shipping_address' not in raw and 'extensions' not in raw, 'fields')
        address = raw.get('shipping')
        locker = raw.get('paczkomat_id')
    else:
        require('shipping' not in raw and 'paczkomat_id' not in raw, 'fields')
        address = raw.get('shipping_address')
        locker = (raw.get('extensions') or {}).get('pickup_point')
    return profile, address, locker


def delivery_fields(service, address, locker):
    """Canonical Woo shipping fields. Never transport a billing address or both target types."""
    if service == 'inpost_locker':
        require(isinstance(locker, str) and locker.strip(), 'locker')
        return dict(shipping={'country': 'PL'}, meta_data=[dict(key='_paczkomat_id', value=locker)])
    require(service in ('dpd_home', 'inpost_home') and isinstance(address, dict), 'address')
    fields = ('first_name', 'last_name', 'country', 'city', 'postcode', 'address_1', 'address_2', 'state')
    return dict(shipping={k: address[k] for k in fields if k in address}, meta_data=[])


def restore_delivery(site, rule, shop, receipt):
    """Recover test delivery fields only from the same site, schema and frozen selection."""
    require(
        shop.get('synthetic') is True and receipt['site'] == site and shop['order']['source'] == rule['url'],
        'scope',
    )
    layout = receipt['layout']
    raw = dict(shop['samples'][layout], layout=layout)
    profile, address, locker = quote_inputs(shop, rule, raw)
    method = receipt['method']
    require(
        digest(profile) == receipt['profile_hash']
        and method in profile['rates']
        and receipt['payment'] in profile['pay_by_rate'][method]
        and rule['methods'].get(method) == receipt['service'],
        'changed',
    )
    fields = delivery_fields(receipt['service'], address, locker)
    require(digest(fields) == receipt['destination_hash'], 'changed')
    return fields


def totals(shop, subtotal, delivery, cod):
    discount = shop['discount']
    tax = shop['tax']
    free = shop.get('free_min')
    require(
        all(type(n) is int and n >= 0 for n in (discount, tax, delivery))
        and (free is None or positive(free)),
        'amount',
    )
    require(discount <= subtotal, 'amount')
    fee = 0 if free is not None and subtotal - discount >= free else delivery
    due = subtotal - discount + fee + tax
    require(due > 0, 'amount')
    return dict(goods=subtotal, discount=discount, tax=tax, fee=fee, due=due, cod=due if cod else 0)


def offer(
    c,
    site,
    rule,
    stores,
    shop,
    values,
    lines,
    mapped,
    labels,
    demand,
    subtotal,
    grams,
    rate,
    fee,
    addr,
    locker,
    cache,
):
    service = rule['methods'][rate]
    amount = totals(shop, subtotal, fee, values['payment'] == 'cod')
    cost = {k: money(v) for k, v in amount.items()}
    door = service != 'inpost_locker'
    base = dict(service=SERVICES[service], rate=rate, cost=cost, lanes=[], allowed=False)
    if values['payment'] not in shop['layouts'][values['layout']]['pay_by_rate'][rate]:
        return dict(base, reason='当前配送渠道不支持所选付款方式')
    packing = shop.get('packing', {})
    if not (
        packing.get('verified') is True
        and positive(packing.get('capacity'))
        and sum(demand.values()) <= packing['capacity']
        and positive(packing.get('tare_grams'))
        and isinstance(packing.get('proof'), str)
        and packing['proof'].strip()
    ):
        return dict(base, reason='缺少适用于本次数量的整箱包装依据，须复核')
    grams += packing['tare_grams']
    if (door and not addr) or (not door and (not locker or locker not in shop.get('points', []))):
        return dict(base, reason='缺少有效上门地址' if door else '缺少已核实的自提柜')
    method, instance = rate.rsplit(':', 1)
    sample = shop['order']
    destination = delivery_fields(service, addr, locker)
    order = dict(
        sample,
        source=rule['url'],
        payment_method=values['payment'],
        line_items=lines,
        shipping=destination['shipping'],
        meta_data=destination['meta_data'],
        shipping_lines=[dict(id=1, method_id=method, instance_id=int(instance))],
        total=cost['due'],
        transaction_id=None if amount['cod'] else 'PREPAID-SAMPLE',
        date_paid_gmt=None if amount['cod'] else sample['date_modified_gmt'],
    )
    versions = []
    eligible = []
    for wid, name in sorted(stores.items()):
        if service not in rule['warehouses'][str(wid)]:
            continue
        limits = rule['packages']['limits'].get(str(wid), {}).get(service, {})
        pools = limits.get('pools', [])
        require(
            isinstance(pools, list) and len(pools) <= 12 and all(isinstance(p, str) for p in pools), 'profile'
        )
        for pool in sorted(set(pools)):
            lane = dict(name=name, inventory=[], valid=False)
            base['lanes'].append(lane)
            try:
                choice = dict(warehouse=wid, pool=pool, grams=grams, mm=shop['box'])
                promises(order, rule, {'1': choice})
                for sku, need in sorted(demand.items()):
                    key = (wid, sku, pool)
                    if key not in cache:
                        require(len(cache) < 96, 'limit')
                        cache[key] = batch_report(
                            c,
                            'checkout-sample',
                            wid,
                            sku,
                            pool,
                            shop['terms'],
                            False,
                            need,
                            bind_version=True,
                        )
                    stock = cache[key]
                    versions.append([wid, sku, pool, stock])
                    buffer = shop['safety'].get(str(wid), {}).get(str(sku))
                    known = not stock['reason'] and type(buffer) is int and buffer >= 0
                    sell = max(0, stock['available'] - buffer) if known else None
                    lane['inventory'].append(
                        dict(
                            sku=labels[sku],
                            pool=stock['pool'],
                            need=need,
                            stock=stock['on_hand'],
                            reserved=stock['reserved'],
                            buffer=buffer,
                            sell=sell,
                            problem=stock['reason'] or ('安全库存未核实' if not known else ''),
                        )
                    )
                lane['valid'] = all(
                    x['sell'] is not None and x['sell'] >= x['need'] for x in lane['inventory']
                )
                if not lane['valid']:
                    lane['reason'] = '库存不足或依据不全'
                else:
                    eligible.append(dict(warehouse=wid, pool=pool))
            except Hold as exc:
                lane['reason'] = REASONS.get(str(exc), '请核实配送资料')
    base['allowed'] = any(l['valid'] for l in base['lanes'])
    if not base['allowed']:
        base['reason'] = '无可整单履约的仓库，转人工核对'
    else:
        base['promise'] = dict(
            site=site,
            layout=values['layout'],
            service=service,
            method=rate,
            payment=values['payment'],
            amount=amount,
            quantities=sorted(demand.items()),
            candidates=eligible,
            packing_proof=packing['proof'],
            grams=grams,
            mm=shop['box'],
            profile_hash=digest(shop['layouts'][values['layout']]),
            stock_hash=digest(versions),
            address_type='door' if door else 'locker',
            destination_hash=digest(destination),
        )
        base['version'] = digest([base['promise'], values, lines, mapped, shop, rule, versions])
    return base


def cart(shop, fields):
    require(shop.get('synthetic') is True and shop.get('currency') == 'PLN', 'scope')
    values = inputs(shop, fields)
    result = dict(
        values=values,
        products=[],
        options=[],
        layouts=LAYOUTS,
        payments=PAYMENTS,
        destinations=DESTINATIONS,
        eligible=False,
    )
    for idx, item in enumerate(shop['catalog']):
        n = values[f'q{idx}']
        result['products'].append(dict(key=f'q{idx}', name=item['label'], price=money(item['price']), qty=n))
    return result


def customer_options(view):
    """Project only service labels and amounts. No stock, evidence, tokens or warehouse identity."""
    choices = []
    for item in view['options']:
        if item.get('allowed') is True:
            choices.append(
                dict(
                    service=item['service'],
                    fee=item['cost']['fee'],
                    due=item['cost']['due'],
                    cod=item['cost']['cod'],
                )
            )
    if choices:
        message = '目前可选的配送方式'
    elif not any(p['qty'] for p in view['products']):
        message = '请先选择商品数量。'
    elif view['values']['destination'] == 'neither':
        message = '请填写上门地址或选择自提柜，再核对配送方式。'
    else:
        message = '暂时无法确认整单配送，请核对收件信息和商品数量后重试。'
    return dict(options=choices, message=message)


def simulate(c, site, rule, stores, shop, fields):
    result = cart(shop, fields)
    values = result['values']
    require(shop['order']['source'] == rule['url'], 'scope')
    lines = []
    subtotal = grams = 0
    for idx, item in enumerate(shop['catalog']):
        n = values[f'q{idx}']
        if n:
            require(positive(item['grams']) and positive(item['price']), 'packing')
            subtotal += item['price'] * n
            grams += item['grams'] * n
            lines.append(dict(item['line'], id=idx + 1, quantity=n))
    if not lines:
        return dict(result, message='请先选择商品数量。')
    try:
        mapped, labels, quantities = mapped_lines(c, site, dict(line_items=lines))
        demand = Counter()
        for k, n in quantities.items():
            demand[mapped[k]] += n
        raw = dict(shop['samples'][values['layout']], layout=values['layout'])
        profile, address, locker = quote_inputs(shop, rule, raw)
        if values['destination'] not in ('both', 'home'):
            address = None
        if values['destination'] not in ('both', 'locker'):
            locker = None
        cache = {}
        options = [
            offer(
                c,
                site,
                rule,
                stores,
                shop,
                values,
                lines,
                mapped,
                labels,
                demand,
                subtotal,
                grams,
                rate,
                fee,
                address,
                locker,
                cache,
            )
            for rate, fee in sorted(profile['rates'].items())
        ]
    except (Hold, KeyError, TypeError, ValueError, AttributeError):
        return dict(result, message='站点资料、商品映射或计价条件不完整，暂停推荐。')
    return dict(
        result,
        profile=profile,
        options=options,
        eligible=any(o['allowed'] for o in options),
        message=(
            '模拟下单会再次核对配送、货权和可售量。'
            if any(o['allowed'] for o in options)
            else '当前没有合适的整单配送方式，需人工复核。'
        ),
    )
