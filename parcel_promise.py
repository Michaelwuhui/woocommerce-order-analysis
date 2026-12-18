"""Validate a complete set of customer promises before reserving any inventory."""

from collections import Counter
from decimal import Decimal
from hashlib import sha256
import re

from inpost_export import extract_inpost_locker_code, normalize_polish_phone
from reconciliation_core import dump
from shipping_review import LOCKER_KEYS, parse, service_check
from sync_order_versions import revision


class Hold(ValueError):
    """Fixed codes only. Never propagate customer data or provider errors to a preview."""


def require(condition, code):
    if not condition:
        raise Hold(code)


def digest(value):
    return sha256(dump(value).encode()).hexdigest()


def positive(value):
    return type(value) is int and 0 < value < 2**63


def minor(value):
    require(
        isinstance(value, (str, Decimal)) and re.fullmatch(r'[0-9]{1,10}(?:\.[0-9]{1,2})?', str(value)),
        'amount',
    )
    return int(Decimal(value) * 100)


def clean(value):
    return (
        isinstance(value, str)
        and 0 < len(value.strip()) <= 190
        and value.strip()[0] not in '=+-@'
        and not re.search(r'[\x00-\x1f;]', value)
    )


def destination(order, line, choice, rule, wid):
    shipping = parse(choice.get('shipping'), dict)
    meta = parse(choice.get('meta_data'), list)
    require(shipping and meta is not None, 'address')
    issues = []
    service = service_check(
        dict(order, shipping_lines=[line], shipping=shipping, meta_data=meta),
        rule,
        [wid],
        lambda code, *_: issues.append(code),
    )
    if issues:
        raise Hold(issues[0])
    require(shipping.get('country') == 'PL', 'region')
    billing = parse(order.get('billing'), dict) or {}
    phone = normalize_polish_phone(billing.get('phone'))
    email = billing.get('email')
    require(phone and clean(email) and re.fullmatch(r'[^@\s]+@[^@\s]+\.[^@\s]+', email), 'contact')
    target = dict(phone=phone, email=email)
    if service == 'inpost_locker':
        codes = [
            extract_inpost_locker_code(m.get('value'))
            for m in meta
            if str(m.get('key')).strip().casefold() in LOCKER_KEYS and m.get('value')
        ]
        require(len(set(codes)) == 1 and re.fullmatch('[A-Z0-9-]{3,20}', codes[0]), 'locker')
        target['locker_code'] = codes[0]
    else:
        fields = [shipping.get(k) for k in ('first_name', 'last_name', 'city', 'address_1', 'postcode')]
        require(all(clean(v) for v in fields) and re.fullmatch('[0-9]{2}-[0-9]{3}', fields[4]), 'address')
        extra = shipping.get('address_2') or ''
        require(not extra or clean(extra), 'address')
        street = (fields[3] + ' ' + extra).strip()
        require(not re.search(r'paczkomat|inpost|locker', street, re.I), 'address')
        target.update(
            recipient_name=' '.join(fields[:2]),
            city=fields[2],
            province=fields[2],
            address=street,
            postcode=fields[4],
        )
    return service, target


def validate_limits(rule, wid, service, assignment, cod):
    cfg = rule['packages']['limits'][str(wid)][service]
    require(
        cfg.get('country') == 'PL'
        and isinstance(cfg['pools'], list)
        and clean(assignment['pool'])
        and assignment['pool'] in cfg['pools'],
        'pool',
    )
    require(
        positive(assignment['grams'])
        and positive(cfg['max_grams'])
        and assignment['grams'] <= cfg['max_grams'],
        'weight',
    )
    box, limit = assignment['mm'], cfg['max_mm']
    require(
        isinstance(box, list)
        and isinstance(limit, list)
        and len(box) == len(limit) == 3
        and all(positive(x) for x in box + limit)
        and all(x <= y for x, y in zip(sorted(box), sorted(limit))),
        'size',
    )
    if cod:
        require(cod <= minor(cfg['max_cod']), 'cod_limit')
    cz = rule.get('cz02')
    if cz and cz['warehouse'] == wid:
        require(assignment['pool'] == cz['pool'] and service.startswith('inpost_'), 'owner')


def promises(order, rule, assignments):
    """Keys of assignments are Woo shipping-line IDs. Never choose a supplier by carrier."""
    try:
        return _promises(order, rule, assignments)
    except (KeyError, TypeError, AttributeError, IndexError) as error:
        raise Hold('configuration') from error


def _promises(order, rule, assignments):
    require(order['source'] == rule['url'] and rule['packages']['scope'] == 'synthetic', 'scope')
    require(revision(order) and order['status'] == 'processing' and order['currency'] == 'PLN', 'status')
    created = revision({'date_modified_gmt': order.get('date_created_gmt')})
    require(created and created <= revision(order), 'time')
    require(
        not order.get('is_undelivered')
        and not order.get('is_problem_return')
        and not order.get('delivery_confirmed')
        and not order.get('carrier_status')
        and parse(order.get('refunds'), list) == [],
        'prior_activity',
    )
    amount = minor(order['total'])
    require(amount > 0, 'amount')
    cod = order['payment_method'] == 'cod'
    if cod:
        require(
            not any(order.get(k) for k in ('date_paid', 'date_paid_gmt', 'set_paid', 'transaction_id')),
            'payment',
        )
    else:
        require(
            isinstance(rule['packages']['prepaid'], list)
            and order['payment_method']
            and order['payment_method'] in rule['packages']['prepaid']
            and order.get('transaction_id')
            and revision({'date_modified_gmt': order.get('date_paid_gmt')}),
            'payment',
        )
    items = parse(order.get('line_items'), list)
    lines = parse(order.get('shipping_lines'), list)
    require(items and lines and len(lines) <= 20 and isinstance(assignments, dict), 'lines')
    ordered = {}
    for row in items:
        key = str(row['id'])
        require(positive(row['id']) and positive(row['quantity']) and key not in ordered, 'items')
        ordered[key] = row['quantity']
    require(
        len(lines) == len(assignments) and {str(line['id']) for line in lines} == set(assignments),
        'assignments',
    )
    split = len(lines) > 1
    if split:
        require(rule['packages'].get('split') is True, 'split')
        require(not cod or rule['packages'].get('split_cod') is True, 'split_cod')
    allocated = Counter()
    parcels = []
    for line in lines:
        key = str(line['id'])
        assignment = assignments[key]
        wid = assignment['warehouse']
        require(positive(line['id']) and positive(wid) and str(wid) in rule['warehouses'], 'warehouse')
        require(order.get('warehouse_id') in (None, wid), 'warehouse')
        if split:
            # Only a verified per-group checkout snapshot may supply different destinations.
            choice = line['v2_promise']
            require(choice['confirmed'] is True and clean(choice['confirmation_ref']), 'consent')
            qty = choice['items']
            collection = minor(choice['cod'])
        else:
            require('v2_promise' not in line, 'ambiguous')
            choice = order
            qty = ordered
            collection = amount if cod else 0
        require(
            isinstance(qty, dict) and qty and all(k in ordered and positive(v) for k, v in qty.items()),
            'items',
        )
        require((collection > 0) == cod, 'payment')
        allocated.update(qty)
        service, target = destination(order, line, choice, rule, wid)
        validate_limits(rule, wid, service, assignment, collection)
        if service == 'inpost_locker':
            # A warehouse-level channel is insufficient. Check the precise pickup point.
            points = rule['packages']['limits'][str(wid)][service].get('points', {})
            point = points.get(target['locker_code'])
            require(
                isinstance(point, dict)
                and point.get('active') is True
                and point.get('country') == 'PL'
                and clean(point.get('proof')),
                'point_unverified',
            )
            if collection:
                require(
                    point.get('cod') is True
                    and point.get('currency') == 'PLN'
                    and collection <= minor(point.get('max_cod')),
                    'point_cod',
                )
        parcels.append(
            dict(
                ref=f"LAB-{order['id']}-{key}",
                line=key,
                method=f"{line['method_id']}:{line['instance_id']}",
                service=service,
                warehouse=wid,
                pool=assignment['pool'],
                grams=assignment['grams'],
                mm=assignment['mm'],
                items=qty,
                cod=collection,
                target=target,
                consent=choice.get('confirmation_ref') if split else None,
            )
        )
    require(allocated == ordered, 'quantities')
    require(sum(p['cod'] for p in parcels) == (amount if cod else 0), 'amount')
    return parcels


def recommend_whole_order(order, rule, offers):
    """Rank complete synthetic stock snapshots. Reservation still locks and checks real lab batches."""
    lines = parse(order.get('shipping_lines'), list)
    require(lines and len(lines) == 1, 'split_review')
    items = parse(order.get('line_items'), list)
    require(items and isinstance(offers, list), 'items')
    need = Counter()
    for item in items:
        require(isinstance(item, dict) and clean(item.get('sku')) and positive(item.get('quantity')), 'items')
        need[item['sku']] += item['quantity']
    viable = {}
    for offer in offers:
        require(isinstance(offer, dict) and isinstance(offer.get('available'), dict), 'stock')
        available = offer['available']
        if not all(positive(available.get(sku)) and available[sku] >= qty for sku, qty in need.items()):
            continue
        try:
            (p,) = promises(order, rule, offer.get('assignments'))
        except Hold as exc:
            if str(exc) in {'service', 'charge', 'warehouse', 'weight', 'size', 'cod_limit', 'owner', 'pool'}:
                continue
            raise
        viable[digest(p)] = p
    return preferred_whole_order(rule, list(viable.values()))


def preferred_whole_order(rule, viable):
    """Share the exact priority and tie policy with the inventory-backed desk."""
    require(viable, 'no_whole_order')
    if len(viable) == 1:
        return viable[0]
    ranking = rule['packages'].get('pool_priority')
    require(isinstance(ranking, dict) and clean(ranking.get('approved_ref')), 'priority')
    pools = ranking.get('pools')
    require(
        isinstance(pools, list)
        and all(clean(x) for x in pools)
        and len(pools) == len(set(pools))
        and all(p['pool'] in pools for p in viable),
        'priority',
    )
    ranked = sorted(viable, key=lambda p: pools.index(p['pool']))
    require(ranked[0]['pool'] != ranked[1]['pool'], 'priority')
    return ranked[0]


def progress(states):
    states = set(states)
    if not states:
        return 'hold'
    if states == {'cancelled'}:
        return 'cancelled'
    if states & {'refused', 'returning', 'returned', 'rejected', 'cancelled'}:
        return 'exception'
    if states == {'delivered'}:
        return 'delivered'
    sent = {'shipped', 'delivered', 'in_transit'}
    if states <= sent:
        return 'shipped'
    return 'partially_shipped' if states & sent else 'reserved'
