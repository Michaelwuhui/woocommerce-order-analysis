"""Project a source-scoped settlement to the legacy order snapshot format.

No site-level totals, unrelated lines or parent-level shipping amounts may
enter a statement whose evidence is narrower than the parent order.
"""
from decimal import Decimal, InvalidOperation


def _amount(value):
    try:
        number = Decimal(str(value))
    except (ValueError, InvalidOperation) as err:
        raise ValueError("分项金额无效，账单未生成") from err
    if not number.is_finite() or number != number.quantize(Decimal("0.01")):
        raise ValueError("分项金额须为有限的货币数额，精确到分")
    return number


def project_source_orders(snapshot):
    """Return None for ordinary periods, [] for a scoped period without goods."""
    if not snapshot.get('restricted_scope'):
        return None
    grouped = {}
    for line in snapshot['source_lines']:
        if line.get('mode') not in {'partner_stock', 'transit_service'} or line.get('pending'):
            continue
        ident = line['order_id']
        if not ident or line['currency'] != snapshot['currency']:
            raise ValueError('来源订单标识或币种不一致')
        row = grouped.setdefault(ident, {
            'id': ident, 'number': line['order_number'], 'date_created': line['order_date'],
            'currency': line['currency'], 'status': line['order_status'],
            'is_undelivered': bool(line['returned']), 'total': Decimal(0),
            'shipping_total': None, 'shipping_loss_amount': Decimal(0),
        })
        # "total" is the scoped recognized merchandise, excluding shipping.
        row['total'] += _amount(line['revenue'])
        row['shipping_loss_amount'] += _amount(line['shipping_loss'])
    return list(grouped.values())


def apply_projection(snapshot, original):
    projected = project_source_orders(snapshot)
    if projected is None:
        return original, None
    detail = {
        'total_orders': len(projected),
        'total_gross_pln': float(sum((r['total'] for r in projected), Decimal(0))),
        'total_net_pln': snapshot['settlement']['net'],
        'amount_basis': 'verified_source_goods_excluding_parent_shipping',
    }
    snapshot['business_detail'] = detail
    return detail, projected
