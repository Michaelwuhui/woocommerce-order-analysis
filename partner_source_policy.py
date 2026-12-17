"""Evidence shared by the legacy Jin goods and parcel calculations."""
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation


# inv_migrations.up_002 / joint shipping rules, and the existing OMS fixtures.
STOCK_CODES = frozenset({'PL', '波兰仓库'})
TRANSIT_CODE = 'PL-JYJG-TRANSIT'
# Warsaw was UTC+01:00 at this single instant. No host timezone or tzdata required.
CUTOVER_LOCAL = datetime(2026, 12, 16, 12)
CUTOVER_UTC = datetime(2026, 12, 16, 11, tzinfo=timezone.utc)


def excluded_at_transition(order):
    """Mirror the existing negative filter. It can never establish ownership."""
    if not str(order.get('date_created') or '').startswith('2026-12-16'):
        return False
    raw = str(order.get('line_items') or '').upper()
    return any(marker in raw for marker in (
        'UMIN', 'WGA 50', 'WGA-50', 'WGA50', '"W50K-', '"U60K-', '"U80K-',
        '"U180K-', 'LEOPARD 40', 'TORNADO 9000', '"40K-', '"9K-'))


def historical(order):
    """Only a provably earlier timestamp can use the old no-OMS convention."""
    gmt = order.get('date_created_gmt')
    raw = str(gmt or order.get('date_created') or '').strip()
    try:
        stamp = datetime.fromisoformat(raw.replace('Z', '+00:00'))
    except ValueError:
        return False
    if len(raw) <= 10 and (gmt or stamp.date() == CUTOVER_LOCAL.date()):
        return False
    if gmt and stamp.tzinfo is None:
        stamp = stamp.replace(tzinfo=timezone.utc)
    return stamp < (CUTOVER_UTC if stamp.tzinfo else CUTOVER_LOCAL)


def warehouse_mode(warehouse, owner, partner_id):
    """Codes identify the two existing contracts. Ownership can veto, never expand them."""
    if warehouse.get('country') != 'PL':
        return 'pending'
    if owner:
        if owner.get('ownership_type') != 'partner':
            return 'pending'
        if owner.get('partner_id') is not None and owner['partner_id'] != partner_id:
            return 'pending'
        if owner.get('partner_id') is None and owner.get('partner_name') not in ('金毅金谷', '金谷金毅'):
            return 'pending'
    if warehouse.get('code') == TRANSIT_CODE:
        return 'transit_service'
    if warehouse.get('code') in STOCK_CODES:
        return 'partner_stock'
    return 'pending'


def units(value):
    """Quantities are whole pieces. Missing evidence is distinct from zero."""
    try:
        number = Decimal(str(value))
    except (InvalidOperation, ValueError):
        return None
    if not number.is_finite() or number < 0 or number != number.to_integral_value():
        return None
    return number


def columns(conn, table):
    return {column[0] for column in conn.execute(f'SELECT * FROM {table} WHERE 1=0').description}


def modern_flags(conn, exists):
    """Use the same order fence in both date windows, including service-only months."""
    recognized, configured = [], []
    for table in ('rec_entries', 'rec_actions', 'rec_orders', 'rec_sources'):
        if not exists(conn, table):
            continue
        condition = " AND m.kind='economic_recognized'" if table == 'rec_actions' else ''
        target = recognized if table in ('rec_entries', 'rec_actions') else configured
        target.append(f'EXISTS (SELECT 1 FROM {table} m WHERE m.order_id=o.id{condition})')
    gmt = 'o.date_created_gmt' if 'date_created_gmt' in columns(conn, 'orders') else 'NULL'
    return (f"{gmt} AS date_created_gmt, ({' OR '.join(recognized) or '1=0'}) AS recognized, "
            f"({' OR '.join(configured) or '1=0'}) AS configured")


def modern_order(order):
    # Old OMS reservations alone do not establish that a historical bill was posted.
    return order['recognized'] or (order['configured'] and not historical(order))
