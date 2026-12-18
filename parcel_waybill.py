"""CZ02 InPost identities in the disposable parcel lab. No provider calls."""

from parcel_promise import digest, require


def tracking_key(number):
    return digest(['CZ02', 'tracking', number.strip().upper()])


def claim(conn, key, *, history_order=None, parcel_ref=None):
    """Use one unique key even when the two transactions have different snapshots."""
    require(bool(history_order) != bool(parcel_ref), 'identity')
    saved = conn.execute(
        """INSERT INTO parcel_waybill_claims(tracking_hash,history_order,parcel_ref)
           VALUES (?,?,?) ON CONFLICT DO NOTHING RETURNING tracking_hash""",
        (key, history_order, parcel_ref),
    ).fetchone()
    if saved:
        return
    require(parcel_ref, 'changed')
    # Later revisions of the *same* receipt are valid. Never transfer the claim.
    same = conn.execute(
        'SELECT 1 FROM parcel_waybill_claims WHERE tracking_hash=? AND parcel_ref=?',
        (key, parcel_ref),
    ).fetchone()
    require(same, 'duplicate')


def claim_receipt(conn, ref, number):
    key = tracking_key(number)
    # Also check records created before the shared claim table was present.
    other = conn.execute(
        """SELECT 1 FROM parcel_history_dispatch WHERE tracking_hash=?
           UNION ALL SELECT 1 FROM oms_shipments WHERE id<>?
             AND lower(trim(carrier_slug))='inpost' AND upper(trim(tracking_number))=?
           UNION ALL SELECT 1 FROM cz02_submissions WHERE ref<>? AND upper(trim(tracking))=?
           LIMIT 1""",
        (key, ref, number, ref, number),
    ).fetchone()
    require(not other, 'duplicate')
    claim(conn, key, parcel_ref=ref)


def package_conflicts(conn, targets):
    """Return only requesting order IDs, never details of other sites or shipments."""
    if not targets:
        return set()
    numbers = [value.strip().upper() for value in targets.values()]
    # Match inside PostgreSQL, including labels created before first receipt.
    # The same order present in both snapshots remains an ordinary existing row.
    conflicts = conn.execute(
        """WITH requested AS (
              SELECT * FROM unnest(?::text[],?::text[],?::text[]) AS r(oid,num,key_hash)
           )
           SELECT r.oid FROM requested r
           WHERE EXISTS (
              SELECT 1 FROM parcel_waybill_claims w JOIN parcel_choices p ON p.ref=w.parcel_ref
              WHERE w.tracking_hash=r.key_hash AND p.order_id<>r.oid
           ) OR EXISTS (
              SELECT 1 FROM oms_shipments s JOIN oms_fulfillments f ON f.id=s.fulfillment_id
              WHERE lower(trim(s.carrier_slug))='inpost' AND upper(trim(s.tracking_number))=r.num
                AND f.order_id<>r.oid
           ) OR EXISTS (
              SELECT 1 FROM cz02_submissions s WHERE upper(trim(s.tracking))=r.num AND s.order_id<>r.oid
           )""",
        (list(targets), numbers, [tracking_key(n) for n in numbers]),
    ).fetchall()
    return {row[0] for row in conflicts}
