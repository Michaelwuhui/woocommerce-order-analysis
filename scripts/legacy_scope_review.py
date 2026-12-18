"""Compare reviewed synthetic scopes with a candidate or rollback, without editing grants."""

from collections import Counter
from dataclasses import dataclass
import os
from legacy_partner_scope import FROZEN_LEGACY_PARTNER_USER_IDS

# One statement, one snapshot. Do not include contact details, amounts or credentials.
ACCESS = """
WITH people AS (SELECT * FROM users WHERE id IN (10,11,18)),
visible AS MATERIALIZED (
    SELECT user_id,id,snapshot_count,header_sha256,rows_sha256
    FROM legacy_partner_statement_access a
    JOIN legacy_partner_statement_manifest m ON a.id=m.statement_id
)
SELECT id,'account',id::text,concat_ws('/',role,can_view_shipping,can_view_reconciliation)
FROM people
UNION ALL
SELECT id,'risk','privileged','user' FROM people
WHERE role='admin' OR can_manage_users OR can_ship OR can_manage_inventory
UNION ALL
SELECT u.id,'risk','warehouse',w.warehouse_id::text FROM people u
    JOIN oms_warehouse_user_permissions w ON w.user_id=u.id AND w.can_ship
UNION ALL
SELECT user_id,'site',site_id::text,partner_id::text
    FROM legacy_partner_site_grants
UNION ALL
SELECT user_id,'order',order_id,concat_ws('/',site_id,partner_id,date_created)
    FROM legacy_partner_order_access
UNION ALL
SELECT user_id,'statement',id::text,header_sha256 FROM visible
UNION ALL
SELECT user_id,'detail',id::text,concat_ws('/',snapshot_count,rows_sha256)
    FROM visible WHERE snapshot_count IS NOT NULL
"""


@dataclass(frozen=True)
class Snapshot:
    facts: frozenset


def snapshot(conn):
    if (
        os.getenv('REC_TEST_POSTGRES') != '1'
        or os.getenv('WOO_DB_HOST') != '127.0.0.1'
        or os.getenv('WOO_DB_NAME_OVERRIDE') != 'woo_reconciliation_test_dev'
    ):
        raise PermissionError('synthetic scope review only')
    if not conn.execute(
        """SELECT current_database()='woo_reconciliation_test_dev'
                      AND inet_server_addr()='127.0.0.1'::inet"""
    ).fetchone()[0]:
        raise PermissionError('wrong database')
    data = [tuple(row[i] for i in range(4)) for row in conn.execute(ACCESS)]
    people = [r[0] for r in data if r[1] == 'account']
    if sorted(people) != sorted(FROZEN_LEGACY_PARTNER_USER_IDS) or len(data) != len(set(data)):
        raise ValueError('incomplete or ambiguous account evidence')
    if any(r[0] not in FROZEN_LEGACY_PARTNER_USER_IDS or not r[2] or not r[3] for r in data):
        raise ValueError('invalid scope evidence')
    return Snapshot(frozenset(data))


def compare(approved, candidate):
    """An empty or unsafe baseline can never pass on matching counts alone."""
    for sample in [approved, candidate]:
        if (
            type(sample) is not Snapshot
            or {r[0] for r in sample.facts if r[1] == 'account'} != FROZEN_LEGACY_PARTNER_USER_IDS
        ):
            raise ValueError('missing scope baseline')
    result = {}
    for uid in sorted(FROZEN_LEGACY_PARTNER_USER_IDS):
        old = {r[1:] for r in approved.facts if r[0] == uid}
        new = {r[1:] for r in candidate.facts if r[0] == uid}

        # Expose only internal IDs and change category. Keep fingerprints private.
        def changes(rows):
            return sorted((kind, key) for kind, key, _ in rows)

        result[uid] = dict(
            added=changes(new - old),
            removed=changes(old - new),
            unsafe=changes(row for row in old | new if row[0] == 'risk'),
            counts=dict(Counter(row[0] for row in new)),
        )
    identical = not any(s[k] for s in result.values() for k in ('added', 'removed', 'unsafe'))
    return dict(consistent=identical, accounts=result)
