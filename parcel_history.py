"""Missing orders only. Explicit UTC window, reviewed terminal evidence, insert-only test transaction."""

from collections import defaultdict
from datetime import datetime, timedelta, timezone
import os
import re

from parcel_promise import digest, minor, positive, require, Hold
from parcel_store import identity, lab, prior_activity
from shipping_review import parse
from sync_order_versions import decide, pilot_sites, revision
from sync_utils import WC_ORDER_FIELDS, woo_order_values


def historic_ok(data):
    require(data.get('status') in ('completed', 'cancelled', 'refunded'), 'unresolved')
    require(data.get('currency') == 'PLN', 'currency')
    minor(data.get('total'))
    items = parse(data.get('line_items'), list)
    require(
        items
        and all(
            isinstance(item, dict) and positive(item.get('id')) and positive(item.get('quantity'))
            for item in items
        )
        and len({r['id'] for r in items}) == len(items),
        'items',
    )
    require(isinstance(data.get('order_key'), str) and data['order_key'].strip(), 'identity')


def restore(conn, site, rule, orders, *, start, end, approvals=None):
    """Missing approvals mean preview. Results contain neither contacts nor delivery data."""
    require(
        positive(site) and site in pilot_sites() and os.getenv('WOO_PARCEL_HISTORY_GUARD') == 'lab', 'scope'
    )
    writing = approvals is not None
    if writing:
        identity(conn, f'{site}-1', rule)
    else:
        lab(conn)
        require(
            re.fullmatch(r'https://[a-z0-9-]+\.invalid', rule.get('url', ''))
            and conn.execute(
                """SELECT 1 FROM sites WHERE id=? AND url=? AND country='PL'
                         AND api_status IS DISTINCT FROM 'archived'""",
                (site, rule['url']),
            ).fetchone(),
            'scope',
        )
    require(isinstance(orders, list) and 0 < len(orders) <= 250, 'page')
    require(
        all(isinstance(t, datetime) and t.utcoffset() == timedelta(0) for t in (start, end))
        and start < end
        and end - start <= timedelta(days=31)
        and end <= datetime.now(timezone.utc),
        'window',
    )
    batches = defaultdict(list)
    for order in orders:
        require(
            isinstance(order, dict) and positive(order.get('id')) and order.get('source') == rule['url'],
            'identity',
        )
        batches[f"{site}-{order['id']}"].append(order)
    if writing:
        conn.execute("SELECT pg_advisory_xact_lock(47823,hashtext(?))", (str(site),))
    keys = defaultdict(set)
    for oid, group in batches.items():
        for record in group:
            key = record.get('order_key')
            if isinstance(key, str) and key.strip():
                keys[key].add(oid)
    report = {}
    with conn._raw.transaction():
        for oid, group in sorted(batches.items()):
            try:
                data, why = decide(group, None)
                require(data, why)
                require(isinstance(data.get('order_key'), str) and data['order_key'].strip(), 'identity')
                require(
                    all(
                        digest(record) == digest(data)
                        for record in group
                        if revision(record) == revision(data)
                    ),
                    'conflict',
                )
                created = revision(dict(date_modified_gmt=data.get('date_created_gmt')))
                require(
                    created
                    and start <= created < end
                    and created <= revision(data) <= datetime.now(timezone.utc),
                    'window',
                )
                require(
                    all(
                        record.get('order_key') == data.get('order_key')
                        and record.get('date_created_gmt') == data.get('date_created_gmt')
                        for record in group
                    ),
                    'identity',
                )
                existing = conn.execute(
                    """SELECT id,source,woo_id,order_key FROM orders
                       WHERE id=? OR (source=? AND (woo_id=? OR order_key=?))"""
                    + (' FOR UPDATE' if writing else ''),
                    (oid, rule['url'], data['id'], data.get('order_key')),
                ).fetchall()
                if existing:
                    require(
                        len(existing) == 1
                        and tuple(existing[0]) == (oid, rule['url'], data['id'], data.get('order_key')),
                        'identity',
                    )
                    report[oid] = dict(status='existing')
                    continue
                # An exact local match keeps its identity. A second source row must
                # never claim that key, and two unrecognized rows cannot race for it.
                require(len(keys[data['order_key']]) == 1, 'identity')
                historic_ok(data)
                require(
                    not prior_activity(conn, oid)
                    and not conn.execute(
                        """SELECT 1 FROM oms_fulfillments WHERE order_id=?
                  UNION ALL SELECT 1 FROM rec_entries WHERE order_id=? UNION ALL SELECT 1 FROM rec_sources WHERE order_id=?
                  UNION ALL SELECT 1 FROM order_notification_jobs WHERE order_id=? LIMIT 1""",
                        (oid,) * 4,
                    ).fetchone(),
                    'prior_activity',
                )
                token = digest([oid, data, start.isoformat(), end.isoformat()])
                approval = (approvals or {}).get(oid)
                if approval is None:
                    report[oid] = dict(status='missing', token=token, source_status=data['status'])
                    continue
                require(
                    isinstance(approval, dict)
                    and approval.get('token') == token
                    and approval.get('confirmed') is True,
                    'changed',
                )
                evidence = approval.get('evidence')
                require(
                    isinstance(evidence, str) and re.fullmatch(r'[a-zA-Z0-9_.-]{1,96}', evidence), 'evidence'
                )
                require(
                    not conn.execute(
                        'SELECT 1 FROM parcel_history WHERE site_id=? AND lower(evidence)=lower(?)',
                        (site, evidence),
                    ).fetchone(),
                    'evidence',
                )
                fields = WC_ORDER_FIELDS + ['woo_id', 'updated_at']
                inserted = conn.execute(
                    f"""INSERT INTO orders ({','.join(fields)}) VALUES ({','.join('?' for _ in fields)})
                                 ON CONFLICT (id) DO NOTHING RETURNING id""",
                    woo_order_values(data, oid, data['id'], datetime.now(timezone.utc).isoformat()),
                ).fetchone()
                require(inserted, 'race')
                conn.execute(
                    """INSERT INTO parcel_history(order_id,site_id,evidence,source_hash,source_version)
                              VALUES (?,?,?,?,?)""",
                    (oid, site, evidence, token, revision(data).isoformat()),
                )
                report[oid] = dict(status='restored')
            except Hold as err:
                report[oid] = dict(status='hold', reason=str(err))
    return report
