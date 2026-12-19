#!/usr/bin/env python3
"""Bootstrap CZ02 80-SKU catalog, live stock & OMS routing, and replan pending post-cutover orders.

Supports --dry-run (executes inside one PostgreSQL transaction and rolls back completely)
and --apply (commits atomically after verification).
"""
from __future__ import annotations

import argparse
from collections import Counter
import datetime as dt
import json
import os
from pathlib import Path
import sys

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import core as c


def _load_catalog(path: Path) -> list[dict]:
    items = json.loads(path.read_text('utf-8'))
    if not isinstance(items, list) or len(items) < 71:
        raise ValueError('unexpected catalog size')
    seen = set()
    for row in items:
        code = str(row.get('sku') or '').strip().upper()
        if not code or code in seen:
            raise ValueError(f'duplicate or empty catalog sku: {code}')
        seen.add(code)
    return items


def _ensure_catalog_and_mappings(raw_conn, catalog: list[dict], cz_wid: int) -> dict:
    now_txt = dt.datetime.now(dt.timezone.utc).strftime('%Y-%m-%d %H:%M:%S')
    brands = {
        str(r['name']).strip().upper(): int(r['id'])
        for r in raw_conn.execute('SELECT id, name FROM public.brands').fetchall()
    }
    existing = {
        str(r['sku_code']).strip().upper(): dict(r)
        for r in raw_conn.execute('SELECT id, sku_code, barcode, is_active FROM public.inv_skus').fetchall()
    }
    created = 0
    reactivated = 0
    sku_ids = []
    for item in catalog:
        code = str(item['sku']).strip().upper()
        brand_id = brands.get(str(item.get('brand') or '').strip().upper())
        if code in existing:
            sid = int(existing[code]['id'])
            if not existing[code]['is_active'] or not existing[code]['barcode']:
                raw_conn.execute(
                    """UPDATE public.inv_skus
                          SET is_active = true,
                              barcode = COALESCE(NULLIF(btrim(barcode), ''), %s),
                              updated_at = %s
                        WHERE id = %s""",
                    (code, now_txt, sid),
                )
                reactivated += 1
        else:
            sid = int(
                raw_conn.execute(
                    """INSERT INTO public.inv_skus(
                         sku_code, name, brand_id, puff_count, flavor, barcode,
                         unit, is_active, notes, created_at, updated_at
                       ) VALUES (%s, %s, %s, %s, %s, %s, 'pcs', true, %s, %s, %s)
                       RETURNING id""",
                    (
                        code,
                        item['name'],
                        brand_id,
                        item.get('puff_count'),
                        item.get('flavor'),
                        code,
                        '捷克02仓(907-2)标准在售商品',
                        now_txt,
                        now_txt,
                    ),
                ).fetchone()['id']
            )
            created += 1
        sku_ids.append(sid)
        raw_conn.execute(
            """INSERT INTO public.oms_sku_warehouses(
                 sku_id, warehouse_id, is_primary, is_enabled, product_type, notes, created_at, updated_at
               ) VALUES (%s, %s, true, true, 'P', '捷克02仓主力发货绑定', %s, %s)
               ON CONFLICT (sku_id, warehouse_id) DO UPDATE SET
                 is_primary = true,
                 is_enabled = true,
                 updated_at = EXCLUDED.updated_at""",
            (sid, cz_wid, now_txt, now_txt),
        )

    # Disable inactive legacy warehouse bindings on these CZ02 SKUs so allocation routes cleanly to CZ02.
    disabled_legacy = raw_conn.execute(
        """UPDATE public.oms_sku_warehouses sw
              SET is_enabled = false, updated_at = %s
             FROM public.warehouses w
            WHERE w.id = sw.warehouse_id
              AND sw.warehouse_id <> %s
              AND w.is_active IS FALSE
              AND sw.is_enabled IS TRUE
              AND sw.sku_id = ANY(%s)""",
        (now_txt, cz_wid, sku_ids),
    ).rowcount
    # Remap any legacy MANUAL-PL-* site aliases whose wc_sku matches a canonical CZ02 SKU.
    remapped_site_aliases = raw_conn.execute(
        """UPDATE public.inv_site_sku_map m
              SET sku_id = canon.id,
                  updated_at = %s
             FROM public.inv_skus old_k,
                  public.inv_skus canon
            WHERE old_k.id = m.sku_id
              AND old_k.sku_code LIKE 'MANUAL-PL-%%'
              AND canon.id = ANY(%s)
              AND upper(btrim(coalesce(m.wc_sku, ''))) = upper(canon.sku_code)""",
        (now_txt, sku_ids),
    ).rowcount

    return {
        'catalog_total': len(catalog),
        'created_skus': created,
        'updated_skus': reactivated,
        'disabled_legacy_bindings': disabled_legacy,
        'remapped_manual_aliases': remapped_site_aliases,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--app-root', type=Path, default=Path('/www/wwwroot/woo-analysis'))
    parser.add_argument('--catalog', type=Path, default=HERE / 'cz02_catalog.json')
    parser.add_argument('--salt-file', type=Path, required=True)
    parser.add_argument('--since', default='2026-12-17')
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument('--dry-run', action='store_true')
    mode.add_argument('--apply', action='store_true')
    args = parser.parse_args()

    if not os.getenv('PGSERVICE'):
        raise RuntimeError('requires local migration owner PGSERVICE')
    salt = args.salt_file.read_text('utf-8').strip()
    if not salt:
        raise RuntimeError('missing salt')
    catalog = _load_catalog(args.catalog)

    # Fetch live CZ02 stock outside any database transaction.
    stocks = c.request(c.STOCK, [], salt)
    if not stocks or any(c.invalid(r) for r in stocks):
        raise RuntimeError('invalid CZ02 stock response')

    sys.path.insert(0, str(args.app_root))
    import psycopg
    from psycopg.rows import dict_row
    import db_backend
    from fulfillment_service import plan_order

    def _connect_as_pg_owner():
        if hasattr(os, 'geteuid') and os.geteuid() == 0:
            import pwd
            pg = pwd.getpwnam('postgres')
            os.setegid(pg.pw_gid)
            os.seteuid(pg.pw_uid)
            try:
                return psycopg.connect('', autocommit=False, row_factory=dict_row, connect_timeout=5)
            finally:
                os.seteuid(0)
                os.setegid(0)
        return psycopg.connect('', autocommit=False, row_factory=dict_row, connect_timeout=5)

    raw_sql = (HERE / 'stock_routing.sql').read_text('utf-8')
    # Strip psql meta-commands (\set, \ir, BEGIN, COMMIT) so it runs inside our explicit transaction.
    record_sql = (HERE / 'record.sql').read_text('utf-8')
    cleaned_lines = []
    for line in raw_sql.splitlines():
        s = line.strip()
        if s.startswith('\\set ') or s in ('BEGIN;', 'COMMIT;'):
            continue
        if s == '\\ir record.sql':
            cleaned_lines.append(record_sql)
        else:
            cleaned_lines.append(line)
    migration_body = '\n'.join(cleaned_lines)

    with _connect_as_pg_owner() as raw:
        ident = raw.execute(
            """SELECT current_database() AS db,
                      inet_server_addr()::text AS addr,
                      current_user = pg_get_userbyid(nspowner) AS owner
                 FROM pg_namespace WHERE nspname = 'phase1a'"""
        ).fetchone()
        if not (ident and ident['db'] == 'woo_analysis' and ident['owner']
                and ident['addr'] in (None, '127.0.0.1', '::1')):
            raise RuntimeError('local migration owner only')

        raw.execute(migration_body)
        cz_wid = int(
            raw.execute("SELECT warehouse_id FROM phase1a.settings WHERE tenant='907-2'").fetchone()['warehouse_id']
        )
        cat_stats = _ensure_catalog_and_mappings(raw, catalog, cz_wid)
        stock_stats = raw.execute(
            'SELECT phase1a.refresh_stock(%s::jsonb) AS res',
            (json.dumps(stocks, ensure_ascii=False),),
        ).fetchone()['res']

        # Identify post-cutover unshipped PL/CZ/HU orders that have no confirmed shipping_logs
        # and no legacy-warehouse active fulfillment.
        candidates = raw.execute(
            """SELECT o.id, o.number, o.source, s.country, o.status, o.date_created,
                      st.aggregate_status AS before_status
                 FROM public.orders o
                 JOIN public.sites s ON s.url = o.source
                 LEFT JOIN public.oms_order_fulfillment_state st ON st.order_id = o.id
                WHERE s.country IN ('PL','HU')
                  AND left(o.date_created, 10) >= %s
                  AND o.status IN ('processing','offline','on-hold','partial-shipped')
                  AND NOT EXISTS (
                    SELECT 1 FROM public.shipping_logs l
                     WHERE l.order_id = o.id AND NOT COALESCE(l.is_partial, false)
                  )
                  AND NOT EXISTS (
                    SELECT 1 FROM public.oms_fulfillments f
                     WHERE f.order_id = o.id
                       AND f.warehouse_id <> %s
                       AND f.status NOT IN ('cancelled','superseded')
                  )
                ORDER BY o.date_created ASC, o.id ASC""",
            (args.since, cz_wid),
        ).fetchall()

        # Wrap the same transactional raw cursor connection via PgCompatConnection (row_factory=tuple)
        # Note: PgCompatConnection expects tuple rows from raw cursor, so temporarily set tuple_row.
        raw.row_factory = db_backend._compat_row_factory
        compat = db_backend.PgCompatConnection(None, raw)

        after_counts = Counter()
        shortage_details = []
        fixed_from_shortage = []
        for row in candidates:
            oid = row['id']
            before = row['before_status'] or 'NONE'
            res = plan_order(compat, oid, actor={'type': 'system', 'name': '捷克02仓库存路由校准'}, commit=False)
            after = res['aggregate_status']
            after_counts[after] += 1
            if before == 'stock_shortage' and after == 'allocated':
                fixed_from_shortage.append({'id': oid, 'number': row['number'], 'source': row['source']})
            if after != 'allocated':
                shortage_details.append({
                    'id': oid,
                    'number': row['number'],
                    'source': row['source'],
                    'date_created': row['date_created'],
                    'before': before,
                    'after': after,
                    'shortages': res.get('shortages', []),
                })

        raw.row_factory = dict_row
        # Verify Phase 1A compatibility: 0 leaked, 0 mixed on existing receipts, and 0 unresolved_oms on newly allocated CZ02 orders.
        leaked = int(raw.execute(
            'SELECT count(*) AS n FROM public.legacy_partner_visible_orders o JOIN phase1a.receipts r ON r.order_id = o.id'
        ).fetchone()['n'])
        mixed = int(raw.execute(
            'SELECT count(*) AS n FROM phase1a.receipts r WHERE phase1a.unresolved_oms(r.order_id)'
        ).fetchone()['n'])
        allocated_blocked_by_phase1a = int(raw.execute(
            """SELECT count(*) AS n
                 FROM public.oms_fulfillments f
                WHERE f.warehouse_id = %s
                  AND f.status NOT IN ('cancelled','superseded')
                  AND phase1a.unresolved_oms(f.order_id)""",
            (cz_wid,),
        ).fetchone()['n'])
        if leaked != 0 or mixed != 0 or allocated_blocked_by_phase1a != 0:
            raise RuntimeError(
                f'Phase 1A safety check failed: leaked={leaked}, mixed={mixed}, cz02_blocked={allocated_blocked_by_phase1a}'
            )

        summary = {
            'mode': 'apply' if args.apply else 'dry-run',
            'warehouse_id': cz_wid,
            'catalog': cat_stats,
            'stock': stock_stats,
            'replanned_total': len(candidates),
            'after_outcomes': dict(after_counts),
            'fixed_from_shortage_count': len(fixed_from_shortage),
            'fixed_from_shortage': fixed_from_shortage,
            'remaining_shortages': shortage_details,
            'phase1a_checks': {
                'leaked': leaked,
                'mixed': mixed,
                'cz02_allocated_blocked_by_phase1a': allocated_blocked_by_phase1a,
            },
        }
        if args.apply:
            raw.commit()
        else:
            raw.rollback()
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
