"""Order-scoped read-only stock diagnostics for the synthetic parcel pilot."""

from collections import Counter
from datetime import date, datetime
import json
import re

from parcel_promise import Hold, positive, require, digest
from parcel_store import ORDER_SELECT, check_new, lab, prior_activity, verify_allocations
from reconciliation_core import order_config, rows, now
from shipping_review import BEIJING, SERVICES, parse
from shipping_review_store import pilot, scope


def site_access(conn, user, config, site):
    """Require both inventory and shipping rights. Never infer rights from a stocktake grant."""
    lab(conn)
    rules = pilot(user, config)
    access, names = scope(conn, user, rules)
    require(site in access, 'scope')
    rule = rules[site]
    warehouse_ids = access[site]['allowed']
    require(
        re.fullmatch(r'https://[a-z0-9-]+\.invalid', rule['url'])
        and rule.get('packages', {}).get('scope') == 'synthetic'
        and set(warehouse_ids) == set(map(int, rule['warehouses'])),
        'scope',
    )
    require(
        conn.execute(
            """SELECT 1 FROM users u JOIN sites s ON s.id=?
        WHERE u.id=? AND (u.username='admin' OR u.can_view_inventory OR u.can_manage_inventory)
        AND s.url=? AND s.country='PL' AND s.api_status IS DISTINCT FROM 'archived'""",
            (site, user.id, rule['url']),
        ).fetchone(),
        'scope',
    )
    return rule, {w: names[w] for w in warehouse_ids}


def inventory_access(conn, user, config, oid):
    require(re.fullmatch(r'[1-9][0-9]{0,15}-[1-9][0-9]{0,17}', oid), 'identity')
    site, woo = map(int, oid.split('-'))
    rule, warehouse_ids = site_access(conn, user, config, site)
    involved = rows(
        conn,
        """SELECT warehouse_id FROM oms_fulfillments WHERE order_id=?
        UNION SELECT warehouse_id FROM parcel_choices WHERE order_id=?
        UNION SELECT warehouse_id FROM orders WHERE id=? AND warehouse_id IS NOT NULL""",
        (oid, oid, oid),
    )
    require(all(w['warehouse_id'] in warehouse_ids for w in involved), 'scope')
    return site, woo, rule, warehouse_ids


def permitted(conn, user, config, oid):
    try:
        inventory_access(conn, user, config, oid)
        return True
    except (Hold, PermissionError):
        return False


def mapped_lines(conn, site, order):
    lines = parse(order['line_items'], list)
    require(lines and len(lines) <= 100, 'mapping')
    mapped = {}
    labels = {}
    quantities = {}
    for line in lines:
        require(
            isinstance(line, dict)
            and positive(line.get('id'))
            and positive(line.get('product_id'))
            and positive(line.get('quantity'))
            and type(line.get('variation_id', 0)) is int
            and 0 <= line.get('variation_id', 0) < 2**63,
            'mapping',
        )
        key = str(line['id'])
        require(key not in mapped, 'mapping')
        matches = rows(
            conn,
            """SELECT m.sku_id,m.wc_sku,m.qty_per_item,k.sku_code
            FROM inv_site_sku_map m JOIN inv_skus k ON k.id=m.sku_id
            WHERE m.site_id=? AND m.wc_product_id=? AND m.wc_variation_id=?
            AND m.is_active AND k.is_active""",
            (site, line['product_id'], line.get('variation_id', 0)),
        )
        require(
            len(matches) == 1
            and matches[0]['wc_sku'] == line.get('sku')
            and line.get('sku')
            and matches[0]['qty_per_item'] == 1,
            'mapping',
        )
        mapped[key] = matches[0]['sku_id']
        labels[mapped[key]] = matches[0]['sku_code']
        quantities[key] = line['quantity']
    return mapped, labels, quantities


def demand(conn, site, order, rule, terms, stores):
    oid = order['id']
    mapped, labels, quantities = mapped_lines(conn, site, order)
    frozen = conn.execute("SELECT * FROM parcel_plans WHERE order_id=?", (oid,)).fetchone()
    need = Counter()
    if frozen:
        require(not prior_activity(conn, oid), 'prior_activity')
        actual = rows(conn, "SELECT woo_line_item_id,sku_id FROM oms_order_items WHERE order_id=?", (oid,))
        require(
            len(actual) == len(mapped) and {r['woo_line_item_id']: r['sku_id'] for r in actual} == mapped,
            'changed',
        )
        require(
            frozen['site_id'] == site
            and frozen['source_hash'] == digest(order)
            and frozen['policy_hash'] == digest([rule, terms]),
            'changed',
        )
        choices = rows(
            conn,
            """SELECT p.ref,p.promise,p.service,p.warehouse_id,s.status,f.order_id,f.warehouse_id AS assigned
            FROM parcel_choices p JOIN oms_shipments s ON s.id=p.ref JOIN oms_fulfillments f ON f.id=s.fulfillment_id
            WHERE p.order_id=? ORDER BY p.ref""",
            (oid,),
        )
        parcels = [json.loads(row['promise']) for row in choices]
        require(choices and digest(parcels) == frozen['choice_hash'], 'changed')
        used = Counter()
        for row, p in zip(choices, parcels):
            require(
                row['status'] != 'cancelled'
                and row['order_id'] == oid
                and row['ref'] == p['ref']
                and row['warehouse_id'] == row['assigned'] == p['warehouse']
                and row['service'] == p['service'],
                'changed',
            )
            for key, n in p['items'].items():
                require(key in mapped and positive(n), 'changed')
                used[key] += n
                need[p['warehouse'], mapped[key], p['pool']] += n
        require(used == quantities, 'changed')
        verify_allocations(
            conn, oid, [dict(p, status=r['status']) for p, r in zip(parcels, choices)], read_only=True
        )
        return need, labels, True, sorted({SERVICES[p['service']] for p in parcels})
    # Before an allocation, compare only warehouses offering the chosen service.
    check_new(conn, oid)
    lines = parse(order['shipping_lines'], list)
    require(lines and len(lines) == 1 and isinstance(lines[0], dict), 'split')
    line = lines[0]
    service = rule['methods'].get(f"{line.get('method_id')}:{line.get('instance_id')}")
    require(service in SERVICES, 'service')
    for wid in stores:
        caps = rule['warehouses'][str(wid)]
        if order['warehouse_id'] not in (None, wid) or service not in caps:
            continue
        if order['payment_method'] == 'cod' and caps[service] is not True:
            continue
        pools = rule['packages']['limits'].get(str(wid), {}).get(service, {}).get('pools')
        require(isinstance(pools, list) and pools and all(isinstance(k, str) and k for k in pools), 'owner')
        cz = rule.get('cz02') or {}
        if wid == cz.get('warehouse'):
            require(service.startswith('inpost_') and cz['pool'] in pools, 'owner')
            pools = [cz['pool']]
        for pool in set(pools):
            for key, qty in quantities.items():
                need[wid, mapped[key], pool] += qty
    require(need, 'service')
    return need, labels, False, [SERVICES[service]]


def incoming(conn, wid, sku, stores):
    """Only approved receipts reduce an open document. No inbound quantity is free stock."""
    docs = rows(
        conn,
        """SELECT p.id,p.kind,p.status,l.qty,
        COALESCE(SUM(r.qty) FILTER (WHERE d.status='approved'),0) AS good,
        COALESCE(SUM(r.damaged_qty) FILTER (WHERE d.status='approved'),0) AS damaged,
        COALESCE(SUM(r.short_qty) FILTER (WHERE d.status='approved'),0) AS missing,
        COALESCE(SUM(r.qty+r.damaged_qty+r.short_qty) FILTER (WHERE d.status='submitted'),0) AS pending
        FROM inv_documents p JOIN inv_document_lines l ON l.document_id=p.id
        LEFT JOIN inv_documents d ON d.parent_id=p.id AND d.kind='receipt' AND d.warehouse_id=p.warehouse_id
        LEFT JOIN inv_document_lines r ON r.document_id=d.id AND r.sku_id=l.sku_id
        WHERE p.warehouse_id=? AND l.sku_id=?
          AND ((p.kind='transfer' AND p.source_warehouse_id=ANY(?) AND p.status IN
          ('in_transit','partial','completed','completed_with_difference')) OR
          (p.kind='replenishment' AND p.status IN ('open','partial','completed','completed_with_difference')))
        GROUP BY p.id,p.kind,p.status,l.qty""",
        (wid, sku, list(stores)),
    )
    result = dict(transit=0, ordered=0, good=0, damaged=0, missing=0, pending=0, count=len(docs), conflicts=0)
    for doc in docs:
        remaining = doc['qty'] - doc['good'] - doc['damaged'] - doc['missing']
        closed = doc['status'] in ('completed', 'completed_with_difference')
        if remaining < doc['pending'] or (closed and remaining != 0):
            result['conflicts'] += 1
            continue
        result['transit' if doc['kind'] == 'transfer' else 'ordered'] += int(remaining)
        for key in ('good', 'damaged', 'missing', 'pending'):
            result[key] += int(doc[key])
    return result


def batch_report(conn, oid, wid, sku, pool, terms, assigned, qty, *, bind_version=False):
    stock = conn.execute(
        """SELECT s.on_hand,s.reserved,COALESCE(i.inventory_authority,'local') AS authority,
         w.is_active,m.is_enabled FROM warehouses w
         LEFT JOIN oms_sku_warehouses m ON m.warehouse_id=w.id AND m.sku_id=?
         LEFT JOIN inv_stock s ON s.warehouse_id=w.id AND s.sku_id=?
         LEFT JOIN oms_warehouse_integrations i ON i.warehouse_id=w.id WHERE w.id=?""",
        (sku, sku, wid),
    ).fetchone()
    lots = rows(
        conn,
        """SELECT b.id,b.qty_remaining,b.expiry_date,r.pool_id,r.reserved,r.unit_cost,r.currency,
        COALESCE(SUM(s.reserved),0) AS allocated,
        COALESCE(SUM(s.reserved) FILTER (WHERE s.order_id=?),0) AS own,
        COALESCE(SUM(s.shipped) FILTER (WHERE s.order_id=?),0) AS sent
        FROM inv_batches b LEFT JOIN rec_batches r ON r.batch_id=b.id
        LEFT JOIN rec_sources s ON s.batch_id=b.id
        WHERE b.warehouse_id=? AND b.sku_id=?
        GROUP BY b.id,b.qty_remaining,b.expiry_date,r.pool_id,r.reserved,r.unit_cost,r.currency ORDER BY b.id""",
        (oid, oid, wid, sku),
    )
    contract = conn.execute(
        """SELECT p.name,p.data AS ownership,c.data FROM rec_objects p
        LEFT JOIN rec_objects c ON c.id=? AND c.kind='contract'
        WHERE p.kind='pool' AND p.id=?""",
        (terms.get('contracts', {}).get(pool), pool),
    ).fetchone()
    own = sum(int(b['own']) for b in lots if b['pool_id'] == pool)
    sent = sum(int(b['sent']) for b in lots if b['pool_id'] == pool)
    result = dict(
        on_hand=stock['on_hand'],
        reserved=stock['reserved'],
        own=own,
        sent=sent,
        pool=contract['name'] if contract else None,
        qty=qty,
        free=None,
        available=None,
        short=None,
        other=0,
        expired=0,
        excluded=0,
        reason=None,
    )

    if bind_version:
        # A replacement lot or changed contract can leave the total unchanged.
        result['inventory_version'] = digest(
            [
                str(contract['ownership']) if contract else '',
                str(contract['data']) if contract else '',
                [[str(value) if value is not None else None for value in row.values()] for row in lots],
            ]
        )

    def unknown(message):
        return dict(result, reason=message)

    if not stock['is_active'] or not stock['is_enabled']:
        return unknown('仓库或该商品的供货关系未启用')
    if stock['authority'] != 'local':
        return unknown('由外部系统管理库存，需核实仓库回执')
    if stock['on_hand'] is None:
        return unknown('缺少实物库存记录')
    if not 0 <= stock['reserved'] <= stock['on_hand']:
        return unknown('实物与预留数量异常')
    if sum(b['qty_remaining'] for b in lots) != stock['on_hand']:
        return unknown('实物与批次余量合计不符')
    if any(not b['pool_id'] and b['qty_remaining'] for b in lots):
        return unknown('在库批次尚未登记货权')
    if any(not 0 <= b['allocated'] == (b['reserved'] or 0) <= b['qty_remaining'] for b in lots) or (
        sum(b['allocated'] for b in lots) != stock['reserved']
    ):
        return unknown('库存、批次和订单来源的预留数不一致')
    if own + sent != (qty if assigned else 0):
        return unknown('本单数量与货权来源不一致')
    result['free'] = stock['on_hand'] - stock['reserved']
    if not contract or not contract['data']:
        return unknown('本单没有对应货权合同')
    agreement = json.loads(contract['data'])
    try:
        active = (
            date.fromisoformat(agreement['effective_from'])
            <= date.fromisoformat(now()[:10])
            < date.fromisoformat(agreement['effective_to'])
        )
    except (KeyError, TypeError, ValueError):
        active = False
    if agreement.get('pool_id') != pool or not active:
        return unknown('货权合同不匹配或不在有效期')
    for b in lots:
        count = b['qty_remaining'] - int(b['allocated'])
        if b['pool_id'] != pool:
            result['other'] += count
        elif terms['policy'] == 'manual' and b['id'] not in terms['preferred_batches']:
            result['excluded'] += count
        elif b['expiry_date']:
            try:
                expired = date.fromisoformat(str(b['expiry_date'])[:10]) < date.today()
            except ValueError:
                return unknown('批次有效期格式异常')
            if expired:
                if b['own']:
                    return unknown('本单预留批次已过期')
                result['expired'] += count
    available = result['free'] - result['other'] - result['excluded'] - result['expired']
    return dict(result, available=available, short=max(0, qty - sent - own - available))


WARNINGS = {
    'mapping': '请核实站点商品与库存 SKU 的对应关系及件数换算。',
    'service': '客户所选配送方式或代收条件没有匹配的仓库。',
    'split': '多包裹订单须先逐包核实客户确认和分仓方案。',
    'owner': '缺少订单货权配置，不能按品牌或国家推算。',
    'changed': '原订单、配送方案或货权配置有变，请重新复核。',
    'status': '当前订单状态不适合估算新增库存需求。',
    'history': '这笔订单已作为历史记录补入，不重复计算库存需求。',
    'manual_upload': '已发现人工发货记录，请核实原客户单号和运单。',
    'prior_activity': '查到已有履约记录，请先核实原单。',
    'size': '候选仓与货盘组合超过单次核对范围，请分开复核。',
}


def inspect_order(conn, user, config, oid):
    site, woo, rule, stores = inventory_access(conn, user, config, oid)
    raw = conn.execute(ORDER_SELECT, (oid, rule['url'], woo)).fetchone()
    require(raw, 'identity')
    order = dict(raw)
    report = dict(
        oid=oid,
        site=site,
        stamp=datetime.now(BEIJING).strftime('%Y-%m-%d %H:%M:%S'),
        lines=[],
        assigned=False,
        warning=None,
    )
    try:
        require(
            order['status'] == 'processing'
            and order['currency'] == 'PLN'
            and not order['delivery_confirmed']
            and not order['is_undelivered']
            and not order['is_problem_return']
            and not order['carrier_status']
            and parse(order['refunds'], list) == [],
            'status',
        )
        terms = order_config(conn, oid)
        require(terms and terms.get('contracts') and terms.get('currency') == 'PLN', 'owner')
        report['review'] = bool(
            conn.execute(
                """SELECT 1 FROM parcel_choices p JOIN parcel_checks c
            ON c.ref=p.ref WHERE p.order_id=? UNION ALL SELECT 1 FROM parcel_review
            WHERE order_id=? AND reason NOT IN ('stock','batch_or_contract') LIMIT 1""",
                (oid, oid),
            ).fetchone()
        )
        need, labels, assigned, services = demand(conn, site, order, rule, terms, stores)
        if (
            assigned
            and conn.execute(
                """SELECT 1 FROM parcel_choices p JOIN oms_shipments s ON s.id=p.ref
            WHERE p.order_id=? AND s.status IN ('rejected','refused','returning','returned') LIMIT 1""",
                (oid,),
            ).fetchone()
        ):
            report['review'] = True
        require(0 < len(need) <= 64, 'size')
        lines = []
        for (wid, sku, pool), qty in sorted(need.items()):
            stock = batch_report(conn, oid, wid, sku, pool, terms, assigned, qty)
            lines.append(
                dict(
                    stock,
                    warehouse=stores[wid],
                    warehouse_id=wid,
                    sku=labels[sku],
                    incoming=incoming(conn, wid, sku, stores),
                )
            )
        report.update(assigned=assigned, lines=lines, services=services)
    except Hold as exc:
        report['warning'] = WARNINGS.get(str(exc), '分配依据或库存流水不一致，须人工复核。')
    return report


def response(app, conn, user, oid):
    from flask import make_response, render_template

    try:
        conn._raw.execute('SET TRANSACTION ISOLATION LEVEL REPEATABLE READ, READ ONLY')
        conn.execute("SET LOCAL statement_timeout='5s'")
        report = inspect_order(conn, user, app.config['WOO_PARCEL_PILOT'], oid)
        return make_response(render_template('parcel_inventory.html', **report))
    except (Hold, PermissionError):
        return make_response('无可用的测试订单', 404)
    except Exception as error:
        app.logger.warning('Stock review unavailable (%s)', type(error).__name__)
        return make_response('库存核对暂不可用', 503)
    finally:
        conn.rollback()
        conn.close()
