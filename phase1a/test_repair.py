"""Local-only, invented identities and labels. No production data, credentials or HTTP requests."""

from collections import Counter
import csv
import datetime as dt
import json
from pathlib import Path
import unittest

import core as c
import sync
import repair18 as repair
from test_pg import connect

HERE = Path(__file__).resolve().parent
WINDOW = repair.WINDOW


def preview(db, keys, invoices, tracks, flag=True):
    refs, orders = sync.scan(db, keys, WINDOW, [])
    return sync.plan(
        db,
        keys,
        refs,
        orders,
        invoices,
        tracks,
        dt.datetime.now(dt.timezone.utc),
        c.SOURCE_ZONE,
        flag,
        WINDOW,
        True,
    )


def seed(db):
    with (HERE / 'prefixes.csv').open(encoding='utf8') as f:
        candidates = list(csv.DictReader(f))
    for r in candidates:
        db.execute(
            """INSERT INTO sites(id,url,consumer_key,consumer_secret,country,api_status)
                      VALUES (%s,%s,'disabled','disabled','PL','ok')""",
            (int(r['site_id']), 'https://' + r['domain']),
        )
        db.execute(
            "insert into phase1a.prefixes values(%s,%s,%s)", (r['prefix'], int(r['site_id']), r['domain'])
        )
    keys = c.prefixes(candidates, {r['id']: r['domain'] for r in db.execute(sync.SITES)})
    assert len(keys) == 18
    db.execute(
        "insert into warehouses(id,code,name,country,is_active) values(1,'old1','first','PL',false),(10,'old10','transit','PL',false)"
    )
    db.execute(
        "insert into inv_skus(id,sku_code,name) select n,'demo'||n,'notebook' from generate_series(1,15) n"
    )
    db.execute("update phase1a.settings set enabled=true,app_verified=true")
    invoices, tracks, ids = [], [], []
    qty = Counter()
    line = 0
    for index in range(121):
        r = candidates[index % len(keys)]
        num = str(800000 + index)
        oid = r['site_id'] + '-' + num
        ref = r['prefix'] + num
        way = str(730000 + index).zfill(24)
        invoice = dict(
            invoiceCode=ref, pickCode=way, statusName='已发货', outboundTime='2026-12-18 08:30:00'
        )
        if index >= 68:
            invoice.update(statusName='已关联物流号', status=5, outboundTime='')
        else:
            tracks.append(dict(orderNo=ref, expressNo=way, statusName='未上线'))
        invoices.append(invoice)
        meta = []
        if index < 8:
            meta = [
                dict(
                    key='_wc_shipment_tracking_items',
                    value=[dict(tracking_number=way, tracking_provider='inpost')],
                )
            ]
        db.execute(
            """insert into orders(id,woo_id,number,source,date_created,status,meta_data)
                      values (%s,%s,%s,%s,'2026-12-17 10:01:01',%s,%s)""",
            (
                oid,
                int(num),
                num,
                'https://' + r['domain'],
                'shipped' if meta else 'processing',
                json.dumps(meta),
            ),
        )
        if index >= 18:
            continue
        ids.append(oid)
        shortage = index >= 11
        db.execute(
            """insert into oms_order_fulfillment_state(order_id,revision,aggregate_status,has_shortage,manual_review)
                      values(%s,1,%s,%s,%s)""",
            (oid, 'stock_shortage' if shortage else 'allocated', shortage, int(shortage)),
        )
        if shortage:
            n = 4 if index == 17 else 1
            db.execute(
                """insert into oms_order_items(order_id,woo_line_item_id,name,ordered_qty,shortage_qty)
                          values(%s,'missing','missing',%s,%s)""",
                (oid, n, n),
            )
        for wh in ([10, 1] if index < 2 else [1] if index == 17 else [10]):
            fid = 'fixture-' + str(index) + '-' + str(wh)
            db.execute(
                """insert into oms_fulfillments(id,order_id,warehouse_id,status,provider,idempotency_key)
                          values(%s,%s,%s,%s,'internal',%s)""",
                (fid, oid, wh, 'stock_shortage' if shortage else 'ready_to_pick', fid),
            )
            db.execute('insert into oms_fulfillment_financials(fulfillment_id) values (%s)', (fid,))
            for k in range((2 if index < 6 else 1) if wh == 10 else (5 if index == 17 else 3)):
                line += 1
                sku = 1 + (line % 15)
                n = 2 if k == 0 and index < 3 and wh == 10 else 1
                oi = db.execute(
                    """insert into oms_order_items(order_id,woo_line_item_id,name,sku_id,ordered_qty,allocated_qty)
                       values(%s,%s,'notebook',%s,%s,%s) returning id""",
                    (oid, str(line), sku, n, n),
                ).fetchone()['id']
                item = db.execute(
                    """insert into oms_fulfillment_items(fulfillment_id,order_item_id,sku_id,allocated_qty)
                       values(%s,%s,%s,%s) returning id""",
                    (fid, oi, sku, n),
                ).fetchone()['id']
                if wh == 10:
                    db.execute(
                        """insert into inv_movements(warehouse_id,sku_id,movement_type,reserved_delta,
                              qty_before,qty_after,reserved_before,reserved_after,ref_type,ref_id,order_id)
                          values(10,%s,'reserve',%s,40,40,%s,%s,'oms_fulfillment_item',%s,%s)""",
                        (sku, n, qty[sku], qty[sku] + n, str(item) + ':reserve', oid),
                    )
                    qty[sku] += n
    for sku, n in qty.items():
        db.execute(
            "insert into inv_stock(warehouse_id,sku_id,on_hand,reserved) values(10,%s,40,%s)", (sku, n)
        )
    decisions = preview(db, keys, invoices, tracks)
    subset = {d['order']['id']: d for d in decisions if d['order']['id'] in ids}
    pins = {
        repair.digest(subset[r['oid']]['ref']): repair.pin(subset[r['oid']], r)
        for r in db.execute(repair.CHECK, (ids,))
    }
    return keys, invoices, tracks, pins, ids


class Rehearsal(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.db = connect()
        with cls.db.transaction():
            cls.keys, cls.invoices, cls.tracks, cls.pins, cls.ids = seed(cls.db)

    @classmethod
    def tearDownClass(cls):
        cls.db.close()

    def plan(self, write=False):
        return repair.preflight(self.db, self.keys, self.pins, self.invoices, self.tracks, write)

    def test_01_rule_and_timer_boundary(self):
        self.assertEqual(repair.digest(json.loads((HERE / 'repair18.json').read_text())), repair.PINNED)
        for flag, expected in [(False, 0), (True, 50)]:
            items = preview(self.db, self.keys, self.invoices, self.tracks, flag)
            self.assertEqual(sum(not d['reasons'] for d in items), expected)
        self.assertEqual(sum(d['reasons'] == ['owned_elsewhere'] for d in items), 18)
        self.assertEqual(sum(d['reasons'] == ['not_outbound'] for d in items), 53)
        with self.db.transaction():
            self.assertEqual(self.plan()['totals'], repair.EXPECTED)
        with self.db.transaction():
            self.db.execute('set local role phase1a_ingest')
            with self.assertRaises(Exception) as error:
                with self.db.transaction():
                    self.db.execute('delete from phase1a.retired')
            self.assertEqual(error.exception.sqlstate, '42501')

    def test_02_drift_blocks_whole_batch(self):
        key = self.ids[0]
        changes = [
            ("insert into oms_shipments(id,fulfillment_id) values('new','fixture-0-10')", ()),
            ("update oms_fulfillments set row_version=2 where order_id=%s", (key,)),
            ("update oms_fulfillment_financials set statement_month='2026-12'", ()),
            ("update oms_fulfillments set external_pick_code='OTHER'", ()),
            (
                "update orders set meta_data='[{\"key\":\"_tracking_number\",\"value\":\"OTHER\"}]' where id=%s",
                (key,),
            ),
            ("update inv_stock set reserved=0", ()),
            ("update oms_fulfillment_items set fulfilled_qty=1", ()),
            ("update inv_movements set ref_id='other'", ()),
            (
                "insert into reconciliation_statements(id,partner_id,period_year,period_month) values(7,1,2026,12)",
                (),
            ),
        ]
        self.db.execute("insert into partners(id,name) values(1,'fixture')")
        for stmt, params in changes:
            with self.subTest(stmt=stmt):
                with self.assertRaises(ValueError):
                    with self.db.transaction():
                        self.db.execute(stmt, params)
                        if 'into reconciliation_statements' in stmt:
                            self.db.execute(
                                'insert into reconciliation_statement_orders(statement_id,order_id) values(7,%s)',
                                (key,),
                            )
                        items = preview(self.db, self.keys, self.invoices, self.tracks)
                        repair.review(
                            items, self.db.execute(repair.CHECK, (self.ids,)).fetchall(), self.pins
                        )
        self.db.execute('insert into phase1a.holds values(%s)', (key,))
        with self.assertRaisesRegex(ValueError, 'protected'), self.db.transaction():
            self.plan()
        self.db.execute('delete from phase1a.holds where order_id=%s', (key,))
        with self.assertRaises(ValueError), self.db.transaction():
            plan = self.plan(True)
            repair.apply_review(self.db, plan, 'invalid')
        self.assertEqual(self.db.execute('select sum(reserved) n from inv_stock').fetchone()['n'], 26)

    def test_03_mid_batch_failure_rolls_back(self):
        with self.assertRaisesRegex(ValueError, 'cannot record'), self.db.transaction():
            p = self.plan(True)
            self.db.execute('insert into phase1a.holds values(%s)', (p['snapshots'][-1]['oid'],))
            repair.apply_review(self.db, p, p['review'])
        self.assertEqual(
            self.db.execute("select count(*) n from oms_fulfillments where status='cancelled'").fetchone()[
                'n'
            ],
            0,
        )
        for table in ('phase1a.retired', 'phase1a.receipts', 'oms_domain_events', 'shipping_logs'):
            self.assertEqual(self.db.execute('select count(*) n from ' + table).fetchone()['n'], 0)
        self.assertEqual(self.db.execute('select sum(reserved) n from inv_stock').fetchone()['n'], 26)

    def test_03_scope_and_access(self):
        with self.db.transaction():
            self.db.execute("set local role phase1a_ingest")
            for query in (
                "select * from phase1a.retired",
                "update inv_stock set reserved=0",
                "update oms_fulfillments set status='cancelled'",
            ):
                with self.assertRaises(Exception) as err:
                    with self.db.transaction():
                        self.db.execute(query)
                self.assertEqual(err.exception.sqlstate, '42501')
        for evidence in (
            dict(pickCode='9' * 24),
            dict(status=5),
            dict(tenantCode='907-1'),
            dict(outboundTime=''),
        ):
            with self.subTest(changes=list(evidence)):
                bad = [dict(self.invoices[0], **evidence), *self.invoices[1:]]
                with self.assertRaises(ValueError), self.db.transaction():
                    repair.preflight(self.db, self.keys, self.pins, bad, self.tracks, False)

    def test_03_stock_drift_after_review(self):
        with self.db.transaction():
            approved = self.plan()['review']
        with self.assertRaisesRegex(ValueError, 'review changed'), self.db.transaction():
            self.db.execute('set transaction isolation level serializable read write')
            self.db.execute('update inv_stock set on_hand=on_hand+1')
            decisions = preview(self.db, self.keys, self.invoices, self.tracks)
            changed = repair.review(
                decisions, self.db.execute(repair.CHECK, (self.ids,)).fetchall(), self.pins
            )
            repair.apply_review(self.db, changed, approved)

    def test_04_close_import_replay_rollback(self):
        orders = self.db.execute('select id,status from orders order by id').fetchall()
        items = preview(self.db, self.keys, self.invoices, self.tracks)
        first = Counter(sync.save(self.db, d) for d in items)
        self.assertEqual(first, dict(inserted=50, owned_elsewhere=18, not_outbound=53))
        with self.db.transaction():
            approval = self.plan()['review']
        with self.db.transaction():
            plan = self.plan(True)
            repair.apply_review(self.db, plan, approval)
        with self.assertRaises(ValueError), self.db.transaction():
            self.plan(True)
        with self.db.transaction():
            self.db.execute('set local role phase1a_ingest')
            items = preview(self.db, self.keys, self.invoices, self.tracks)
            self.assertEqual(
                Counter(sync.save(self.db, d) for d in items), dict(unchanged=68, not_outbound=53)
            )
        self.assertEqual(
            self.db.execute("select count(*) n from shipping_logs where carrier_slug='inpost'").fetchone()[
                'n'
            ],
            68,
        )
        self.assertEqual(
            self.db.execute("select count(*) n from oms_fulfillments where status='cancelled'").fetchone()[
                'n'
            ],
            20,
        )
        self.assertEqual(
            self.db.execute(
                "select count(*) n from oms_fulfillment_items where allocated_qty=cancelled_qty"
            ).fetchone()['n'],
            34,
        )
        self.assertEqual(
            self.db.execute('select sum(shortage_qty) n from oms_order_items').fetchone()['n'], 10
        )
        self.assertEqual(self.db.execute('select id,status from orders order by id').fetchall(), orders)
        self.assertEqual(
            self.db.execute(
                "select count(*) n, sum(qty_delta) d,sum(reserved_delta) r from inv_movements where movement_type='release'"
            ).fetchone(),
            dict(n=23, d=0, r=-26),
        )
        for table in (
            'openbot_cfworks_outbox',
            'oms_integration_jobs',
            'external_operations',
            'oms_shipment_notifications',
        ):
            self.assertEqual(self.db.execute('select count(*) n from ' + table).fetchone()['n'], 0)
        rollback = '\n'.join(
            l for l in (HERE / 'rollback.sql').read_text('utf8').splitlines() if not l.startswith('\\')
        )
        self.db.execute(rollback)
        self.assertEqual(self.db.execute('select count(*) n from phase1a.holds').fetchone()['n'], 68)
        self.assertEqual(self.db.execute('select count(*) n from shipping_logs').fetchone()['n'], 0)
        self.assertEqual(self.db.execute('select sum(reserved) n from inv_stock').fetchone()['n'], 0)
        self.assertEqual(
            self.db.execute("select count(*) n from oms_fulfillments where status='cancelled'").fetchone()[
                'n'
            ],
            20,
        )
        print('50 + 18 = 68, repeat=68 unchanged, rollback protected=68')
