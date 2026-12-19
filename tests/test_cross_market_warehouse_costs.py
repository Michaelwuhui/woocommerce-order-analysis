import ast
import json
import sqlite3
import unittest
from pathlib import Path

from product_recognition import parse_product_name

ROOT = Path(__file__).resolve().parents[1]


def _load_routing_helpers():
    source = ROOT.joinpath('app.py').read_text(encoding='utf-8')
    tree = ast.parse(source)
    wanted_assigns = {'_CZECH_SWITCH_CUTOFF', '_CZECH_SWITCH_SAME_DAY_START', '_CZECH_SWITCH_ITEM_MARKERS'}
    wanted_funcs = {'_is_pre_czech_switch_order', '_dedup_int_list', '_load_warehouse_routing', '_resolve_order_warehouses'}
    nodes = []
    for node in tree.body:
        if isinstance(node, ast.Assign):
            for t in node.targets:
                if isinstance(t, ast.Name) and t.id in wanted_assigns:
                    nodes.append(node)
                    break
        elif isinstance(node, ast.FunctionDef) and node.name in wanted_funcs:
            nodes.append(node)
    ns = {'json': json}
    exec(compile(ast.Module(body=nodes, type_ignores=[]), str(ROOT / 'app.py'), 'exec'), ns)
    return ns


class CrossMarketWarehouseCostsTests(unittest.TestCase):
    def test_shorthand_k_puff_recognition(self):
        brands = [
            {'id': 6, 'name': 'UMIN', 'aliases': ['Umin'], 'patterns': ['UMIN']},
            {'id': 28, 'name': 'WGA', 'aliases': ['Wga'], 'patterns': ['WGA']},
        ]
        p1 = parse_product_name('WGA 50K – Trzy Tryby Mocy 15W/20W/25W - GREEN APPLE', brands, [])
        self.assertEqual(p1['brand'], 'WGA')
        self.assertEqual(p1['puffs'], 50000)

        p2 = parse_product_name('UMIN Quads 4w1 80K Puffs – Ekran 4K - Mango', brands, [])
        self.assertEqual(p2['brand'], 'UMIN')
        self.assertEqual(p2['puffs'], 80000)

        p3 = parse_product_name('Device Ekran 4K HD - Mint', brands, [])
        self.assertIsNone(p3['puffs'])

    def test_pre_and_post_czech_switch_warehouse_resolution(self):
        ns = _load_routing_helpers()
        conn = sqlite3.connect(':memory:')
        conn.row_factory = sqlite3.Row
        conn.executescript('''
            CREATE TABLE warehouses (
                id INTEGER PRIMARY KEY,
                name TEXT,
                country TEXT,
                default_currency TEXT,
                is_active INTEGER
            );
            CREATE TABLE inv_market_warehouses (
                id INTEGER PRIMARY KEY,
                market_code TEXT,
                warehouse_id INTEGER,
                priority INTEGER,
                is_active INTEGER
            );
            INSERT INTO warehouses VALUES (1, '波兰仓库', 'PL', 'PLN', 0);
            INSERT INTO warehouses VALUES (2, '澳洲仓库', 'AU', 'AUD', 1);
            INSERT INTO warehouses VALUES (8, '匈牙利仓库', 'HU', 'HUF', 0);
            INSERT INTO warehouses VALUES (10, '金毅金谷临时中转仓', 'PL', 'PLN', 0);
            INSERT INTO warehouses VALUES (11, '捷克907-2仓', 'CZ', 'PLN', 1);
            INSERT INTO inv_market_warehouses VALUES (17, 'HU', 11, 0, 1);
            INSERT INTO inv_market_warehouses VALUES (18, 'PL', 11, 0, 1);
        ''')
        routing = ns['_load_warehouse_routing'](conn)
        resolve = ns['_resolve_order_warehouses']

        self.assertEqual(routing['active_for_market']['PL'], [11])
        self.assertEqual(routing['active_for_market']['HU'], [11])
        self.assertEqual(routing['active_for_market']['CZ'], [11])
        self.assertEqual(routing['active_for_market']['AU'], [2])

        # 切仓前波兰历史订单：优先匹配旧波兰仓，不误报未映射
        pre_whs = resolve(routing, 'PL', None, '2026-12-10T11:00:00', '[{"name":"Hifancy 45000"}]')
        self.assertEqual(pre_whs[:2], [1, 10])

        # 2026-12-16 当日捷克仓新品订单：严格走捷克907-2仓 (11)，不回退旧仓
        same_day_cz = resolve(routing, 'PL', None, '2026-12-16T09:30:00', '[{"name":"WGA 50K - Mint"}]')
        self.assertEqual(same_day_cz, [11])

        # 切仓后波兰订单（即使卖 Fumot Tornado 9000）：严格走捷克907-2仓 (11)，不回退旧波兰仓
        post_whs = resolve(routing, 'PL', None, '2026-12-18T15:00:00', '[{"name":"Fumot Tornado 9000"}]')
        self.assertEqual(post_whs, [11])

        # 切仓后管理员显式指派回旧波兰仓清尾货的订单：严格走显式指派的波兰仓库 (1)
        explicit_legacy = resolve(routing, 'PL', 1, '2026-12-18T05:39:54', '[{"name":"Merrymi Blade 30000"}]')
        self.assertEqual(explicit_legacy, [1])
        conn.close()

    def test_product_costs_template_auto_alert_and_market_warehouses(self):
        tpl = ROOT.joinpath('templates', 'product_costs.html').read_text(encoding='utf-8')
        self.assertIn('const MARKET_WAREHOUSES =', tpl)
        self.assertIn('function getWarehousesForCountry(country)', tpl)
        self.assertIn('refreshUnmappedSummary()', tpl)
        self.assertIn('id="unmappedAlertBanner"', tpl)


if __name__ == '__main__':
    unittest.main()
