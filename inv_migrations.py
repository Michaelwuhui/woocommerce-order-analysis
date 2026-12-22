"""
inv_migrations.py — 进销存模块的可回滚数据库迁移。

为什么自己写一个迷你迁移器而不用 Alembic:
  - 这是迁移前保留的 SQLite 专用迁移器。
  - PostgreSQL 使用 migrations/postgresql 下的版本化迁移；本脚本在该后端
    只允许查看 status，up/down 会在建立连接或备份前安全拒绝。
  - 我们只需要:有序应用 / 按序回滚 / 记录已应用版本 / 改动前自动备份。

约束(对齐用户锁定的硬约束):
  - 只新建 inv_* 表;绝不 ALTER 现有表的列含义、绝不删现有表的列或数据。
  - 唯一对现有表的"加列"是给 users 加 can_view_inventory / can_manage_inventory
    两个权限开关(纯新增布尔列,不影响任何现有列含义)—— 这是可接受的加法。
  - 每个迁移提供 up(conn) 与 down(conn),down 必须能干净回滚 up。
  - up/down 前自动把 DB 复制成 *.db.pre<version> 快照(.gitignore 已忽略 *.db.pre*)。

用法:
  venv/bin/python inv_migrations.py status     # 查看已应用/待应用
  venv/bin/python inv_migrations.py up          # 应用所有待应用迁移
  venv/bin/python inv_migrations.py up 001       # 应用到(含)001
  venv/bin/python inv_migrations.py down         # 回滚最近一个迁移
  venv/bin/python inv_migrations.py down 001     # 回滚回到(含)001 之前 -> 即回滚 001 及之后全部
"""

import sys
import shutil
import datetime
import json
import db_backend as sqlite3

from inv_common import (
    DB_FILE,
    JYJG_REORDER_POINT_SETTING,
    JYJG_TARGET_STOCK_SETTING,
    get_conn,
    record_movement,
)
from managed_transfer_catalog import (
    JYJG_TRANSIT_ROUTING_POLICY,
    JYJG_TRANSIT_ROUTING_SETTING,
    JYJG_TRANSIT_WAREHOUSE_CODE,
    JYJG_TRANSFER_SOURCE,
    catalog_rows,
)


# ───────────────────────── 迁移注册表 ─────────────────────────
# 每个迁移是 (version, name, up_fn, down_fn)。version 字符串保证字典序 = 应用序。

def _ensure_meta(conn):
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_schema_migrations (
            version    TEXT PRIMARY KEY,
            name       TEXT,
            applied_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.commit()


def _applied(conn):
    _ensure_meta(conn)
    return {r['version'] for r in
            conn.execute('SELECT version FROM inv_schema_migrations').fetchall()}


# ───────────────── 001: 全套 inv_ 核心表 ─────────────────

def up_001(conn):
    """创建全套库存核心表 + 给 users 加两个权限开关。幂等(IF NOT EXISTS)。"""

    # ── SKU 主档:库存最小核算单位 ──
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_skus (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            sku_code        TEXT NOT NULL UNIQUE,
            name            TEXT NOT NULL,
            brand_id        INTEGER,          -- 软关联 brands.id(只读)
            series_id       INTEGER,          -- 软关联 series.id(只读)
            puff_count      INTEGER,
            flavor          TEXT,
            barcode         TEXT,
            unit            TEXT DEFAULT 'pcs',
            shelf_life_days INTEGER,          -- 默认保质期天数(批次未填到期日时回退用)
            is_active       INTEGER DEFAULT 1,
            notes           TEXT,
            created_at      TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at      TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_skus_brand ON inv_skus(brand_id, series_id)')

    # ── 站点 WC 商品 ↔ SKU 映射 ──
    # 一个 WC 商品(可含变体)对应一个 SKU;bundle 用 qty_per_item 表达"一件=N支"。
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_site_sku_map (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            site_id         INTEGER NOT NULL,  -- 软关联 sites.id
            wc_product_id   INTEGER,           -- WooCommerce 商品 id
            wc_variation_id INTEGER DEFAULT 0, -- 变体 id(无变体=0)
            wc_sku          TEXT,              -- WC 自带 sku 字符串(若有)
            raw_name        TEXT,              -- line item 名称(兜底匹配)
            sku_id          INTEGER NOT NULL,  -- -> inv_skus.id
            qty_per_item    INTEGER DEFAULT 1, -- 每件 WC 商品折合多少个 SKU 单位
            is_active       INTEGER DEFAULT 1,
            created_at      TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at      TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(site_id, wc_product_id, wc_variation_id),
            FOREIGN KEY (sku_id) REFERENCES inv_skus(id) ON DELETE CASCADE
        )
    ''')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_ssm_site ON inv_site_sku_map(site_id)')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_ssm_sku ON inv_site_sku_map(sku_id)')

    # ── 仓库扩展属性(不动现有 warehouses 表) ──
    # ownership_type: 'self' 自营 | 'partner' 合伙人。partner_name 记合伙人名(如 金毅金谷)。
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_warehouse_ext (
            warehouse_id   INTEGER PRIMARY KEY,   -- 软关联 warehouses.id
            ownership_type TEXT NOT NULL DEFAULT 'self',
            partner_name   TEXT,
            partner_id     INTEGER,               -- 可选软关联 partners.id(未来对账打通用)
            region         TEXT,                  -- 备注性质的地理大区(可空)
            is_fulfillment INTEGER DEFAULT 1,     -- 是否参与自动分仓(0=只记账不参与发货路由)
            notes          TEXT,
            created_at     TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at     TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')

    # ── 市场 → 仓库优先级(未来新市场只加这张表的行) ──
    # market_code 通常是目的市场国家码(CZ/HU/PL/AU...)。priority 越小越优先。
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_market_warehouses (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            market_code  TEXT NOT NULL,
            warehouse_id INTEGER NOT NULL,        -- 软关联 warehouses.id
            priority     INTEGER NOT NULL DEFAULT 100,
            is_active    INTEGER DEFAULT 1,
            notes        TEXT,
            created_at   TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at   TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(market_code, warehouse_id)
        )
    ''')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_mw_market ON inv_market_warehouses(market_code, priority)')

    # ── 库存台账:仓 × SKU 的现存/预留(可用 = on_hand - reserved,不落库实时算) ──
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_stock (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            warehouse_id INTEGER NOT NULL,
            sku_id       INTEGER NOT NULL,
            on_hand      INTEGER NOT NULL DEFAULT 0,
            reserved     INTEGER NOT NULL DEFAULT 0,
            updated_at   TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(warehouse_id, sku_id),
            FOREIGN KEY (sku_id) REFERENCES inv_skus(id) ON DELETE CASCADE
        )
    ''')

    # ── 供应商 ──
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_suppliers (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            name       TEXT NOT NULL,
            contact    TEXT,
            phone      TEXT,
            email      TEXT,
            address    TEXT,
            currency   TEXT DEFAULT 'CNY',
            is_active  INTEGER DEFAULT 1,
            notes      TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')

    # ── 采购单 + 明细 ──
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_purchase_orders (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            po_no         TEXT UNIQUE,
            supplier_id   INTEGER,
            warehouse_id  INTEGER NOT NULL,
            status        TEXT NOT NULL DEFAULT 'draft',  -- draft/received/cancelled
            order_date    TEXT,
            received_date TEXT,
            currency      TEXT DEFAULT 'CNY',
            total_amount  REAL DEFAULT 0,
            operator_id   INTEGER,
            operator_name TEXT,
            note          TEXT,
            created_at    TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at    TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_purchase_order_items (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            po_id           INTEGER NOT NULL,
            sku_id          INTEGER NOT NULL,
            qty             INTEGER NOT NULL DEFAULT 0,
            unit_cost       REAL DEFAULT 0,
            batch_no        TEXT,
            production_date TEXT,
            expiry_date     TEXT,
            received_qty    INTEGER DEFAULT 0,
            note            TEXT,
            FOREIGN KEY (po_id) REFERENCES inv_purchase_orders(id) ON DELETE CASCADE,
            FOREIGN KEY (sku_id) REFERENCES inv_skus(id)
        )
    ''')

    # ── 批次(生产日/到期日/单位成本/剩余量),FEFO 先到期先发 ──
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_batches (
            id                INTEGER PRIMARY KEY AUTOINCREMENT,
            warehouse_id      INTEGER NOT NULL,
            sku_id            INTEGER NOT NULL,
            batch_no          TEXT,
            production_date   TEXT,
            expiry_date       TEXT,
            unit_cost         REAL DEFAULT 0,
            cost_currency     TEXT DEFAULT 'CNY',
            qty_received      INTEGER NOT NULL DEFAULT 0,
            qty_remaining     INTEGER NOT NULL DEFAULT 0,
            purchase_order_id INTEGER,
            created_at        TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at        TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (sku_id) REFERENCES inv_skus(id) ON DELETE CASCADE
        )
    ''')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_batches_fefo ON inv_batches(warehouse_id, sku_id, expiry_date)')

    # ── 出入库流水(append-only 审计,只增不改) ──
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_movements (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            ts              TEXT DEFAULT CURRENT_TIMESTAMP,
            warehouse_id    INTEGER NOT NULL,
            sku_id          INTEGER NOT NULL,
            batch_id        INTEGER,
            movement_type   TEXT NOT NULL,
            qty_delta       INTEGER NOT NULL DEFAULT 0,   -- 对 on_hand 的有符号增量
            reserved_delta  INTEGER NOT NULL DEFAULT 0,   -- 对 reserved 的有符号增量
            qty_before      INTEGER,
            qty_after       INTEGER,
            reserved_before INTEGER,
            reserved_after  INTEGER,
            ref_type        TEXT,          -- order/po/fulfillment/manual...
            ref_id          TEXT,
            order_id        TEXT,          -- 软关联 orders.id(跨站撞号代理键),可空
            operator_id     INTEGER,
            operator_name   TEXT,
            note            TEXT
        )
    ''')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_mov_wh_sku ON inv_movements(warehouse_id, sku_id, ts)')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_mov_order ON inv_movements(order_id)')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_mov_ref ON inv_movements(ref_type, ref_id)')

    # ── 分单(fulfillment)+ 明细 ──
    # 一个订单可拆成多个 fulfillment(不同仓发货)。
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_fulfillments (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            order_id        TEXT NOT NULL,    -- 软关联 orders.id(<site_id>-<woo_id>)
            source          TEXT,             -- 站点 url(冗余,便于查询)
            warehouse_id    INTEGER NOT NULL,
            status          TEXT NOT NULL DEFAULT 'planned',  -- planned/reserved/shipped/cancelled
            is_split        INTEGER DEFAULT 0,
            split_index     INTEGER DEFAULT 1,
            split_total     INTEGER DEFAULT 1,
            tracking_number TEXT,
            carrier_slug    TEXT,
            operator_id     INTEGER,
            operator_name   TEXT,
            note            TEXT,
            created_at      TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at      TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_ful_order ON inv_fulfillments(order_id)')
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_fulfillment_items (
            id             INTEGER PRIMARY KEY AUTOINCREMENT,
            fulfillment_id INTEGER NOT NULL,
            sku_id         INTEGER NOT NULL,
            qty            INTEGER NOT NULL DEFAULT 0,
            batch_id       INTEGER,
            note           TEXT,
            FOREIGN KEY (fulfillment_id) REFERENCES inv_fulfillments(id) ON DELETE CASCADE,
            FOREIGN KEY (sku_id) REFERENCES inv_skus(id)
        )
    ''')

    # ── 给 users 加两个库存权限开关(纯新增布尔列,不改现有列含义) ──
    for col in ('can_view_inventory', 'can_manage_inventory'):
        try:
            conn.execute(f'ALTER TABLE users ADD COLUMN {col} INTEGER DEFAULT 0')
        except sqlite3.OperationalError:
            pass  # 已存在

    conn.commit()


def down_001(conn):
    """回滚 001:删除所有 inv_* 核心表。

    注意:不删 users 上新增的两个布尔列 —— sqlite 早期不支持 DROP COLUMN,
    且删列有改动现有表结构风险;这两个纯新增列留着无害(默认 0),符合
    "禁止手删表的列或数据" 的硬约束。
    """
    for t in (
        'inv_fulfillment_items', 'inv_fulfillments',
        'inv_movements', 'inv_batches',
        'inv_purchase_order_items', 'inv_purchase_orders', 'inv_suppliers',
        'inv_stock', 'inv_market_warehouses', 'inv_warehouse_ext',
        'inv_site_sku_map', 'inv_skus',
    ):
        conn.execute(f'DROP TABLE IF EXISTS {t}')
    conn.commit()


# ───────────────── 002: 种子数据(匈牙利仓 + 波兰合伙人 + CZ/HU 市场) ─────────────────

def up_002(conn):
    """业务种子:
       1) 建匈牙利(HU)自营仓(若不存在);
       2) 标波兰仓为合伙人(金毅金谷)仓,匈牙利仓为自营;
       3) 配置市场路由:CZ -> [HU 优先, PL 次之];HU -> [HU];PL -> [PL];
       全部幂等。
    """
    # 1) 匈牙利自营仓
    hu = conn.execute("SELECT id FROM warehouses WHERE code='HU' OR country='HU'").fetchone()
    if not hu:
        conn.execute(
            'INSERT INTO warehouses (name, code, country, default_currency, notes) '
            "VALUES ('匈牙利仓库', 'HU', 'HU', 'HUF', '本系统自营仓(库存真账本)')")
        hu_id = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
    else:
        hu_id = hu['id']

    # 波兰仓:取 code='PL' 或 country='PL' 的第一个(现有 id=1 波兰仓库)
    pl = conn.execute("SELECT id FROM warehouses WHERE code='PL' OR country='PL' ORDER BY id LIMIT 1").fetchone()
    pl_id = pl['id'] if pl else None

    # 2) 仓库扩展:HU 自营,PL 合伙人(金毅金谷)
    conn.execute('''INSERT INTO inv_warehouse_ext (warehouse_id, ownership_type, partner_name, notes)
                    VALUES (?, 'self', NULL, '匈牙利自营仓')
                    ON CONFLICT(warehouse_id) DO UPDATE SET ownership_type='self', updated_at=CURRENT_TIMESTAMP''',
                 (hu_id,))
    if pl_id:
        conn.execute('''INSERT INTO inv_warehouse_ext (warehouse_id, ownership_type, partner_name, notes)
                        VALUES (?, 'partner', '金毅金谷', '波兰合伙人仓(金毅金谷)')
                        ON CONFLICT(warehouse_id) DO UPDATE SET
                            ownership_type='partner', partner_name='金毅金谷', updated_at=CURRENT_TIMESTAMP''',
                     (pl_id,))

    # 3) 市场 → 仓优先级
    def set_route(market, warehouse_id, priority, note):
        if not warehouse_id:
            return
        conn.execute('''INSERT INTO inv_market_warehouses (market_code, warehouse_id, priority, notes)
                        VALUES (?,?,?,?)
                        ON CONFLICT(market_code, warehouse_id) DO UPDATE SET
                            priority=excluded.priority, is_active=1, updated_at=CURRENT_TIMESTAMP''',
                     (market, warehouse_id, priority, note))

    set_route('CZ', hu_id, 10, '捷克优先匈牙利仓(就近)')
    set_route('CZ', pl_id, 20, '捷克次选波兰合伙人仓(缺货拆单)')
    set_route('HU', hu_id, 10, '匈牙利本地仓')
    set_route('PL', pl_id, 10, '波兰本地仓')
    conn.commit()


def down_002(conn):
    """回滚 002:删除本迁移写入的市场路由与仓库扩展标记;
       匈牙利仓是否删除取决于是否由本迁移创建 —— 为稳妥起见保留仓库本身
       (避免误删可能已被引用的主数据),仅清掉扩展属性与市场路由。
    """
    conn.execute("DELETE FROM inv_market_warehouses WHERE market_code IN ('CZ','HU','PL')")
    # 仅删除我们标记过的扩展行(HU 自营 / PL 合伙人)
    conn.execute('''DELETE FROM inv_warehouse_ext WHERE warehouse_id IN (
                        SELECT id FROM warehouses WHERE code IN ('HU','PL') OR country IN ('HU','PL'))''')
    conn.commit()


# ───────────────── 003: 订单库存联动状态表 ─────────────────

def up_003(conn):
    """inv_order_state:记录每张订单当前的库存联动状态,使卖出扣减幂等。

    committed_json 保存当前已提交的明细与批次分配,以便订单状态回退时精确冲销。
    inv_state: reserved(已预留) | shipped(已出库) | released(已释放) |
               returned(已退货入库) | blocked(有未映射,无法扣减) | none。
    """
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_order_state (
            order_id          TEXT PRIMARY KEY,   -- 软关联 orders.id(<site>-<woo>)
            source            TEXT,
            inv_state         TEXT NOT NULL DEFAULT 'none',
            warehouse_id      INTEGER,
            committed_json    TEXT,               -- {mode, warehouse_id, lines:[{sku_id,qty}], batches:[{batch_id,qty}]}
            last_order_status TEXT,
            market_code       TEXT,
            note              TEXT,
            processed_at      TEXT,
            created_at        TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at        TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_ostate_state ON inv_order_state(inv_state)')
    conn.commit()


def down_003(conn):
    conn.execute('DROP TABLE IF EXISTS inv_order_state')
    conn.commit()


# ───────────────── 004: 库存下推 WP 日志 ─────────────────

def up_004(conn):
    """inv_push_logs:记录每次把可用库存下推到各站 WC 商品的结果(审计 + 对账)。"""
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_push_logs (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            ts              TEXT DEFAULT CURRENT_TIMESTAMP,
            site_id         INTEGER,
            source          TEXT,
            wc_product_id   INTEGER,
            wc_variation_id INTEGER DEFAULT 0,
            sku_id          INTEGER,
            prev_qty        INTEGER,   -- 推送前 WC 库存(对账时填,纯推送可空)
            pushed_qty      INTEGER,   -- 本次下推的可用数量
            status          TEXT,      -- ok / error / skipped / dry
            error           TEXT,
            operator_id     INTEGER,
            operator_name   TEXT
        )
    ''')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_push_site ON inv_push_logs(site_id, ts)')
    conn.commit()


def down_004(conn):
    conn.execute('DROP TABLE IF EXISTS inv_push_logs')
    conn.commit()


# ───────────────── 005: 通知中心 + SKU 补货点 ─────────────────

def up_005(conn):
    """inv_notifications(站内通知)+ 给 inv_skus 加 reorder_point(补货点,纯新增列)。"""
    conn.execute('''
        CREATE TABLE IF NOT EXISTS inv_notifications (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            ntype        TEXT NOT NULL,        -- restock / near_expiry / expired / slow_moving
            severity     TEXT NOT NULL DEFAULT 'info',  -- info / warning / danger
            title        TEXT NOT NULL,
            body         TEXT,
            sku_id       INTEGER,
            warehouse_id INTEGER,
            ref_type     TEXT,
            ref_id       TEXT,
            dedup_key    TEXT,                 -- 同一未读问题去重
            status       TEXT NOT NULL DEFAULT 'unread',  -- unread / read / dismissed
            emailed      INTEGER DEFAULT 0,
            created_at   TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at   TEXT DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_notif_status ON inv_notifications(status, ntype)')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_inv_notif_dedup ON inv_notifications(dedup_key, status)')
    try:
        conn.execute('ALTER TABLE inv_skus ADD COLUMN reorder_point INTEGER DEFAULT 0')
    except sqlite3.OperationalError:
        pass
    conn.commit()


def down_005(conn):
    conn.execute('DROP TABLE IF EXISTS inv_notifications')
    # 不删 inv_skus.reorder_point(纯新增列,删列有风险且违反"禁止删列")
    conn.commit()


# ───────────────── 006: 多仓履约 V2 + 外部 WMS 可靠性底座 ─────────────────

def up_006(conn):
    """Add the durable multi-warehouse fulfillment domain.

    These tables are intentionally separate from the original
    ``inv_fulfillments`` tables.  The old tables are rebuilt from order state
    and are unsuitable for an external WMS identity that must never disappear.
    """

    conn.executescript('''
        CREATE TABLE IF NOT EXISTS oms_order_items (
            id                 INTEGER PRIMARY KEY AUTOINCREMENT,
            order_id           TEXT NOT NULL,
            woo_line_item_id   TEXT NOT NULL,
            line_index         INTEGER NOT NULL DEFAULT 0,
            wc_product_id      INTEGER,
            wc_variation_id    INTEGER DEFAULT 0,
            wc_sku             TEXT,
            sku_id             INTEGER,
            name               TEXT NOT NULL,
            ordered_qty        INTEGER NOT NULL,
            cancelled_qty      INTEGER NOT NULL DEFAULT 0,
            allocated_qty      INTEGER NOT NULL DEFAULT 0,
            shortage_qty       INTEGER NOT NULL DEFAULT 0,
            raw_json           TEXT,
            created_at         TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at         TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(order_id, woo_line_item_id),
            FOREIGN KEY (sku_id) REFERENCES inv_skus(id)
        );
        CREATE INDEX IF NOT EXISTS idx_oms_oi_order ON oms_order_items(order_id);
        CREATE INDEX IF NOT EXISTS idx_oms_oi_sku ON oms_order_items(sku_id);

        CREATE TABLE IF NOT EXISTS oms_order_fulfillment_state (
            order_id               TEXT PRIMARY KEY,
            revision               INTEGER NOT NULL DEFAULT 0,
            plan_hash              TEXT,
            aggregate_status       TEXT NOT NULL DEFAULT 'unallocated',
            has_shortage           INTEGER NOT NULL DEFAULT 0,
            manual_review          INTEGER NOT NULL DEFAULT 0,
            manual_reason          TEXT,
            completion_sync_status TEXT NOT NULL DEFAULT 'not_ready',
            last_planned_at        TEXT,
            created_at             TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at             TEXT DEFAULT CURRENT_TIMESTAMP
        );
        CREATE INDEX IF NOT EXISTS idx_oms_ofs_status
            ON oms_order_fulfillment_state(aggregate_status, has_shortage, manual_review);

        CREATE TABLE IF NOT EXISTS oms_sku_warehouses (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            sku_id        INTEGER NOT NULL,
            warehouse_id  INTEGER NOT NULL,
            is_primary    INTEGER NOT NULL DEFAULT 0,
            is_enabled    INTEGER NOT NULL DEFAULT 1,
            wms_product_name_zh TEXT,
            wms_product_name_en TEXT,
            wms_product_image   TEXT,
            product_type        TEXT NOT NULL DEFAULT 'P',
            notes         TEXT,
            created_at    TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at    TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(sku_id, warehouse_id),
            FOREIGN KEY (sku_id) REFERENCES inv_skus(id) ON DELETE CASCADE
        );
        CREATE INDEX IF NOT EXISTS idx_oms_sw_warehouse ON oms_sku_warehouses(warehouse_id, is_enabled);

        CREATE TABLE IF NOT EXISTS oms_warehouse_integrations (
            warehouse_id       INTEGER PRIMARY KEY,
            provider           TEXT NOT NULL DEFAULT 'internal',
            external_code      TEXT,
            channel_code       TEXT,
            base_url           TEXT,
            is_enabled         INTEGER NOT NULL DEFAULT 1,
            auto_submit        INTEGER NOT NULL DEFAULT 0,
            inventory_authority TEXT NOT NULL DEFAULT 'local',
            tracking_mode      TEXT NOT NULL DEFAULT 'official_and_third_party',
            config_json        TEXT,
            created_at         TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at         TEXT DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS oms_shipping_costs (
            id             INTEGER PRIMARY KEY AUTOINCREMENT,
            market_code    TEXT NOT NULL,
            warehouse_id   INTEGER NOT NULL,
            service_code   TEXT NOT NULL DEFAULT 'default',
            amount         REAL,
            currency       TEXT NOT NULL DEFAULT 'EUR',
            is_active      INTEGER NOT NULL DEFAULT 1,
            effective_from TEXT,
            effective_to   TEXT,
            notes          TEXT,
            created_at     TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at     TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(market_code, warehouse_id, service_code)
        );
        CREATE INDEX IF NOT EXISTS idx_oms_cost_market ON oms_shipping_costs(market_code, is_active, amount);

        CREATE TABLE IF NOT EXISTS oms_fulfillments (
            id                     TEXT PRIMARY KEY,
            order_id               TEXT NOT NULL,
            warehouse_id           INTEGER NOT NULL,
            revision               INTEGER NOT NULL DEFAULT 1,
            status                 TEXT NOT NULL DEFAULT 'planned',
            mode                   TEXT NOT NULL DEFAULT 'internal',
            provider               TEXT,
            external_warehouse_code TEXT,
            external_invoice_code  TEXT,
            channel_code           TEXT,
            idempotency_key        TEXT NOT NULL,
            plan_hash              TEXT,
            payload_hash           TEXT,
            external_pick_code     TEXT,
            external_label_url     TEXT,
            last_error_code        TEXT,
            last_error_message     TEXT,
            retry_count            INTEGER NOT NULL DEFAULT 0,
            next_retry_at          TEXT,
            row_version            INTEGER NOT NULL DEFAULT 1,
            operator_id            INTEGER,
            operator_name          TEXT,
            submitted_at           TEXT,
            accepted_at            TEXT,
            shipped_at             TEXT,
            delivered_at           TEXT,
            cancelled_at           TEXT,
            created_at             TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at             TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(order_id, warehouse_id, revision),
            UNIQUE(idempotency_key),
            UNIQUE(provider, external_invoice_code)
        );
        CREATE INDEX IF NOT EXISTS idx_oms_ful_order ON oms_fulfillments(order_id, revision);
        CREATE INDEX IF NOT EXISTS idx_oms_ful_queue ON oms_fulfillments(warehouse_id, status, updated_at);

        CREATE TABLE IF NOT EXISTS oms_fulfillment_items (
            id                INTEGER PRIMARY KEY AUTOINCREMENT,
            fulfillment_id    TEXT NOT NULL,
            order_item_id     INTEGER NOT NULL,
            sku_id            INTEGER NOT NULL,
            allocated_qty     INTEGER NOT NULL,
            fulfilled_qty     INTEGER NOT NULL DEFAULT 0,
            cancelled_qty     INTEGER NOT NULL DEFAULT 0,
            sku_code_snapshot TEXT,
            barcode_snapshot  TEXT,
            name_snapshot     TEXT,
            raw_json          TEXT,
            created_at        TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at        TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(fulfillment_id, order_item_id),
            FOREIGN KEY (fulfillment_id) REFERENCES oms_fulfillments(id) ON DELETE RESTRICT,
            FOREIGN KEY (order_item_id) REFERENCES oms_order_items(id) ON DELETE RESTRICT,
            FOREIGN KEY (sku_id) REFERENCES inv_skus(id)
        );
        CREATE INDEX IF NOT EXISTS idx_oms_fi_fulfillment ON oms_fulfillment_items(fulfillment_id);

        CREATE TABLE IF NOT EXISTS oms_shipments (
            id                   TEXT PRIMARY KEY,
            fulfillment_id       TEXT NOT NULL,
            external_shipment_id TEXT,
            carrier_slug         TEXT,
            carrier_name         TEXT,
            tracking_number      TEXT,
            label_url            TEXT,
            weight_kg            REAL,
            status               TEXT NOT NULL DEFAULT 'label_pending',
            tracking_source      TEXT,
            woo_sync_status      TEXT NOT NULL DEFAULT 'pending',
            notification_status  TEXT NOT NULL DEFAULT 'pending',
            shipped_at           TEXT,
            delivered_at         TEXT,
            created_at           TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at           TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(carrier_slug, tracking_number),
            UNIQUE(fulfillment_id, external_shipment_id),
            FOREIGN KEY (fulfillment_id) REFERENCES oms_fulfillments(id) ON DELETE RESTRICT
        );
        CREATE INDEX IF NOT EXISTS idx_oms_ship_ful ON oms_shipments(fulfillment_id);
        CREATE INDEX IF NOT EXISTS idx_oms_ship_track ON oms_shipments(tracking_number, status);

        CREATE TABLE IF NOT EXISTS oms_shipment_items (
            shipment_id        TEXT NOT NULL,
            fulfillment_item_id INTEGER NOT NULL,
            quantity           INTEGER NOT NULL,
            PRIMARY KEY (shipment_id, fulfillment_item_id),
            FOREIGN KEY (shipment_id) REFERENCES oms_shipments(id) ON DELETE RESTRICT,
            FOREIGN KEY (fulfillment_item_id) REFERENCES oms_fulfillment_items(id) ON DELETE RESTRICT
        );

        CREATE TABLE IF NOT EXISTS oms_tracking_events (
            id                INTEGER PRIMARY KEY AUTOINCREMENT,
            shipment_id       TEXT NOT NULL,
            provider          TEXT NOT NULL,
            external_event_id TEXT,
            event_fingerprint TEXT NOT NULL,
            raw_status        TEXT,
            normalized_status TEXT NOT NULL,
            event_at          TEXT,
            received_at       TEXT DEFAULT CURRENT_TIMESTAMP,
            location          TEXT,
            description       TEXT,
            payload_hash      TEXT,
            raw_payload       TEXT,
            UNIQUE(shipment_id, event_fingerprint),
            FOREIGN KEY (shipment_id) REFERENCES oms_shipments(id) ON DELETE RESTRICT
        );
        CREATE INDEX IF NOT EXISTS idx_oms_te_shipment ON oms_tracking_events(shipment_id, event_at);

        CREATE TABLE IF NOT EXISTS oms_integration_jobs (
            id               INTEGER PRIMARY KEY AUTOINCREMENT,
            job_type         TEXT NOT NULL,
            aggregate_type   TEXT,
            aggregate_id     TEXT,
            idempotency_key  TEXT NOT NULL UNIQUE,
            payload_json     TEXT,
            payload_hash     TEXT,
            status           TEXT NOT NULL DEFAULT 'pending',
            attempts         INTEGER NOT NULL DEFAULT 0,
            max_attempts     INTEGER NOT NULL DEFAULT 10,
            available_at     TEXT DEFAULT CURRENT_TIMESTAMP,
            locked_at        TEXT,
            locked_by        TEXT,
            lease_expires_at TEXT,
            last_error_code  TEXT,
            last_error       TEXT,
            created_at       TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at       TEXT DEFAULT CURRENT_TIMESTAMP,
            completed_at     TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_oms_jobs_ready
            ON oms_integration_jobs(status, available_at, lease_expires_at);

        CREATE TABLE IF NOT EXISTS oms_webhook_inbox (
            id                INTEGER PRIMARY KEY AUTOINCREMENT,
            provider          TEXT NOT NULL,
            external_event_id TEXT,
            payload_hash      TEXT NOT NULL,
            headers_json      TEXT,
            payload_json      TEXT,
            status            TEXT NOT NULL DEFAULT 'received',
            received_at       TEXT DEFAULT CURRENT_TIMESTAMP,
            processed_at      TEXT,
            error             TEXT,
            UNIQUE(provider, external_event_id),
            UNIQUE(provider, payload_hash)
        );

        CREATE TABLE IF NOT EXISTS oms_external_api_calls (
            id                 INTEGER PRIMARY KEY AUTOINCREMENT,
            correlation_id     TEXT NOT NULL,
            job_id             INTEGER,
            provider           TEXT NOT NULL,
            operation          TEXT NOT NULL,
            method             TEXT NOT NULL,
            endpoint           TEXT NOT NULL,
            request_hash       TEXT,
            request_redacted   TEXT,
            response_http_code INTEGER,
            response_code      TEXT,
            response_redacted  TEXT,
            duration_ms        INTEGER,
            attempt            INTEGER NOT NULL DEFAULT 1,
            outcome            TEXT NOT NULL,
            error              TEXT,
            created_at         TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (job_id) REFERENCES oms_integration_jobs(id)
        );
        CREATE INDEX IF NOT EXISTS idx_oms_api_corr ON oms_external_api_calls(correlation_id, created_at);

        CREATE TABLE IF NOT EXISTS oms_domain_events (
            id             INTEGER PRIMARY KEY AUTOINCREMENT,
            aggregate_type TEXT NOT NULL,
            aggregate_id   TEXT NOT NULL,
            event_type     TEXT NOT NULL,
            from_status    TEXT,
            to_status      TEXT,
            actor_type     TEXT NOT NULL DEFAULT 'system',
            actor_id       TEXT,
            actor_name     TEXT,
            correlation_id TEXT,
            reason         TEXT,
            payload_json   TEXT,
            created_at     TEXT DEFAULT CURRENT_TIMESTAMP
        );
        CREATE INDEX IF NOT EXISTS idx_oms_de_aggregate
            ON oms_domain_events(aggregate_type, aggregate_id, created_at);

        CREATE TABLE IF NOT EXISTS oms_warehouse_user_permissions (
            user_id        INTEGER NOT NULL,
            warehouse_id   INTEGER NOT NULL,
            can_view       INTEGER NOT NULL DEFAULT 1,
            can_pick       INTEGER NOT NULL DEFAULT 0,
            can_pack       INTEGER NOT NULL DEFAULT 0,
            can_ship       INTEGER NOT NULL DEFAULT 0,
            can_cancel     INTEGER NOT NULL DEFAULT 0,
            can_retry      INTEGER NOT NULL DEFAULT 0,
            can_reconcile  INTEGER NOT NULL DEFAULT 0,
            created_at     TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at     TEXT DEFAULT CURRENT_TIMESTAMP,
            PRIMARY KEY (user_id, warehouse_id)
        );

        CREATE TABLE IF NOT EXISTS oms_shipment_notifications (
            id               INTEGER PRIMARY KEY AUTOINCREMENT,
            shipment_id      TEXT NOT NULL,
            channel          TEXT NOT NULL DEFAULT 'email',
            template_version TEXT NOT NULL DEFAULT 'ast-v1',
            status           TEXT NOT NULL DEFAULT 'pending',
            attempts         INTEGER NOT NULL DEFAULT 0,
            provider_message_id TEXT,
            last_error       TEXT,
            sent_at          TEXT,
            created_at       TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at       TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(shipment_id, channel, template_version),
            FOREIGN KEY (shipment_id) REFERENCES oms_shipments(id) ON DELETE RESTRICT
        );

        CREATE TABLE IF NOT EXISTS oms_external_stock (
            warehouse_id      INTEGER NOT NULL,
            sku_barcode       TEXT NOT NULL,
            sku_id            INTEGER,
            quantity          INTEGER NOT NULL DEFAULT 0,
            lock_quantity     INTEGER NOT NULL DEFAULT 0,
            available_quantity INTEGER NOT NULL DEFAULT 0,
            source_updated_at TEXT,
            synced_at         TEXT DEFAULT CURRENT_TIMESTAMP,
            raw_json          TEXT,
            PRIMARY KEY (warehouse_id, sku_barcode),
            FOREIGN KEY (sku_id) REFERENCES inv_skus(id)
        );
        CREATE INDEX IF NOT EXISTS idx_oms_es_sku ON oms_external_stock(warehouse_id, sku_id);

        CREATE TABLE IF NOT EXISTS oms_reconciliation_issues (
            id             INTEGER PRIMARY KEY AUTOINCREMENT,
            issue_type     TEXT NOT NULL,
            severity       TEXT NOT NULL DEFAULT 'warning',
            aggregate_type TEXT,
            aggregate_id   TEXT,
            dedup_key      TEXT NOT NULL,
            status         TEXT NOT NULL DEFAULT 'open',
            detail_json    TEXT,
            first_seen_at  TEXT DEFAULT CURRENT_TIMESTAMP,
            last_seen_at   TEXT DEFAULT CURRENT_TIMESTAMP,
            resolved_at    TEXT,
            resolved_by    INTEGER,
            UNIQUE(dedup_key, status)
        );
    ''')

    hu = conn.execute(
        "SELECT id FROM warehouses WHERE country='HU' OR code='HU' ORDER BY id LIMIT 1"
    ).fetchone()
    pl = conn.execute(
        "SELECT id FROM warehouses WHERE country='PL' OR code='PL' ORDER BY id LIMIT 1"
    ).fetchone()
    hu_id = hu['id'] if hu else None
    pl_id = pl['id'] if pl else None

    if hu_id:
        conn.execute('''
            INSERT INTO oms_warehouse_integrations
                (warehouse_id, provider, external_code, channel_code, base_url,
                 is_enabled, auto_submit, inventory_authority, tracking_mode, config_json)
            VALUES (?, 'hungary_wms', 'HU01', '欧洲直发-25',
                    'http://cod.kuasuda.com/apicall', 1, 0, 'external_wms',
                    'official_and_third_party', '{"country_format":"zh-CN","pack_type":0}')
            ON CONFLICT(warehouse_id) DO UPDATE SET
                provider=excluded.provider,
                external_code=excluded.external_code,
                channel_code=excluded.channel_code,
                base_url=excluded.base_url,
                inventory_authority=excluded.inventory_authority,
                tracking_mode=excluded.tracking_mode,
                updated_at=CURRENT_TIMESTAMP
        ''', (hu_id,))
    if pl_id:
        conn.execute('''
            INSERT INTO oms_warehouse_integrations
                (warehouse_id, provider, is_enabled, auto_submit,
                 inventory_authority, tracking_mode, config_json)
            VALUES (?, 'internal', 1, 0, 'local',
                    'official_and_third_party', '{}')
            ON CONFLICT(warehouse_id) DO UPDATE SET
                provider='internal', inventory_authority='local',
                tracking_mode='official_and_third_party', updated_at=CURRENT_TIMESTAMP
        ''', (pl_id,))

    # All three stores may use both warehouses.  Site preference is applied by
    # the planner; Czech orders additionally compare configured shipping cost.
    routes = (
        ('PL', pl_id, 10, '波兰站双仓有货时优先波兰仓'),
        ('PL', hu_id, 20, '波兰站匈牙利仓备选'),
        ('HU', hu_id, 10, '匈牙利站双仓有货时优先匈牙利仓'),
        ('HU', pl_id, 20, '匈牙利站波兰仓备选'),
        ('CZ', hu_id, 10, '捷克站按运费成本选择;未配置成本时使用本优先级'),
        ('CZ', pl_id, 20, '捷克站按运费成本选择;未配置成本时使用本优先级'),
    )
    for market, warehouse_id, priority, note in routes:
        if warehouse_id:
            conn.execute('''
                INSERT INTO inv_market_warehouses
                    (market_code, warehouse_id, priority, is_active, notes)
                VALUES (?, ?, ?, 1, ?)
                ON CONFLICT(market_code, warehouse_id) DO UPDATE SET
                    priority=excluded.priority, is_active=1, notes=excluded.notes,
                    updated_at=CURRENT_TIMESTAMP
            ''', (market, warehouse_id, priority, note))

    # Deploy the schema dark.  Planning/worker/WMS writes are enabled only
    # after SKU mappings, warehouse permissions and CZ cost routes are ready.
    conn.execute(
        "INSERT OR IGNORE INTO settings (key, value) VALUES ('oms_fulfillment_enabled', '0')"
    )
    conn.execute(
        "INSERT OR IGNORE INTO settings (key, value) VALUES ('oms_auto_plan_enabled', '0')"
    )
    conn.commit()


def down_006(conn):
    """Rollback only the new V2 domain; external WMS actions are never undone."""

    hu = conn.execute(
        "SELECT id FROM warehouses WHERE country='HU' OR code='HU' ORDER BY id LIMIT 1"
    ).fetchone()
    pl = conn.execute(
        "SELECT id FROM warehouses WHERE country='PL' OR code='PL' ORDER BY id LIMIT 1"
    ).fetchone()
    if hu and pl:
        conn.execute(
            "DELETE FROM inv_market_warehouses WHERE market_code='PL' AND warehouse_id=?",
            (hu['id'],),
        )
        conn.execute(
            "DELETE FROM inv_market_warehouses WHERE market_code='HU' AND warehouse_id=?",
            (pl['id'],),
        )
    for table in (
        'oms_reconciliation_issues', 'oms_external_stock',
        'oms_shipment_notifications', 'oms_warehouse_user_permissions',
        'oms_domain_events', 'oms_external_api_calls', 'oms_webhook_inbox',
        'oms_integration_jobs', 'oms_tracking_events', 'oms_shipment_items',
        'oms_shipments', 'oms_fulfillment_items', 'oms_fulfillments',
        'oms_shipping_costs', 'oms_warehouse_integrations',
        'oms_sku_warehouses', 'oms_order_fulfillment_state', 'oms_order_items',
    ):
        conn.execute(f'DROP TABLE IF EXISTS {table}')
    conn.execute(
        "DELETE FROM settings WHERE key IN ('oms_fulfillment_enabled','oms_auto_plan_enabled')"
    )
    conn.commit()


# ───────────────── 007: 履约资金责任与月结费用底座 ─────────────────

def up_007(conn):
    """Persist COD collection ownership separately from warehouse fees.

    A split COD order can have both Poland and Hungary fulfillments.  Poland
    collects the customer's full COD amount; the Hungary parcel is submitted
    with zero COD and its storage/transport fees are reconciled from the
    supplier's month-end statement.
    """

    conn.executescript('''
        CREATE TABLE IF NOT EXISTS oms_fulfillment_financials (
            fulfillment_id          TEXT PRIMARY KEY,
            payment_method          TEXT,
            cod_collection_role     TEXT NOT NULL DEFAULT 'not_applicable',
            cod_amount              TEXT NOT NULL DEFAULT '0',
            cod_currency            TEXT,
            settlement_mode         TEXT NOT NULL DEFAULT 'internal',
            statement_month         TEXT,
            warehouse_storage_fee   TEXT,
            warehouse_shipping_fee  TEXT,
            fee_currency            TEXT,
            reconciliation_status   TEXT NOT NULL DEFAULT 'unbilled',
            notes                   TEXT,
            created_at              TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at              TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (fulfillment_id) REFERENCES oms_fulfillments(id) ON DELETE RESTRICT
        );
        CREATE INDEX IF NOT EXISTS idx_oms_ff_statement
            ON oms_fulfillment_financials(settlement_mode, statement_month, reconciliation_status);
    ''')

    # Backfill safely if a previous release already created fulfillments.
    groups = conn.execute(
        '''SELECT f.order_id, f.revision, o.payment_method, o.total, o.currency
           FROM oms_fulfillments f
           JOIN orders o ON o.id=f.order_id
           WHERE f.status!='superseded'
           GROUP BY f.order_id, f.revision'''
    ).fetchall()
    for group in groups:
        fulfillments = conn.execute(
            '''SELECT f.id, UPPER(COALESCE(w.country,'')) AS warehouse_country
               FROM oms_fulfillments f
               LEFT JOIN warehouses w ON w.id=f.warehouse_id
               WHERE f.order_id=? AND f.revision=? AND f.status!='superseded' ''',
            (group['order_id'], group['revision']),
        ).fetchall()
        countries = {row['warehouse_country'] for row in fulfillments}
        is_cod = str(group['payment_method'] or '').lower() == 'cod'
        split_pl_hu = {'PL', 'HU'}.issubset(countries)
        for fulfillment in fulfillments:
            country = fulfillment['warehouse_country']
            if not is_cod:
                role, amount = 'not_applicable', '0'
            elif split_pl_hu:
                role = 'collector' if country == 'PL' else 'instruction_only'
                amount = str(group['total'] or '0') if country == 'PL' else '0'
            else:
                role, amount = 'collector', str(group['total'] or '0')
            settlement = 'monthly_statement' if country == 'HU' else 'internal'
            conn.execute(
                '''INSERT OR IGNORE INTO oms_fulfillment_financials
                   (fulfillment_id, payment_method, cod_collection_role,
                    cod_amount, cod_currency, settlement_mode, fee_currency,
                    reconciliation_status, notes)
                   VALUES (?,?,?,?,?,?,?,?,?)''',
                (
                    fulfillment['id'], group['payment_method'], role, amount,
                    group['currency'], settlement, group['currency'], 'unbilled',
                    '迁移 007 自动回填',
                ),
            )
    conn.commit()


def down_007(conn):
    """Remove only the new financial responsibility table."""

    conn.execute('DROP TABLE IF EXISTS oms_fulfillment_financials')
    conn.commit()


# ───────────────── 008: 分仓 COD 商品与客户运费快照 ─────────────────

def up_008(conn):
    """Separate merchandise, customer shipping and order-level adjustments.

    WooCommerce remains the source of truth for the order total and the
    customer-facing shipping charge.  For a Poland+Hungary COD split, Poland
    collects its merchandise plus the full customer shipping charge while
    Hungary collects only its allocated merchandise amount.
    """

    columns = {
        row['name']
        for row in conn.execute('PRAGMA table_info(oms_fulfillment_financials)').fetchall()
    }
    additions = [
        ('merchandise_amount', "TEXT NOT NULL DEFAULT '0'"),
        ('customer_shipping_amount', "TEXT NOT NULL DEFAULT '0'"),
        ('order_adjustment_amount', "TEXT NOT NULL DEFAULT '0'"),
        ('source_order_total', 'TEXT'),
        ('source_shipping_total', 'TEXT'),
        ('allocation_method', "TEXT NOT NULL DEFAULT 'legacy_requires_replan'"),
    ]
    for name, definition in additions:
        if name not in columns:
            conn.execute(
                f'ALTER TABLE oms_fulfillment_financials ADD COLUMN {name} {definition}'
            )

    conn.execute(
        '''UPDATE oms_fulfillment_financials
           SET source_order_total=(
                 SELECT CAST(o.total AS TEXT)
                 FROM oms_fulfillments f JOIN orders o ON o.id=f.order_id
                 WHERE f.id=oms_fulfillment_financials.fulfillment_id
               ),
               source_shipping_total=(
                 SELECT CAST(COALESCE(o.shipping_total,0) AS TEXT)
                 FROM oms_fulfillments f JOIN orders o ON o.id=f.order_id
                 WHERE f.id=oms_fulfillment_financials.fulfillment_id
               )
           WHERE source_order_total IS NULL OR source_shipping_total IS NULL'''
    )

    # Existing split COD rows were created under migration 007's old
    # "Poland collects everything" rule.  Never silently submit those rows
    # under the new contract: require an explicit re-plan first.
    conn.execute(
        '''UPDATE oms_order_fulfillment_state
           SET aggregate_status='manual_review', manual_review=1,
               manual_reason='COD 分仓金额规则已更新，请重新分仓后再发货',
               updated_at=CURRENT_TIMESTAMP
           WHERE order_id IN (
             SELECT f.order_id
             FROM oms_fulfillments f
             JOIN orders o ON o.id=f.order_id
             JOIN warehouses w ON w.id=f.warehouse_id
             WHERE f.status NOT IN ('cancelled','superseded','delivered','returned')
               AND LOWER(COALESCE(o.payment_method,''))='cod'
             GROUP BY f.order_id, f.revision
             HAVING SUM(CASE WHEN UPPER(COALESCE(w.country,''))='PL' THEN 1 ELSE 0 END)>0
                AND SUM(CASE WHEN UPPER(COALESCE(w.country,''))='HU' THEN 1 ELSE 0 END)>0
           )'''
    )
    conn.commit()


def down_008(conn):
    """Restore the migration-007 financial table while preserving its rows."""

    conn.executescript('''
        DROP INDEX IF EXISTS idx_oms_ff_statement;
        ALTER TABLE oms_fulfillment_financials
            RENAME TO oms_fulfillment_financials_pre008;

        CREATE TABLE oms_fulfillment_financials (
            fulfillment_id          TEXT PRIMARY KEY,
            payment_method          TEXT,
            cod_collection_role     TEXT NOT NULL DEFAULT 'not_applicable',
            cod_amount              TEXT NOT NULL DEFAULT '0',
            cod_currency            TEXT,
            settlement_mode         TEXT NOT NULL DEFAULT 'internal',
            statement_month         TEXT,
            warehouse_storage_fee   TEXT,
            warehouse_shipping_fee  TEXT,
            fee_currency            TEXT,
            reconciliation_status   TEXT NOT NULL DEFAULT 'unbilled',
            notes                   TEXT,
            created_at              TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at              TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (fulfillment_id) REFERENCES oms_fulfillments(id) ON DELETE RESTRICT
        );

        INSERT INTO oms_fulfillment_financials
            (fulfillment_id, payment_method, cod_collection_role, cod_amount,
             cod_currency, settlement_mode, statement_month,
             warehouse_storage_fee, warehouse_shipping_fee, fee_currency,
             reconciliation_status, notes, created_at, updated_at)
        SELECT fulfillment_id, payment_method, cod_collection_role, cod_amount,
               cod_currency, settlement_mode, statement_month,
               warehouse_storage_fee, warehouse_shipping_fee, fee_currency,
               reconciliation_status, notes, created_at, updated_at
        FROM oms_fulfillment_financials_pre008;

        DROP TABLE oms_fulfillment_financials_pre008;
        CREATE INDEX idx_oms_ff_statement
            ON oms_fulfillment_financials(settlement_mode, statement_month, reconciliation_status);
    ''')
    conn.commit()


# ───────────────── 009: 人工合作仓 + Packeta 承运商 ─────────────────

def up_009(conn):
    """Model Poland as partner-reported stock and seed Packeta tracking.

    The Poland partner does not maintain quantity-level inventory in this OMS.
    Product shortages are reported operationally, so the allocator must not
    treat a missing ``inv_stock`` row as zero stock.  Hungary remains
    ``external_wms`` and still requires explicit WMS product data and stock.
    """

    pl = conn.execute(
        "SELECT id FROM warehouses WHERE country='PL' OR code='PL' ORDER BY id LIMIT 1"
    ).fetchone()
    if pl:
        previous = conn.execute(
            "SELECT inventory_authority, config_json FROM oms_warehouse_integrations WHERE warehouse_id=?",
            (pl["id"],),
        ).fetchone()
        if previous:
            conn.execute(
                "INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
                (
                    "migration_009_pl_integration_previous",
                    json.dumps(
                        {
                            "inventory_authority": previous["inventory_authority"],
                            "config_json": previous["config_json"],
                        },
                        ensure_ascii=False,
                    ),
                ),
            )
            try:
                config = json.loads(previous["config_json"] or "{}")
            except (TypeError, ValueError):
                config = {}
            config.update(
                {
                    "stock_policy": "partner_reported",
                    "shortage_policy": "manual_notification",
                    "requires_quantity_inventory": False,
                }
            )
            conn.execute(
                """UPDATE oms_warehouse_integrations
                   SET inventory_authority='manual_partner', config_json=?,
                       updated_at=CURRENT_TIMESTAMP
                   WHERE warehouse_id=?""",
                (json.dumps(config, ensure_ascii=False, separators=(",", ":")), pl["id"]),
            )

    carrier_table = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='shipping_carriers'"
    ).fetchone()
    if carrier_table:
        previous = conn.execute(
            "SELECT slug, name, tracking_url, is_active FROM shipping_carriers WHERE slug='packeta'"
        ).fetchone()
        conn.execute(
            "INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
            (
                "migration_009_packeta_previous",
                json.dumps(dict(previous), ensure_ascii=False) if previous else "__absent__",
            ),
        )
        conn.execute(
            """INSERT INTO shipping_carriers (slug, name, tracking_url, is_active)
               VALUES ('packeta', 'Packeta', 'https://tracking.packeta.com/en/{tracking}', 1)
               ON CONFLICT(slug) DO UPDATE SET
                   name=excluded.name,
                   tracking_url=excluded.tracking_url,
                   is_active=1"""
        )
    conn.commit()


def down_009(conn):
    """Restore pre-009 carrier/inventory settings without touching shipments."""

    pl = conn.execute(
        "SELECT id FROM warehouses WHERE country='PL' OR code='PL' ORDER BY id LIMIT 1"
    ).fetchone()
    saved_pl = conn.execute(
        "SELECT value FROM settings WHERE key='migration_009_pl_integration_previous'"
    ).fetchone()
    if pl and saved_pl:
        try:
            previous = json.loads(saved_pl["value"])
        except (TypeError, ValueError):
            previous = {}
        conn.execute(
            """UPDATE oms_warehouse_integrations
               SET inventory_authority=?, config_json=?, updated_at=CURRENT_TIMESTAMP
               WHERE warehouse_id=? AND inventory_authority='manual_partner'""",
            (
                previous.get("inventory_authority") or "local",
                previous.get("config_json"),
                pl["id"],
            ),
        )

    carrier_table = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='shipping_carriers'"
    ).fetchone()
    saved_carrier = conn.execute(
        "SELECT value FROM settings WHERE key='migration_009_packeta_previous'"
    ).fetchone()
    if carrier_table and saved_carrier:
        if saved_carrier["value"] == "__absent__":
            conn.execute("DELETE FROM shipping_carriers WHERE slug='packeta'")
        else:
            try:
                previous = json.loads(saved_carrier["value"])
            except (TypeError, ValueError):
                previous = None
            if previous:
                conn.execute(
                    """INSERT INTO shipping_carriers (slug, name, tracking_url, is_active)
                       VALUES (?, ?, ?, ?)
                       ON CONFLICT(slug) DO UPDATE SET
                           name=excluded.name,
                           tracking_url=excluded.tracking_url,
                           is_active=excluded.is_active""",
                    (
                        previous["slug"],
                        previous["name"],
                        previous.get("tracking_url"),
                        previous.get("is_active", 1),
                    ),
                )
    conn.execute(
        "DELETE FROM settings WHERE key IN ('migration_009_pl_integration_previous','migration_009_packeta_previous')"
    )
    conn.commit()


# ───────────────── 010: 新波兰 WMS 隔离路由底座 ─────────────────

NEW_PL_WMS_CODE = "PL-NEW-WMS"
MIGRATION_010_STATE_KEY = "migration_010_previous_state"


def _migration_010_row(conn, sql, args=()):
    row = conn.execute(sql, args).fetchone()
    return dict(row) if row else None


def up_010(conn):
    """Create a fail-closed Poland WMS profile and pause Hungary routing.

    The HuaLei API endpoints are known, but production credentials, the
    shipping product_id and the four exact SKUs are not available yet.
    Therefore the integration remains disabled and no SKU is seeded.  The
    API does not expose inventory, so availability is partner-confirmed; a
    mapped SKU is still exclusive and never silently falls back elsewhere.
    """

    warehouse = _migration_010_row(
        conn, "SELECT * FROM warehouses WHERE code=? ORDER BY id LIMIT 1",
        (NEW_PL_WMS_CODE,),
    )
    hu_integrations = [
        dict(row) for row in conn.execute(
            "SELECT warehouse_id, auto_submit FROM oms_warehouse_integrations WHERE provider='hungary_wms'"
        ).fetchall()
    ]
    hu_routes = [
        dict(row) for row in conn.execute(
            """SELECT mw.id, mw.is_active
               FROM inv_market_warehouses mw
               JOIN oms_warehouse_integrations wi ON wi.warehouse_id=mw.warehouse_id
               WHERE wi.provider='hungary_wms'"""
        ).fetchall()
    ]
    tracked_settings = (
        "oms_hungary_wms_development_paused",
        "oms_hungary_wms_routing_enabled",
        "oms_new_pl_wms_routing_enabled",
    )
    previous_settings = {}
    for key in tracked_settings:
        row = conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        previous_settings[key] = row["value"] if row else None
    state = {
        "warehouse": warehouse,
        "hu_integrations": hu_integrations,
        "hu_routes": hu_routes,
        "settings": previous_settings,
    }

    if not warehouse:
        conn.execute(
            """INSERT INTO warehouses (name, code, country, is_active)
               VALUES ('新波兰仓（API）', ?, 'PL', 1)""",
            (NEW_PL_WMS_CODE,),
        )
        warehouse = _migration_010_row(
            conn, "SELECT * FROM warehouses WHERE id=last_insert_rowid()"
        )
    warehouse_id = warehouse["id"]
    state["warehouse_id"] = warehouse_id
    state["integration"] = _migration_010_row(
        conn, "SELECT * FROM oms_warehouse_integrations WHERE warehouse_id=?",
        (warehouse_id,),
    )
    state["warehouse_ext"] = _migration_010_row(
        conn, "SELECT * FROM inv_warehouse_ext WHERE warehouse_id=?",
        (warehouse_id,),
    )
    state["routes"] = [
        dict(row) for row in conn.execute(
            "SELECT * FROM inv_market_warehouses WHERE warehouse_id=? ORDER BY market_code",
            (warehouse_id,),
        ).fetchall()
    ]
    conn.execute(
        "INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
        (MIGRATION_010_STATE_KEY, json.dumps(state, ensure_ascii=False)),
    )

    config = json.dumps(
        {
            "routing_policy": "exclusive_mapped_skus",
            "api_family": "sz56t_hualei_legacy",
            "integration_status": "awaiting_credentials_product_id_and_skus",
            "required_sku_count": 4,
            "stock_policy": "partner_reported",
            "print_base_url": "http://175.178.192.240:8089",
            "product_id": None,
            "trade_type": "ZYXT",
            "order_returnsign": "N",
            "duty_type": "Other",
            "consignee_type": "02",
            "cargo_type": "P",
            "print_type": "lab10_10",
        },
        ensure_ascii=False,
        separators=(",", ":"),
    )
    conn.execute(
        """INSERT INTO oms_warehouse_integrations
             (warehouse_id, provider, external_code, channel_code, base_url,
              is_enabled, auto_submit, inventory_authority, tracking_mode,
              config_json)
           VALUES (?, 'poland_wms', 'SZ56T', NULL,
                   'http://175.178.192.240:8082', 0, 0, 'manual_partner',
                   'official_and_third_party', ?)
           ON CONFLICT(warehouse_id) DO UPDATE SET
             provider='poland_wms', external_code='SZ56T', channel_code=NULL,
             base_url='http://175.178.192.240:8082', is_enabled=0, auto_submit=0,
             inventory_authority='manual_partner',
             tracking_mode='official_and_third_party', config_json=excluded.config_json,
             updated_at=CURRENT_TIMESTAMP""",
        (warehouse_id, config),
    )
    conn.execute(
        """INSERT INTO inv_warehouse_ext
             (warehouse_id, ownership_type, partner_name, region,
              is_fulfillment, notes)
           VALUES (?, 'partner', '新波兰仓', 'PL', 1,
                   '仅履约明确映射的四款商品；API 联调完成前禁止外发')
           ON CONFLICT(warehouse_id) DO UPDATE SET
             ownership_type='partner', partner_name='新波兰仓', region='PL',
             is_fulfillment=1, notes=excluded.notes,
             updated_at=CURRENT_TIMESTAMP""",
        (warehouse_id,),
    )
    for market in ("PL", "CZ", "HU"):
        conn.execute(
            """INSERT INTO inv_market_warehouses
                 (market_code, warehouse_id, priority, is_active, notes)
               VALUES (?, ?, 5, 1, '仅限明确映射的四款商品；不参与普通商品兜底')
               ON CONFLICT(market_code, warehouse_id) DO UPDATE SET
                 priority=5, is_active=1, notes=excluded.notes,
                 updated_at=CURRENT_TIMESTAMP""",
            (market, warehouse_id),
        )

    conn.execute(
        "UPDATE oms_warehouse_integrations SET auto_submit=0, updated_at=CURRENT_TIMESTAMP WHERE provider='hungary_wms'"
    )
    conn.execute(
        """UPDATE inv_market_warehouses SET is_active=0, updated_at=CURRENT_TIMESTAMP
           WHERE warehouse_id IN (
             SELECT warehouse_id FROM oms_warehouse_integrations
             WHERE provider='hungary_wms'
           )"""
    )
    for key, value in (
        ("oms_hungary_wms_development_paused", "1"),
        ("oms_hungary_wms_routing_enabled", "0"),
        ("oms_new_pl_wms_routing_enabled", "0"),
    ):
        conn.execute(
            "INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
            (key, value),
        )
    conn.commit()


def down_010(conn):
    """Restore pre-010 routing; preserve any later warehouse audit data."""

    saved = conn.execute(
        "SELECT value FROM settings WHERE key=?", (MIGRATION_010_STATE_KEY,)
    ).fetchone()
    if not saved:
        return
    state = json.loads(saved["value"])
    warehouse_id = int(state["warehouse_id"])

    for row in state.get("hu_integrations") or []:
        conn.execute(
            """UPDATE oms_warehouse_integrations
               SET auto_submit=?, updated_at=CURRENT_TIMESTAMP
               WHERE warehouse_id=?""",
            (row["auto_submit"], row["warehouse_id"]),
        )
    for row in state.get("hu_routes") or []:
        conn.execute(
            """UPDATE inv_market_warehouses
               SET is_active=?, updated_at=CURRENT_TIMESTAMP WHERE id=?""",
            (row["is_active"], row["id"]),
        )
    for key, value in (state.get("settings") or {}).items():
        if value is None:
            conn.execute("DELETE FROM settings WHERE key=?", (key,))
        else:
            conn.execute(
                "INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
                (key, value),
            )

    references = 0
    for table in (
        "oms_fulfillments",
        "oms_sku_warehouses",
        "oms_external_stock",
        "inv_stock",
        "inv_movements",
        "inv_market_warehouses",
    ):
        if table == "inv_market_warehouses":
            continue
        if conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table,)
        ).fetchone():
            references += conn.execute(
                f"SELECT COUNT(*) FROM {table} WHERE warehouse_id=?", (warehouse_id,)
            ).fetchone()[0]

    conn.execute("DELETE FROM inv_market_warehouses WHERE warehouse_id=?", (warehouse_id,))
    previous_routes = state.get("routes") or []
    for row in previous_routes:
        conn.execute(
            """INSERT INTO inv_market_warehouses
                 (id, market_code, warehouse_id, priority, is_active, notes,
                  created_at, updated_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                row["id"], row["market_code"], row["warehouse_id"],
                row["priority"], row["is_active"], row.get("notes"),
                row.get("created_at"), row.get("updated_at"),
            ),
        )

    previous_integration = state.get("integration")
    previous_ext = state.get("warehouse_ext")
    if state.get("warehouse") is None and references:
        conn.execute(
            """UPDATE oms_warehouse_integrations
               SET is_enabled=0, auto_submit=0, updated_at=CURRENT_TIMESTAMP
               WHERE warehouse_id=?""",
            (warehouse_id,),
        )
        conn.execute(
            "UPDATE warehouses SET is_active=0, updated_at=CURRENT_TIMESTAMP WHERE id=?",
            (warehouse_id,),
        )
    else:
        conn.execute(
            "DELETE FROM oms_warehouse_integrations WHERE warehouse_id=?", (warehouse_id,)
        )
        if previous_integration:
            conn.execute(
                """INSERT INTO oms_warehouse_integrations
                     (warehouse_id, provider, external_code, channel_code, base_url,
                      is_enabled, auto_submit, inventory_authority, tracking_mode,
                      config_json, created_at, updated_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                tuple(previous_integration.get(key) for key in (
                    "warehouse_id", "provider", "external_code", "channel_code",
                    "base_url", "is_enabled", "auto_submit", "inventory_authority",
                    "tracking_mode", "config_json", "created_at", "updated_at",
                )),
            )
        conn.execute("DELETE FROM inv_warehouse_ext WHERE warehouse_id=?", (warehouse_id,))
        if previous_ext:
            conn.execute(
                """INSERT INTO inv_warehouse_ext
                     (warehouse_id, ownership_type, partner_name, partner_id, region,
                      is_fulfillment, notes, created_at, updated_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                tuple(previous_ext.get(key) for key in (
                    "warehouse_id", "ownership_type", "partner_name", "partner_id",
                    "region", "is_fulfillment", "notes", "created_at", "updated_at",
                )),
            )
        if state.get("warehouse") is None:
            conn.execute("DELETE FROM warehouses WHERE id=?", (warehouse_id,))

    conn.execute("DELETE FROM settings WHERE key=?", (MIGRATION_010_STATE_KEY,))
    conn.commit()


# ───────────────── 011: 匈牙利 Packeta + 四款专仓商品隔离 ─────────────────

MIGRATION_011_STATE_KEY = "migration_011_previous_state"
MANAGED_PRODUCT_FAMILIES = [
    "fumot-eco-4in1-80k",
    "fumot-leopard-40k",
    "fumot-randm-tornado-9000",
    "fumot-randm-tornado-15000",
]


def _migration_table_exists(conn, name):
    return bool(conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,)
    ).fetchone())


def up_011(conn):
    """Separate Czech Packeta from Hungary's Express One last mile.

    The migration also reserves the four managed product families before their
    variant-level SKU mapping is complete and scopes the Poland manual shippers
    to the legacy partner warehouse.  External WMS routing/auto-submit remains
    disabled; this migration cannot create a supplier dispatch.
    """
    tracked_settings = (
        "oms_managed_product_isolation_enabled",
        "oms_managed_product_families",
    )
    state = {"settings": {}, "country_permissions": [], "warehouse_permissions": []}
    for key in tracked_settings:
        row = conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        state["settings"][key] = row["value"] if row else None

    if _migration_table_exists(conn, "shipping_carriers"):
        row = conn.execute(
            "SELECT slug,name,tracking_url,is_active FROM shipping_carriers WHERE slug='packeta-hu'"
        ).fetchone()
        state["packeta_hu"] = dict(row) if row else None

    new_pl = conn.execute(
        "SELECT warehouse_id,config_json FROM oms_warehouse_integrations WHERE provider='poland_wms' ORDER BY warehouse_id LIMIT 1"
    ).fetchone()
    state["new_pl_integration"] = dict(new_pl) if new_pl else None

    manual_pl = conn.execute(
        """SELECT w.id FROM warehouses w
           JOIN oms_warehouse_integrations wi ON wi.warehouse_id=w.id
           WHERE w.country='PL' AND w.is_active=1
             AND wi.inventory_authority='manual_partner'
             AND COALESCE(wi.provider,'internal')!='poland_wms'
           ORDER BY w.id LIMIT 1"""
    ).fetchone()
    state["manual_pl_warehouse_id"] = manual_pl["id"] if manual_pl else None

    users = []
    if _migration_table_exists(conn, "users"):
        users = conn.execute(
            "SELECT id,username FROM users WHERE username IN ('jinyi','jingu','钱品宏') ORDER BY id"
        ).fetchall()
    if _migration_table_exists(conn, "user_country_permissions"):
        for user in users:
            if user["username"] not in {"jinyi", "jingu"}:
                continue
            existed = bool(conn.execute(
                "SELECT 1 FROM user_country_permissions WHERE user_id=? AND country='HU'",
                (user["id"],),
            ).fetchone())
            state["country_permissions"].append({
                "user_id": user["id"], "country": "HU", "existed": existed,
            })

    if manual_pl and _migration_table_exists(conn, "oms_warehouse_user_permissions"):
        for user in users:
            previous = conn.execute(
                "SELECT * FROM oms_warehouse_user_permissions WHERE user_id=? AND warehouse_id=?",
                (user["id"], manual_pl["id"]),
            ).fetchone()
            state["warehouse_permissions"].append({
                "user_id": user["id"],
                "warehouse_id": manual_pl["id"],
                "previous": dict(previous) if previous else None,
            })

    conn.execute(
        "INSERT OR REPLACE INTO settings (key,value) VALUES (?,?)",
        (MIGRATION_011_STATE_KEY, json.dumps(state, ensure_ascii=False)),
    )
    conn.execute(
        "INSERT OR REPLACE INTO settings (key,value) VALUES ('oms_managed_product_isolation_enabled','1')"
    )
    conn.execute(
        "INSERT OR REPLACE INTO settings (key,value) VALUES ('oms_managed_product_families',?)",
        (json.dumps(MANAGED_PRODUCT_FAMILIES, ensure_ascii=False, separators=(",", ":")),),
    )

    if _migration_table_exists(conn, "shipping_carriers"):
        conn.execute(
            """INSERT INTO shipping_carriers (slug,name,tracking_url,is_active)
               VALUES ('packeta-hu','Packeta / Express One（匈牙利）',
                       'https://tracking.expressone.hu/?plc_number={tracking}',1)
               ON CONFLICT(slug) DO UPDATE SET name=excluded.name,
                 tracking_url=excluded.tracking_url,is_active=1"""
        )

    if new_pl:
        try:
            config = json.loads(new_pl["config_json"] or "{}")
        except (TypeError, ValueError):
            config = {}
        config["routing_policy"] = "managed_wms_skus"
        config["managed_product_families"] = MANAGED_PRODUCT_FAMILIES
        conn.execute(
            "UPDATE oms_warehouse_integrations SET config_json=?,updated_at=CURRENT_TIMESTAMP WHERE warehouse_id=?",
            (json.dumps(config, ensure_ascii=False, separators=(",", ":")), new_pl["warehouse_id"]),
        )

    if _migration_table_exists(conn, "user_country_permissions"):
        for item in state["country_permissions"]:
            conn.execute(
                "INSERT OR IGNORE INTO user_country_permissions (user_id,country) VALUES (?,?)",
                (item["user_id"], item["country"]),
            )

    if manual_pl and _migration_table_exists(conn, "oms_warehouse_user_permissions"):
        for user in users:
            conn.execute(
                """INSERT INTO oms_warehouse_user_permissions
                     (user_id,warehouse_id,can_view,can_pick,can_pack,can_ship,
                      can_cancel,can_retry,can_reconcile)
                   VALUES (?,?,1,1,1,1,1,0,0)
                   ON CONFLICT(user_id,warehouse_id) DO UPDATE SET
                     can_view=1,can_pick=1,can_pack=1,can_ship=1,can_cancel=1,
                     updated_at=CURRENT_TIMESTAMP""",
                (user["id"], manual_pl["id"]),
            )
    conn.commit()


def down_011(conn):
    row = conn.execute(
        "SELECT value FROM settings WHERE key=?", (MIGRATION_011_STATE_KEY,)
    ).fetchone()
    if not row:
        return
    state = json.loads(row["value"])

    for key, value in (state.get("settings") or {}).items():
        if value is None:
            conn.execute("DELETE FROM settings WHERE key=?", (key,))
        else:
            conn.execute("INSERT OR REPLACE INTO settings (key,value) VALUES (?,?)", (key, value))

    if _migration_table_exists(conn, "shipping_carriers"):
        previous = state.get("packeta_hu")
        if previous:
            conn.execute(
                """INSERT INTO shipping_carriers (slug,name,tracking_url,is_active)
                   VALUES (?,?,?,?) ON CONFLICT(slug) DO UPDATE SET
                     name=excluded.name,tracking_url=excluded.tracking_url,is_active=excluded.is_active""",
                (previous["slug"], previous["name"], previous["tracking_url"], previous["is_active"]),
            )
        else:
            conn.execute("DELETE FROM shipping_carriers WHERE slug='packeta-hu'")

    new_pl = state.get("new_pl_integration")
    if new_pl:
        conn.execute(
            "UPDATE oms_warehouse_integrations SET config_json=?,updated_at=CURRENT_TIMESTAMP WHERE warehouse_id=?",
            (new_pl.get("config_json"), new_pl["warehouse_id"]),
        )

    if _migration_table_exists(conn, "user_country_permissions"):
        for item in state.get("country_permissions") or []:
            if not item.get("existed"):
                conn.execute(
                    "DELETE FROM user_country_permissions WHERE user_id=? AND country=?",
                    (item["user_id"], item["country"]),
                )

    if _migration_table_exists(conn, "oms_warehouse_user_permissions"):
        columns = (
            "user_id", "warehouse_id", "can_view", "can_pick", "can_pack",
            "can_ship", "can_cancel", "can_retry", "can_reconcile",
        )
        for item in state.get("warehouse_permissions") or []:
            previous = item.get("previous")
            if not previous:
                conn.execute(
                    "DELETE FROM oms_warehouse_user_permissions WHERE user_id=? AND warehouse_id=?",
                    (item["user_id"], item["warehouse_id"]),
                )
                continue
            conn.execute(
                """INSERT INTO oms_warehouse_user_permissions
                     (user_id,warehouse_id,can_view,can_pick,can_pack,can_ship,
                      can_cancel,can_retry,can_reconcile)
                   VALUES (?,?,?,?,?,?,?,?,?)
                   ON CONFLICT(user_id,warehouse_id) DO UPDATE SET
                     can_view=excluded.can_view,can_pick=excluded.can_pick,
                     can_pack=excluded.can_pack,can_ship=excluded.can_ship,
                     can_cancel=excluded.can_cancel,can_retry=excluded.can_retry,
                     can_reconcile=excluded.can_reconcile,updated_at=CURRENT_TIMESTAMP""",
                tuple(previous.get(column) for column in columns),
            )
    conn.execute("DELETE FROM settings WHERE key=?", (MIGRATION_011_STATE_KEY,))
    conn.commit()


# ───────────────── 012: 匈牙利 Packeta 主承运商语义修正 ─────────────────

MIGRATION_012_STATE_KEY = "migration_012_previous_state"


def up_012(conn):
    """Keep Packeta as carrier and Express One as Hungary last mile.

    The stored template represents the primary Packeta number. Application
    code switches to Express One only for a long numeric PLC number.
    """
    previous = None
    if _migration_table_exists(conn, "shipping_carriers"):
        row = conn.execute(
            "SELECT slug,name,tracking_url,is_active FROM shipping_carriers WHERE slug='packeta-hu'"
        ).fetchone()
        previous = dict(row) if row else None
    conn.execute(
        "INSERT OR REPLACE INTO settings (key,value) VALUES (?,?)",
        (MIGRATION_012_STATE_KEY, json.dumps(previous, ensure_ascii=False)),
    )
    if _migration_table_exists(conn, "shipping_carriers"):
        conn.execute(
            """INSERT INTO shipping_carriers (slug,name,tracking_url,is_active)
               VALUES ('packeta-hu','Packeta（匈牙利，Express One 末端派送）',
                       'https://tracking.packeta.com/en/{tracking}',1)
               ON CONFLICT(slug) DO UPDATE SET name=excluded.name,
                 tracking_url=excluded.tracking_url,is_active=1"""
        )
    conn.commit()


def down_012(conn):
    row = conn.execute(
        "SELECT value FROM settings WHERE key=?", (MIGRATION_012_STATE_KEY,)
    ).fetchone()
    if not row:
        return
    previous = json.loads(row["value"])
    if _migration_table_exists(conn, "shipping_carriers"):
        if previous:
            conn.execute(
                """INSERT INTO shipping_carriers (slug,name,tracking_url,is_active)
                   VALUES (?,?,?,?) ON CONFLICT(slug) DO UPDATE SET
                     name=excluded.name,tracking_url=excluded.tracking_url,
                     is_active=excluded.is_active""",
                (
                    previous["slug"], previous["name"],
                    previous["tracking_url"], previous["is_active"],
                ),
            )
        else:
            conn.execute("DELETE FROM shipping_carriers WHERE slug='packeta-hu'")
    conn.execute("DELETE FROM settings WHERE key=?", (MIGRATION_012_STATE_KEY,))
    conn.commit()


# ───────────────── 013: 订单图片群通知 ─────────────────

def up_013(conn):
    """Create the durable order-notification domain.

    Delivery is deliberately dark-launched: jobs may be generated for local
    preview/testing, while the real provider flag remains disabled.
    """
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS notification_targets (
            id TEXT PRIMARY KEY,
            name TEXT NOT NULL,
            channel_type TEXT NOT NULL
                CHECK(channel_type IN ('WECOM_BOT','MANUAL_WECHAT','FAKE')),
            secret_ref TEXT,
            store_id TEXT,
            warehouse_id INTEGER,
            shipping_method TEXT,
            environment TEXT NOT NULL DEFAULT 'test'
                CHECK(environment IN ('test','production')),
            enabled INTEGER NOT NULL DEFAULT 1 CHECK(enabled IN (0,1)),
            rate_limit_per_minute INTEGER NOT NULL DEFAULT 15
                CHECK(rate_limit_per_minute BETWEEN 1 AND 60),
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY(warehouse_id) REFERENCES warehouses(id)
        );
        CREATE INDEX IF NOT EXISTS idx_notification_targets_route
            ON notification_targets(enabled, store_id, warehouse_id, shipping_method);

        CREATE TABLE IF NOT EXISTS order_notification_event_inbox (
            event_id TEXT PRIMARY KEY,
            event_type TEXT NOT NULL,
            occurred_at TEXT,
            source TEXT NOT NULL,
            payload_hash TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'received',
            error_summary TEXT,
            received_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            processed_at TEXT
        );

        CREATE TABLE IF NOT EXISTS order_notification_jobs (
            id TEXT PRIMARY KEY,
            queue_job_id INTEGER,
            event_id TEXT NOT NULL,
            event_type TEXT NOT NULL CHECK(event_type IN
                ('ORDER_READY','ORDER_UPDATED','ORDER_CANCELLED','ORDER_HOLD','MANUAL_RESEND')),
            store_id TEXT NOT NULL,
            order_id TEXT NOT NULL,
            order_version TEXT NOT NULL,
            target_id TEXT,
            idempotency_key TEXT NOT NULL UNIQUE,
            status TEXT NOT NULL,
            snapshot_json TEXT NOT NULL,
            snapshot_hash TEXT NOT NULL,
            changed_fields_json TEXT,
            template_version TEXT NOT NULL,
            image_paths_json TEXT,
            sent_pages_json TEXT,
            image_sha256 TEXT,
            image_width INTEGER,
            image_height INTEGER,
            image_bytes INTEGER,
            scheduled_at TEXT NOT NULL,
            sent_at TEXT,
            resend_of TEXT,
            resend_sequence INTEGER NOT NULL DEFAULT 0,
            last_error_code TEXT,
            last_error_summary TEXT,
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY(target_id) REFERENCES notification_targets(id),
            FOREIGN KEY(queue_job_id) REFERENCES oms_integration_jobs(id),
            FOREIGN KEY(resend_of) REFERENCES order_notification_jobs(id)
        );
        CREATE INDEX IF NOT EXISTS idx_order_notification_order
            ON order_notification_jobs(order_id, created_at, id);
        CREATE INDEX IF NOT EXISTS idx_order_notification_status
            ON order_notification_jobs(status, scheduled_at);

        CREATE TABLE IF NOT EXISTS order_notification_attempts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            job_id TEXT NOT NULL,
            attempt_no INTEGER NOT NULL,
            started_at TEXT NOT NULL,
            finished_at TEXT,
            http_status INTEGER,
            provider_error_code TEXT,
            response_summary TEXT,
            result TEXT NOT NULL CHECK(result IN
                ('STARTED','SUCCESS','RETRYABLE','PERMANENT_FAILURE','BLOCKED','MANUAL_READY')),
            FOREIGN KEY(job_id) REFERENCES order_notification_jobs(id),
            UNIQUE(job_id, attempt_no)
        );

        CREATE TABLE IF NOT EXISTS notification_audit_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            action TEXT NOT NULL,
            object_type TEXT NOT NULL,
            object_id TEXT NOT NULL,
            actor_type TEXT NOT NULL,
            actor_id TEXT,
            request_id TEXT,
            before_summary TEXT,
            after_summary TEXT,
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE INDEX IF NOT EXISTS idx_notification_audit_object
            ON notification_audit_logs(object_type, object_id, created_at);
        """
    )
    defaults = {
        "order_notification_enabled": "0",
        "order_notification_send_enabled": "0",
        "order_notification_test_send_enabled": "0",
        "order_notification_debounce_seconds": "45",
        "order_notification_template_version": "order-card-v1",
        "order_notification_image_retention_days": "30",
        "order_notification_render_source": "email",
    }
    for key, value in defaults.items():
        conn.execute(
            "INSERT OR IGNORE INTO settings (key,value) VALUES (?,?)", (key, value)
        )
    conn.commit()


def down_013(conn):
    """Remove an unused notification schema, never historical audit data."""
    for table in (
        "notification_targets",
        "order_notification_attempts",
        "notification_audit_logs",
        "order_notification_jobs",
        "order_notification_event_inbox",
    ):
        if _migration_table_exists(conn, table):
            count = conn.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0]
            if count:
                raise RuntimeError(
                    "013 含通知/审计历史，拒绝删除；请关闭开关并保留表作为回滚"
                )
    conn.executescript(
        """
        DROP TABLE IF EXISTS order_notification_attempts;
        DROP TABLE IF EXISTS notification_audit_logs;
        DROP TABLE IF EXISTS order_notification_jobs;
        DROP TABLE IF EXISTS order_notification_event_inbox;
        DROP TABLE IF EXISTS notification_targets;
        """
    )
    conn.execute(
        "DELETE FROM settings WHERE key IN "
        "('order_notification_enabled','order_notification_send_enabled',"
        "'order_notification_test_send_enabled',"
        "'order_notification_debounce_seconds','order_notification_template_version',"
        "'order_notification_image_retention_days','order_notification_render_source')"
    )
    conn.commit()


# ───────────────── 014: 前端管理多负责人群 Webhook ─────────────────

def up_014(conn):
    """Add encrypted webhooks, multi-manager routing and soft deletion."""
    columns = {
        row[1] for row in conn.execute("PRAGMA table_info(notification_targets)")
    }
    if "manager_scope" not in columns:
        conn.execute(
            """ALTER TABLE notification_targets ADD COLUMN manager_scope TEXT
               NOT NULL DEFAULT 'all'
               CHECK(manager_scope IN ('all','selected'))"""
        )
    if "manager_names_json" not in columns:
        conn.execute(
            """ALTER TABLE notification_targets ADD COLUMN manager_names_json TEXT
               NOT NULL DEFAULT '[]'"""
        )
    if "secret_ciphertext" not in columns:
        conn.execute(
            "ALTER TABLE notification_targets ADD COLUMN secret_ciphertext TEXT"
        )
    if "webhook_fingerprint" not in columns:
        conn.execute(
            "ALTER TABLE notification_targets ADD COLUMN webhook_fingerprint TEXT"
        )
    if "deleted_at" not in columns:
        conn.execute(
            "ALTER TABLE notification_targets ADD COLUMN deleted_at TEXT"
        )
    conn.executescript(
        """
        DROP INDEX IF EXISTS idx_notification_targets_route;
        CREATE INDEX IF NOT EXISTS idx_notification_targets_route
            ON notification_targets(
                enabled, deleted_at, environment, store_id, manager_scope,
                warehouse_id, shipping_method
            );
        """
    )
    conn.commit()


def down_014(conn):
    """Remove managed webhook fields only when no target depends on them."""
    columns = {
        row[1] for row in conn.execute("PRAGMA table_info(notification_targets)")
    }
    required = {
        "manager_scope", "manager_names_json", "secret_ciphertext",
        "webhook_fingerprint", "deleted_at",
    }
    if not required.issubset(columns):
        return
    used = conn.execute(
        """SELECT COUNT(*) FROM notification_targets
             WHERE manager_scope<>'all'
                OR manager_names_json<>'[]'
                OR secret_ciphertext IS NOT NULL
                OR webhook_fingerprint IS NOT NULL
                OR deleted_at IS NOT NULL"""
    ).fetchone()[0]
    if used:
        raise RuntimeError(
            "014 含前端管理的群 Webhook 或负责人路由，拒绝删除"
        )
    conn.executescript(
        """
        DROP INDEX IF EXISTS idx_notification_targets_route;
        ALTER TABLE notification_targets DROP COLUMN deleted_at;
        ALTER TABLE notification_targets DROP COLUMN webhook_fingerprint;
        ALTER TABLE notification_targets DROP COLUMN secret_ciphertext;
        ALTER TABLE notification_targets DROP COLUMN manager_names_json;
        ALTER TABLE notification_targets DROP COLUMN manager_scope;
        CREATE INDEX IF NOT EXISTS idx_notification_targets_route
            ON notification_targets(enabled, store_id, warehouse_id, shipping_method);
        """
    )
    conn.commit()


# ───────────────── 015: 负责人群同时抄送总群 ─────────────────

def up_015(conn):
    """Allow one specific route to fan out to its environment fallback group."""
    columns = {
        row[1] for row in conn.execute("PRAGMA table_info(notification_targets)")
    }
    if "copy_to_fallback" not in columns:
        conn.execute(
            """ALTER TABLE notification_targets ADD COLUMN copy_to_fallback INTEGER
               NOT NULL DEFAULT 0 CHECK(copy_to_fallback IN (0,1))"""
        )
    conn.commit()


def down_015(conn):
    """Remove the fan-out flag only when no route has enabled it."""
    columns = {
        row[1] for row in conn.execute("PRAGMA table_info(notification_targets)")
    }
    if "copy_to_fallback" not in columns:
        return
    used = conn.execute(
        "SELECT COUNT(*) FROM notification_targets WHERE copy_to_fallback=1"
    ).fetchone()[0]
    if used:
        raise RuntimeError("015 仍有目标启用抄送总群，拒绝删除字段")
    conn.execute("ALTER TABLE notification_targets DROP COLUMN copy_to_fallback")
    conn.commit()


# ───────────────── 016: 国家级订单群路由 ─────────────────

def up_016(conn):
    """Add an optional country dimension between site and manager routing."""
    columns = {
        row[1] for row in conn.execute("PRAGMA table_info(notification_targets)")
    }
    if "country_code" not in columns:
        conn.execute(
            "ALTER TABLE notification_targets ADD COLUMN country_code TEXT COLLATE NOCASE"
        )
    conn.executescript(
        """
        DROP INDEX IF EXISTS idx_notification_targets_route;
        CREATE INDEX IF NOT EXISTS idx_notification_targets_route
            ON notification_targets(
                enabled, deleted_at, environment, store_id, country_code,
                manager_scope, warehouse_id, shipping_method
            );
        """
    )
    conn.commit()


def down_016(conn):
    """Remove country routing only when no target uses it."""
    columns = {
        row[1] for row in conn.execute("PRAGMA table_info(notification_targets)")
    }
    if "country_code" not in columns:
        return
    used = conn.execute(
        """SELECT COUNT(*) FROM notification_targets
             WHERE TRIM(COALESCE(country_code,''))<>''"""
    ).fetchone()[0]
    if used:
        raise RuntimeError("016 仍有目标使用国家路由，拒绝删除字段")
    conn.executescript(
        """
        DROP INDEX IF EXISTS idx_notification_targets_route;
        ALTER TABLE notification_targets DROP COLUMN country_code;
        CREATE INDEX IF NOT EXISTS idx_notification_targets_route
            ON notification_targets(
                enabled, deleted_at, environment, store_id, manager_scope,
                warehouse_id, shipping_method
            );
        """
    )
    conn.commit()


# ───────────────── 017: 金毅金谷临时中转仓与590支有限库存 ─────────────────

MIGRATION_017_STATE_KEY = "migration_017_previous_state"


def _migration_017_dict(row):
    return dict(row) if row else None


def up_017(conn):
    """Create the finite-stock temporary transit warehouse.

    This migration cannot submit an external WMS order. It seeds only the 59
    approved SKUs, records 10 units each through the inventory ledger, grants
    the existing Poland operators access, and enables PL/CZ/HU routing.
    """

    catalog = catalog_rows()
    if len(catalog) != 59 or len({row["sku_code"] for row in catalog}) != 59:
        raise RuntimeError("017 调拨目录必须包含59个唯一SKU")
    if sum(int(row["quantity"]) for row in catalog) != 590:
        raise RuntimeError("017 调拨目录合计必须为590支")

    previous_setting = conn.execute(
        "SELECT value FROM settings WHERE key=?",
        (JYJG_TRANSIT_ROUTING_SETTING,),
    ).fetchone()
    warehouse = conn.execute(
        "SELECT * FROM warehouses WHERE code=?",
        (JYJG_TRANSIT_WAREHOUSE_CODE,),
    ).fetchone()
    state = {
        "setting": previous_setting["value"] if previous_setting else None,
        "warehouse_existed": bool(warehouse),
        "warehouse_active": int(warehouse["is_active"]) if warehouse else None,
        "routes": [],
        "permissions": [],
    }
    if not warehouse:
        conn.execute(
            "INSERT INTO warehouses (name,code,country,is_active) VALUES (?,?,?,1)",
            ("金毅金谷临时中转仓", JYJG_TRANSIT_WAREHOUSE_CODE, "PL"),
        )
        warehouse = conn.execute(
            "SELECT * FROM warehouses WHERE id=last_insert_rowid()"
        ).fetchone()
    warehouse_id = int(warehouse["id"])
    state["warehouse_id"] = warehouse_id
    state["integration"] = _migration_017_dict(conn.execute(
        "SELECT * FROM oms_warehouse_integrations WHERE warehouse_id=?",
        (warehouse_id,),
    ).fetchone())
    state["warehouse_ext"] = _migration_017_dict(conn.execute(
        "SELECT * FROM inv_warehouse_ext WHERE warehouse_id=?",
        (warehouse_id,),
    ).fetchone())
    state["routes"] = [
        dict(row) for row in conn.execute(
            "SELECT * FROM inv_market_warehouses WHERE warehouse_id=?",
            (warehouse_id,),
        ).fetchall()
    ]

    conn.execute(
        "UPDATE warehouses SET name=?,country='PL',is_active=1 WHERE id=?",
        ("金毅金谷临时中转仓", warehouse_id),
    )
    conn.execute(
        '''INSERT INTO inv_warehouse_ext
             (warehouse_id,ownership_type,partner_name,region,is_fulfillment,notes)
           VALUES (?,'partner','金毅金谷','PL',1,?)
           ON CONFLICT(warehouse_id) DO UPDATE SET
             ownership_type='partner',partner_name='金毅金谷',region='PL',
             is_fulfillment=1,notes=excluded.notes,updated_at=CURRENT_TIMESTAMP''',
        (
            warehouse_id,
            "临时有限库存仓；仅管理已实际调拨的590支，金毅/金谷/钱品宏手工Packeta发货",
        ),
    )
    integration_config = json.dumps(
        {
            "routing_policy": JYJG_TRANSIT_ROUTING_POLICY,
            "stock_policy": "finite_local_ledger",
            "shipping_mode": "manual_packeta",
            "cutover_policy": "new_orders_only",
            "source_workbook": JYJG_TRANSFER_SOURCE,
            "sku_count": 59,
            "initial_quantity": 590,
        },
        ensure_ascii=False,
        separators=(",", ":"),
    )
    conn.execute(
        '''INSERT INTO oms_warehouse_integrations
             (warehouse_id,provider,external_code,channel_code,base_url,
              is_enabled,auto_submit,inventory_authority,tracking_mode,config_json)
           VALUES (?,'internal',NULL,NULL,NULL,1,0,'local',
                   'official_and_third_party',?)
           ON CONFLICT(warehouse_id) DO UPDATE SET
             provider='internal',external_code=NULL,channel_code=NULL,base_url=NULL,
             is_enabled=1,auto_submit=0,inventory_authority='local',
             tracking_mode='official_and_third_party',config_json=excluded.config_json,
             updated_at=CURRENT_TIMESTAMP''',
        (warehouse_id, integration_config),
    )
    for market in ("PL", "CZ", "HU"):
        conn.execute(
            '''INSERT INTO inv_market_warehouses
                 (market_code,warehouse_id,priority,is_active,notes)
               VALUES (?,?,1,1,?)
               ON CONFLICT(market_code,warehouse_id) DO UPDATE SET
                 priority=1,is_active=1,notes=excluded.notes,
                 updated_at=CURRENT_TIMESTAMP''',
            (market, warehouse_id, "四个Fumot系列已调拨SKU优先路由；库存用完后缺货"),
        )

    for item in catalog:
        note_marker = json.dumps(
            {
                "managed_family": item["family"],
                "source": JYJG_TRANSFER_SOURCE,
            },
            ensure_ascii=False,
            separators=(",", ":"),
        )
        conn.execute(
            '''INSERT INTO inv_skus
                 (sku_code,name,puff_count,flavor,unit,is_active,notes)
               VALUES (?,?,?,?, 'pcs',1,?)
               ON CONFLICT(sku_code) DO UPDATE SET
                 name=excluded.name,puff_count=excluded.puff_count,
                 flavor=excluded.flavor,unit='pcs',is_active=1,
                 notes=CASE
                   WHEN COALESCE(inv_skus.notes,'') LIKE '%\"managed_family\"%'
                     THEN inv_skus.notes
                   ELSE TRIM(COALESCE(inv_skus.notes,'') || char(10) || excluded.notes)
                 END,
                 updated_at=CURRENT_TIMESTAMP''',
            (
                item["sku_code"],
                f"{item['product_name']} - {item['flavor']}",
                item["puff_count"],
                item["flavor"],
                note_marker,
            ),
        )
        sku_id = int(conn.execute(
            "SELECT id FROM inv_skus WHERE sku_code=?",
            (item["sku_code"],),
        ).fetchone()["id"])
        conn.execute(
            '''INSERT INTO oms_sku_warehouses
                 (sku_id,warehouse_id,is_primary,is_enabled,product_type,notes)
               VALUES (?,?,1,1,'P',?)
               ON CONFLICT(sku_id,warehouse_id) DO UPDATE SET
                 is_primary=1,is_enabled=1,product_type='P',notes=excluded.notes,
                 updated_at=CURRENT_TIMESTAMP''',
            (sku_id, warehouse_id, "金毅金谷临时调拨库存；不允许无限库存分配"),
        )
        stock = conn.execute(
            "SELECT on_hand,reserved FROM inv_stock WHERE warehouse_id=? AND sku_id=?",
            (warehouse_id, sku_id),
        ).fetchone()
        if stock and (int(stock["on_hand"]) != int(item["quantity"]) or int(stock["reserved"]) != 0):
            raise RuntimeError(
                f"017 {item['sku_code']} 已存在非预期库存 "
                f"on_hand={stock['on_hand']} reserved={stock['reserved']}"
            )
        if not stock:
            record_movement(
                conn,
                warehouse_id=warehouse_id,
                sku_id=sku_id,
                movement_type="init",
                qty_delta=int(item["quantity"]),
                ref_type="migration",
                ref_id=f"017:{item['sku_code']}",
                operator_name="system",
                note=f"临时中转仓期初建账；来源 {JYJG_TRANSFER_SOURCE}",
            )

    if _migration_table_exists(conn, "users") and _migration_table_exists(
        conn, "oms_warehouse_user_permissions"
    ):
        users = conn.execute(
            '''SELECT id,username,name FROM users
               WHERE LOWER(COALESCE(username,'')) IN ('jinyi','jingu','qianpinhong')
                  OR COALESCE(name,'') IN ('金毅','金谷','钱品宏')'''
        ).fetchall()
        for user in users:
            previous = conn.execute(
                "SELECT * FROM oms_warehouse_user_permissions WHERE user_id=? AND warehouse_id=?",
                (user["id"], warehouse_id),
            ).fetchone()
            state["permissions"].append({
                "user_id": int(user["id"]),
                "previous": _migration_017_dict(previous),
            })
            conn.execute(
                '''INSERT INTO oms_warehouse_user_permissions
                     (user_id,warehouse_id,can_view,can_pick,can_pack,can_ship,
                      can_cancel,can_retry,can_reconcile)
                   VALUES (?,?,1,1,1,1,1,0,0)
                   ON CONFLICT(user_id,warehouse_id) DO UPDATE SET
                     can_view=1,can_pick=1,can_pack=1,can_ship=1,can_cancel=1,
                     updated_at=CURRENT_TIMESTAMP''',
                (user["id"], warehouse_id),
            )

    conn.execute(
        "INSERT OR REPLACE INTO settings (key,value) VALUES (?, '1')",
        (JYJG_TRANSIT_ROUTING_SETTING,),
    )
    conn.execute(
        '''UPDATE oms_order_items SET shortage_qty=0,updated_at=CURRENT_TIMESTAMP
           WHERE order_id IN (
             SELECT id FROM orders WHERE status IN ('cancelled','refunded','failed','trash')
           )'''
    )
    conn.execute(
        '''UPDATE oms_order_fulfillment_state
           SET aggregate_status='cancelled',has_shortage=0,manual_review=0,
               manual_reason=NULL,updated_at=CURRENT_TIMESTAMP
           WHERE order_id IN (
             SELECT id FROM orders WHERE status IN ('cancelled','refunded','failed','trash')
           )'''
    )
    conn.execute(
        "INSERT OR REPLACE INTO settings (key,value) VALUES (?,?)",
        (MIGRATION_017_STATE_KEY, json.dumps(state, ensure_ascii=False)),
    )
    conn.commit()


def down_017(conn):
    """Operational rollback: stop new routing and retain all stock/audit history."""

    row = conn.execute(
        "SELECT value FROM settings WHERE key=?",
        (MIGRATION_017_STATE_KEY,),
    ).fetchone()
    if not row:
        return
    state = json.loads(row["value"])
    warehouse_id = int(state["warehouse_id"])
    previous_setting = state.get("setting")
    if previous_setting is None:
        conn.execute("DELETE FROM settings WHERE key=?", (JYJG_TRANSIT_ROUTING_SETTING,))
    else:
        conn.execute(
            "INSERT OR REPLACE INTO settings (key,value) VALUES (?,?)",
            (JYJG_TRANSIT_ROUTING_SETTING, previous_setting),
        )
    conn.execute(
        "UPDATE inv_market_warehouses SET is_active=0,updated_at=CURRENT_TIMESTAMP WHERE warehouse_id=?",
        (warehouse_id,),
    )
    conn.execute(
        "UPDATE oms_warehouse_integrations SET is_enabled=0,auto_submit=0,updated_at=CURRENT_TIMESTAMP WHERE warehouse_id=?",
        (warehouse_id,),
    )
    if not state.get("warehouse_existed"):
        conn.execute("UPDATE warehouses SET is_active=0 WHERE id=?", (warehouse_id,))
    else:
        conn.execute(
            "UPDATE warehouses SET is_active=? WHERE id=?",
            (int(state.get("warehouse_active") or 0), warehouse_id),
        )
    conn.execute("DELETE FROM settings WHERE key=?", (MIGRATION_017_STATE_KEY,))
    conn.commit()


# ───────────────── 018: 人工发货权限收口与中转仓补货策略 ─────────────────

MIGRATION_018_STATE_KEY = "migration_018_previous_state"


def up_018(conn):
    """Make manual partner shipping a single-step, warehouse-scoped role."""

    setting_keys = (JYJG_REORDER_POINT_SETTING, JYJG_TARGET_STOCK_SETTING)
    previous_settings = {}
    for key in setting_keys:
        row = conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        previous_settings[key] = row["value"] if row else None

    target_warehouses = conn.execute(
        """SELECT id FROM warehouses
           WHERE code=? OR code='波兰仓库' OR name='波兰仓库'
           ORDER BY id""",
        (JYJG_TRANSIT_WAREHOUSE_CODE,),
    ).fetchall()
    warehouse_ids = [int(row["id"]) for row in target_warehouses]
    target_users = conn.execute(
        """SELECT id FROM users
           WHERE LOWER(COALESCE(username,'')) IN ('jinyi','jingu','qianpinhong')
              OR COALESCE(name,'') IN ('金毅','金谷','钱品宏')
           ORDER BY id"""
    ).fetchall()
    user_ids = [int(row["id"]) for row in target_users]

    partner_id = None
    if _migration_table_exists(conn, "partners"):
        partner = conn.execute(
            """SELECT id FROM partners
               WHERE name LIKE '%金谷金毅%' OR name LIKE '%金毅金谷%'
               ORDER BY id LIMIT 1"""
        ).fetchone()
        partner_id = int(partner["id"]) if partner else None

    state = {
        "settings": previous_settings,
        "warehouse_ext": [],
        "permissions": [],
    }
    for warehouse_id in warehouse_ids:
        previous_ext = conn.execute(
            "SELECT * FROM inv_warehouse_ext WHERE warehouse_id=?", (warehouse_id,)
        ).fetchone()
        state["warehouse_ext"].append({
            "warehouse_id": warehouse_id,
            "previous": dict(previous_ext) if previous_ext else None,
        })
        if partner_id is not None:
            conn.execute(
                """INSERT INTO inv_warehouse_ext
                     (warehouse_id,ownership_type,partner_name,partner_id,is_fulfillment)
                   VALUES (?,'partner','金毅金谷',?,1)
                   ON CONFLICT(warehouse_id) DO UPDATE SET
                     ownership_type='partner',partner_name='金毅金谷',partner_id=excluded.partner_id,
                     is_fulfillment=1,updated_at=CURRENT_TIMESTAMP""",
                (warehouse_id, partner_id),
            )
        for user_id in user_ids:
            previous = conn.execute(
                "SELECT * FROM oms_warehouse_user_permissions WHERE user_id=? AND warehouse_id=?",
                (user_id, warehouse_id),
            ).fetchone()
            state["permissions"].append({
                "user_id": user_id,
                "warehouse_id": warehouse_id,
                "previous": dict(previous) if previous else None,
            })
            conn.execute(
                """INSERT INTO oms_warehouse_user_permissions
                     (user_id,warehouse_id,can_view,can_pick,can_pack,can_ship,
                      can_cancel,can_retry,can_reconcile)
                   VALUES (?,?,1,0,0,1,0,0,0)
                   ON CONFLICT(user_id,warehouse_id) DO UPDATE SET
                     can_view=1,can_pick=0,can_pack=0,can_ship=1,can_cancel=0,
                     can_retry=0,can_reconcile=0,updated_at=CURRENT_TIMESTAMP""",
                (user_id, warehouse_id),
            )

    conn.execute(
        "INSERT OR REPLACE INTO settings (key,value) VALUES (?, '3')",
        (JYJG_REORDER_POINT_SETTING,),
    )
    conn.execute(
        "INSERT OR REPLACE INTO settings (key,value) VALUES (?, '10')",
        (JYJG_TARGET_STOCK_SETTING,),
    )
    conn.execute(
        "INSERT OR REPLACE INTO settings (key,value) VALUES (?,?)",
        (MIGRATION_018_STATE_KEY, json.dumps(state, ensure_ascii=False)),
    )
    conn.commit()


def down_018(conn):
    """Restore permissions, ownership links and replenishment settings."""

    row = conn.execute(
        "SELECT value FROM settings WHERE key=?", (MIGRATION_018_STATE_KEY,)
    ).fetchone()
    if not row:
        return
    state = json.loads(row["value"])
    for entry in state.get("permissions", []):
        previous = entry.get("previous")
        key = (entry["user_id"], entry["warehouse_id"])
        if previous is None:
            conn.execute(
                "DELETE FROM oms_warehouse_user_permissions WHERE user_id=? AND warehouse_id=?",
                key,
            )
        else:
            conn.execute(
                """UPDATE oms_warehouse_user_permissions SET
                     can_view=?,can_pick=?,can_pack=?,can_ship=?,can_cancel=?,
                     can_retry=?,can_reconcile=?,created_at=?,updated_at=?
                   WHERE user_id=? AND warehouse_id=?""",
                (
                    previous["can_view"], previous["can_pick"], previous["can_pack"],
                    previous["can_ship"], previous["can_cancel"], previous["can_retry"],
                    previous["can_reconcile"], previous["created_at"], previous["updated_at"],
                    *key,
                ),
            )
    for entry in state.get("warehouse_ext", []):
        previous = entry.get("previous")
        warehouse_id = entry["warehouse_id"]
        if previous is None:
            conn.execute("DELETE FROM inv_warehouse_ext WHERE warehouse_id=?", (warehouse_id,))
        else:
            conn.execute(
                """UPDATE inv_warehouse_ext SET
                     ownership_type=?,partner_name=?,partner_id=?,region=?,is_fulfillment=?,
                     notes=?,created_at=?,updated_at=? WHERE warehouse_id=?""",
                (
                    previous["ownership_type"], previous["partner_name"], previous["partner_id"],
                    previous["region"], previous["is_fulfillment"], previous["notes"],
                    previous["created_at"], previous["updated_at"], warehouse_id,
                ),
            )
    for key, value in state.get("settings", {}).items():
        if value is None:
            conn.execute("DELETE FROM settings WHERE key=?", (key,))
        else:
            conn.execute("INSERT OR REPLACE INTO settings (key,value) VALUES (?,?)", (key, value))
    conn.execute("DELETE FROM settings WHERE key=?", (MIGRATION_018_STATE_KEY,))
    conn.commit()


# ───────────────── 019: 仓库优先的 Woo 商品目录与映射审计 ─────────────────

def up_019(conn):
    """Cache read-only Woo catalogue scans used by the mapping readiness UI."""
    conn.executescript(
        '''
        CREATE TABLE IF NOT EXISTS inv_site_catalog_scans (
            site_id        INTEGER NOT NULL,
            warehouse_id   INTEGER NOT NULL,
            status         TEXT NOT NULL DEFAULT 'pending',
            started_at     TEXT,
            finished_at    TEXT,
            total_products INTEGER NOT NULL DEFAULT 0,
            error          TEXT,
            PRIMARY KEY (site_id, warehouse_id)
        );

        CREATE TABLE IF NOT EXISTS inv_site_product_catalog (
            id                INTEGER PRIMARY KEY AUTOINCREMENT,
            site_id           INTEGER NOT NULL,
            warehouse_id      INTEGER NOT NULL,
            wc_product_id     INTEGER NOT NULL,
            wc_variation_id   INTEGER NOT NULL DEFAULT 0,
            wc_sku            TEXT,
            name              TEXT NOT NULL,
            product_type      TEXT,
            manage_stock      INTEGER NOT NULL DEFAULT 0,
            stock_quantity    INTEGER,
            permalink         TEXT,
            candidate_sku_id  INTEGER,
            match_method      TEXT,
            match_confidence  INTEGER NOT NULL DEFAULT 0,
            scanned_at        TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(site_id, warehouse_id, wc_product_id, wc_variation_id),
            FOREIGN KEY (candidate_sku_id) REFERENCES inv_skus(id)
        );
        CREATE INDEX IF NOT EXISTS idx_inv_catalog_site_wh
            ON inv_site_product_catalog(site_id, warehouse_id);
        CREATE INDEX IF NOT EXISTS idx_inv_catalog_candidate
            ON inv_site_product_catalog(candidate_sku_id);

        CREATE TABLE IF NOT EXISTS inv_mapping_audit (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            action        TEXT NOT NULL,
            site_id       INTEGER NOT NULL,
            warehouse_id  INTEGER,
            sku_id        INTEGER,
            map_id        INTEGER,
            match_method  TEXT,
            operator_id   INTEGER,
            operator_name TEXT,
            payload_json  TEXT,
            created_at    TEXT DEFAULT CURRENT_TIMESTAMP
        );
        CREATE INDEX IF NOT EXISTS idx_inv_mapping_audit_site
            ON inv_mapping_audit(site_id, created_at);
        '''
    )
    conn.commit()


def down_019(conn):
    conn.execute('DROP TABLE IF EXISTS inv_mapping_audit')
    conn.execute('DROP TABLE IF EXISTS inv_site_product_catalog')
    conn.execute('DROP TABLE IF EXISTS inv_site_catalog_scans')
    conn.commit()


# ───────────────── 020: 联合发货组与包裹履约关联 ─────────────────

JOINT_DISPATCH_SETTING = "oms_joint_dispatch_groups"
MIGRATION_020_STATE_KEY = "inv_migration_020_previous_state"


def up_020(conn):
    """Keep warehouse stock ledgers separate while allowing one physical parcel."""
    conn.executescript(
        '''
        CREATE TABLE IF NOT EXISTS oms_shipment_fulfillments (
            shipment_id   TEXT NOT NULL,
            fulfillment_id TEXT NOT NULL,
            role          TEXT NOT NULL DEFAULT 'companion',
            created_at    TEXT DEFAULT CURRENT_TIMESTAMP,
            PRIMARY KEY (shipment_id, fulfillment_id),
            FOREIGN KEY (shipment_id) REFERENCES oms_shipments(id) ON DELETE RESTRICT,
            FOREIGN KEY (fulfillment_id) REFERENCES oms_fulfillments(id) ON DELETE RESTRICT
        );
        CREATE INDEX IF NOT EXISTS idx_oms_sf_fulfillment
            ON oms_shipment_fulfillments(fulfillment_id, shipment_id);
        INSERT OR IGNORE INTO oms_shipment_fulfillments (shipment_id,fulfillment_id,role)
            SELECT id,fulfillment_id,'primary' FROM oms_shipments;
        '''
    )
    previous = conn.execute(
        "SELECT value FROM settings WHERE key=?", (JOINT_DISPATCH_SETTING,)
    ).fetchone()
    conn.execute(
        "INSERT OR REPLACE INTO settings (key,value) VALUES (?,?)",
        (
            MIGRATION_020_STATE_KEY,
            json.dumps({"joint_dispatch_groups": previous["value"] if previous else None}),
        ),
    )
    if not previous:
        conn.execute(
            "INSERT INTO settings (key,value) VALUES (?,?)",
            (
                JOINT_DISPATCH_SETTING,
                json.dumps(
                    {
                        "jyjg_poland": {
                            "label": "金毅金谷联合发货",
                            "warehouse_codes": ["波兰仓库", "PL-JYJG-TRANSIT"],
                        }
                    },
                    ensure_ascii=False,
                    separators=(",", ":"),
                ),
            ),
        )
    conn.commit()


def down_020(conn):
    state_row = conn.execute(
        "SELECT value FROM settings WHERE key=?", (MIGRATION_020_STATE_KEY,)
    ).fetchone()
    state = json.loads(state_row["value"]) if state_row and state_row["value"] else {}
    previous = state.get("joint_dispatch_groups")
    if previous is None:
        conn.execute("DELETE FROM settings WHERE key=?", (JOINT_DISPATCH_SETTING,))
    else:
        conn.execute(
            "INSERT OR REPLACE INTO settings (key,value) VALUES (?,?)",
            (JOINT_DISPATCH_SETTING, previous),
        )
    conn.execute("DELETE FROM settings WHERE key=?", (MIGRATION_020_STATE_KEY,))
    conn.execute("DROP TABLE IF EXISTS oms_shipment_fulfillments")
    conn.commit()


# ───────────────── 021: 按站点的 Woo 库存自动同步 ─────────────────

AUTO_PUSH_SETTING_KEYS = (
    "inv_auto_push_global_enabled",
    "inv_auto_push_zero_guard_percent",
    "inv_auto_push_max_drop_percent",
    "inv_auto_push_external_freshness_minutes",
)
MIGRATION_021_STATE_KEY = "inv_migration_021_previous_state"


def up_021(conn):
    """Add fail-closed per-site stock sync configuration and execution audit."""
    conn.executescript(
        '''
        CREATE TABLE IF NOT EXISTS inv_site_sync_config (
            site_id                INTEGER PRIMARY KEY,
            mode                   TEXT NOT NULL DEFAULT 'off'
                                   CHECK(mode IN ('off','observe','live','paused')),
            interval_minutes       INTEGER NOT NULL DEFAULT 15 CHECK(interval_minutes >= 5),
            allocation_strategy    TEXT NOT NULL DEFAULT 'quota'
                                   CHECK(allocation_strategy IN ('quota','mirror','status_only')),
            allocation_weight      INTEGER NOT NULL DEFAULT 1 CHECK(allocation_weight >= 1),
            safety_stock           INTEGER NOT NULL DEFAULT 0 CHECK(safety_stock >= 0),
            failure_threshold      INTEGER NOT NULL DEFAULT 3 CHECK(failure_threshold >= 1),
            consecutive_failures   INTEGER NOT NULL DEFAULT 0,
            last_attempt_at        TEXT,
            last_success_at        TEXT,
            next_run_at            TEXT,
            last_error             TEXT,
            paused_reason          TEXT,
            updated_by             INTEGER,
            updated_by_name        TEXT,
            created_at             TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at             TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
        );
        CREATE INDEX IF NOT EXISTS idx_inv_sync_due
            ON inv_site_sync_config(mode, next_run_at);

        CREATE TABLE IF NOT EXISTS inv_push_runs (
            id                INTEGER PRIMARY KEY AUTOINCREMENT,
            site_id           INTEGER NOT NULL,
            trigger_type      TEXT NOT NULL,
            configured_mode   TEXT NOT NULL,
            dry_run           INTEGER NOT NULL DEFAULT 1,
            status            TEXT NOT NULL DEFAULT 'running',
            total_count       INTEGER NOT NULL DEFAULT 0,
            ok_count          INTEGER NOT NULL DEFAULT 0,
            unchanged_count   INTEGER NOT NULL DEFAULT 0,
            error_count       INTEGER NOT NULL DEFAULT 0,
            fatal_error       TEXT,
            operator_id       INTEGER,
            operator_name     TEXT,
            started_at        TEXT DEFAULT CURRENT_TIMESTAMP,
            finished_at       TEXT,
            FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE RESTRICT
        );
        CREATE INDEX IF NOT EXISTS idx_inv_push_runs_site
            ON inv_push_runs(site_id, started_at DESC);

        CREATE TABLE IF NOT EXISTS inv_push_locks (
            site_id       INTEGER PRIMARY KEY,
            lock_token    TEXT NOT NULL,
            acquired_at   TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS inv_site_sync_audit (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            site_id         INTEGER,
            action          TEXT NOT NULL,
            before_json     TEXT,
            after_json      TEXT,
            operator_id     INTEGER,
            operator_name   TEXT,
            created_at      TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (site_id) REFERENCES sites(id) ON DELETE SET NULL
        );
        CREATE INDEX IF NOT EXISTS idx_inv_sync_audit_site
            ON inv_site_sync_audit(site_id, created_at DESC);
        '''
    )
    state_row = conn.execute(
        "SELECT 1 FROM settings WHERE key=?", (MIGRATION_021_STATE_KEY,)
    ).fetchone()
    if not state_row:
        previous = {}
        for key in AUTO_PUSH_SETTING_KEYS:
            row = conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
            previous[key] = row["value"] if row else None
        conn.execute(
            "INSERT INTO settings (key,value) VALUES (?,?)",
            (MIGRATION_021_STATE_KEY, json.dumps(previous, ensure_ascii=False)),
        )
    defaults = {
        "inv_auto_push_global_enabled": "0",
        "inv_auto_push_zero_guard_percent": "50",
        "inv_auto_push_max_drop_percent": "80",
        "inv_auto_push_external_freshness_minutes": "180",
    }
    for key, value in defaults.items():
        conn.execute(
            "INSERT OR IGNORE INTO settings (key,value) VALUES (?,?)",
            (key, value),
        )
    conn.commit()


def down_021(conn):
    """Remove the scheduler control plane without touching item push history."""
    conn.execute("DROP TABLE IF EXISTS inv_site_sync_audit")
    conn.execute("DROP TABLE IF EXISTS inv_push_locks")
    conn.execute("DROP TABLE IF EXISTS inv_push_runs")
    conn.execute("DROP TABLE IF EXISTS inv_site_sync_config")
    state_row = conn.execute(
        "SELECT value FROM settings WHERE key=?", (MIGRATION_021_STATE_KEY,)
    ).fetchone()
    previous = json.loads(state_row["value"]) if state_row and state_row["value"] else {}
    for key in AUTO_PUSH_SETTING_KEYS:
        if previous.get(key) is None:
            conn.execute("DELETE FROM settings WHERE key=?", (key,))
        else:
            conn.execute(
                "INSERT OR REPLACE INTO settings (key,value) VALUES (?,?)",
                (key, previous[key]),
            )
    conn.execute("DELETE FROM settings WHERE key=?", (MIGRATION_021_STATE_KEY,))
    conn.commit()


MIGRATIONS = [
    ('001', 'core_inv_schema', up_001, down_001),
    ('002', 'seed_hu_pl_markets', up_002, down_002),
    ('003', 'order_inventory_state', up_003, down_003),
    ('004', 'inv_push_logs', up_004, down_004),
    ('005', 'notifications', up_005, down_005),
    ('006', 'multi_warehouse_fulfillment_v2', up_006, down_006),
    ('007', 'fulfillment_cod_and_monthly_settlement', up_007, down_007),
    ('008', 'split_cod_shipping_allocation', up_008, down_008),
    ('009', 'manual_partner_pl_and_packeta', up_009, down_009),
    ('010', 'new_poland_wms_isolated_routing', up_010, down_010),
    ('011', 'packeta_hu_and_managed_product_isolation', up_011, down_011),
    ('012', 'packeta_hu_primary_last_mile_semantics', up_012, down_012),
    ('013', 'order_image_group_notifications', up_013, down_013),
    ('014', 'managed_multi_manager_group_webhooks', up_014, down_014),
    ('015', 'copy_specific_routes_to_fallback_group', up_015, down_015),
    ('016', 'country_order_notification_routes', up_016, down_016),
    ('017', 'jyjg_temporary_transit_finite_stock', up_017, down_017),
    ('018', 'manual_shipper_scope_and_replenishment', up_018, down_018),
    ('019', 'warehouse_first_woo_mapping_catalog', up_019, down_019),
    ('020', 'joint_dispatch_groups', up_020, down_020),
    ('021', 'per_site_automatic_inventory_sync', up_021, down_021),
]


# ───────────────────────── 运行器 ─────────────────────────

def _require_sqlite_migration_backend(command):
    if sqlite3.is_postgres_backend():
        raise SystemExit(
            f"拒绝执行 inv_migrations.py {command}：旧迁移器仅支持 SQLite；"
            "PostgreSQL 请使用 migrations/postgresql 下的版本化迁移。"
        )

def _backup(tag):
    stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    dst = f'{DB_FILE}.pre{tag}_{stamp}'
    try:
        shutil.copy2(DB_FILE, dst)
        print(f'  [backup] {DB_FILE} -> {dst}')
    except FileNotFoundError:
        print(f'  [backup] 跳过:{DB_FILE} 不存在')


def cmd_status():
    conn = get_conn()
    applied = _applied(conn)
    backend = 'PostgreSQL' if sqlite3.is_postgres_backend() else f'SQLite ({DB_FILE})'
    print(f'数据库后端: {backend}')
    print('版本   状态        名称')
    for v, name, _, _ in MIGRATIONS:
        mark = '已应用' if v in applied else '待应用'
        print(f'{v}    {mark}      {name}')
    conn.close()


def cmd_up(target=None):
    _require_sqlite_migration_backend('up')
    conn = get_conn()
    applied = _applied(conn)
    pending = [m for m in MIGRATIONS if m[0] not in applied
               and (target is None or m[0] <= target)]
    if not pending:
        print('没有待应用的迁移。')
        conn.close()
        return
    _backup('up' + pending[0][0])
    for v, name, up_fn, _ in pending:
        print(f'应用 {v} {name} ...')
        up_fn(conn)
        conn.execute('INSERT OR REPLACE INTO inv_schema_migrations (version, name) VALUES (?,?)',
                     (v, name))
        conn.commit()
        print(f'  ✓ {v} 完成')
    conn.close()
    print('全部应用完毕。')


def cmd_down(target=None):
    """回滚。target=None 只回滚最近一个;target=版本号 回滚 >=该版本 的全部。"""
    _require_sqlite_migration_backend('down')
    conn = get_conn()
    applied = _applied(conn)
    to_rollback = sorted([m for m in MIGRATIONS if m[0] in applied],
                         key=lambda m: m[0], reverse=True)
    if target is None:
        to_rollback = to_rollback[:1]
    else:
        to_rollback = [m for m in to_rollback if m[0] >= target]
    if not to_rollback:
        print('没有可回滚的迁移。')
        conn.close()
        return
    _backup('down' + to_rollback[0][0])
    for v, name, _, down_fn in to_rollback:
        print(f'回滚 {v} {name} ...')
        down_fn(conn)
        conn.execute('DELETE FROM inv_schema_migrations WHERE version=?', (v,))
        conn.commit()
        print(f'  ✓ {v} 已回滚')
    conn.close()
    print('回滚完毕。')


if __name__ == '__main__':
    cmd = sys.argv[1] if len(sys.argv) > 1 else 'status'
    arg = sys.argv[2] if len(sys.argv) > 2 else None
    if cmd == 'status':
        cmd_status()
    elif cmd == 'up':
        cmd_up(arg)
    elif cmd == 'down':
        cmd_down(arg)
    else:
        print(__doc__)
        sys.exit(1)
