"""捷克 02 费率的显式迁移。调用方传入专用 sqlite3 或 psycopg 连接，不读取环境配置。

migrate(conn) 正向安装或恢复，rollback(conn) 仅将独立表改名封存。
每次操作单独提交，保留所有历史版本，应用启动及查询不做任何 DDL。
"""
import sqlite3

TABLE = 'cz02_fulfillment_rates'
ARCHIVE = TABLE + '_archive'
KEYS = ('warehouse_id', 'destination_country', 'effective_date')
DEFAULT = dict(
    warehouse_id=11, destination_country='PL', effective_date='2026-12-01',
    operation_eur='2.50', included_units=10, extra_unit_eur='0.30', packaging_eur='0.60',
    base_kg='2.000', delivery_eur='3.90', step_kg='1.000', delivery_step_eur='0.60',
    cod_min_eur='1.50', cod_percent='2.00', return_eur='4.10', unpack_unit_eur='0.50',
    shelving_fee_per_unit_eur='0.50', include_shelving_fee=False,
)
FEES = tuple(k for k in DEFAULT if k.endswith('_eur'))
WEIGHTS = ('base_kg', 'step_kg')


def _change(conn, reverse):
    sqlite = isinstance(conn, sqlite3.Connection)
    auto = not sqlite and conn.autocommit
    if auto:
        conn.autocommit = False
    if sqlite:
        conn.execute('BEGIN IMMEDIATE')
    try:
        if sqlite:
            present = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            grant = False
        else:
            conn.execute("SET LOCAL search_path=public")
            conn.execute("SELECT pg_advisory_xact_lock(907211, 1)")
            present = {r[0] for r in conn.execute(
                "SELECT tablename FROM pg_tables WHERE schemaname='public'")}
            grant = conn.execute("SELECT 1 FROM pg_roles WHERE rolname='woo_analysis_app'").fetchone()
        if {TABLE, ARCHIVE} <= present:
            raise RuntimeError('在线表与封存表同时存在，拒绝覆盖')
        if reverse:
            if TABLE in present:
                if grant:
                    conn.execute(f'REVOKE ALL ON {TABLE} FROM woo_analysis_app')
                conn.execute(f'ALTER TABLE {TABLE} RENAME TO {ARCHIVE}')
        else:
            if not conn.execute("SELECT 1 FROM warehouses WHERE id=11 AND code='CZ02'").fetchone():
                raise RuntimeError('仓库 11 尚未核实为 CZ02')
            if ARCHIVE in present:
                conn.execute(f'ALTER TABLE {ARCHIVE} RENAME TO {TABLE}')
            # 两库均用规范十进制文本保存单价，避免 SQLite REAL 及旧兼容层的浮点转换。
            amounts = ', '.join(f'{key} TEXT NOT NULL' for key in (*FEES, *WEIGHTS, 'cod_percent'))
            conn.execute(f"""CREATE TABLE IF NOT EXISTS {TABLE} (
                warehouse_id INTEGER NOT NULL CHECK (warehouse_id=11),
                destination_country TEXT NOT NULL CHECK (length(destination_country)=2),
                effective_date TEXT NOT NULL CHECK (length(effective_date)=10),
                {amounts},
                included_units INTEGER NOT NULL CHECK (included_units>0),
                include_shelving_fee INTEGER NOT NULL CHECK (include_shelving_fee IN (0,1)),
                revision INTEGER NOT NULL DEFAULT 1 CHECK (revision>0),
                PRIMARY KEY (warehouse_id,destination_country,effective_date)
            )""")
            fields = ','.join(DEFAULT)
            marks = ','.join(['?' if sqlite else '%s'] * len(DEFAULT))
            conn.execute(f'INSERT INTO {TABLE} ({fields}) VALUES ({marks}) ON CONFLICT DO NOTHING',
                         tuple(0 if v is False else v for v in DEFAULT.values()))
            if not sqlite:
                conn.execute(f'REVOKE ALL ON {TABLE} FROM PUBLIC')
                if grant:
                    conn.execute(f'REVOKE ALL ON {TABLE} FROM woo_analysis_app')
                    conn.execute(f'GRANT SELECT, INSERT, UPDATE ON {TABLE} TO woo_analysis_app')
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        if auto:
            conn.autocommit = True


def migrate(conn):
    _change(conn, False)


def rollback(conn):
    _change(conn, True)
