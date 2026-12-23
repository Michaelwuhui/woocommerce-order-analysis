"""捷克仓手动库存同步与入账后的缺货重排。"""

from contextlib import closing
import logging
from time import monotonic

import psycopg
from psycopg.types.json import Jsonb

import db_backend
from fulfillment_common import get_conn
import inventory_replan
from legacy_partner_scope import is_frozen_legacy_partner_user
from . import store


def allowed(db, uid):
    return db.execute('SELECT phase1b.can_sync_stock(%s) AS ok', (uid,)).fetchone()['ok']


def enabled(user):
    """页面在未安装二期或回滚后隐藏入口，不影响既有订单和台账。"""
    if not db_backend.is_postgres_backend() or not user.is_authenticated or is_frozen_legacy_partner_user(user):
        return False
    try:
        with store.connect() as db:
            installed = db.execute("SELECT to_regprocedure('phase1b.can_sync_stock(bigint)') AS fn").fetchone()
            return bool(installed['fn'] and allowed(db, int(user.id)))
    except psycopg.Error:
        logging.warning('捷克仓库存入口暂不可用')
        return False


def status(db):
    return db.execute('SELECT phase1b.stock_status() AS result').fetchone()['result']


def refresh(db, uid, provider_factory):
    summary = status(db)
    if not summary['cooldown_remaining']:
        # 只串行手动请求。排队后重新取数，避免多人同时点击产生重复查询。
        db.execute("SET LOCAL lock_timeout='12s'")
        db.execute('SELECT pg_advisory_xact_lock(9072,605)')
        summary = status(db)
    if summary['cooldown_remaining']:
        return dict(summary, throttled=True)
    items = provider_factory().fetch_inventory(deadline=monotonic() + 8)
    db.execute("SET LOCAL lock_timeout='3s'")
    return db.execute(
        'SELECT phase1b.manual_refresh_stock(%s,%s) AS result', (uid, Jsonb(items))
    ).fetchone()['result']


def replan():
    """库存已独立提交。按原有顺序逐单锁定并复核，保留一期排队任务兜底。"""
    recovered = 0
    failed = False
    try:
        with closing(get_conn()) as conn:
            orders = inventory_replan.eligible_restock_orders(conn, 11)
            for order in orders:
                try:
                    conn.execute("SET LOCAL lock_timeout='700ms'")
                    result = inventory_replan.handle_restocked_order(
                        conn, {'id': None},
                        {'warehouse_id': 11, 'order_id': order['id'], 'source': 'manual_refresh_stock'},
                    )
                    conn.commit()
                    if result['action'] == 'planned' and result['aggregate_status'] == 'allocated':
                        recovered += 1
                except Exception:
                    failed = True
                    conn.rollback()
                    logging.warning('捷克仓订单 %s 即时重排失败，保留后台任务', order['id'])
    except Exception:
        failed = True
        logging.warning('捷克仓缺货重排未完成，保留后台任务')
    return recovered, failed
