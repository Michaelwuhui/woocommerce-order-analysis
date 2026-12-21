"""单通道执行器。进程丢失时由数据库释放会话锁，接任者只回收状态，绝不重发未知建单。"""

import argparse
import logging
import signal
from threading import Event
import time

import psycopg

from . import service, store
from .rules import Blocked, identify_remote, require
from .transport import Provider, Rejected, Unavailable
from .woo import Woo, WooFailure


def recover(db):
    # 只有已经拿到全局会话锁的执行器才可以回收崩溃现场。
    db.execute(
        """UPDATE phase1b.submissions SET status='unknown_outcome',updated_at=clock_timestamp(),
                  message='执行器中断，请按原单号回读，禁止重推' WHERE status='submitting'"""
    )
    db.execute(
        """UPDATE phase1b.woo_backfill_jobs SET status=CASE WHEN attempts>=4 THEN 'backfill_failed'
                  ELSE 'pending' END,updated_at=now(),message='回填中断，须先回读源站' WHERE status='running'"""
    )
    db.commit()


def finish(db, oid, remote=None, *, message='', adopted=False):
    if remote:
        db.execute(
            """UPDATE phase1b.submissions SET status='submitted',tracking_number=%s,remote_code=%s,
            remote_status=%s,message=%s,updated_at=clock_timestamp(),origin=CASE WHEN %s THEN 'adopted_remote'
            ELSE origin END WHERE order_id=%s AND status IN ('queued','submitting')""",
            (remote['tracking_number'], remote['remote_code'], remote['remote_status'], message, adopted, oid),
        )
    else:
        db.execute(
            """UPDATE phase1b.submissions SET status='unknown_outcome',message=%s,updated_at=clock_timestamp()
                      WHERE order_id=%s AND status='submitting'""",
            (message, oid),
        )
    db.commit()


def push_one(db, provider):
    row = db.execute(
        """SELECT s.*,b.operator_id FROM phase1b.submissions s JOIN phase1b.batches b ON b.id=s.batch_id
                        WHERE s.status='queued' ORDER BY s.created_at,s.order_id LIMIT 1"""
    ).fetchone()
    if not row:
        db.commit()
        return False
    oid = row['order_id']
    # 持久化时间跨进程生效。完成时间也参与计算，避免提交事务或网络排队缩短实际间隔。
    delay = db.execute(
        """SELECT extract(epoch FROM (max(updated_at)+interval '4.2 seconds'-clock_timestamp())) AS remaining
                          FROM phase1b.submissions WHERE submitting_at IS NOT NULL"""
    ).fetchone()['remaining']
    db.commit()
    if delay and delay > 0:
        time.sleep(min(float(delay), 4.2))
    fixes = {oid: row['replacement_locker']} if row['replacement_locker'] else {}
    try:
        preview, private = service.prepare(
            db, row['operator_id'], [oid], fixes, provider, b'', submit=True, worker=True
        )
        result = preview['rows'][0]
        item = private.get(oid)
        require(
            item and result['group'] in ('ready', 'warning', 'adopted_remote'),
            result.get('message', '执行前校验未通过'),
        )
        require(
            item['order_hash'] == row['order_hash'] and set(result['warnings']) <= set(row['warnings']),
            '排队期间订单内容或风险已变化，请重新预检',
        )
        if item.get('remote'):
            finish(db, oid, item['remote'], message='发送前查到已有仓单，已认领', adopted=True)
            return True
    except (Blocked, store.Denied, Unavailable) as error:
        message = str(error) or '发货权限已变化，请重新预检'
        db.execute(
            """UPDATE phase1b.submissions SET status='blocked',message=%s,updated_at=now()
                      WHERE order_id=%s AND status='queued'""",
            (message, oid),
        )
        db.commit()
        return True
    sending = db.execute(
        """UPDATE phase1b.submissions SET status='submitting',
                            submitting_at=clock_timestamp(),updated_at=clock_timestamp()
                            WHERE order_id=%s AND status='queued' RETURNING invoice_code""",
        (oid,),
    ).fetchone()
    db.commit()
    if not sending:
        return True
    ref = sending['invoice_code']
    try:
        provider.create(item['payload'])
        remote = None
        for wait_sec in (3.0, 4.0):
            time.sleep(wait_sec)
            try:
                remote = identify_remote([ref], provider.lookup([ref]))
            except Blocked as err:
                if '运单未确认' not in str(err):
                    raise
                remote = None
            if remote:
                break
        require(remote, '未查到确定回执')
        finish(db, oid, remote, message='跨速达已受理')
    except Rejected as error:
        try:
            found = provider.lookup([ref])
        except Unavailable:
            finish(db, oid, message='建单拒单后回读超时，仅允许原单号回读')
            return True
        if ref in found:
            try:
                remote = identify_remote([ref], found)
            except Blocked:
                remote = None
            if remote:
                finish(db, oid, remote, message='建单回执含告警但远端已受理')
            else:
                finish(db, oid, message='建单结果待核实，仅允许原单号回读')
        else:
            db.execute(
                """UPDATE phase1b.submissions SET status='blocked',submitting_at=NULL,
                          message=%s,updated_at=clock_timestamp()
                          WHERE order_id=%s AND status='submitting'""",
                (str(error), oid),
            )
            db.commit()
    except (Unavailable, Blocked, TimeoutError, OSError):
        finish(db, oid, message='建单结果待核实，仅允许原单号回读')
    return True


def backfill_one(db, woo_factory=Woo):
    # 再核一次回执、出库日志、站点开关、来源和订单主键。凭据只在消费时读入内存。
    job = db.execute(
        """
        SELECT j.*,s.url,s.consumer_key,s.consumer_secret,s.cod_on_hold_is_shipped,c.domain
        FROM phase1b.woo_backfill_jobs j JOIN phase1b.sites c ON c.site_id=j.site_id
        JOIN public.sites s ON s.id=c.site_id
        JOIN phase1b.receipts r ON r.order_id=j.order_id AND r.tracking=j.tracking_number
          AND r.woo_id=j.woo_id AND r.source=s.url AND r.shipped_at=j.shipped_at
        JOIN public.orders o ON o.id=j.order_id AND o.source=s.url AND o.woo_id=j.woo_id AND o.warehouse_id=11
        WHERE j.status='pending' AND j.next_attempt_at<=now() AND c.auto_woo_backfill_enabled AND c.ready
          AND NOT EXISTS(SELECT FROM phase1b.holds WHERE order_id=j.order_id)
        ORDER BY j.next_attempt_at,j.order_id LIMIT 1 FOR UPDATE OF j SKIP LOCKED"""
    ).fetchone()
    if not job:
        db.commit()
        return False
    oid = job['order_id']
    attempt = job['attempts'] + 1
    db.execute(
        """UPDATE phase1b.woo_backfill_jobs SET status='running',attempts=%s,updated_at=now()
                  WHERE order_id=%s""",
        (attempt, oid),
    )
    db.commit()
    method, local, delay = '', None, 0

    def record_write():
        # 第一次外部写之前提交检查点。响应丢失时，后续自动重试只允许读取证据。
        db.execute(
            """UPDATE phase1b.woo_backfill_jobs SET verify_only=true,updated_at=now()
                      WHERE order_id=%s AND status='running'""",
            (oid,),
        )
        db.commit()

    try:
        site = {
            key: job.pop(key) for key in ('consumer_key', 'consumer_secret', 'domain', 'cod_on_hold_is_shipped')
        }
        site['url'] = job['url']
        connector = woo_factory(site, job)
        connector.before_write = record_write
        status, message, method, local = connector.run()
    except (WooFailure, TimeoutError, OSError) as error:
        message = str(error) if isinstance(error, WooFailure) else '源站连接异常'
        status = 'pending' if attempt < 4 else 'backfill_failed'
        delay = 30 * 2 ** (attempt - 1)
    store.lock_orders(db, [oid])
    if local:
        db.execute(
            """UPDATE public.orders SET status=%s WHERE id=%s AND source=%s AND woo_id=%s
                      AND status IN ('processing','on-hold') AND warehouse_id=11""",
            (local, oid, job['url'], job['woo_id']),
        )
    db.execute(
        """UPDATE phase1b.woo_backfill_jobs SET status=%s,method=%s,message=%s,updated_at=now(),
                  next_attempt_at=now()+%s*interval '1 second' WHERE order_id=%s AND status='running'""",
        (status, method, message, delay, oid),
    )
    store.audit(db, None, oid, '源站回填', status=status, attempt=attempt, method=method, message=message)
    db.commit()
    if status in ('skipped_terminal_status', 'backfill_failed') or '人工核对' in message:
        logging.warning('订单 %s 需要人工核对，%s', oid, message)
    return True


def tick(db, provider, woo_factory=Woo, *, stopping=None):
    if not db.execute('SELECT pg_try_advisory_lock(9072,602) AS acquired').fetchone()['acquired']:
        db.rollback()
        return False
    try:
        recover(db)
        filled = backfill_one(db, woo_factory)
        if stopping is not None and stopping.is_set():
            return filled
        return push_one(db, provider) or filled
    finally:
        db.rollback()
        db.execute('SELECT pg_advisory_unlock(9072,602)')
        db.commit()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--once', action='store_true', help='只执行一轮')
    args = parser.parse_args()
    stopping = Event()
    signal.signal(signal.SIGTERM, lambda *_: stopping.set())
    provider = Provider()
    with store.connect() as db:
        while not stopping.is_set():
            try:
                worked = tick(db, provider, stopping=stopping)
            except psycopg.Error:
                logging.error('数据库连接或队列异常，退出并由服务管理器重新启动')
                return 1
            if args.once:
                return 0
            if not worked:
                stopping.wait(2)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
