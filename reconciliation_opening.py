"""Read-only opening balances and historical exception review for internal finance."""
from collections import Counter, defaultdict
from datetime import datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_UP
import json
from pathlib import Path

START = '2026-10-01'
BEIJING = timezone(timedelta(hours=8))
SQL = Path(__file__).resolve().parent / 'sql'
REASONS = {
    'goods_review': '已发且有妥投证据，待核实货权',
    'transit_review': '有中转记录，商品和服务费分列',
    'sync_review': '发货同步未确认',
    'mixed_proof': '补发、拆包或多种记录冲突',
    'void_dispatched': '有发货记录但订单已失效',
    'loss_review': '退件、退款或损失待核',
    'renamed_site': '站点地址变动待核',
    'delivery_review': '未取得完整妥投依据',
    'other_owner': '币种或仓库不符',
    'other_ledger': '已有独立账本',
    'new_source': '冻结边界后或切换日排除',
    'no_jin_dispatch': '无金毅金谷发货凭证',
    'amount_review': '商品或金额待核',
}
REVIEW_STATUS = {
    'cancel_preview': '未找到出运或支付证据',
    'paid_review': '已付款，单列复核',
    'conflict': '另有物流或履约线索',
    'unknown': '站点或状态需要复核',
}


def money(value):
    return Decimal(str(value)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)


def pending_statement_ids(conn, partner_id):
    """Latest versions only. Neither a provisional amount nor its payments
    can increase or reduce the outstanding balance of another bill.
    """
    from partner_statement_sources import exists
    if not exists(conn, 'reconciliation_statement_versions'):
        return set()
    rows = conn.execute('''
        SELECT s.id FROM reconciliation_statements s
        JOIN reconciliation_statement_versions v ON v.statement_id=s.id
        WHERE s.partner_id=? AND (s.period_year>2026 OR (s.period_year=2026 AND s.period_month>=10))
          AND v.revision=(SELECT MAX(x.revision) FROM reconciliation_statement_versions x
                          WHERE x.statement_id=s.id)
          AND (v.settlement_ready=0 OR v.pending_orders>0)
    ''', (partner_id,)).fetchall()
    return {row['id'] for row in rows}


def cancellation_preview(rows):
    """Project a new status without making any changes to the source records."""
    seen = set()
    out = []
    for row in rows:
        reason = row['bucket']
        if reason not in REVIEW_STATUS or row['period'] != 'prior':
            continue
        items = row.get('review_orders') or []
        # The application's compatibility cursor serializes PostgreSQL JSON.
        if isinstance(items, str):
            items = json.loads(items)
        if not isinstance(items, list) or row['orders'] != len(items):
            raise ValueError('待核数量与明细不符')
        for order in items:
            key = order['id']
            if not key or key in seen or not order['local_date'] < START:
                raise ValueError('订单标识或下单时间异常')
            seen.add(key)
            # Paid cases get a separate review. No refund, notification or
            # inventory release is ever scheduled from this projection.
            proposed = 'cancelled' if reason == 'cancel_preview' else order['status']
            out.append(dict(order, market=row['country'], proposed=proposed,
                            reason=REVIEW_STATUS[reason], preview_only=True))
    return sorted(out, key=lambda item:(item['market'], item['local_date'], item['id']))


def summarize(rows):
    """Never convert a missing owner, an order amount or a fee into a payment."""
    prior, reasons, periods = Counter(), Counter(), {}
    invalid_dates = 0
    for row in rows:
        key, bucket, n = row['period'], row['bucket'], row['orders']
        if key == 'prior':
            prior[bucket] += n
            prior['all'] += n
            prior['crossed'] += row['crossed']
            continue
        if key == '?':
            invalid_dates += n
            continue
        if row['country'] != 'PL':
            continue
        month = periods.setdefault(key, dict(month=key, all=0, dispatched=0, eligible=0, unverified=0,
                                              basis=Decimal('0.00'), incidents=0, loss=Decimal('0.00')))
        month['all'] += n
        month['dispatched'] += row['jin_dispatched']
        month['incidents'] += row['incidents']
        month['loss'] += money(row['loss_pln'])
        reasons[REASONS[bucket]] += n
        if bucket == 'goods_review':
            month['eligible'] += n
            month['unverified'] += row['missing_stock']
            month['basis'] += money(row['goods_pln'])
    return dict(prior=prior, invalid_dates=invalid_dates, months=sorted(periods.values(),key=lambda m:m['month']),
                reasons=reasons.most_common(), cancellations=cancellation_preview(rows))


def cz02_book(records):
    """Separate custody for Huang Biao. A revision supersedes its prior copy.
    This is a worksheet of evidence, never a liability or a paid amount.
    """
    latest, revisions = {}, {}
    for r in records:
        if r['warehouse_code']!='CZ02' or r['owner_key']!='huang_biao' or r['currency']!='PLN':
            raise ValueError('货主、仓库或币种不匹配')
        key=(r['account_key'],r['warehouse_code'],r['receipt_ref'])
        if (not all(str(x or '').strip() for x in (*key, r['site_order_key'], r['evidence_ref']))
                or not isinstance(r['revision'], int) or r['revision'] < 1):
            raise ValueError('缺少归属凭证')
        version = (key, r['revision'])
        if version in revisions and revisions[version] != r:
            raise ValueError('同一回执版本存在冲突')
        revisions[version] = r
        if key in latest:
            prior = latest[key]
            if prior['site_order_key']!=r['site_order_key']:
                raise ValueError('同一仓库回执包含相互矛盾的证据')
            if r['revision'] <= prior['revision']:
                continue
        latest[key] = r
    refs = Counter(r['site_order_key'] for r in latest.values())
    counts = Counter()
    services = Counter()
    amounts = defaultdict(Decimal)
    for r in latest.values():
        accepted = r['accepted_at']
        if isinstance(accepted,str):
            accepted = datetime.fromisoformat(accepted)
        if accepted.tzinfo is None:
            raise ValueError('缺少明确时区')
        if accepted.astimezone(BEIJING).time() > datetime.strptime('15:00','%H:%M').time():
            counts['after_cutoff'] += 1
        services[r['service']] += 1
        if refs[r['site_order_key']]!=1 or r['service'] not in ('inpost_home','inpost_locker') or r['cod_amount'] is None:
            counts['pending'] += 1
            continue
        amount = money(r['cod_amount'])
        if not amount.is_finite() or amount<0:
            raise ValueError('代收金额异常')
        amounts['expected'] += amount
        if r['status'] in ('shipped','delivered') and str(r.get('dispatch_proof') or '').strip():
            counts['dispatch_proven'] += 1
            if str(r.get('payment_proof') or '').strip():
                counts['has_remittance_proof'] += 1
        else:
            counts['pending'] += 1
    return dict(records=len(latest),counts=counts,services=services,expected=amounts['expected'],
                reference_only=True)


def load_review(conn):
    if not hasattr(conn,'_raw'):
        raise RuntimeError('核对页使用 PostgreSQL 隔离库')
    # The compatibility compiler performs catalog queries before executing SQL.
    # Set isolation first on a new session. Keep all reads on the guarded cursor.
    conn._raw.execute('SET TRANSACTION ISOLATION LEVEL REPEATABLE READ READ ONLY')
    conn.execute("SET LOCAL statement_timeout = '5s'")
    return read_rows(conn)


def read_rows(conn):
    rows = [dict(row) for row in conn.execute((SQL/'reconciliation_opening.sql').read_text('utf-8')).fetchall()]
    result = summarize(rows)
    exists = conn.execute("SELECT to_regclass('public.cz02_review_receipts')").fetchone()[0]
    result['cz02'] = None
    if exists:
        result['cz02'] = cz02_book(dict(row) for row in conn.execute('SELECT * FROM public.cz02_review_receipts'))
    return result
