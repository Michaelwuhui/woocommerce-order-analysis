"""Evidence-only shipping review. No API clients, tasks or state transitions."""

from datetime import datetime, time, timedelta, timezone
from decimal import Decimal, InvalidOperation
import json
import re

from inpost_export import extract_inpost_locker_code

BEIJING = timezone(timedelta(hours=8))
SERVICES = {'dpd_home': 'DPD 上门', 'inpost_locker': 'InPost 自提柜', 'inpost_home': 'InPost 上门'}
PARCELS = {
    'label_pending': '待生成面单',
    'label_ready': '面单已生成',
    'not_found': '无轨迹',
    'shipped': '已标发货',
    'in_transit': '运输中',
    'pickup_ready': '可取件',
    'undelivered': '未送达',
    'exception': '轨迹异常',
    'expired': '取件超期',
    'returning': '退回中',
    'returned': '已退回',
    'delivered': '已妥投',
}
TERMINAL = {'shipped', 'completed', 'cancelled', 'refunded', 'failed', 'trash'}
VOID = {'cancelled', 'refunded', 'failed', 'trash'}
# Ordered by urgency. Each order is counted once even when several checks fail.
REASONS = {
    'duplicate': ('运单重复', '发货负责人', '核对原始面单和包裹归属，确认前保留原记录。'),
    'conflict': ('记录冲突', '运营负责人', '核对源站订单、仓库原始回执与修改记录。'),
    'charge': ('代收待核', '财务与仓库', '核对支付方式、币种和包裹代收依据，防止重复收款。'),
    'unknown': ('提交结果未知', '发货负责人', '先查原单回执，避免重复提交。'),
    'rejected': ('明确拒绝', '发货负责人', '核对拒绝方与原始凭证，确认是否已生成包裹。'),
    'return': ('配送异常', '售后负责人', '核对拒收、退回或改派记录，逐包确认去向。'),
    'shortage': ('库存不足', '仓库负责人', '核对可用量、已预留数量和缺货行。'),
    'partial': ('部分履约', '仓库负责人', '核对剩余商品和每个包裹的实际进度。'),
    'reship': ('补发待核', '售后负责人', '比对原包与补发包裹，分别确认两次物流。'),
    'service': ('配送待核', '站点负责人', '核对买家选择、地址类型与仓库服务，保留原选择。'),
    'manual': ('人工复核', '运营负责人', '核实最新履约计划、货权和对应仓库。'),
    'unassigned': ('待分仓', '运营负责人', '核实商品来源和仓库归属。'),
    'receipt': ('待出库凭证', '仓库负责人', '核对仓库出库回执。仓库受理和面单都不能单独证明出库。'),
}
GROUPS = {'action': '待处理', 'watch': '待出库凭证', 'clear': '已核实', 'all': '所有记录'}
LOCKER_KEYS = {'_billing_inpost', 'wybrany paczkomat', '_paczkomat_id', 'paczkomat_key'}


def parse(value, kind):
    if isinstance(value, str):
        try:
            value = json.loads(value)
        except (ValueError, RecursionError):
            return None
    return value if isinstance(value, kind) else None


def moment(value, *, require_zone=False):
    # OMS and shipping_logs use text timestamps defaulted to UTC in PostgreSQL.
    try:
        instant = datetime.fromisoformat(str(value).replace('Z', '+00:00'))
        if instant.tzinfo is None:
            if require_zone:
                return None
            instant = instant.replace(tzinfo=timezone.utc)
        return instant.astimezone(BEIJING)
    except (ValueError, OverflowError):
        return None


def duration(start, now):
    if not start or start > now:
        return '时间待核'
    minutes = int((now - start).total_seconds() // 60)
    if minutes >= 1440:
        return f'{minutes // 1440} 天 {minutes % 1440 // 60} 小时'
    return f'{minutes // 60} 小时 {minutes % 60} 分' if minutes >= 60 else f'{minutes} 分钟'


def service_check(order, policy, warehouse_ids, flag):
    """Read every Woo shipping line. Titles, brands and carriers never choose a warehouse."""
    lines = parse(order.get('shipping_lines'), list) or []
    if len(lines) != 1 or not isinstance(lines[0], dict):
        flag('service', '含多条配送记录，需逐包确认' if len(lines) > 1 else '缺少有效配送记录')
        return None
    line = lines[0]
    service = policy['methods'].get(f"{line.get('method_id')}:{line.get('instance_id')}")
    if not service:
        flag('service', '站点配送方式未映射')
        return None
    for wid in warehouse_ids:
        capability = policy['warehouses'][str(wid)]
        if service not in capability:
            flag('service', '仓库未配置该配送服务')
        elif order.get('payment_method') == 'cod' and capability[service] is not True:
            flag('charge', '该仓库服务未确认可代收')
    metadata = parse(order.get('meta_data'), list)
    if metadata is None or any(not isinstance(item, dict) for item in metadata):
        flag('service', '自提柜字段无法核实')
        return service
    values = [
        str(m.get('value') or '').strip()
        for m in metadata
        if str(m.get('key')).strip().casefold() in LOCKER_KEYS and m.get('value')
    ]
    if service == 'inpost_locker':
        codes = {extract_inpost_locker_code(v) for v in values}
        if len(codes) != 1 or '' in codes:
            flag('service', '缺少唯一有效柜号')
    elif values:
        flag('service', '上门订单含柜号，须确认收货地址')
    else:
        address = parse(order.get('shipping'), dict) or {}
        if not all(
            isinstance(address.get(k), str) and address[k].strip() for k in ('address_1', 'postcode', 'city')
        ) or not re.search(r'\d', str(address.get('address_1')) + str(address.get('address_2', ''))):
            flag('service', '上门地址或门牌不完整')
    return service


def upload_day(uploaded):
    """Nominal cutoff bucket in Beijing, not a promise of carrier handover."""
    beijing = uploaded.astimezone(BEIJING)
    return beijing.date() + timedelta(days=int(beijing.time() > time(15)))


def check_receipts(order, receipts, service, flag, note, now):
    """Latest revision per receipt within one authorized site/account. Never sum COD."""
    if not receipts:
        return
    if len(receipts) != 1 or receipts[0]['identity_conflict']:
        flag('conflict', '仓库回执改绑或同单多回执，须查原号')
        return
    row = receipts[0]
    accepted = moment(row['accepted_at'], require_zone=True)
    if not accepted or not str(row['evidence_ref'] or '').strip():
        flag('conflict', '缺少受理时区或回执凭证')
        return
    if accepted > now:
        flag('conflict', '仓库受理日期无效')
        return
    uploaded = moment(row.get('uploaded_at'), require_zone=True)
    if row.get('uploaded_at') is not None and (not uploaded or uploaded > accepted):
        flag('conflict', '仓库上传时间无效或晚于受理时间', accepted)
        return
    if uploaded:
        note(f"捷克 02 仓受理，按上传时间归入计划 {upload_day(uploaded):%m-%d} 批次", accepted)
    else:
        note('捷克 02 仓已受理，上传时间待核', accepted)
    if row['service'] != service or service not in ('inpost_home', 'inpost_locker'):
        flag('service', '仓库回执与买家配送选择无法对应', accepted)
    if order['currency'] != row['currency'] or order.get('payment_method') in (None, ''):
        flag('charge', '缺少付款方式或币种不一致', accepted)
    else:
        try:
            expected = Decimal(str(order['total'])) if order['payment_method'] == 'cod' else Decimal(0)
            received = Decimal(str(row['cod_amount']))
            if not received.is_finite() or received < 0 or received != expected:
                flag('charge', '回执代收与订单付款条件不符', accepted)
        except InvalidOperation:
            flag('charge', '缺少可核实的代收金额', accepted)
    status = row['status']
    proof = str(row.get('dispatch_proof') or '').strip()
    if status in ('returned', 'returning', 'refused', 'undelivered'):
        flag('return', '仓库记录退回或拒收', accepted)
    elif status == 'rejected':
        flag('rejected', '仓库回执明确拒绝', accepted)
    elif status in ('shipped', 'delivered') and proof:
        if order['status'] in VOID:
            flag('conflict', '订单已失效，仍有出库凭证', accepted)
        note('已取得仓库出库凭证')
    elif (
        status in ('accepted', 'picking', 'packed', 'pending_review', 'label_ready', 'shipped', 'delivered')
        and not proof
    ):
        flag('receipt', '仓库回执尚无实际出库凭证', accepted)
    else:
        flag('manual', '仓库状态和出库凭证需复查', accepted)


def check_operations(operations, flag, note):
    """A confirmed local commit closes that attempt only. A failed preflight is not a rejection."""
    for op in operations:
        status, stamp = op['status'], moment(op['updated_at'])
        if status in ('pending', 'external_success', 'reconciliation_required'):
            text = {
                'external_success': '源站已接受，本地尚未提交',
                'reconciliation_required': '来源站点写入结果待核',
                'pending': '发货提交尚未确认',
            }[status]
            flag('unknown', text, moment(op['created_at']))
            note(
                {
                    'read_failed': '回读失败',
                    'remote_absent': '回读未找到原单号',
                    'needs_review': '回读证据冲突',
                }.get(op['outcome'], text),
                stamp,
            )
        elif status == 'failed':
            http = str(op['http_status'])
            if (
                op['phase'] != 'retry_preflight'
                and re.fullmatch('4[0-9]{2}', http)
                and http not in ('408', '429')
            ):
                flag('rejected', '源站明确拒绝写入', stamp)
            else:
                flag('unknown', '预检失败或缺少明确拒绝凭证', stamp)
        elif status in ('notified', 'local_committed') and (
            op['outcome'] == 'verified' or op['confirmation'] in ('verified_get', 'preflight_get')
        ):
            note('源站回读已核实，本地同步完成', stamp)


def review_order(order, policy, warehouses, now):
    """Reduce a single visible order. Only allowlisted labels go to HTML."""
    issues, notes = {}, {}

    def note(text, stamp=None):
        if text not in notes or (stamp and (not notes[text] or stamp > notes[text])):
            notes[text] = stamp

    def flag(key, text, stamp=None):
        note(text, stamp)
        if key not in issues or (stamp and (not issues[key] or stamp < issues[key])):
            issues[key] = stamp

    status = order['status']
    active = status not in TERMINAL
    tasks = order.get('tasks', [])
    logs = order.get('logs', [])
    receipts = order.get('receipts', [])
    state_time = moment(order.get('state_time'))
    assigned = {f['warehouse_id'] for f in tasks}
    if order.get('warehouse_id'):
        assigned.add(order['warehouse_id'])
    if receipts:
        assigned.add(policy['cz02']['warehouse'])
    if order.get('duplicate'):
        flag('duplicate', '同一承运商与运单号关联多个可见订单', order.get('duplicate_at'))
    check_operations(order.get('operations', []), flag, note)
    confirmed = [log for log in logs if log['status'] in ('shipped', 'delivered')]
    pending = [log for log in logs if log['status'] == 'pending_sync']
    if pending and not ({'rejected', 'unknown'} & issues.keys()):
        flag('unknown', '发货日志仍待同步', moment(pending[0]['shipped_at']))
    if status in VOID and (confirmed or tasks or notes):
        flag('conflict', '订单已失效，仍有包裹或履约记录', state_time)
    if order.get('is_problem_return') or order.get('is_undelivered'):
        flag('return', '订单标记退回或未送达', moment(order.get('return_time')))
    if confirmed and any(r['is_reship'] for r in confirmed) and status not in ('completed', 'refunded'):
        flag('reship', '发货日志含补发记录', moment(confirmed[-1]['shipped_at']))
    if (
        status == 'partial-shipped'
        or order.get('aggregate_status') in ('partially_shipped', 'partially_delivered')
        or (active and confirmed and confirmed[-1]['is_partial'])
    ):
        flag(
            'partial',
            '订单或履约计划仍有未完成部分',
            state_time or (moment(confirmed[-1]['shipped_at']) if confirmed else None),
        )
    if active and (not confirmed or tasks or status == 'partial-shipped'):
        if order.get('has_shortage') or order.get('aggregate_status') == 'stock_shortage':
            flag('shortage', '当前履约计划标记缺货', state_time)
        elif order.get('manual_review') or order.get('aggregate_status') in (
            'manual_review',
            'allocation_blocked',
        ):
            flag('manual', '履约计划待复核', state_time)
    for task in tasks:
        code, stamp = task['status'], moment(task['updated_at'])
        if code == 'stock_shortage':
            flag('shortage', '履约单标记缺货', stamp)
        elif code in ('submission_unknown', 'failed_retryable', 'cancel_pending'):
            flag('unknown', '仓库操作结果未确认', stamp)
        elif code in ('rejected', 'cancel_rejected'):
            flag('rejected', '仓库拒绝请求' if code == 'rejected' else '仓库拒绝取消', stamp)
        elif code in ('exception', 'manual_review', 'manual_hold', 'failed_terminal'):
            flag('manual', '履约单要求人工核对', stamp)
        elif code in ('returned', 'returning'):
            flag('return', '履约单退回中或已退回', stamp)
    parcels = order.get('parcels', [])
    package_details = []
    for package in parcels:
        stamp = moment(package['updated_at'])
        stage = package['status']
        if stage in ('exception', 'returning', 'returned', 'undelivered', 'expired'):
            flag('return', '包裹出现异常或退件', stamp)
        if stage not in PARCELS or stage == 'not_found':
            flag('manual', '包裹进度未确认', stamp)
        if status in VOID and stage in ('in_transit', 'delivered', 'pickup_ready', 'shipped'):
            flag('conflict', '订单已失效，包裹仍有物流进度', stamp)
        carrier = {'dpd': 'DPD', 'inpost': 'InPost'}.get(
            str(package.get('carrier_slug')).lower(), '其他承运商'
        )
        package_details.append(
            (warehouses[package['warehouse_id']], carrier, PARCELS.get(stage, '待核'), stamp)
        )
    progress = {p['status'] for p in parcels}
    if ('delivered' in progress and len(progress) > 1) or (
        progress & {'shipped', 'in_transit', 'pickup_ready'} and progress & {'label_pending', 'label_ready'}
    ):
        flag('partial', '各包裹尚未全部发出或妥投', state_time)
    if any(f['status'] in ('shipped', 'delivered') for f in tasks) and any(
        f['status'] not in ('shipped', 'delivered', 'returned', 'returning') for f in tasks
    ):
        flag('partial', '不同仓库的履约进度不一致', state_time)
    if (len(assigned) > 1 or len(parcels) > 1) and order.get('payment_method') == 'cod':
        flag('charge', '多仓或多包需逐包核对代收，不能沿用整单金额', state_time)
    if receipts and len(assigned) > 1:
        flag('conflict', '回执和履约仓库不唯一', state_time)
    if active and status in ('processing', 'pending', 'offline') and not (assigned or confirmed or pending):
        flag('unassigned', '未找到明确的履约仓库', moment(order.get('date_created_gmt')))
    service = None
    if (
        receipts
        or issues
        or notes
        or (active and not confirmed and status in ('processing', 'partial-shipped'))
    ):
        service = service_check(order, policy, assigned, flag)
        check_receipts(order, receipts, service, flag, note, now)
    if not issues and not notes:
        return None
    keys = [key for key in REASONS if key in issues]
    group = 'clear' if not keys else ('watch' if keys == ['receipt'] else 'action')
    since = min((t for t in issues.values() if t), default=None)
    latest = max((t for t in notes.values() if t), default=None)
    evidences = sorted(notes, key=lambda text: (notes[text] is not None, notes[text] or now), reverse=True)
    return dict(
        oid=order['id'],
        site=order['site_id'],
        warehouses=sorted(assigned),
        warehouse_names=[warehouses[wid] for wid in sorted(assigned)],
        service=SERVICES.get(service, '待核实'),
        group=group,
        keys=keys,
        reasons=[REASONS[key] for key in keys],
        evidence=evidences,
        latest=latest,
        since=since,
        age=duration(since, now) if keys else '—',
        package_details=package_details,
        related=sorted(order.get('related', ()))[:4],
        has_receipt=bool(receipts),
        packages=len(parcels),
        log_count=len(confirmed),
        pending_count=len(pending),
    )
