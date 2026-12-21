"""真实出库后的单次回填。返回值只包含中文说明及内部状态，不保存独立站响应正文。"""

import json
import re
from uuid import uuid4

import requests

from phase1a.core import BJ, WAYBILL

TERMINAL = {'cancelled', 'refunded', 'trash', 'failed'}
LINK = 'https://inpost.pl/sledzenie-przesylek?number={tracking_number}'


class WooFailure(RuntimeError):
    pass


def contains(value, tracking):
    if isinstance(value, dict):
        return any(contains(item, tracking) for item in value.values())
    if isinstance(value, list):
        return any(contains(item, tracking) for item in value)
    return bool(re.search(r'(?<![0-9])' + tracking + r'(?![0-9])', str(value)))


def present(order, tracking):
    return any(contains(order.get(key), tracking) for key in ('meta_data', 'line_items'))


def shipped_status(site, order):
    return (
        'on-hold' if order.get('payment_method') == 'cod' and site['cod_on_hold_is_shipped'] == 1 else 'completed'
    )


def villa_payload(order, status, tracking, name, link, shipped_at):
    stamp = int(shipped_at.timestamp())
    entry = dict(
        tracking_provider='inpost-paczkomaty',
        custom_tracking_provider=name,
        custom_tracking_link=link,
        tracking_number=tracking,
        date_shipped=str(stamp),
        status_shipped='1',
        tracking_id=uuid4().hex,
    )
    value = json.dumps(
        [
            dict(
                tracking_number=tracking,
                carrier_slug='inpost',
                carrier_name=name,
                carrier_url=LINK,
                carrier_type='custom-carrier',
                time=stamp,
            )
        ],
        ensure_ascii=False,
    )
    fields = dict(
        _tracking_number=tracking,
        _tracking_provider='inpost',
        _date_shipped=str(stamp),
        _wc_shipment_tracking_items=[entry],
    )
    return dict(
        status=status,
        meta_data=[dict(key=k, value=v) for k, v in fields.items()],
        line_items=[
            dict(id=item['id'], meta_data=[dict(key='_vi_wot_order_item_tracking_data', value=value)])
            for item in order['line_items']
            if item.get('id')
        ],
    )


class Woo:
    def __init__(self, site, job, session=None):
        self.session = session or requests.Session()
        self.session.trust_env = False
        self.site, self.job = site, job
        self.auth = (site['consumer_key'], site['consumer_secret'])
        if (
            site['url'] != 'https://' + site['domain']
            or not all(self.auth)
            or not WAYBILL.fullmatch(job['tracking_number'])
        ):
            raise WooFailure('源站身份、凭据或单号无效')
        self.path = f"wc/v3/orders/{job['woo_id']}"
        self.plugin = f"woo-tracking/v1/orders/{job['woo_id']}"
        self.tracking = job['tracking_number']
        self.before_write = None

    def call(self, verb, path, data=None, *, optional=False):
        headers = {'Accept': 'application/json'}
        if path.startswith('woo-tracking/'):
            headers.update({'X-Woo-Tracking-Key': self.auth[0], 'X-Woo-Tracking-Secret': self.auth[1]})
        try:
            if verb != 'GET' and self.before_write:
                self.before_write()
                self.before_write = None
            result = self.session.request(
                verb,
                self.site['url'] + '/wp-json/' + path,
                json=data,
                auth=self.auth,
                timeout=(4, 18),
                headers=headers,
                allow_redirects=False,
            )
            if optional and result.status_code == 404:
                return None
            if result.status_code not in (200, 201):
                raise WooFailure(f'源站接口返回异常，状态码 {result.status_code}')
            body = result.json()
            if not isinstance(body, dict):
                raise WooFailure('源站应答格式异常')
            return body
        except (requests.RequestException, ValueError, OSError):
            raise WooFailure('源站连接超时或应答无效') from None

    def read(self):
        order = self.call('GET', self.path)
        if (
            str(order.get('id')) != str(self.job['woo_id'])
            or not order.get('status')
            or not isinstance(order.get('meta_data'), list)
            or not isinstance(order.get('line_items'), list)
            or not all(isinstance(item, dict) for item in order['line_items'])
        ):
            raise WooFailure('源站订单身份或物流字段不完整')
        return order

    def notify(self):
        # 只有明确查到无发货邮件时才允许补发。超时、未知结构均禁止第二条通知路径。
        try:
            result = self.call('GET', self.plugin + '/email-logs', optional=True)
            if result is None or not isinstance(result.get('logs'), list):
                return '邮件日志不可用，请人工核对通知，未补发'
            for item in result['logs']:
                if (
                    not isinstance(item, dict)
                    or not isinstance(item.get('subject'), str)
                    or not item['subject'].strip()
                ):
                    return '邮件日志不完整，请人工核对通知，未补发'
                if contains(item, self.tracking) or re.search(
                    'wysłan|wyslan|w drodze|shipped|tracking|nadane|przesyłk|completed|zrealizowan',
                    item['subject'],
                    re.I,
                ):
                    return '发货邮件已由源站触发'
            sent = self.call(
                'POST',
                self.plugin + '/trigger-shipment-email',
                dict(tracking_number=self.tracking, carrier_slug='inpost'),
                optional=True,
            )
            if sent is not None and sent.get('email_sent') is True:
                return '源站确认已触发发货邮件'
            if sent and sent.get('plugin') == 'none' and sent.get('email_sent') is False:
                # 仅明确没有邮件插件且日志确认未发时，使用原生客户通知备注。
                name = 'InPost Kurier' if self.tracking.startswith('523') else 'InPost Paczkomaty'
                self.call(
                    'POST',
                    self.path + '/notes',
                    dict(
                        customer_note=True,
                        note=f'{name} {self.tracking}\n' + LINK.format(tracking_number=self.tracking),
                    ),
                )
                return '已提交原生客户物流通知'
            return '源站未确认邮件，请人工核对，禁止重复发信'
        except WooFailure:
            return '邮件状态未知，请人工核对，禁止重复发信'

    def run(self):
        order = self.read()
        if order['status'] in TERMINAL:
            return 'skipped_terminal_status', '源站已取消、退款、删除或失败，已拦截，请核对', '', None
        status = shipped_status(self.site, order)
        if present(order, self.tracking):
            return 'already_synced', '源站已有相同运单，未写入或发信', '', status
        if self.job.get('verify_only'):
            raise WooFailure('上次写入结果未知，回读未找到运单，请人工核对源站与邮件记录')
        if order['status'] not in ('processing', 'on-hold', 'shipped', 'completed') or order.get('refunds'):
            raise WooFailure('源站状态或退款信息需要核对')
        name = 'InPost Kurier' if self.tracking.startswith('523') else 'InPost Paczkomaty'
        link = LINK.format(tracking_number=self.tracking)
        shared = dict(
            tracking_number=self.tracking,
            custom_tracking_link=link,
            date_shipped=self.job['shipped_at'].astimezone(BJ).date().isoformat(),
        )
        suffix = f"/v3/orders/{self.job['woo_id']}/shipment-trackings"
        pro = dict(shared, status_shipped=1, tracking_provider='inpost-paczkomaty', replace_tracking=0)
        method = 'ast_pro'
        if self.call('POST', 'wc-ast-pro' + suffix, pro, optional=True) is None:
            free = dict(shared, tracking_provider=name, custom_tracking_provider=name)
            if self.call('POST', 'wc-ast' + suffix, free, optional=True) is not None:
                method = 'ast_free'
                self.call('PUT', self.path, dict(status=status))
            else:
                method = 'villatheme'
                if not order['line_items'] or not all(item.get('id') for item in order['line_items']):
                    raise WooFailure('源站商品行编号缺失，暂缓写入物流')
                self.call(
                    'PUT',
                    self.path,
                    villa_payload(order, status, self.tracking, name, link, self.job['shipped_at']),
                )
        verified = self.read()
        if verified['status'] in TERMINAL:
            return 'skipped_terminal_status', '回读时源站已终止，请人工核对', method, None
        if not present(verified, self.tracking):
            raise WooFailure('回读未确认运单已保存')
        message = self.notify() if method == 'villatheme' else '已回读确认运单，由源站插件通知'
        return 'synced', message, method, status
