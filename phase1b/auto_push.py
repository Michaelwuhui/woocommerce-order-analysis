# -*- coding: utf-8 -*-
"""香港端捷克 02 仓（跨速达 907-2）定时全自动推仓与异常单企微提醒守护器。

核心边界与五道防错护栏：
1. 站点级开关隔离：严格仅扫描 phase1b.sites 中 ready=true、web_push_enabled=true 且 auto_push_enabled=true 的站点
   （默认仅吴辉名下 7 个波兰站开启，同事站点保持 false 由各负责人在网页端手动点推）。
2. 双旦快递停交静默缓冲窗：圣诞（12.24~12.27 20:00）与元旦（01.01~01.03 20:00）快递无法交寄期间自动暂缓推仓，
   留足假期客户改单/取消窗口，并在复工前晚 21:30 班次自动集中开闸推单。
3. 客户预约延期与人工锁单池（phase1b.customer_holds）：命中未到期预约延期或人工核实锁单的订单静默暂缓。
4. 同机邮件协同中心 + 社媒中心 48 小时未闭环消息实时避让（Fail-Closed）：
   - 推仓前直查同机 mail_collaboration_center 与 social.db；
   - 凡买家邮箱、收件手机号后 9 位或订单号存在未回复邮件/社媒私信（或处于待拍板挂起态），一律暂缓推仓；
   - 若邮件或社媒核验数据源本身读取失败，严格 Fail-Closed 中止本轮自动推仓并推送企微告警，绝不盲目裸推。
5. WooCommerce 源站实时状态二次验真 + 负责人专属企微群告警：
   - 仅自动入队满 2 小时冷静期、零告警的全绿订单（ready）及远端已建单认领（adopted_remote）；
   - 入队前实时请求源站 REST API 确认订单仍为 processing 且无退款；若源站已 cancelled 则当场同步回香港库并拦截；
   - 存在黄牌（疑似重单/大额单）、需换快递柜、缺货/地址错误或未处理客诉的订单，汇总推送至对应负责人专属企业微信群
     （物理硬锁：严禁回退发送至「全部站点订单群」）。
"""

from __future__ import annotations

import argparse
import base64
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
import hashlib
import json
import os
from pathlib import Path
import re
import sqlite3
import sys
import urllib.error
import urllib.request
from uuid import uuid4

from cryptography.fernet import Fernet
import psycopg
from psycopg.rows import dict_row

from order_notification_provider import ProviderError, provider_for
from order_notification_service import is_fallback_target, resolve_target
from . import service, store
from .rules import Blocked, digest, parse
from .transport import Provider, Unavailable

TZ_CN = timezone(timedelta(hours=8))

HOLIDAY_COURIER_PAUSE_WINDOWS: tuple[tuple[str, str, str], ...] = (
    ('2026-12-24T00:00:00+08:00', '2026-12-27T20:00:00+08:00', '圣诞快递停交缓冲窗(12.27 21:30集中直传赶12.28首班车)'),
    ('2027-01-01T00:00:00+08:00', '2027-01-03T20:00:00+08:00', '元旦快递停交缓冲窗(01.03 21:30集中直传赶01.04首班车)'),
)

OWN_MAILBOXES = {
    'kxmyt.wf@gmail.com',
    'kxmyt.wf@hotmail.com',
    'matt2807pl@gmail.com',
    'strefajednorazowek@gmail.com',
}

BRAND_DOMAINS = {
    'strefajednorazowek.com', 'vapegopl.com', 'hifancypolska.pl', 'merrymipolska.pl',
    'jednorazowkisklep.pl', 'epapierosypolska.pl', 'chmurkapolska.com', 'puffpolska.com',
    'fumotpolska.com', 'airmezpolska.com', 'vape-go.cz', 'vapego.hu',
    'ausmokeshop.com', 'iget1.com', 'alibarbar1.com', 'ozshelf.com',
    'strefajednorazowek.pl', 'vapego.pl', 'fumotpolska.pl', 'airmezpolska.pl',
    'chmurkapolska.pl', 'puffpolska.pl',
}

NOISE_SENDER_PATTERNS = (
    'mailer-daemon', 'postmaster@', 'linkedin.com', 'made-in-china.com', 'quora.com',
    'blackhatworld.com', 'elementor.com', 'bsf.io', 'wincher.com', 'ahrefs.com',
    'semalt.org', 'icopify.co', 'lawpath.com.au', 'langchain.com', 'kie.ai', 'okx.com',
    'buymeacoffee.com', 'theshikilab.com', 'customeremail.microsoft.com', 'bingwb@microsoft.com',
    'maccount@microsoft.com', 'sc-noreply@google.com', 'opal-noreply@google.com',
    'hello@woocommerce.com', 'forpsi.com', 'googleone-noreply@google.com',
    'googleplay-noreply@google.com', 'googlepay-noreply@google.com', 'families-noreply@google.com',
    'noreply-accounts@google.com', 'noreply@tm.openai.com', 'noreply@x.ai', 'verify@x.com',
    'info@x.com', 'noreply@email.apple.com', 'nitropack.io', 'microsoftrewards.com',
    'email.meta.com', 'facebookmail.com', 'unsplash.com', 'account-alerts@t.brevo.com',
    'smtp-brevo.com', 'orders@dynadot.com', 'shop@allencj.com', 'customer-service@ovh.com',
    'pomocdlatomka.pl', 'seopress.org', 'dodopayments.com', 'cloudplatform-noreply@google.com',
    'googlecommunityteam-noreply@google.com', 'google-gemini-noreply@google.com',
    'googleaistudio-noreply@google.com', 'googledev-noreply@google.com',
    'googledevelopers-noreply@google.com', 'payments-noreply@google.com',
    'azure-noreply@microsoft.com', 'promomail.microsoft.com', 'mail.ctexcel.com',
    'sales@racknerd.com', 'team@opencode.ai', 'support@independentwp.com', 'admin@pabbly.com',
    'keywordseverywhere.com', 'info.n8n.io', 'newsletter@inwx.com', 'mail.tinyfish.io',
    'account.tikhub.io', 'noreply@email.openai.com', 'no-reply@slack.com',
    'email.globalspec.com', 'm.ngrok.com', 'mypikpak.net', 'donotreply@e.godaddy.com',
    'donotreply@godaddy.com', 'creem.io', 'noreply@similarweb.com',
    'noreply-purchases@youtube.com', 'gamma.app', 'desktopcommander.app', 'news.termius.com',
    'notifications@dynadot.com', 'notifications@email.link.com', 'wpmanageninja.com',
    'newsletter@netim.com', 'hello@openbot.run', 'paddle.com', 'support@services.ovhcloud.com',
    'tanihotelwarszawa.pl', 'intocloudstech.com',
    'account-security-noreply@accountprotection.microsoft.com', 'no-reply@accounts.google.com',
    'accounts@dynadot.com', 'cctldassistance@godaddy.com', 'automat@dns.pl',
    'noreply@notify.cloudflare.com', 'compliance@t.brevo.com', 'businessprofile-noreply@google.com',
)

SYSTEM_ORDER_SUBJECT_TOKENS = (
    'new order', 'nowe zamówienie', 'nová objednávka', 'új rendelés',
    'cancelled', 'anulowane', 'byla zrušena', 'stornována', 'törölve', 'lemondva',
    '已取消', 'failed order', 'nieudane', 'refunded', 'zwrócone',
    '请审核：', 'wordfence', 'new user registration', 'openbot 通道验收', 'fluentsmtp verification',
    'delivery status notification', 'undeliverable',
)

NON_ORDER_TOKENS = {
    '2023', '2024', '2025', '2026', '2027', '2028', '2029', '2030',
    '9000', '10000', '12000', '15000', '18000', '20000', '23000', '25000',
    '30000', '35000', '40000', '45000', '50000', '60000', '70000', '80000', '180000',
}

EMAIL_RE = re.compile(r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}')
PHONE_RE = re.compile(r'\+?\d[\d\s()-]{7,16}\d')
ORDER_HASH_RE = re.compile(
    r'(?:#|nr\.?\s*|zam[oó]wieni[ea]\s*(?:nr\.?\s*)?|order\s*(?:no\.?|number|#)?\s*)(\d{3,7})\b',
    re.IGNORECASE,
)
SOCIAL_ORDER_RE = re.compile(r'(?:#|nr\s*|zam[oó]wieni[ea]\s*|order\s*)(\d{3,7})\b|\b(\d{4,6})\b', re.IGNORECASE)


class InboxGuardError(RuntimeError):
    """未回复邮件或社媒核验数据源异常，触发 Fail-Closed 暂缓推仓。"""


@dataclass
class UnhandledContacts:
    emails: set[str] = field(default_factory=set)
    phones_9: set[str] = field(default_factory=set)
    order_nums: set[str] = field(default_factory=set)
    mail_threads: int = 0
    social_threads: int = 0


def check_holiday_pause_window(cur: datetime) -> str:
    t = cur.astimezone(TZ_CN)
    for start_s, end_s, label in HOLIDAY_COURIER_PAUSE_WINDOWS:
        if datetime.fromisoformat(start_s) <= t < datetime.fromisoformat(end_s):
            return label
    return ''


def _extract_email(raw: str) -> str:
    m = EMAIL_RE.search(raw or '')
    return m.group(0).lower() if m else (raw or '').strip().lower()


def _is_own_sender(addr: str) -> bool:
    addr = _extract_email(addr)
    if addr in OWN_MAILBOXES:
        return True
    if '@' in addr and addr.split('@', 1)[1] in BRAND_DOMAINS:
        return True
    return False


def _parse_iso_ts(val: str) -> float:
    try:
        s = str(val or '').strip()
        if not s:
            return 0.0
        if s.endswith('Z'):
            s = s[:-1] + '+00:00'
        d = datetime.fromisoformat(s)
        if d.tzinfo is None:
            d = d.replace(tzinfo=timezone.utc)
        return d.astimezone(timezone.utc).timestamp()
    except Exception:
        return 0.0


def _phone_last9(raw: str) -> str:
    digits = re.sub(r'\D', '', str(raw or ''))
    return digits[-9:] if len(digits) >= 9 else ''


def default_inbox_scanner(hours: int = 48) -> UnhandledContacts:
    """直查香港同机邮件协同中心与社媒中心最近 48 小时未回复客户进线（任何异常直接抛 InboxGuardError）。"""
    result = UnhandledContacts()
    now_utc = datetime.now(timezone.utc)
    cutoff_dt = now_utc - timedelta(hours=hours)
    cutoff_ts = int(cutoff_dt.timestamp())

    # 1. 扫描邮件协同中心
    key_path = Path(os.environ.get('CZ02_MAIL_KEY_FILE', '/etc/mail-collaboration-center/credentials/field-encryption-key'))
    ack_path = Path(os.environ.get('CZ02_MAIL_ACK_FILE', '/var/lib/mail-collaboration-center/openbot-handled-ack.json'))
    mail_dsn = os.environ.get('CZ02_MAIL_DB_DSN', 'dbname=mail_collaboration_center user=postgres host=/var/run/postgresql')

    try:
        fernet = Fernet(key_path.read_bytes().strip())
        watermarks: dict[str, float] = {}
        ignored_msgs: set[str] = set()
        if ack_path.is_file():
            ack_data = json.loads(ack_path.read_text(encoding='utf-8'))
            if isinstance(ack_data, dict):
                for k, v in (ack_data.get('thread_watermarks') or {}).items():
                    ts = _parse_iso_ts(v)
                    if k and ts > 0:
                        k_str = str(k).strip()
                        watermarks[k_str] = max(watermarks.get(k_str, 0.0), ts)
                        if ':' in k_str:
                            bare = k_str.split(':', 1)[1]
                            watermarks[bare] = max(watermarks.get(bare, 0.0), ts)
                for mid in (ack_data.get('ignored_msgs') or []):
                    if str(mid).strip():
                        ignored_msgs.add(str(mid).strip())

        def dec(val) -> str:
            if val is None:
                return ''
            return fernet.decrypt(bytes(val)).decode('utf-8', 'replace')

        switched_euid = False
        if os.name != 'nt' and hasattr(os, 'geteuid') and os.geteuid() == 0 and 'password=' not in mail_dsn:
            import pwd
            pw = pwd.getpwnam('postgres')
            os.setegid(pw.pw_gid)
            os.seteuid(pw.pw_uid)
            switched_euid = True
        try:
            with psycopg.connect(mail_dsn, autocommit=True, row_factory=dict_row, connect_timeout=5) as mdb:
                mdb.execute('SET default_transaction_read_only = on')
                accounts = {str(r['id']): r for r in mdb.execute('SELECT id, provider, address FROM mail_accounts').fetchall()}
                active = mdb.execute(
                    '''SELECT DISTINCT provider_thread_id FROM mail_messages
                       WHERE occurred_at >= %s AND COALESCE(provider_deleted, false) = false''',
                    (cutoff_dt,),
                ).fetchall()
                tids = [r['provider_thread_id'] for r in active if r['provider_thread_id']]
                threads: dict[str, list[dict]] = defaultdict(list)
                if tids:
                    rows = mdb.execute(
                        '''SELECT account_id, provider_message_id, provider_thread_id, sender_ciphertext,
                                  subject, body_ciphertext, occurred_at, direction, folder, labels
                           FROM mail_messages
                           WHERE provider_thread_id = ANY(%s) AND COALESCE(provider_deleted, false) = false
                           ORDER BY occurred_at ASC''',
                        (tids,),
                    ).fetchall()
                    for r in rows:
                        acc = accounts.get(str(r['account_id']), {'provider': 'unknown'})
                        labels = r['labels'] or []
                        raw_dir = r['direction']
                        if raw_dir == 'draft' or 'DRAFT' in labels or r['folder'] == 'drafts':
                            real_dir = 'draft'
                        elif raw_dir == 'outbound' or r['folder'] in ('sent', 'sentitems') or 'SENT' in labels:
                            real_dir = 'outbound'
                        else:
                            real_dir = 'inbound'
                        tkey = f"{acc['provider']}:{r['provider_thread_id']}"
                        threads[tkey].append({
                            'thread_id': r['provider_thread_id'],
                            'msg_id': str(r['provider_message_id'] or ''),
                            'dir': real_dir,
                            'ts': r['occurred_at'].timestamp(),
                            'sender': _extract_email(dec(r['sender_ciphertext'])),
                            'subject': str(r['subject'] or ''),
                            'body': dec(r['body_ciphertext']),
                            'labels': labels,
                        })
        finally:
            if switched_euid:
                os.seteuid(0)
                os.setegid(0)

            for tkey, mlist in threads.items():
                inbounds = [m for m in mlist if m['dir'] == 'inbound']
                if not inbounds:
                    continue
                last_in = inbounds[-1]
                s_addr = last_in['sender']
                subj = (mlist[-1]['subject'] or inbounds[0]['subject']).strip()
                low_subj = subj.lower()
                if any(pat in s_addr for pat in NOISE_SENDER_PATTERNS) or 'CATEGORY_PROMOTIONS' in last_in['labels']:
                    continue
                if any(tok in low_subj for tok in SYSTEM_ORDER_SUBJECT_TOKENS):
                    continue
                customer_addr = s_addr
                if _is_own_sender(s_addr) or s_addr.startswith('wordpress@'):
                    form_emails = [
                        e.lower() for e in EMAIL_RE.findall(last_in['body'])
                        if not _is_own_sender(e) and not e.lower().endswith('@smtp-brevo.com')
                    ]
                    if not form_emails:
                        continue
                    customer_addr = form_emails[0]
                if last_in['msg_id'] and last_in['msg_id'] in ignored_msgs:
                    continue
                has_outbound_after = any(m['dir'] == 'outbound' and m['ts'] >= last_in['ts'] for m in mlist)
                if has_outbound_after:
                    continue
                wm_ts = max(watermarks.get(tkey, 0.0), watermarks.get(last_in['thread_id'], 0.0))
                if wm_ts >= last_in['ts'] - 2.0:
                    continue
                result.mail_threads += 1
                if customer_addr:
                    result.emails.add(customer_addr.lower())
                combined = f"{subj}\n{last_in['body']}"
                for m in ORDER_HASH_RE.finditer(combined):
                    num = m.group(1)
                    if num not in NON_ORDER_TOKENS:
                        result.order_nums.add(num)
    except Exception as exc:
        raise InboxGuardError(f'邮件协同中心未回信扫描失败: {type(exc).__name__}') from exc

    # 2. 扫描社媒协同中心
    social_path = Path(os.environ.get('CZ02_SOCIAL_DB_FILE', '/var/lib/openbot-social-hub/social.db'))
    try:
        if not social_path.is_file():
            raise FileNotFoundError(str(social_path))
        sconn = sqlite3.connect(f'file:{social_path.as_posix()}?mode=ro', uri=True, timeout=5.0)
        sconn.row_factory = sqlite3.Row
        try:
            srows = sconn.execute(
                'SELECT * FROM social_threads WHERE unreplied = 1 AND COALESCE(last_inbound_at, 0) >= ?',
                (cutoff_ts,),
            ).fetchall()
            for r in srows:
                result.social_threads += 1
                if r['platform'] == 'whatsapp':
                    p9 = _phone_last9(r['peer_id'] or '')
                    if p9:
                        result.phones_9.add(p9)
                msgs = sconn.execute(
                    'SELECT direction, text FROM social_messages WHERE thread_key=? ORDER BY id DESC LIMIT 15',
                    (r['thread_key'],),
                ).fetchall()
                joined = '\n'.join((m['text'] or '') for m in msgs if m['direction'] == 'inbound')
                for em in EMAIL_RE.findall(joined):
                    if not _is_own_sender(em):
                        result.emails.add(em.lower())
                for ph in PHONE_RE.findall(joined):
                    p9 = _phone_last9(ph)
                    if p9:
                        result.phones_9.add(p9)
                for m1, m2 in SOCIAL_ORDER_RE.findall(joined):
                    val = m1 or m2
                    if val and val not in NON_ORDER_TOKENS:
                        result.order_nums.add(val)
        finally:
            sconn.close()
    except Exception as exc:
        raise InboxGuardError(f'社媒协同中心未回私信扫描失败: {type(exc).__name__}') from exc

    return result


def default_source_checker(order_meta: dict) -> tuple[str, str]:
    """入队前实时查询 WooCommerce 源站订单状态，返回 (status, reason)。"""
    url = str(order_meta['url']).rstrip('/')
    woo_id = int(order_meta['woo_id'])
    ck = str(order_meta['consumer_key'] or '').strip()
    cs = str(order_meta['consumer_secret'] or '').strip()
    if not ck or not cs:
        return 'error', '源站缺少 API 密钥'
    endpoint = f'{url}/wp-json/wc/v3/orders/{woo_id}'
    token = base64.b64encode(f'{ck}:{cs}'.encode('utf-8')).decode('ascii')
    req = urllib.request.Request(
        endpoint,
        headers={
            'Authorization': f'Basic {token}',
            'User-Agent': 'WooAnalysis-CZ02-AutoPush/1.0',
            'Accept': 'application/json',
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            if resp.status != 200:
                return 'error', f'源站 HTTP {resp.status}'
            data = json.loads(resp.read().decode('utf-8', 'replace'))
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            return 'trash', '源站订单已不存在(404)'
        return 'error', f'源站 HTTP {exc.code}'
    except Exception:
        return 'error', '源站连接超时或网络波动'

    st = str(data.get('status') or '').strip().lower()
    refunds = data.get('refunds') if isinstance(data.get('refunds'), list) else []
    if refunds:
        return 'refunded', '源站订单已有退款记录'
    return st, ''


def _order_matches_customer_hold(order_meta: dict, active_holds: dict[str, dict]) -> dict | None:
    prefix = order_meta['prefix']
    woo_id = str(order_meta['woo_id'])
    number = str(order_meta.get('number') or woo_id)
    domain = order_meta['domain'].lower().removeprefix('www.')
    oid = str(order_meta['id']).lower()
    keys = {
        f'{prefix}{woo_id}'.lower(),
        f'{prefix}{number}'.lower(),
        oid,
        f'{domain}#{woo_id}',
        f'{domain}#{number}',
        f'{domain}:{woo_id}',
        f'{domain}:{number}',
    }
    for k in keys:
        if k in active_holds:
            return active_holds[k]
    return None


def _order_matches_unhandled_inbox(order_meta: dict, unhandled: UnhandledContacts) -> str:
    bill = parse(order_meta.get('billing') or '{}', dict)
    ship = parse(order_meta.get('shipping') or '{}', dict)
    email = str(bill.get('email') or '').strip().lower()
    if email and email in unhandled.emails:
        return '买家邮箱存在未回复邮件或社媒咨询，待 OpenBot 客服处理后再推'
    for raw_ph in (ship.get('phone'), bill.get('phone')):
        p9 = _phone_last9(raw_ph or '')
        if p9 and p9 in unhandled.phones_9:
            return '买家手机号存在未回复 WhatsApp/TG 私信，待 OpenBot 客服处理后再推'
    for num in (str(order_meta.get('number') or ''), str(order_meta.get('woo_id') or '')):
        if num and num in unhandled.order_nums:
            return f'客户未回消息中提及单号 #{num}，待核实处理后再推'
    return ''


def _resolve_manager_exclusive_wecom_target(db, sample_site: dict) -> dict | None:
    """按站点与负责人解析专属企微群，物理硬锁绝不回退到『全部站点订单群』。"""
    rows = db.execute(
        """SELECT * FROM public.notification_targets
           WHERE enabled IS TRUE AND deleted_at IS NULL AND environment='production' AND channel_type='WECOM_BOT'"""
    ).fetchall()
    snapshot = {
        'store_id': sample_site['url'],
        'site_country': sample_site['country'],
        'site_manager': sample_site['manager'],
        'warehouse_id': 11,
        'shipping_method': '',
    }
    # 借用内存 sqlite 兼容接口或直接复用同等打分逻辑并剔除 fallback target
    best_score = -1
    best_targets: list[dict] = []
    for r in rows:
        t = dict(r)
        if t.get('id') == 'wecom_vapesklep_production' or is_fallback_target(t):
            continue
        if t.get('store_id') and t['store_id'] != snapshot['store_id']:
            continue
        if t.get('country_code') and str(t['country_code']).casefold() != str(snapshot['site_country'] or '').casefold():
            continue
        scope = str(t.get('manager_scope') or 'all')
        if scope == 'selected':
            try:
                names = json.loads(t.get('manager_names_json') or '[]')
            except ValueError:
                names = []
            mgr = str(snapshot['site_manager'] or '').strip()
            if not mgr or mgr not in {str(x).strip() for x in names if isinstance(x, str)}:
                continue
        if t.get('warehouse_id') is not None and int(t['warehouse_id']) != 11:
            continue
        if t.get('shipping_method'):
            continue
        score = (
            16 * bool(t.get('store_id'))
            + 8 * bool(t.get('country_code'))
            + 4 * (scope == 'selected')
            + 2 * (t.get('warehouse_id') is not None)
        )
        if score > best_score:
            best_score = score
            best_targets = [t]
        elif score == best_score:
            best_targets.append(t)
    return best_targets[0] if len(best_targets) == 1 and best_score > 0 else None


def default_wecom_sender(target: dict, content: str) -> dict:
    if target.get('id') == 'wecom_vapesklep_production' or is_fallback_target(target):
        raise RuntimeError('安全护栏拦截：严禁将捷克 02 仓推单简报发送至全部站点公共订单群')
    return provider_for('WECOM_BOT').send_text(content, target)


def _sync_source_cancelled_order(db, oid: str, new_status: str, note: str) -> None:
    with db.transaction():
        store.lock_orders(db, [oid])
        db.execute(
            "UPDATE public.orders SET status=%s WHERE id=%s AND status='processing'",
            (new_status, oid),
        )
        db.execute(
            """UPDATE public.oms_order_items
               SET cancelled_qty=ordered_qty, shortage_qty=0, updated_at=CURRENT_TIMESTAMP
               WHERE order_id=%s""",
            (oid,),
        )
        db.execute(
            """UPDATE public.oms_order_fulfillment_state
               SET aggregate_status='cancelled', has_shortage=false, manual_review=0,
                   manual_reason=NULL, updated_at=CURRENT_TIMESTAMP
               WHERE order_id=%s""",
            (oid,),
        )
        store.audit(db, None, oid, '自动推仓前源站状态复核已取消同步拦截', source_status=new_status, note=note)


def run_auto_push(
    db,
    *,
    provider=None,
    inbox_scanner=None,
    source_checker=None,
    wecom_sender=None,
    now: datetime | None = None,
    dry_run: bool = False,
    ignore_holiday: bool = False,
) -> dict:
    cur = now or datetime.now(timezone.utc)
    provider = provider or Provider()
    inbox_scanner = inbox_scanner or default_inbox_scanner
    source_checker = source_checker or default_source_checker
    wecom_sender = wecom_sender or default_wecom_sender

    if not db.execute('SELECT pg_try_advisory_lock(9072, 604) AS ok').fetchone()['ok']:
        db.rollback()
        return {'status': 'busy', 'enqueued': 0}

    try:
        if not ignore_holiday:
            pause_label = check_holiday_pause_window(cur)
            if pause_label:
                return {'status': 'holiday_paused', 'window': pause_label, 'enqueued': 0}

        admin_row = db.execute(
            """SELECT id FROM public.users
               WHERE role='admin' AND id NOT IN (10,11,18)
               ORDER BY CASE WHEN username='admin' THEN 0 ELSE 1 END, id LIMIT 1"""
        ).fetchone()
        if not admin_row:
            return {'status': 'no_admin', 'enqueued': 0}
        admin_uid = int(admin_row['id'])

        candidates = db.execute(
            """
            SELECT o.id, o.woo_id, o.number, o.source, o.date_created, o.billing, o.shipping,
                   s.id AS site_id, coalesce(btrim(s.manager),'') AS manager, s.country, s.url,
                   s.consumer_key, s.consumer_secret, cfg.prefix, cfg.domain
            FROM public.orders o
            JOIN public.sites s ON s.url=o.source
            JOIN phase1b.sites cfg ON cfg.site_id=s.id
            LEFT JOIN phase1b.allocations plan ON plan.order_id=o.id
            WHERE cfg.ready AND cfg.web_push_enabled AND cfg.auto_push_enabled
              AND o.status='processing'
              AND coalesce(o.warehouse_id, plan.warehouse_id)=11
              AND NOT EXISTS (
                    SELECT 1 FROM phase1b.submissions sub
                    WHERE sub.order_id=o.id AND sub.status IN ('queued','submitting','submitted','unknown_outcome','outbound')
                  )
              AND NOT EXISTS (SELECT 1 FROM public.shipping_logs l WHERE l.order_id=o.id)
              AND NOT EXISTS (SELECT 1 FROM phase1b.receipts r WHERE r.order_id=o.id)
            ORDER BY o.date_created ASC, o.id ASC
            LIMIT 150
            """
        ).fetchall()
        db.commit()

        if not candidates:
            return {'status': 'idle', 'candidates': 0, 'enqueued': 0, 'adopted': 0, 'alerts_sent': 0}

        meta_by_id = {r['id']: dict(r) for r in candidates}
        sample_by_mgr: dict[str, dict] = {}
        for m in meta_by_id.values():
            if m['manager'] and m['manager'] not in sample_by_mgr:
                sample_by_mgr[m['manager']] = m

        # 读取未到期的客户预约延期/人工锁单池
        today_cn = cur.astimezone(TZ_CN).date()
        hold_rows = db.execute(
            'SELECT hold_key, hold_until, reason FROM phase1b.customer_holds WHERE NOT released AND hold_until >= %s',
            (today_cn,),
        ).fetchall()
        db.commit()
        active_holds = {str(r['hold_key']).strip().lower(): dict(r) for r in hold_rows}

        # Fail-Closed 扫描同机邮件与社媒未回复客户进线
        try:
            unhandled = inbox_scanner()
        except InboxGuardError as exc:
            err_text = str(exc)
            alerts_sent = _notify_guard_failure(db, sample_by_mgr, err_text, wecom_sender, cur, dry_run=dry_run)
            return {
                'status': 'inbox_guard_failed',
                'error': err_text,
                'candidates': len(candidates),
                'enqueued': 0,
                'adopted': 0,
                'alerts_sent': alerts_sent,
            }

        eval_ids: list[str] = []
        held_orders: list[str] = []
        attention_by_mgr: dict[str, list[dict]] = defaultdict(list)

        for oid, m in meta_by_id.items():
            h = _order_matches_customer_hold(m, active_holds)
            if h:
                held_orders.append(oid)
                continue
            inbox_reason = _order_matches_unhandled_inbox(m, unhandled)
            if inbox_reason:
                attention_by_mgr[m['manager']].append({
                    'order_id': oid,
                    'domain': m['domain'],
                    'number': m['number'],
                    'tag': '⏸️ 客诉待回',
                    'reason': inbox_reason,
                })
                continue
            eval_ids.append(oid)

        auto_ready_ids: list[str] = []
        cooldown_ids: list[str] = []
        source_cancelled_ids: list[str] = []

        if eval_ids:
            preview, _ = service.prepare(db, admin_uid, eval_ids, {}, provider, b'autopush', submit=False)
            db.commit()
            for row in preview['rows']:
                oid = row['order_id']
                m = meta_by_id[oid]
                grp = row['group']
                warns = row.get('warnings') or []
                if grp == 'adopted_remote':
                    auto_ready_ids.append(oid)
                elif grp == 'ready' and not warns:
                    src_status, src_reason = source_checker(m)
                    if src_status in ('cancelled', 'refunded', 'trash', 'failed'):
                        if not dry_run:
                            _sync_source_cancelled_order(db, oid, 'cancelled' if src_status == 'trash' else src_status, src_reason)
                        source_cancelled_ids.append(oid)
                    elif src_status == 'processing':
                        auto_ready_ids.append(oid)
                    else:
                        attention_by_mgr[m['manager']].append({
                            'order_id': oid,
                            'domain': m['domain'],
                            'number': m['number'],
                            'tag': '⚠️ 源站复核',
                            'reason': src_reason or f'源站当前状态为 {src_status}，暂缓自动推仓',
                        })
                elif grp == 'warning' and warns == ['距下单未满 2 小时冷静期']:
                    cooldown_ids.append(oid)
                else:
                    other_warns = [w for w in warns if w != '距下单未满 2 小时冷静期']
                    if grp == 'warning':
                        tag = '🟡 黄牌待审'
                        reason = '；'.join(other_warns or warns)
                    elif grp == 'needs_locker_fix':
                        tag = '🟠 需换柜号'
                        reason = row.get('message') or '快递柜不在跨速达白名单，请在网页选择推荐替代柜'
                    else:
                        tag = '🔴 校验拦截'
                        reason = row.get('message') or '推仓校验未通过'
                    attention_by_mgr[m['manager']].append({
                        'order_id': oid,
                        'domain': m['domain'],
                        'number': m['number'],
                        'tag': tag,
                        'reason': reason,
                    })

        enqueued_by_mgr: dict[str, list[dict]] = defaultdict(list)
        adopted_by_mgr: dict[str, list[dict]] = defaultdict(list)
        batch_id_str = None

        if auto_ready_ids and not dry_run:
            with db.transaction():
                preview2, private2 = service.prepare(
                    db, admin_uid, auto_ready_ids, {}, provider, b'autopush', submit=True
                )
                final_rows = [
                    r for r in preview2['rows']
                    if r['group'] in ('adopted_remote',) or (r['group'] == 'ready' and not r.get('warnings'))
                ]
                if final_rows:
                    batch = uuid4()
                    batch_id_str = str(batch)
                    db.execute(
                        'INSERT INTO phase1b.batches(id, operator_id, payload_hash) VALUES (%s, %s, %s)',
                        (batch, admin_uid, preview2['payload_hash']),
                    )
                    for r in final_rows:
                        oid = r['order_id']
                        item = private2[oid]
                        m = meta_by_id[oid]
                        remote = item.get('remote')
                        status = 'submitted' if remote else 'queued'
                        origin = 'adopted_remote' if remote else 'web'
                        db.execute(
                            """
                            INSERT INTO phase1b.submissions(
                                order_id, site_id, woo_id, batch_id, invoice_code, remote_code, origin, status,
                                remote_status, tracking_number, order_hash, demand, original_locker, replacement_locker,
                                warnings, message
                            )
                            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,NULL,'[]',%s)
                            ON CONFLICT (order_id) DO UPDATE SET
                                batch_id=excluded.batch_id, invoice_code=excluded.invoice_code, remote_code=excluded.remote_code,
                                origin=excluded.origin, status=excluded.status, remote_status=excluded.remote_status,
                                tracking_number=excluded.tracking_number, order_hash=excluded.order_hash,
                                demand=excluded.demand, original_locker=excluded.original_locker, replacement_locker=NULL,
                                warnings='[]', submitting_at=NULL, updated_at=now(), message=excluded.message
                            WHERE phase1b.submissions.status='blocked'
                            """,
                            (
                                oid,
                                item['site_id'],
                                item['woo_id'],
                                batch,
                                item['payload']['invoiceCode'],
                                remote['remote_code'] if remote else None,
                                origin,
                                status,
                                remote['remote_status'] if remote else None,
                                remote['tracking_number'] if remote else None,
                                item['order_hash'],
                                json.dumps(item['demand']),
                                item['original'] or None,
                                '定时自动查重认领已有仓单' if remote else '香港定时全自动推仓已入队',
                            ),
                        )
                        store.audit(
                            db,
                            admin_uid,
                            oid,
                            '定时自动认领已有仓单' if remote else '香港定时全自动推仓入队',
                            batch_id=batch_id_str,
                            invoice_code=item['payload']['invoiceCode'],
                        )
                        rec = {'order_id': oid, 'domain': m['domain'], 'number': m['number']}
                        if remote:
                            adopted_by_mgr[m['manager']].append(rec)
                        else:
                            enqueued_by_mgr[m['manager']].append(rec)
        elif auto_ready_ids and dry_run:
            for oid in auto_ready_ids:
                m = meta_by_id[oid]
                enqueued_by_mgr[m['manager']].append({'order_id': oid, 'domain': m['domain'], 'number': m['number']})

        alerts_sent = _dispatch_manager_summaries(
            db, sample_by_mgr, enqueued_by_mgr, adopted_by_mgr, attention_by_mgr, wecom_sender, cur, dry_run=dry_run
        )

        return {
            'status': 'ok',
            'dry_run': dry_run,
            'batch_id': batch_id_str,
            'candidates': len(candidates),
            'enqueued': sum(len(v) for v in enqueued_by_mgr.values()),
            'adopted': sum(len(v) for v in adopted_by_mgr.values()),
            'cooldown_skipped': len(cooldown_ids),
            'held_skipped': len(held_orders),
            'source_cancelled_synced': len(source_cancelled_ids),
            'manual_attention': sum(len(v) for v in attention_by_mgr.values()),
            'alerts_sent': alerts_sent,
        }
    finally:
        db.rollback()
        db.execute('SELECT pg_advisory_unlock(9072, 604)')
        db.commit()


def _notify_guard_failure(db, sample_by_mgr: dict, err_text: str, wecom_sender, cur: datetime, *, dry_run: bool) -> int:
    sent = 0
    dedup_cutoff = cur - timedelta(hours=6)
    state_hash = hashlib.sha256(err_text.encode('utf-8')).hexdigest()[:24]
    for mgr, sample in sample_by_mgr.items():
        target = _resolve_manager_exclusive_wecom_target(db, sample)
        if not target:
            continue
        dkey = f'guard_fail:{mgr}'
        prev = db.execute(
            'SELECT state_hash, sent_at FROM phase1b.alert_dedup WHERE dedup_key=%s', (dkey,)
        ).fetchone()
        db.commit()
        if prev and prev['state_hash'] == state_hash and prev['sent_at'] >= dedup_cutoff:
            continue
        content = (
            '⚠️ 捷克02仓定时自动推仓安全暂缓\n'
            f'负责人：{mgr}\n'
            f'原因：{err_text}\n'
            '处置：已触发 Fail-Closed 保护，本班次未自动推送任何订单，请检查邮件/社媒协同服务或登录订单系统人工核对。'
        )
        if not dry_run:
            try:
                wecom_sender(target, content)
                with db.transaction():
                    db.execute(
                        """INSERT INTO phase1b.alert_dedup(dedup_key, state_hash, sent_at)
                           VALUES (%s, %s, %s)
                           ON CONFLICT (dedup_key) DO UPDATE SET state_hash=excluded.state_hash, sent_at=excluded.sent_at""",
                        (dkey, state_hash, cur),
                    )
                sent += 1
            except ProviderError:
                pass
    return sent


def _dispatch_manager_summaries(
    db,
    sample_by_mgr: dict,
    enqueued_by_mgr: dict,
    adopted_by_mgr: dict,
    attention_by_mgr: dict,
    wecom_sender,
    cur: datetime,
    *,
    dry_run: bool,
) -> int:
    sent = 0
    dedup_cutoff = cur - timedelta(hours=12)
    all_mgrs = sorted(set(enqueued_by_mgr) | set(adopted_by_mgr) | set(attention_by_mgr))
    for mgr in all_mgrs:
        sample = sample_by_mgr.get(mgr)
        if not sample:
            continue
        target = _resolve_manager_exclusive_wecom_target(db, sample)
        if not target:
            continue
        enq = enqueued_by_mgr.get(mgr, [])
        adp = adopted_by_mgr.get(mgr, [])
        att = attention_by_mgr.get(mgr, [])

        fresh_att = []
        att_hashes: list[tuple[str, str]] = []
        for item in att:
            dkey = f"att:{item['order_id']}"
            shash = hashlib.sha256(f"{item['tag']}|{item['reason']}".encode('utf-8')).hexdigest()[:24]
            att_hashes.append((dkey, shash))
            prev = db.execute(
                'SELECT state_hash, sent_at FROM phase1b.alert_dedup WHERE dedup_key=%s', (dkey,)
            ).fetchone()
            if not prev or prev['state_hash'] != shash or prev['sent_at'] < dedup_cutoff:
                fresh_att.append(item)
        db.commit()

        # 若本轮既没有自动推单/认领，又没有新产生的（或满12h未处理的）异常单，则静默防骚扰
        if not enq and not adp and not fresh_att:
            continue

        ts_cn = cur.astimezone(TZ_CN).strftime('%m-%d %H:%M')
        lines = [f'📦 捷克02仓自动推仓简报（{ts_cn}）']
        if enq:
            by_dom: dict[str, list[str]] = defaultdict(list)
            for x in enq:
                by_dom[x['domain'].removeprefix('www.')].append(f"#{x['number']}")
            summary_parts = [f"{dom}({','.join(nums[:6])}{'等' + str(len(nums)) + '单' if len(nums) > 6 else ''})" for dom, nums in by_dom.items()]
            lines.append(f"✅ 已自动入队推仓：{len(enq)} 笔 — {'；'.join(summary_parts)}")
        if adp:
            lines.append(f"🔗 已自动认领远端仓单：{len(adp)} 笔")
        if att:
            lines.append(f"⚠️ 待人工核对处理：{len(att)} 笔（已自动跳过未硬推）")
            for item in att[:10]:
                dom = item['domain'].removeprefix('www.')
                lines.append(f"• {dom} #{item['number']}：{item['tag']}｜{item['reason']}")
            if len(att) > 10:
                lines.append(f"• …其余 {len(att) - 10} 笔请登录「发货管理 → 待发货」查看")

        content = '\n'.join(lines)
        if not dry_run:
            try:
                wecom_sender(target, content)
                with db.transaction():
                    for dkey, shash in att_hashes:
                        db.execute(
                            """INSERT INTO phase1b.alert_dedup(dedup_key, state_hash, sent_at)
                               VALUES (%s, %s, %s)
                               ON CONFLICT (dedup_key) DO UPDATE SET state_hash=excluded.state_hash, sent_at=excluded.sent_at""",
                            (dkey, shash, cur),
                        )
                sent += 1
            except ProviderError:
                pass
    return sent


def main() -> int:
    parser = argparse.ArgumentParser(description='香港端捷克 02 仓定时全自动推仓与企微提醒')
    parser.add_argument('--dry-run', action='store_true', help='仅预演分桶，不入队也不发企微')
    parser.add_argument('--ignore-holiday', action='store_true', help='忽略双旦快递停交静默缓冲窗')
    args = parser.parse_args()

    with store.connect() as db:
        res = run_auto_push(db, dry_run=args.dry_run, ignore_holiday=args.ignore_holiday)
    print(json.dumps(res, ensure_ascii=False))
    return 0 if res.get('status') in ('ok', 'idle', 'holiday_paused', 'busy') else 2


if __name__ == '__main__':
    sys.exit(main())
