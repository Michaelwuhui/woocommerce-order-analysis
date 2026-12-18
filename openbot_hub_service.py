#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""OpenBot 多租户接入中心核心业务服务与免 SSH 受控网关执行层。"""

from __future__ import annotations

import contextlib
import email.header
import email.utils
import imaplib
import json
import os
import re
import smtplib
import ssl
import urllib.error
import urllib.request
from datetime import datetime, timedelta, timezone
from email.mime.text import MIMEText
from typing import Any

import psycopg
import requests
from psycopg.rows import dict_row

import db_backend
from oid_utils import woo_post_id
from openbot_hub_crypto import (
    decrypt_secret,
    encrypt_secret,
    generate_api_token,
    hash_api_token,
    load_internal_token,
    make_tenant_slug,
    mask_secret,
    mask_url,
    normalize_domain,
    post_openbot_webhook,
    validate_webhook_url,
)

CFWORKS_WATCH_URL = os.getenv("OPENBOT_CFWORKS_WATCH_URL", "http://127.0.0.1:8792")
MAIL_HUB_URL = os.getenv("OPENBOT_MAIL_HUB_URL", "http://127.0.0.1:8793")
SOCIAL_HUB_URL = os.getenv("OPENBOT_SOCIAL_HUB_URL", "http://127.0.0.1:8795")
WA_BRIDGE_URL = os.getenv("OPENBOT_WA_BRIDGE_URL", "http://127.0.0.1:8794")
TG_USER_BRIDGE_URL = os.getenv("OPENBOT_TG_USER_BRIDGE_URL", "http://127.0.0.1:8796")

DEFAULT_COD_ALERT_CONFIG: dict[str, Any] = {
    "eu_new_qty": 11,
    "eu_new_amount": 650,
    "eu_old_qty": 15,
    "eu_old_amount": 900,
    "au_qty": 9,
    "au_amount": 380,
    "enable_dup_24h": True,
    "enable_blocked_check": True,
    "enable_note_keywords": True,
}

COD_PAYMENT_HINTS = ("cod", "pobran", "dobirk", "dobírk", "utanvet", "utánvét", "cash on delivery", "przy odbiorze")
DEFAULT_EVENT_TYPES = {
    "cfworks": "cfworks.event",
    "mail": "mail.inbound",
    "social": "social.inbound",
}


class HubServiceError(RuntimeError):
    def __init__(self, message: str, status_code: int = 400, code: str = "hub_error"):
        super().__init__(message)
        self.status_code = status_code
        self.code = code


@contextlib.contextmanager
def pg_conn():
    """获取独立 PostgreSQL dict_row 连接，避免影响核心 SQLite 兼容池状态。"""
    kwargs = dict(db_backend._postgres_kwargs())
    kwargs["row_factory"] = dict_row
    conn = psycopg.connect(**kwargs)
    try:
        yield conn
    finally:
        conn.close()


def _iso(val: Any) -> str | None:
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.astimezone(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")
    return str(val)


def _json_loads(raw: Any, default: Any) -> Any:
    if raw is None or raw == "":
        return default
    if isinstance(raw, (dict, list)):
        return raw
    try:
        return json.loads(raw)
    except Exception:
        return default


def _internal_http(base_url: str, method: str, path: str, payload: dict[str, Any] | None = None, timeout: float = 8.0) -> tuple[bool, int, Any]:
    url = base_url.rstrip("/") + "/" + path.lstrip("/")
    headers = {"Accept": "application/json"}
    tok = load_internal_token()
    if tok:
        headers["x-internal-token"] = tok
    data = None
    if payload is not None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, method=method.upper(), headers=headers)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", "replace")
            try:
                return True, int(resp.status), json.loads(raw) if raw else {}
            except Exception:
                return True, int(resp.status), {"raw": raw[:300]}
    except urllib.error.HTTPError as exc:
        raw = ""
        try:
            raw = exc.read().decode("utf-8", "replace")
        except Exception:
            pass
        try:
            parsed = json.loads(raw) if raw else {"error": f"HTTP {exc.code}"}
        except Exception:
            parsed = {"error": raw[:300] or f"HTTP {exc.code}"}
        return False, int(exc.code), parsed
    except Exception as exc:
        return False, 0, {"error": f"{exc.__class__.__name__}: {str(exc)[:160]}"}


def _notify_daemon_reload(service_kind: str) -> None:
    """尽力通知对应守护进程热加载，不阻断网页保存。"""
    targets = {
        "cfworks": (CFWORKS_WATCH_URL, "/reload"),
        "mail": (MAIL_HUB_URL, "/reload"),
        "social": (SOCIAL_HUB_URL, "/internal/reload"),
    }
    if service_kind in targets:
        base, path = targets[service_kind]
        _internal_http(base, "POST", path, {}, timeout=2.5)


def write_audit(cur, *, tenant_id: int | None, actor_type: str, actor_id: str, action: str, target_ref: str = "", status: str = "ok", detail: dict[str, Any] | None = None) -> None:
    cur.execute(
        """
        INSERT INTO openbot_audit_logs (tenant_id, actor_type, actor_id, action, target_ref, status, detail_json)
        VALUES (%s, %s, %s, %s, %s, %s, %s::jsonb)
        """,
        (tenant_id, actor_type, str(actor_id), action, str(target_ref)[:200], status, json.dumps(detail or {}, ensure_ascii=False)),
    )


def ensure_tenant_for_user(cur, user_id: int) -> dict[str, Any]:
    """确保用户拥有对应的 openbot_tenants 记录及 3 条 Webhook 路由骨架。"""
    cur.execute("SELECT * FROM openbot_tenants WHERE user_id = %s", (user_id,))
    row = cur.fetchone()
    if not row:
        cur.execute("SELECT id, username, name FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        if not u:
            raise HubServiceError("用户不存在", 404, "user_not_found")
        base_slug = make_tenant_slug(u["id"], u["username"])
        slug = base_slug
        cur.execute("SELECT 1 FROM openbot_tenants WHERE slug = %s", (slug,))
        if cur.fetchone():
            slug = f"{base_slug}_{u['id']}"
        display = (u["name"] or u["username"] or slug).strip()
        is_legacy = u["username"] == "admin"
        cur.execute(
            """
            INSERT INTO openbot_tenants (user_id, slug, display_name, enabled, is_legacy_owner, cod_alert_config_json)
            VALUES (%s, %s, %s, TRUE, %s, %s)
            RETURNING *
            """,
            (user_id, slug, display, is_legacy, json.dumps(DEFAULT_COD_ALERT_CONFIG)),
        )
        row = cur.fetchone()
    for ch, ev in DEFAULT_EVENT_TYPES.items():
        cur.execute(
            """
            INSERT INTO openbot_webhook_routes (tenant_id, channel, enabled, event_type)
            VALUES (%s, %s, FALSE, %s)
            ON CONFLICT (tenant_id, channel) DO NOTHING
            """,
            (row["id"], ch, ev),
        )
    return dict(row)


def _load_eligible_sites(cur, user_row: dict[str, Any], tenant_id: int) -> list[dict[str, Any]]:
    """查询该用户在 cfworks.vip 有权绑定的站点列表，并标注全局占用互斥状态。"""
    is_super = user_row["username"] == "admin"
    user_name = (user_row.get("name") or "").strip()

    cur.execute(
        """
        SELECT ts.domain, ts.tenant_id, ts.site_id, ts.market_mode, ts.brand_name, ts.from_email, ts.start_slug,
               t.display_name AS owner_name, t.slug AS owner_slug
        FROM openbot_tenant_sites ts
        JOIN openbot_tenants t ON t.id = ts.tenant_id
        """
    )
    bound_map: dict[str, dict[str, Any]] = {r["domain"]: dict(r) for r in cur.fetchall()}

    if is_super:
        cur.execute(
            "SELECT id, url, manager, country, api_status FROM sites WHERE COALESCE(api_status, '') != 'archived' ORDER BY id"
        )
        site_rows = cur.fetchall()
    else:
        cur.execute(
            """
            SELECT DISTINCT s.id, s.url, s.manager, s.country, s.api_status
            FROM sites s
            WHERE COALESCE(s.api_status, '') != 'archived'
              AND NOT EXISTS (
                  SELECT 1 FROM user_site_exclusions e WHERE e.user_id = %s AND e.site_id = s.id
              )
              AND (
                  (TRIM(COALESCE(s.manager, '')) = %s AND %s != '')
                  OR EXISTS (SELECT 1 FROM user_site_permissions p WHERE p.user_id = %s AND p.site_id = s.id)
              )
            ORDER BY s.id
            """,
            (user_row["id"], user_name, user_name, user_row["id"]),
        )
        site_rows = cur.fetchall()

    items: list[dict[str, Any]] = []
    seen_domains: set[str] = set()
    for s in site_rows:
        dom = normalize_domain(s["url"])
        if not dom or dom in seen_domains:
            continue
        seen_domains.add(dom)
        b = bound_map.get(dom)
        country = (s.get("country") or "").upper()
        default_mode = "au_online" if country == "AU" else "eu_cod"
        items.append(
            {
                "site_id": s["id"],
                "domain": dom,
                "url": s["url"],
                "manager": s.get("manager") or "",
                "country": country,
                "bound_by_me": bool(b and b["tenant_id"] == tenant_id),
                "bound_by_other": bool(b and b["tenant_id"] != tenant_id),
                "bound_owner_name": (b["owner_name"] if b else ""),
                "market_mode": (b["market_mode"] if b else default_mode),
                "brand_name": (b["brand_name"] if b else dom.split(".")[0].upper()),
                "from_email": (b["from_email"] if b else f"support@{dom}"),
                "start_slug": (b["start_slug"] if b else dom.split(".")[0]),
            }
        )

    # 补入租户已绑定但暂未出现在 sites 表中的历史旧域/新站
    for dom, b in bound_map.items():
        if b["tenant_id"] == tenant_id and dom not in seen_domains:
            items.append(
                {
                    "site_id": b["site_id"],
                    "domain": dom,
                    "url": f"https://{dom}",
                    "manager": user_name,
                    "country": "AU" if b["market_mode"] == "au_online" else "EU",
                    "bound_by_me": True,
                    "bound_by_other": False,
                    "bound_owner_name": b["owner_name"],
                    "market_mode": b["market_mode"],
                    "brand_name": b["brand_name"],
                    "from_email": b["from_email"],
                    "start_slug": b["start_slug"],
                }
            )
    return items


def get_tenant_dashboard(user_id: int) -> dict[str, Any]:
    """获取当前登录用户的完整 OpenBot 控制面视图（严禁回传任何明文密钥）。"""
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username, name, role, can_use_openbot FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        if not u:
            raise HubServiceError("用户不存在", 404)
        tenant = ensure_tenant_for_user(cur, user_id)
        conn.commit()
        tid = tenant["id"]

        sites = _load_eligible_sites(cur, dict(u), tid)

        cur.execute("SELECT * FROM openbot_webhook_routes WHERE tenant_id = %s ORDER BY channel", (tid,))
        routes = {}
        for r in cur.fetchall():
            routes[r["channel"]] = {
                "channel": r["channel"],
                "enabled": bool(r["enabled"]),
                "event_type": r["event_type"],
                "url_configured": bool(r["url_ciphertext"]),
                "url_fingerprint": r["url_fingerprint"],
                "secret_configured": bool(r["secret_ciphertext"]),
                "secret_fingerprint": r["secret_fingerprint"],
                "last_delivery_at": _iso(r["last_delivery_at"]),
                "last_delivery_status": r["last_delivery_status"],
                "last_delivery_error": r["last_delivery_error"],
                "updated_at": _iso(r["updated_at"]),
            }

        cur.execute(
            """
            SELECT id, name, token_prefix, revoked, last_used_at, last_used_ip, created_at
            FROM openbot_api_tokens
            WHERE tenant_id = %s AND revoked = FALSE
            ORDER BY created_at DESC
            """,
            (tid,),
        )
        tokens = [
            {
                "id": r["id"],
                "name": r["name"],
                "token_prefix": r["token_prefix"],
                "last_used_at": _iso(r["last_used_at"]),
                "last_used_ip": r["last_used_ip"],
                "created_at": _iso(r["created_at"]),
            }
            for r in cur.fetchall()
        ]

        cur.execute(
            """
            SELECT id, provider, email_address, display_name, imap_host, imap_port,
                   credential_fingerprint, enabled, brand_domains_json, noise_senders_json,
                   last_sync_at, last_sync_status, last_sync_error, consecutive_failures
            FROM openbot_mail_accounts
            WHERE tenant_id = %s
            ORDER BY id
            """,
            (tid,),
        )
        mail_accounts = [
            {
                "id": r["id"],
                "provider": r["provider"],
                "email_address": r["email_address"],
                "display_name": r["display_name"],
                "imap_host": r["imap_host"],
                "imap_port": r["imap_port"],
                "credential_configured": bool(r["credential_fingerprint"]),
                "credential_fingerprint": r["credential_fingerprint"],
                "enabled": bool(r["enabled"]),
                "brand_domains": _json_loads(r["brand_domains_json"], []),
                "noise_senders": _json_loads(r["noise_senders_json"], []),
                "last_sync_at": _iso(r["last_sync_at"]),
                "last_sync_status": r["last_sync_status"],
                "last_sync_error": r["last_sync_error"],
                "consecutive_failures": r["consecutive_failures"],
            }
            for r in cur.fetchall()
        ]

        cur.execute(
            """
            SELECT id, name, smtp_host, smtp_port, smtp_user, password_fingerprint,
                   domains_json, default_from_name, bcc_email, enabled, updated_at
            FROM openbot_smtp_profiles
            WHERE tenant_id = %s
            ORDER BY id
            """,
            (tid,),
        )
        smtp_profiles = [
            {
                "id": r["id"],
                "name": r["name"],
                "smtp_host": r["smtp_host"],
                "smtp_port": r["smtp_port"],
                "smtp_user": r["smtp_user"],
                "password_configured": bool(r["password_fingerprint"]),
                "password_fingerprint": r["password_fingerprint"],
                "domains": _json_loads(r["domains_json"], []),
                "default_from_name": r["default_from_name"],
                "bcc_email": r["bcc_email"],
                "enabled": bool(r["enabled"]),
                "updated_at": _iso(r["updated_at"]),
            }
            for r in cur.fetchall()
        ]

        cur.execute(
            """
            SELECT id, platform, channel_key, display_name, enabled, credential_fingerprint,
                   config_json, status, status_detail, last_connected_at, updated_at
            FROM openbot_social_channels
            WHERE tenant_id = %s
            ORDER BY platform, id
            """,
            (tid,),
        )
        social_channels = [
            {
                "id": r["id"],
                "platform": r["platform"],
                "channel_key": r["channel_key"],
                "display_name": r["display_name"],
                "enabled": bool(r["enabled"]),
                "credential_configured": bool(r["credential_fingerprint"]),
                "credential_fingerprint": r["credential_fingerprint"],
                "config": _json_loads(r["config_json"], {}),
                "status": r["status"],
                "status_detail": r["status_detail"],
                "last_connected_at": _iso(r["last_connected_at"]),
                "updated_at": _iso(r["updated_at"]),
            }
            for r in cur.fetchall()
        ]

        cur.execute(
            """
            SELECT event_id, kind, site_domain, webhook_sent, acked, attempts, last_http_status, created_at
            FROM openbot_cfworks_outbox
            WHERE tenant_id = %s
            ORDER BY created_at DESC LIMIT 20
            """,
            (tid,),
        )
        recent_outbox = [
            {
                "event_id": r["event_id"],
                "kind": r["kind"],
                "site_domain": r["site_domain"],
                "webhook_sent": bool(r["webhook_sent"]),
                "acked": bool(r["acked"]),
                "attempts": r["attempts"],
                "last_http_status": r["last_http_status"],
                "created_at": _iso(r["created_at"]),
            }
            for r in cur.fetchall()
        ]

        cur.execute(
            """
            SELECT id, actor_type, actor_id, action, target_ref, status, detail_json, created_at
            FROM openbot_audit_logs
            WHERE tenant_id = %s
            ORDER BY created_at DESC LIMIT 30
            """,
            (tid,),
        )
        recent_audits = [
            {
                "id": r["id"],
                "actor_type": r["actor_type"],
                "actor_id": r["actor_id"],
                "action": r["action"],
                "target_ref": r["target_ref"],
                "status": r["status"],
                "detail": r["detail_json"] or {},
                "created_at": _iso(r["created_at"]),
            }
            for r in cur.fetchall()
        ]

    # 实时探活底层守护服务状态（快速超时，不影响页面打开）
    wa_ok, _, wa_status = _internal_http(WA_BRIDGE_URL, "GET", f"/tenants/{tenant['slug']}/status", timeout=2.5)
    tg_user_ok, _, tg_user_status = _internal_http(TG_USER_BRIDGE_URL, "GET", f"/tenants/{tenant['slug']}/status", timeout=2.5)
    cfw_ok, _, cfw_health = _internal_http(CFWORKS_WATCH_URL, "GET", "/health", timeout=2.0)
    mail_ok, _, mail_health = _internal_http(MAIL_HUB_URL, "GET", "/health", timeout=2.0)
    soc_ok, _, soc_health = _internal_http(SOCIAL_HUB_URL, "GET", "/health", timeout=2.0)

    cod_cfg = dict(DEFAULT_COD_ALERT_CONFIG)
    cod_cfg.update(_json_loads(tenant.get("cod_alert_config_json"), {}))

    return {
        "ok": True,
        "user": {
            "id": u["id"],
            "username": u["username"],
            "name": u["name"] or u["username"],
            "is_super_admin": u["username"] == "admin",
        },
        "tenant": {
            "id": tid,
            "slug": tenant["slug"],
            "display_name": tenant["display_name"],
            "enabled": bool(tenant["enabled"]),
            "is_legacy_owner": bool(tenant["is_legacy_owner"]),
            "allow_mail_send": bool(tenant["allow_mail_send"]),
            "allow_order_cancel_cod": bool(tenant["allow_order_cancel_cod"]),
            "allow_order_cancel_paid": bool(tenant["allow_order_cancel_paid"]),
            "allow_order_note": bool(tenant["allow_order_note"]),
            "allow_order_flavor_change": bool(tenant["allow_order_flavor_change"]),
            "allow_social_send": bool(tenant["allow_social_send"]),
            "subscribe_shared_stock": bool(tenant["subscribe_shared_stock"]),
            "cod_alert_config": cod_cfg,
            "admin_tg_chat_id": tenant["admin_tg_chat_id"],
            "mirror_mode": tenant["mirror_mode"],
        },
        "sites": sites,
        "webhooks": routes,
        "tokens": tokens,
        "mail_accounts": mail_accounts,
        "smtp_profiles": smtp_profiles,
        "social_channels": social_channels,
        "recent_outbox": recent_outbox,
        "recent_audits": recent_audits,
        "daemons": {
            "cfworks_watch": {"online": cfw_ok, "detail": cfw_health if cfw_ok else {}},
            "mail_hub": {"online": mail_ok, "detail": mail_health if mail_ok else {}},
            "social_hub": {"online": soc_ok, "detail": soc_health if soc_ok else {}},
            "wa_bridge": {"online": wa_ok, "detail": wa_status if wa_ok else {}},
            "tg_user_bridge": {"online": tg_user_ok, "detail": tg_user_status if tg_user_ok else {}},
        },
    }


def save_tenant_sites(user_id: int, site_items: list[dict[str, Any]]) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username, name FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        if not u:
            raise HubServiceError("用户不存在", 404)
        tenant = ensure_tenant_for_user(cur, user_id)
        tid = tenant["id"]

        eligible = _load_eligible_sites(cur, dict(u), tid)
        eligible_map = {x["domain"]: x for x in eligible}

        clean_rows: list[dict[str, Any]] = []
        seen: set[str] = set()
        for item in site_items:
            dom = normalize_domain(item.get("domain") or "")
            if not dom or dom in seen:
                continue
            seen.add(dom)
            if dom not in eligible_map and u["username"] != "admin":
                raise HubServiceError(f"站点 {dom} 不在您的负责/授权范围内，禁止绑定", 403, "site_forbidden")
            if dom in eligible_map and eligible_map[dom]["bound_by_other"]:
                raise HubServiceError(
                    f"站点 {dom} 已被 {eligible_map[dom]['bound_owner_name']} 绑定，禁止重复占用",
                    409,
                    "site_conflict",
                )
            mode = str(item.get("market_mode") or (eligible_map[dom]["market_mode"] if dom in eligible_map else "eu_cod")).strip()
            if mode not in {"eu_cod", "au_online"}:
                mode = "eu_cod"
            clean_rows.append(
                {
                    "site_id": eligible_map[dom]["site_id"] if dom in eligible_map else None,
                    "domain": dom,
                    "market_mode": mode,
                    "brand_name": str(item.get("brand_name") or dom.split(".")[0].upper()).strip()[:80],
                    "from_email": str(item.get("from_email") or f"support@{dom}").strip().lower()[:120],
                    "start_slug": re.sub(r"[^a-z0-9_-]+", "", str(item.get("start_slug") or dom.split(".")[0]).lower())[:32],
                }
            )

        # 二次数据库唯一性检查（防并发抢绑）
        if clean_rows:
            cur.execute(
                "SELECT domain, tenant_id FROM openbot_tenant_sites WHERE domain = ANY(%s) AND tenant_id != %s",
                ([r["domain"] for r in clean_rows], tid),
            )
            conflict = cur.fetchone()
            if conflict:
                raise HubServiceError(f"站点 {conflict['domain']} 已被其他租户占用", 409, "site_conflict")

        cur.execute("DELETE FROM openbot_tenant_sites WHERE tenant_id = %s", (tid,))
        for r in clean_rows:
            cur.execute(
                """
                INSERT INTO openbot_tenant_sites (tenant_id, site_id, domain, market_mode, brand_name, from_email, start_slug)
                VALUES (%s, %s, %s, %s, %s, %s, %s)
                """,
                (tid, r["site_id"], r["domain"], r["market_mode"], r["brand_name"], r["from_email"], r["start_slug"]),
            )
        write_audit(
            cur,
            tenant_id=tid,
            actor_type="web_user",
            actor_id=u["username"],
            action="config.sites_update",
            target_ref=f"{len(clean_rows)} sites",
            detail={"domains": [r["domain"] for r in clean_rows]},
        )
        conn.commit()

    _notify_daemon_reload("cfworks")
    _notify_daemon_reload("social")
    return {"ok": True, "bound_count": len(clean_rows)}


def save_webhook_route(user_id: int, channel: str, data: dict[str, Any]) -> dict[str, Any]:
    if channel not in DEFAULT_EVENT_TYPES:
        raise HubServiceError("不支持的 Webhook 通道", 400)
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        tid = tenant["id"]

        cur.execute("SELECT * FROM openbot_webhook_routes WHERE tenant_id = %s AND channel = %s", (tid, channel))
        existing = cur.fetchone() or {}

        enabled = bool(data.get("enabled", existing.get("enabled", False)))
        event_type = str(data.get("event_type") or existing.get("event_type") or DEFAULT_EVENT_TYPES[channel]).strip()[:80]
        raw_url = str(data.get("url") or "").strip()
        raw_secret = str(data.get("secret") or "").strip()

        url_ct = existing.get("url_ciphertext") or ""
        url_fp = existing.get("url_fingerprint") or ""
        if raw_url:
            validated = validate_webhook_url(raw_url)
            url_ct = encrypt_secret(validated)
            url_fp = mask_url(validated)

        sec_ct = existing.get("secret_ciphertext") or ""
        sec_fp = existing.get("secret_fingerprint") or ""
        if raw_secret:
            if len(raw_secret) < 8:
                raise HubServiceError("Webhook Secret 长度过短（至少 8 位，通常以 whsec_ 开头）", 400)
            sec_ct = encrypt_secret(raw_secret)
            sec_fp = mask_secret(raw_secret)

        if enabled and (not url_ct or not sec_ct):
            if not tenant.get("is_legacy_owner"):
                raise HubServiceError("启用 Webhook 前必须同时填写 Webhook URL 与 Secret", 400)

        cur.execute(
            """
            UPDATE openbot_webhook_routes
            SET enabled = %s, event_type = %s,
                url_ciphertext = %s, url_fingerprint = %s,
                secret_ciphertext = %s, secret_fingerprint = %s,
                updated_at = NOW()
            WHERE tenant_id = %s AND channel = %s
            """,
            (enabled, event_type, url_ct, url_fp, sec_ct, sec_fp, tid, channel),
        )

        if channel == "cfworks":
            sub_stock = bool(data.get("subscribe_shared_stock", tenant["subscribe_shared_stock"]))
            cod_cfg = dict(DEFAULT_COD_ALERT_CONFIG)
            cod_cfg.update(_json_loads(tenant.get("cod_alert_config_json"), {}))
            if isinstance(data.get("cod_alert_config"), dict):
                for k in ("eu_new_qty", "eu_new_amount", "eu_old_qty", "eu_old_amount", "au_qty", "au_amount"):
                    if k in data["cod_alert_config"]:
                        cod_cfg[k] = max(1, int(data["cod_alert_config"][k]))
                for k in ("enable_dup_24h", "enable_blocked_check", "enable_note_keywords"):
                    if k in data["cod_alert_config"]:
                        cod_cfg[k] = bool(data["cod_alert_config"][k])
            cur.execute(
                """
                UPDATE openbot_tenants
                SET subscribe_shared_stock = %s, cod_alert_config_json = %s, updated_at = NOW()
                WHERE id = %s
                """,
                (sub_stock, json.dumps(cod_cfg), tid),
            )

        write_audit(
            cur,
            tenant_id=tid,
            actor_type="web_user",
            actor_id=u["username"],
            action=f"config.webhook_{channel}",
            target_ref=event_type,
            detail={"enabled": enabled, "url_updated": bool(raw_url), "secret_updated": bool(raw_secret)},
        )
        conn.commit()

    _notify_daemon_reload(channel)
    return {"ok": True, "channel": channel, "enabled": enabled, "url_fingerprint": url_fp, "secret_fingerprint": sec_fp}


def test_webhook_route(user_id: int, channel: str) -> dict[str, Any]:
    if channel not in DEFAULT_EVENT_TYPES:
        raise HubServiceError("不支持的 Webhook 通道", 400)
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        tid = tenant["id"]
        cur.execute("SELECT * FROM openbot_webhook_routes WHERE tenant_id = %s AND channel = %s", (tid, channel))
        route = cur.fetchone()
        if not route or not route["url_ciphertext"] or not route["secret_ciphertext"]:
            raise HubServiceError("请先保存 Webhook URL 和 Secret 后再发测试包", 400)
        url = decrypt_secret(route["url_ciphertext"])
        secret = decrypt_secret(route["secret_ciphertext"])
        event_type = route["event_type"] or DEFAULT_EVENT_TYPES[channel]

        code, desc, did = post_openbot_webhook(
            url=url,
            secret=secret,
            event_type=event_type,
            data={
                "kind": "ping_test",
                "channel": channel,
                "tenant": tenant["slug"],
                "message": f"来自 cfworks.vip OpenBot 接入中心的 {channel} 通道连通性自检包，无需人工处理。",
            },
        )
        ok = 200 <= code < 300
        cur.execute(
            """
            UPDATE openbot_webhook_routes
            SET last_delivery_at = NOW(), last_delivery_status = %s,
                last_delivery_error = %s, updated_at = NOW()
            WHERE id = %s
            """,
            (code, "" if ok else desc[:300], route["id"]),
        )
        write_audit(
            cur,
            tenant_id=tid,
            actor_type="web_user",
            actor_id=u["username"],
            action=f"webhook.test_{channel}",
            target_ref=did,
            status="ok" if ok else "error",
            detail={"http_status": code, "desc": desc[:160]},
        )
        conn.commit()
    return {"ok": ok, "http_status": code, "desc": desc, "delivery_id": did}


def create_api_token(user_id: int, name: str = "OpenBot桌面端") -> dict[str, Any]:
    raw, prefix, digest = generate_api_token()
    clean_name = str(name or "OpenBot桌面端").strip()[:60] or "OpenBot桌面端"
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        tid = tenant["id"]
        cur.execute(
            """
            INSERT INTO openbot_api_tokens (tenant_id, name, token_prefix, token_hash)
            VALUES (%s, %s, %s, %s)
            RETURNING id, created_at
            """,
            (tid, clean_name, prefix, digest),
        )
        row = cur.fetchone()
        write_audit(
            cur,
            tenant_id=tid,
            actor_type="web_user",
            actor_id=u["username"],
            action="token.create",
            target_ref=prefix,
            detail={"name": clean_name},
        )
        conn.commit()
    return {
        "ok": True,
        "id": row["id"],
        "name": clean_name,
        "token_prefix": prefix,
        "token": raw,  # 仅在创建瞬间返回一次明文
        "created_at": _iso(row["created_at"]),
    }


def revoke_api_token(user_id: int, token_id: int) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        tid = tenant["id"]
        cur.execute(
            "UPDATE openbot_api_tokens SET revoked = TRUE WHERE id = %s AND tenant_id = %s RETURNING token_prefix",
            (token_id, tid),
        )
        row = cur.fetchone()
        if not row:
            raise HubServiceError("Token 不存在或无权吊销", 404)
        write_audit(
            cur,
            tenant_id=tid,
            actor_type="web_user",
            actor_id=u["username"],
            action="token.revoke",
            target_ref=row["token_prefix"],
        )
        conn.commit()
    return {"ok": True}


def authenticate_bearer_token(auth_header: str, client_ip: str = "") -> dict[str, Any]:
    """校验免 SSH 客户端 Bearer Token，返回严格绑定租户上下文与白名单域名集合。"""
    hdr = str(auth_header or "").strip()
    if not hdr.lower().startswith("bearer "):
        raise HubServiceError("缺少 Authorization: Bearer 凭据", 401, "missing_token")
    raw = hdr[7:].strip()
    if not raw.startswith("obk_live_"):
        raise HubServiceError("Token 格式无效", 401, "invalid_token")
    digest = hash_api_token(raw)

    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute(
            """
            SELECT tk.id AS token_id, tk.token_prefix,
                   t.*, u.username, u.name AS user_name, u.can_use_openbot
            FROM openbot_api_tokens tk
            JOIN openbot_tenants t ON t.id = tk.tenant_id
            JOIN users u ON u.id = t.user_id
            WHERE tk.token_hash = %s AND tk.revoked = FALSE
            """,
            (digest,),
        )
        row = cur.fetchone()
        if not row:
            raise HubServiceError("Token 无效或已吊销", 401, "invalid_token")
        if not row["enabled"] or (row["username"] != "admin" and not row["can_use_openbot"]):
            raise HubServiceError("该账号的 OpenBot 接入权限已被停用", 403, "tenant_disabled")

        cur.execute(
            "UPDATE openbot_api_tokens SET last_used_at = NOW(), last_used_ip = %s WHERE id = %s",
            (str(client_ip or "")[:64], row["token_id"]),
        )
        cur.execute("SELECT domain, site_id, market_mode, brand_name, from_email, start_slug FROM openbot_tenant_sites WHERE tenant_id = %s", (row["id"],))
        site_rows = [dict(r) for r in cur.fetchall()]
        conn.commit()

    ctx = dict(row)
    ctx["bound_sites"] = site_rows
    ctx["bound_domains"] = {r["domain"] for r in site_rows}
    return ctx


# ======================== 邮件账号与 Brevo SMTP 管理 ========================

def save_mail_account(user_id: int, data: dict[str, Any]) -> dict[str, Any]:
    email_addr = str(data.get("email_address") or "").strip().lower()
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email_addr):
        raise HubServiceError("请输入有效的 Gmail 邮箱地址", 400)
    app_pwd = re.sub(r"\s+", "", str(data.get("app_password") or "").strip())
    imap_host = str(data.get("imap_host") or "imap.gmail.com").strip().lower()
    imap_port = int(data.get("imap_port") or 993)
    if imap_host in {"localhost", "127.0.0.1", "0.0.0.0"} or imap_host.startswith("10.") or imap_host.startswith("192.168."):
        raise HubServiceError("IMAP 主机地址不合法", 400)
    display_name = str(data.get("display_name") or email_addr).strip()[:100]
    enabled = bool(data.get("enabled", True))
    brand_domains = [normalize_domain(x) for x in (data.get("brand_domains") or []) if normalize_domain(x)]
    noise_senders = [str(x).strip().lower() for x in (data.get("noise_senders") or []) if str(x).strip()]

    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        tid = tenant["id"]

        cur.execute("SELECT id, tenant_id, credential_ciphertext, credential_fingerprint FROM openbot_mail_accounts WHERE email_address = %s", (email_addr,))
        existing = cur.fetchone()
        if existing and existing["tenant_id"] != tid:
            raise HubServiceError("该邮箱已被其他同事绑定，禁止跨租户共用", 409)

        if existing:
            cred_ct = existing["credential_ciphertext"]
            cred_fp = existing["credential_fingerprint"]
            if app_pwd:
                cred_ct = encrypt_secret(json.dumps({"app_password": app_pwd}))
                cred_fp = mask_secret(app_pwd)
            cur.execute(
                """
                UPDATE openbot_mail_accounts
                SET display_name = %s, imap_host = %s, imap_port = %s,
                    credential_ciphertext = %s, credential_fingerprint = %s,
                    enabled = %s, brand_domains_json = %s, noise_senders_json = %s,
                    updated_at = NOW()
                WHERE id = %s
                RETURNING id
                """,
                (display_name, imap_host, imap_port, cred_ct, cred_fp, enabled, json.dumps(brand_domains), json.dumps(noise_senders), existing["id"]),
            )
            acc_id = cur.fetchone()["id"]
        else:
            if not app_pwd:
                raise HubServiceError("首次绑定 Gmail 必须填写 16 位应用专用密码", 400)
            cred_ct = encrypt_secret(json.dumps({"app_password": app_pwd}))
            cred_fp = mask_secret(app_pwd)
            cur.execute(
                """
                INSERT INTO openbot_mail_accounts
                    (tenant_id, provider, email_address, display_name, imap_host, imap_port,
                     credential_ciphertext, credential_fingerprint, enabled, brand_domains_json, noise_senders_json)
                VALUES (%s, 'gmail_imap', %s, %s, %s, %s, %s, %s, %s, %s, %s)
                RETURNING id
                """,
                (tid, email_addr, display_name, imap_host, imap_port, cred_ct, cred_fp, enabled, json.dumps(brand_domains), json.dumps(noise_senders)),
            )
            acc_id = cur.fetchone()["id"]

        write_audit(
            cur,
            tenant_id=tid,
            actor_type="web_user",
            actor_id=u["username"],
            action="config.mail_account_save",
            target_ref=email_addr,
            detail={"enabled": enabled, "imap_host": imap_host, "pwd_updated": bool(app_pwd)},
        )
        conn.commit()

    _notify_daemon_reload("mail")
    return {"ok": True, "id": acc_id, "email_address": email_addr}


def delete_mail_account(user_id: int, account_id: int) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        cur.execute("DELETE FROM openbot_mail_accounts WHERE id = %s AND tenant_id = %s RETURNING email_address", (account_id, tenant["id"]))
        row = cur.fetchone()
        if not row:
            raise HubServiceError("邮箱不存在或无权删除", 404)
        write_audit(cur, tenant_id=tenant["id"], actor_type="web_user", actor_id=u["username"], action="config.mail_account_delete", target_ref=row["email_address"])
        conn.commit()
    _notify_daemon_reload("mail")
    return {"ok": True}


def test_mail_account_imap(user_id: int, account_id: int) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        tenant = ensure_tenant_for_user(cur, user_id)
        cur.execute("SELECT * FROM openbot_mail_accounts WHERE id = %s AND tenant_id = %s", (account_id, tenant["id"]))
        acc = cur.fetchone()
        if not acc:
            raise HubServiceError("邮箱不存在", 404)
        cred = json.loads(decrypt_secret(acc["credential_ciphertext"]) or "{}")
        pwd = cred.get("app_password") or ""
        if not pwd:
            raise HubServiceError("未配置应用专用密码", 400)

    try:
        ctx = ssl.create_default_context()
        with imaplib.IMAP4_SSL(acc["imap_host"], int(acc["imap_port"] or 993), ssl_context=ctx, timeout=15) as imap:
            imap.login(acc["email_address"], pwd)
            st, data = imap.select("INBOX", readonly=True)
            msg_count = int(data[0].decode()) if st == "OK" and data and data[0] else 0
            imap.logout()
        return {"ok": True, "email_address": acc["email_address"], "inbox_count": msg_count, "message": f"IMAP 只读登录成功，收件箱当前 {msg_count} 封邮件"}
    except Exception as exc:
        return {"ok": False, "email_address": acc["email_address"], "error": f"IMAP 登录失败: {str(exc)[:200]}"}


def sync_mail_account_now(user_id: int, account_id: int) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        tenant = ensure_tenant_for_user(cur, user_id)
        cur.execute("SELECT id FROM openbot_mail_accounts WHERE id = %s AND tenant_id = %s", (account_id, tenant["id"]))
        if not cur.fetchone():
            raise HubServiceError("邮箱不存在", 404)
    ok, code, res = _internal_http(MAIL_HUB_URL, "POST", "/sync-now", {"tenant_id": tenant["id"], "account_id": account_id}, timeout=35.0)
    if not ok:
        return {"ok": False, "http_status": code, "error": res.get("error", "邮件守护服务暂不可用")}
    return {"ok": True, "result": res}


def save_smtp_profile(user_id: int, data: dict[str, Any]) -> dict[str, Any]:
    name = re.sub(r"[^a-zA-Z0-9_-]+", "_", str(data.get("name") or "default").strip())[:40] or "default"
    smtp_host = str(data.get("smtp_host") or "smtp-relay.brevo.com").strip().lower()
    smtp_port = int(data.get("smtp_port") or 587)
    smtp_user = str(data.get("smtp_user") or "").strip()
    smtp_pass = str(data.get("smtp_password") or "").strip()
    if not smtp_user:
        raise HubServiceError("请填写 Brevo / SMTP 登录账号", 400)
    if smtp_host in {"localhost", "127.0.0.1", "0.0.0.0"} or smtp_host.startswith("10.") or smtp_host.startswith("192.168."):
        raise HubServiceError("SMTP 主机地址不合法", 400)
    domains = [normalize_domain(x) for x in (data.get("domains") or []) if normalize_domain(x)]
    default_from_name = str(data.get("default_from_name") or "").strip()[:80]
    bcc_email = str(data.get("bcc_email") or "").strip().lower()[:120]
    enabled = bool(data.get("enabled", True))

    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        tid = tenant["id"]

        cur.execute("SELECT * FROM openbot_smtp_profiles WHERE tenant_id = %s AND name = %s", (tid, name))
        existing = cur.fetchone()
        if existing:
            pw_ct = existing["password_ciphertext"]
            pw_fp = existing["password_fingerprint"]
            if smtp_pass:
                pw_ct = encrypt_secret(smtp_pass)
                pw_fp = mask_secret(smtp_pass)
            cur.execute(
                """
                UPDATE openbot_smtp_profiles
                SET smtp_host = %s, smtp_port = %s, smtp_user = %s,
                    password_ciphertext = %s, password_fingerprint = %s,
                    domains_json = %s, default_from_name = %s, bcc_email = %s,
                    enabled = %s, updated_at = NOW()
                WHERE id = %s RETURNING id
                """,
                (smtp_host, smtp_port, smtp_user, pw_ct, pw_fp, json.dumps(domains), default_from_name, bcc_email, enabled, existing["id"]),
            )
            pid = cur.fetchone()["id"]
        else:
            if not smtp_pass:
                raise HubServiceError("首次新建发信通道必须填写 SMTP 密钥/密码", 400)
            pw_ct = encrypt_secret(smtp_pass)
            pw_fp = mask_secret(smtp_pass)
            cur.execute(
                """
                INSERT INTO openbot_smtp_profiles
                    (tenant_id, name, smtp_host, smtp_port, smtp_user, password_ciphertext, password_fingerprint,
                     domains_json, default_from_name, bcc_email, enabled)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                RETURNING id
                """,
                (tid, name, smtp_host, smtp_port, smtp_user, pw_ct, pw_fp, json.dumps(domains), default_from_name, bcc_email, enabled),
            )
            pid = cur.fetchone()["id"]
        write_audit(cur, tenant_id=tid, actor_type="web_user", actor_id=u["username"], action="config.smtp_save", target_ref=name, detail={"smtp_host": smtp_host, "domains": domains})
        conn.commit()
    return {"ok": True, "id": pid, "name": name}


def delete_smtp_profile(user_id: int, profile_id: int) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        cur.execute("DELETE FROM openbot_smtp_profiles WHERE id = %s AND tenant_id = %s RETURNING name", (profile_id, tenant["id"]))
        row = cur.fetchone()
        if not row:
            raise HubServiceError("发信配置不存在", 404)
        write_audit(cur, tenant_id=tenant["id"], actor_type="web_user", actor_id=u["username"], action="config.smtp_delete", target_ref=row["name"])
        conn.commit()
    return {"ok": True}


def test_smtp_profile(user_id: int, profile_id: int) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        tenant = ensure_tenant_for_user(cur, user_id)
        cur.execute("SELECT * FROM openbot_smtp_profiles WHERE id = %s AND tenant_id = %s", (profile_id, tenant["id"]))
        prof = cur.fetchone()
        if not prof:
            raise HubServiceError("发信配置不存在", 404)
        pwd = decrypt_secret(prof["password_ciphertext"])
    try:
        port = int(prof["smtp_port"] or 587)
        if port == 465:
            with smtplib.SMTP_SSL(prof["smtp_host"], port, timeout=15) as server:
                server.login(prof["smtp_user"], pwd)
        else:
            with smtplib.SMTP(prof["smtp_host"], port, timeout=15) as server:
                server.ehlo()
                server.starttls(context=ssl.create_default_context())
                server.ehlo()
                server.login(prof["smtp_user"], pwd)
        return {"ok": True, "message": f"SMTP 认证握手成功（{prof['smtp_host']}:{port}）"}
    except Exception as exc:
        return {"ok": False, "error": f"SMTP 认证失败: {str(exc)[:200]}"}


# ======================== 社媒通道管理（TG Bot / WA 扫码 / TG 个人号） ========================

def save_social_settings(user_id: int, data: dict[str, Any]) -> dict[str, Any]:
    chat_id = str(data.get("admin_tg_chat_id") or "").strip()
    if chat_id and not re.fullmatch(r"-?\d{5,20}", chat_id):
        raise HubServiceError("管理员 Telegram Chat ID 必须为数字", 400)
    mirror_mode = str(data.get("mirror_mode") or "dm").strip()
    if mirror_mode not in {"dm", "off"}:
        mirror_mode = "dm"
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        cur.execute(
            "UPDATE openbot_tenants SET admin_tg_chat_id = %s, mirror_mode = %s, updated_at = NOW() WHERE id = %s",
            (chat_id, mirror_mode, tenant["id"]),
        )
        write_audit(cur, tenant_id=tenant["id"], actor_type="web_user", actor_id=u["username"], action="config.social_settings", target_ref=chat_id, detail={"mirror_mode": mirror_mode})
        conn.commit()
    _notify_daemon_reload("social")
    return {"ok": True}


def save_tg_bot_channel(user_id: int, data: dict[str, Any]) -> dict[str, Any]:
    channel_key = re.sub(r"[^a-zA-Z0-9_-]+", "_", str(data.get("channel_key") or "main_bot").strip())[:32] or "main_bot"
    bot_token = str(data.get("bot_token") or "").strip()
    enabled = bool(data.get("enabled", True))
    start_map = data.get("start_map") if isinstance(data.get("start_map"), dict) else {}
    skip_peers = [str(x).strip() for x in (data.get("skip_peers") or []) if str(x).strip()]

    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        tid = tenant["id"]

        cur.execute(
            "SELECT * FROM openbot_social_channels WHERE tenant_id = %s AND platform = 'telegram_bot' AND channel_key = %s",
            (tid, channel_key),
        )
        existing = cur.fetchone()
        cfg = _json_loads(existing["config_json"], {}) if existing else {}
        cred_ct = existing["credential_ciphertext"] if existing else ""
        cred_fp = existing["credential_fingerprint"] if existing else ""
        display_name = existing["display_name"] if existing else channel_key
        status = existing["status"] if existing else "disconnected"
        status_detail = existing["status_detail"] if existing else ""

        if bot_token:
            # 实时调用 Telegram getMe 校验 Token 合法性，并安全清理旧 Webhook
            try:
                r = requests.get(f"https://api.telegram.org/bot{bot_token}/getMe", timeout=12)
                j = r.json()
                if not j.get("ok"):
                    raise HubServiceError(f"Telegram Bot Token 无效: {j.get('description', 'getMe 失败')}", 400)
                me = j["result"]
                cfg["bot_id"] = me.get("id")
                cfg["username"] = me.get("username") or ""
                display_name = f"@{me.get('username')}" if me.get("username") else str(me.get("first_name") or channel_key)
                # 自动摘除旧 Webhook 以便香港网关长轮询接管
                requests.get(f"https://api.telegram.org/bot{bot_token}/deleteWebhook?drop_pending_updates=false", timeout=10)
            except HubServiceError:
                raise
            except Exception as exc:
                raise HubServiceError(f"校验 Telegram Bot Token 失败: {str(exc)[:160]}", 400) from exc
            cred_ct = encrypt_secret(bot_token)
            cred_fp = mask_secret(bot_token)
            status = "connected" if enabled else "disconnected"
            status_detail = f"已校验 {display_name}"
        elif not existing:
            raise HubServiceError("首次添加 Telegram Bot 必须填写 Bot Token", 400)

        cfg["start_map"] = {str(k).strip().lower(): normalize_domain(v) for k, v in start_map.items() if str(k).strip() and normalize_domain(v)}
        cfg["skip_peers"] = skip_peers

        if existing:
            cur.execute(
                """
                UPDATE openbot_social_channels
                SET display_name = %s, enabled = %s, credential_ciphertext = %s, credential_fingerprint = %s,
                    config_json = %s, status = %s, status_detail = %s, updated_at = NOW()
                WHERE id = %s RETURNING id
                """,
                (display_name, enabled, cred_ct, cred_fp, json.dumps(cfg, ensure_ascii=False), status, status_detail, existing["id"]),
            )
            cid = cur.fetchone()["id"]
        else:
            cur.execute(
                """
                INSERT INTO openbot_social_channels
                    (tenant_id, platform, channel_key, display_name, enabled, credential_ciphertext,
                     credential_fingerprint, config_json, status, status_detail)
                VALUES (%s, 'telegram_bot', %s, %s, %s, %s, %s, %s, %s, %s)
                RETURNING id
                """,
                (tid, channel_key, display_name, enabled, cred_ct, cred_fp, json.dumps(cfg, ensure_ascii=False), status, status_detail),
            )
            cid = cur.fetchone()["id"]
        write_audit(cur, tenant_id=tid, actor_type="web_user", actor_id=u["username"], action="config.tg_bot_save", target_ref=display_name, detail={"enabled": enabled})
        conn.commit()

    _notify_daemon_reload("social")
    return {"ok": True, "id": cid, "display_name": display_name, "username": cfg.get("username", "")}


def delete_social_channel(user_id: int, channel_id: int) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        cur.execute("DELETE FROM openbot_social_channels WHERE id = %s AND tenant_id = %s RETURNING display_name, platform", (channel_id, tenant["id"]))
        row = cur.fetchone()
        if not row:
            raise HubServiceError("社媒通道不存在", 404)
        write_audit(cur, tenant_id=tenant["id"], actor_type="web_user", actor_id=u["username"], action="config.social_channel_delete", target_ref=f"{row['platform']}:{row['display_name']}")
        conn.commit()
    _notify_daemon_reload("social")
    return {"ok": True}


def wa_bridge_action(user_id: int, action: str, payload: dict[str, Any] | None = None) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        slug = tenant["slug"]
        tid = tenant["id"]
        # 确保存在 whatsapp_bridge 登记行
        cur.execute(
            """
            INSERT INTO openbot_social_channels (tenant_id, platform, channel_key, display_name, enabled, status)
            VALUES (%s, 'whatsapp_bridge', 'wa_main', 'WhatsApp 扫码桥接', TRUE, 'disconnected')
            ON CONFLICT (tenant_id, platform, channel_key) DO NOTHING
            """,
            (tid,),
        )
        conn.commit()

    if action == "status":
        ok, code, res = _internal_http(WA_BRIDGE_URL, "GET", f"/tenants/{slug}/status", timeout=8.0)
    elif action == "qr":
        ok, code, res = _internal_http(WA_BRIDGE_URL, "POST", f"/tenants/{slug}/qr", {"tenant_id": tid, "admin_tg_chat_id": tenant["admin_tg_chat_id"]}, timeout=20.0)
    elif action == "logout":
        ok, code, res = _internal_http(WA_BRIDGE_URL, "POST", f"/tenants/{slug}/logout", {}, timeout=12.0)
    else:
        raise HubServiceError("不支持的 WA 动作", 400)

    if not ok:
        return {"ok": False, "http_status": code, "error": res.get("error", "WhatsApp 桥接服务未就绪")}

    # 回写最新在线状态到 DB
    st = "connected" if res.get("connected") else ("qr_ready" if res.get("qr_data_url") or res.get("qr_pending") else "disconnected")
    detail = str(res.get("me") or res.get("last_disconnect_reason") or st)[:160]
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute(
            """
            UPDATE openbot_social_channels
            SET status = %s, status_detail = %s,
                last_connected_at = CASE WHEN %s = 'connected' THEN NOW() ELSE last_connected_at END,
                updated_at = NOW()
            WHERE tenant_id = %s AND platform = 'whatsapp_bridge' AND channel_key = 'wa_main'
            """,
            (st, detail, st, tid),
        )
        if action in {"qr", "logout"}:
            write_audit(cur, tenant_id=tid, actor_type="web_user", actor_id=u["username"], action=f"social.wa_{action}", target_ref=slug, detail={"status": st})
        conn.commit()
    return {"ok": True, **res}


def tg_user_bridge_action(user_id: int, action: str, payload: dict[str, Any] | None = None) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username FROM users WHERE id = %s", (user_id,))
        u = cur.fetchone()
        tenant = ensure_tenant_for_user(cur, user_id)
        slug = tenant["slug"]
        tid = tenant["id"]
        body = dict(payload or {})
        body["tenant_id"] = tid

        if action == "config":
            api_id = str(body.get("api_id") or "").strip()
            api_hash = str(body.get("api_hash") or "").strip()
            if not api_id.isdigit() or len(api_hash) < 16:
                raise HubServiceError("请填写正确的 Telegram api_id（纯数字）与 api_hash", 400)
            cred_ct = encrypt_secret(json.dumps({"api_id": int(api_id), "api_hash": api_hash}))
            cred_fp = f"{api_id}:{mask_secret(api_hash)}"
            cur.execute(
                """
                INSERT INTO openbot_social_channels (tenant_id, platform, channel_key, display_name, enabled, credential_ciphertext, credential_fingerprint, status)
                VALUES (%s, 'telegram_user', 'tg_personal', 'Telegram 个人号桥接', TRUE, %s, %s, 'disconnected')
                ON CONFLICT (tenant_id, platform, channel_key) DO UPDATE
                SET credential_ciphertext = EXCLUDED.credential_ciphertext,
                    credential_fingerprint = EXCLUDED.credential_fingerprint,
                    enabled = TRUE, updated_at = NOW()
                """,
                (tid, cred_ct, cred_fp),
            )
            write_audit(cur, tenant_id=tid, actor_type="web_user", actor_id=u["username"], action="social.tg_user_config", target_ref=slug)
            conn.commit()

    endpoint_map = {
        "status": ("GET", f"/tenants/{slug}/status"),
        "config": ("POST", f"/tenants/{slug}/config"),
        "qr": ("POST", f"/tenants/{slug}/qr"),
        "code": ("POST", f"/tenants/{slug}/send-code"),
        "verify": ("POST", f"/tenants/{slug}/verify-code"),
        "logout": ("POST", f"/tenants/{slug}/logout"),
    }
    if action not in endpoint_map:
        raise HubServiceError("不支持的 Telegram 个人号动作", 400)
    method, path = endpoint_map[action]
    ok, code, res = _internal_http(TG_USER_BRIDGE_URL, method, path, None if method == "GET" else body, timeout=20.0)
    if not ok:
        return {"ok": False, "http_status": code, "error": res.get("error", "Telegram 个人号桥接暂不可用")}
    return {"ok": True, **res}


# ======================== 超级管理员全局总控台 ========================

def get_admin_overview() -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute(
            """
            SELECT u.id, u.username, u.name, u.role, u.can_use_openbot,
                   (SELECT count(*) FROM sites s WHERE TRIM(COALESCE(s.manager,'')) = TRIM(COALESCE(u.name,'')) AND COALESCE(s.api_status,'') != 'archived') AS owned_sites_count,
                   t.id AS tenant_id, t.slug, t.enabled AS tenant_enabled, t.is_legacy_owner,
                   t.allow_mail_send, t.allow_order_cancel_cod, t.allow_order_cancel_paid,
                   t.allow_order_note, t.allow_order_flavor_change, t.allow_social_send,
                   t.subscribe_shared_stock
            FROM users u
            LEFT JOIN openbot_tenants t ON t.user_id = u.id
            ORDER BY u.id
            """
        )
        users_rows = [dict(r) for r in cur.fetchall()]

        cur.execute("SELECT tenant_id, domain FROM openbot_tenant_sites ORDER BY domain")
        sites_by_tid: dict[int, list[str]] = {}
        for r in cur.fetchall():
            sites_by_tid.setdefault(r["tenant_id"], []).append(r["domain"])

        cur.execute("SELECT tenant_id, channel, enabled, url_fingerprint, last_delivery_at, last_delivery_status FROM openbot_webhook_routes")
        routes_by_tid: dict[int, dict[str, Any]] = {}
        for r in cur.fetchall():
            routes_by_tid.setdefault(r["tenant_id"], {})[r["channel"]] = {
                "enabled": bool(r["enabled"]),
                "configured": bool(r["url_fingerprint"]),
                "last_delivery_at": _iso(r["last_delivery_at"]),
                "last_delivery_status": r["last_delivery_status"],
            }

        cur.execute("SELECT tenant_id, count(*) AS cnt FROM openbot_mail_accounts WHERE enabled = TRUE GROUP BY tenant_id")
        mail_cnt = {r["tenant_id"]: r["cnt"] for r in cur.fetchall()}

        cur.execute("SELECT tenant_id, platform, status, display_name FROM openbot_social_channels WHERE enabled = TRUE")
        soc_by_tid: dict[int, list[dict[str, Any]]] = {}
        for r in cur.fetchall():
            soc_by_tid.setdefault(r["tenant_id"], []).append(dict(r))

        cur.execute(
            """
            SELECT a.id, a.tenant_id, t.slug, a.actor_type, a.actor_id, a.action, a.target_ref, a.status, a.detail_json, a.created_at
            FROM openbot_audit_logs a
            LEFT JOIN openbot_tenants t ON t.id = a.tenant_id
            ORDER BY a.created_at DESC LIMIT 60
            """
        )
        audits = [
            {
                "id": r["id"],
                "slug": r["slug"] or "-",
                "actor_type": r["actor_type"],
                "actor_id": r["actor_id"],
                "action": r["action"],
                "target_ref": r["target_ref"],
                "status": r["status"],
                "detail": r["detail_json"] or {},
                "created_at": _iso(r["created_at"]),
            }
            for r in cur.fetchall()
        ]

    for u in users_rows:
        tid = u.get("tenant_id")
        u["can_use_openbot"] = bool(u["can_use_openbot"] or u["username"] == "admin")
        u["bound_domains"] = sites_by_tid.get(tid, []) if tid else []
        u["webhooks"] = routes_by_tid.get(tid, {}) if tid else {}
        u["mail_accounts_count"] = mail_cnt.get(tid, 0) if tid else 0
        u["social_channels"] = soc_by_tid.get(tid, []) if tid else []

    return {"ok": True, "users": users_rows, "audits": audits}


def admin_toggle_user_openbot(admin_username: str, target_user_id: int, enabled: bool, auto_bind_sites: bool = False) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, username, name FROM users WHERE id = %s", (target_user_id,))
        u = cur.fetchone()
        if not u:
            raise HubServiceError("目标用户不存在", 404)
        if u["username"] == "admin" and not enabled:
            raise HubServiceError("超级管理员 OpenBot 权限不可关闭", 400)

        cur.execute("UPDATE users SET can_use_openbot = %s WHERE id = %s", (bool(enabled), target_user_id))
        tenant = ensure_tenant_for_user(cur, target_user_id)
        cur.execute("UPDATE openbot_tenants SET enabled = %s, updated_at = NOW() WHERE id = %s", (bool(enabled), tenant["id"]))

        auto_bound = []
        if enabled and auto_bind_sites:
            eligible = _load_eligible_sites(cur, dict(u), tenant["id"])
            for s in eligible:
                if not s["bound_by_other"] and not s["bound_by_me"]:
                    cur.execute(
                        """
                        INSERT INTO openbot_tenant_sites (tenant_id, site_id, domain, market_mode, brand_name, from_email, start_slug)
                        VALUES (%s, %s, %s, %s, %s, %s, %s)
                        ON CONFLICT (domain) DO NOTHING
                        """,
                        (tenant["id"], s["site_id"], s["domain"], s["market_mode"], s["brand_name"], s["from_email"], s["start_slug"]),
                    )
                    auto_bound.append(s["domain"])

        write_audit(
            cur,
            tenant_id=tenant["id"],
            actor_type="web_user",
            actor_id=admin_username,
            action="admin.toggle_user_openbot",
            target_ref=u["username"],
            detail={"enabled": bool(enabled), "auto_bound_sites": auto_bound},
        )
        conn.commit()
    _notify_daemon_reload("cfworks")
    _notify_daemon_reload("mail")
    _notify_daemon_reload("social")
    return {"ok": True, "user_id": target_user_id, "enabled": bool(enabled), "auto_bound_sites": auto_bound}


def admin_update_tenant_permissions(admin_username: str, tenant_id: int, data: dict[str, Any]) -> dict[str, Any]:
    allowed_fields = (
        "enabled",
        "allow_mail_send",
        "allow_order_cancel_cod",
        "allow_order_cancel_paid",
        "allow_order_note",
        "allow_order_flavor_change",
        "allow_social_send",
        "subscribe_shared_stock",
    )
    updates = {k: bool(data[k]) for k in allowed_fields if k in data}
    if not updates:
        raise HubServiceError("没有可更新的权限字段", 400)
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT id, slug FROM openbot_tenants WHERE id = %s", (tenant_id,))
        t = cur.fetchone()
        if not t:
            raise HubServiceError("租户不存在", 404)
        sets = ", ".join(f"{k} = %s" for k in updates) + ", updated_at = NOW()"
        cur.execute(f"UPDATE openbot_tenants SET {sets} WHERE id = %s", (*updates.values(), tenant_id))
        write_audit(cur, tenant_id=tenant_id, actor_type="web_user", actor_id=admin_username, action="admin.update_tenant_perms", target_ref=t["slug"], detail=updates)
        conn.commit()
    _notify_daemon_reload("cfworks")
    return {"ok": True, "tenant_id": tenant_id, "updated": updates}


# ======================== 免 SSH 受控网关核心执行层（/api/openbot/v1/*） ========================


def _order_scope(cur, tenant):
    """Recheck the existing tenant and the exact site IDs for OMS data on each use."""
    from legacy_partner_scope import frozen_user_id

    uid = tenant.get("user_id")
    if type(uid) is not int or frozen_user_id(uid):
        raise HubServiceError("当前身份没有订单网关权限", 403, "order_access_denied")
    cur.execute(
        """
        SELECT u.username, u.name, t.subscribe_shared_stock
        FROM openbot_tenants t JOIN users u ON u.id = t.user_id
        WHERE t.id = %s AND t.user_id = %s AND t.enabled
          AND (u.username = 'admin' OR u.can_use_openbot)
          AND NOT EXISTS (SELECT 1 FROM partner_users pu WHERE pu.user_id=u.id)
        """,
        (tenant["id"], uid),
    )
    who = cur.fetchone()
    if not who:
        raise HubServiceError("请核对订单查询授权", 403, "order_access_denied")
    name = (who["name"] or "").strip()
    cur.execute(
        """
        SELECT ts.site_id, ts.domain, s.url
        FROM openbot_tenant_sites ts JOIN sites s ON s.id=ts.site_id
        WHERE ts.tenant_id = %s AND s.api_status IS DISTINCT FROM 'archived'
          AND NOT EXISTS (SELECT 1 FROM user_site_exclusions x WHERE x.user_id=%s AND x.site_id=s.id)
          AND (%s OR (%s <> '' AND TRIM(s.manager)=%s)
               OR EXISTS (SELECT 1 FROM user_site_permissions p WHERE p.user_id=%s AND p.site_id=s.id))
        """,
        (tenant["id"], uid, who["username"] == "admin", name, name, uid),
    )
    bound = {(s["site_id"], s["domain"]) for s in tenant.get("bound_sites", ())}
    allowed = {}
    for row in cur.fetchall():
        domain = row["domain"]
        if (
            (row["site_id"], domain) in bound
            and domain in tenant["bound_domains"]
            and domain
            and domain == normalize_domain(row["url"])
        ):
            allowed[domain] = row["site_id"]
    return allowed, bool(who["subscribe_shared_stock"] and tenant.get("subscribe_shared_stock"))


def _assert_order_in_tenant_scope(
    cur, tenant: dict[str, Any], order_ref: str
) -> tuple[dict[str, Any], dict[str, Any]]:
    sites, _ = _order_scope(cur, tenant)
    if not sites:
        raise HubServiceError("暂无可用的订单站点", 403, "no_bound_sites")
    q = str(order_ref or "").strip().lstrip("#")
    if not q:
        raise HubServiceError("请提供订单号", 400)
    cur.execute(
        """
        SELECT o.* FROM orders o JOIN sites s ON s.url=o.source AND s.id=ANY(%s)
            AND o.id=s.id::text||'-'||o.woo_id::text
        WHERE o.id=%s OR o.number=%s ORDER BY o.date_created DESC LIMIT 2
        """,
        (list(sites.values()), q, q),
    )
    matches = cur.fetchall()
    if not matches:
        raise HubServiceError("未找到订单", 404, "order_not_found")
    if len(matches) != 1:
        raise HubServiceError("匹配到多个站点，请传入完整复合订单 ID", 409, "ambiguous_order_id")
    order = dict(matches[0])
    cur.execute(
        "SELECT * FROM sites WHERE id=%s AND url=%s",
        (sites.get(normalize_domain(order["source"])), order["source"]),
    )
    site = cur.fetchone()
    if not site:
        raise HubServiceError("订单所属站点配置不存在", 404, "site_not_found")
    return order, dict(site)


# Restrict acknowledgements and delivery to the same visible records. Shared stock
# has no order site and is separately opt-in. Never promote unscoped order events.
_EVENT_SCOPE = """
    tenant_id = %s AND jsonb_typeof(payload_json)='object' AND (
        (site_domain = ANY(%s)
         AND COALESCE(payload_json->>'site_domain',site_domain)=site_domain
         AND EXISTS (
             SELECT 1 FROM openbot_tenant_sites b
             WHERE b.tenant_id=openbot_cfworks_outbox.tenant_id
               AND b.domain=openbot_cfworks_outbox.site_domain
               AND COALESCE(payload_json->>'site_id',b.site_id::text)=b.site_id::text
               AND (COALESCE(payload_json->>'order_id','') !~ '^[0-9]+-'
                    OR split_part(payload_json->>'order_id','-',1)=b.site_id::text)
         ))
        OR (%s AND kind='stock.changed' AND site_domain=''
            AND NOT (payload_json ?| ARRAY['order_id','order','orders','customer','billing','shipping','site_id','site_domain']))
    )
"""


def gateway_cfworks_pull(tenant: dict[str, Any], limit: int = 50) -> dict[str, Any]:
    lim = max(1, min(int(limit or 50), 100))
    with pg_conn() as conn, conn.cursor() as cur:
        sites, shared = _order_scope(cur, tenant)
        cur.execute(
            f"""
            SELECT event_id, kind, site_domain, payload_json, created_at
            FROM openbot_cfworks_outbox
            WHERE {_EVENT_SCOPE} AND acked = FALSE
            ORDER BY created_at ASC, id ASC LIMIT %s
            """,
            (tenant["id"], list(sites), shared, lim),
        )
        rows = cur.fetchall()
    events = [
        {
            "event_id": r["event_id"],
            "kind": r["kind"],
            "event_type": r["kind"],
            "site_domain": r["site_domain"],
            "created_at": _iso(r["created_at"]),
            "data": r["payload_json"],
        }
        for r in rows
    ]
    return {
        "ok": True,
        "tenant": tenant["slug"],
        "count": len(events),
        "stock_changed_count": sum(1 for e in events if e["kind"] == "stock.changed"),
        "cod_alert_count": sum(1 for e in events if e["kind"] == "order.cod_alert"),
        "events": events,
    }


def gateway_cfworks_ack(
    tenant: dict[str, Any], *, ack_all: bool = False, up_to_id: str = "", event_ids: list[str] | None = None
) -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        sites, shared = _order_scope(cur, tenant)
        params = [tenant["id"], list(sites), shared]
        where = ""
        if not ack_all:
            if up_to_id:
                cur.execute(
                    f"SELECT created_at,id FROM openbot_cfworks_outbox WHERE {_EVENT_SCOPE} AND event_id=%s",
                    [*params, up_to_id],
                )
                ref = cur.fetchone()
                if not ref:
                    return {"ok": True, "acked_count": 0}
                where = " AND (created_at,id) <= (%s,%s)"
                params.extend([ref["created_at"], ref["id"]])
            elif event_ids:
                where = " AND event_id=ANY(%s)"
                params.append([str(x).strip() for x in event_ids if str(x).strip()])
            else:
                raise HubServiceError("请提供 ack_all、up_to_id 或 event_ids", 400)
        cur.execute(
            f"UPDATE openbot_cfworks_outbox SET acked=TRUE WHERE {_EVENT_SCOPE} AND NOT acked" + where,
            params,
        )
        cnt = cur.rowcount
        conn.commit()
    return {"ok": True, "acked_count": cnt}


def gateway_orders_query(tenant: dict[str, Any], q: str, limit: int = 15) -> dict[str, Any]:
    if not tenant["bound_domains"]:
        return {"ok": True, "count": 0, "orders": [], "warning": "尚未绑定负责站点"}
    term = str(q or "").strip().lstrip("#")
    if not term:
        raise HubServiceError("请提供订单号、客户邮箱或手机号", 400)
    digits = re.sub(r"[^0-9]", "", term)
    tail9 = ("%" + digits[-9:]) if len(digits) >= 7 else ""
    lim = max(1, min(int(limit or 15), 30))

    with pg_conn() as conn, conn.cursor() as cur:
        sites, _ = _order_scope(cur, tenant)
        if not sites:
            return {"ok": True, "count": 0, "orders": [], "warning": "暂无已授权的负责站点"}
        cur.execute(
            """
            SELECT o.id, o.number, o.source, o.status, o.total, o.currency,
                   o.payment_method, o.payment_method_title, o.customer_note,
                   o.billing, o.shipping, o.line_items, o.date_created,
                   o.is_undelivered
            FROM orders o JOIN sites s ON s.url=o.source AND s.id=ANY(%s)
              AND o.id=s.id::text||'-'||o.woo_id::text
            WHERE (
                  o.id = %s
                  OR o.number = %s
                  OR LOWER(COALESCE((CASE WHEN pg_input_is_valid(o.billing,'jsonb') THEN o.billing::jsonb END)->>'email', '')) = LOWER(%s)
                  OR (%s != '' AND REGEXP_REPLACE(COALESCE((CASE WHEN pg_input_is_valid(o.billing,'jsonb') THEN o.billing::jsonb END)->>'phone', ''), '[^0-9]', '', 'g') LIKE %s)
              )
            ORDER BY o.date_created DESC LIMIT %s
            """,
            (list(sites.values()), term, term, term, tail9, tail9, lim),
        )
        rows = [dict(r) for r in cur.fetchall()]
        order_ids = [r["id"] for r in rows]

        notes_by_oid: dict[str, list[dict[str, Any]]] = {}
        ship_by_oid: dict[str, list[dict[str, Any]]] = {}
        if order_ids:
            cur.execute(
                """
                SELECT order_id, note, date_created, customer_note, author, added_by_user
                FROM order_notes
                WHERE order_id = ANY(%s)
                ORDER BY date_created DESC
                """,
                (order_ids,),
            )
            for n in cur.fetchall():
                notes_by_oid.setdefault(n["order_id"], []).append(dict(n))

            cur.execute(
                """
                SELECT sl.order_id, sl.tracking_number, sl.carrier_slug AS carrier, sl.status,
                       sl.shipped_at AS created_at
                FROM shipping_logs sl JOIN orders o ON o.id=sl.order_id
                  AND o.woo_id=sl.woo_order_id AND o.source=sl.source
                WHERE sl.order_id = ANY(%s)
                ORDER BY sl.shipped_at DESC, sl.id DESC
                """,
                (order_ids,),
            )
            for sl in cur.fetchall():
                ship_by_oid.setdefault(sl["order_id"], []).append(
                    {
                        "tracking_number": sl.get("tracking_number"),
                        "carrier": sl.get("carrier"),
                        "status": sl.get("status"),
                        "created_at": _iso(sl.get("created_at")),
                    }
                )

    result = []
    for o in rows:
        bil = _json_loads(o.get("billing"), {})
        items = _json_loads(o.get("line_items"), [])
        if not isinstance(bil, dict):
            bil = {}
        if not isinstance(items, list):
            items = []
        numbers = {r["tracking_number"] for r in ship_by_oid.get(o["id"], []) if r["tracking_number"]}
        result.append(
            {
                "id": o["id"],
                "number": o["number"],
                "site": normalize_domain(o.get("source") or ""),
                "status": o["status"],
                "total": str(o.get("total") or ""),
                "currency": o.get("currency") or "",
                "payment_method": o.get("payment_method") or "",
                "payment_method_title": o.get("payment_method_title") or "",
                "customer_note": o.get("customer_note") or "",
                "customer_name": f"{bil.get('first_name', '')} {bil.get('last_name', '')}".strip(),
                "email": bil.get("email") or "",
                "phone": bil.get("phone") or "",
                "city": bil.get("city") or "",
                "postcode": bil.get("postcode") or "",
                "address_1": bil.get("address_1") or "",
                "date_created": _iso(o.get("date_created")),
                "tracking_number": next(iter(numbers)) if len(numbers) == 1 else "",
                "is_undelivered": bool(o.get("is_undelivered")),
                "items": [
                    {
                        "name": it.get("name"),
                        "sku": it.get("sku"),
                        "quantity": it.get("quantity"),
                        "total": it.get("total"),
                    }
                    for it in items
                    if isinstance(it, dict)
                ],
                "notes": notes_by_oid.get(o["id"], [])[:10],
                "shipping_logs": ship_by_oid.get(o["id"], [])[:5],
            }
        )
    return {"ok": True, "count": len(result), "orders": result}


def _is_cod_order(order: dict[str, Any]) -> bool:
    pm = f"{order.get('payment_method') or ''} {order.get('payment_method_title') or ''}".lower()
    return any(h in pm for h in COD_PAYMENT_HINTS)


def gateway_order_cancel(tenant: dict[str, Any], order_ref: str, reason: str = "", dry_run: bool = False) -> dict[str, Any]:
    """受控取消未发货订单：强制白名单锁 + 未发货无运单校验 + COD 支付方式硬门禁 + 双写源站与本地。"""
    if not tenant.get("allow_order_cancel_cod") and not tenant.get("allow_order_cancel_paid"):
        raise HubServiceError("该租户未开通取消订单权限", 403, "cancel_disabled")

    with pg_conn() as conn, conn.cursor() as cur:
        order, site = _assert_order_in_tenant_scope(cur, tenant, order_ref)
        oid = order["id"]
        site_dom = normalize_domain(order.get("source") or "")
        is_cod = _is_cod_order(order)

        if not is_cod and not tenant.get("allow_order_cancel_paid"):
            raise HubServiceError(
                f"订单 {oid} 为非 COD 在线实付单（{order.get('payment_method_title') or order.get('payment_method')}），默认禁止自动取消，请转人工确认",
                403,
                "paid_order_cancel_blocked",
            )
        if is_cod and not tenant.get("allow_order_cancel_cod"):
            raise HubServiceError("该租户未开通 COD 未发货单自动取消权限", 403, "cod_cancel_disabled")

        if str(order.get("status") or "").lower() not in {"pending", "processing"}:
            raise HubServiceError(f"订单当前状态为 {order.get('status')}，不允许自动取消", 409, "invalid_status")

        if str(order.get("tracking_number") or "").strip():
            raise HubServiceError("订单已有运单号，禁止自动取消", 409, "has_tracking")

        cur.execute("SELECT 1 FROM shipping_logs WHERE order_id = %s LIMIT 1", (oid,))
        if cur.fetchone():
            raise HubServiceError("订单已有发货日志，禁止自动取消", 409, "has_shipping_log")

        cur.execute(
            """
            SELECT 1 FROM oms_shipments s JOIN oms_fulfillments f ON f.id = s.fulfillment_id
            WHERE f.order_id = %s AND (s.status != 'cancelled' OR s.shipped_at IS NOT NULL) LIMIT 1
            """,
            (oid,),
        )
        if cur.fetchone():
            raise HubServiceError("订单已有仓库出库/运单记录，禁止自动取消", 409, "has_oms_shipment")

        cur.execute("SELECT 1 FROM oms_order_fulfillment_state WHERE order_id = %s LIMIT 1", (oid,))
        has_fulfillment = bool(cur.fetchone())

        if dry_run:
            return {
                "ok": True,
                "dry_run": True,
                "order_id": oid,
                "site": site_dom,
                "status": order["status"],
                "is_cod": is_cod,
                "has_fulfillment": has_fulfillment,
                "cancellable": True,
            }

    # 真实执行：优先走现有 order_cancellation.cancel_fulfillment_order，保持履约状态机一致
    if has_fulfillment:
        from fulfillment_common import get_conn
        from order_cancellation import cancel_fulfillment_order

        fconn = get_conn()
        try:
            res, http_code = cancel_fulfillment_order(
                fconn,
                oid,
                actor={"type": "user", "id": tenant["user_id"], "name": f"{tenant['display_name']}(OpenBot)"},
                allowed_warehouse_ids=None,
            )
        finally:
            fconn.close()
        ok = 200 <= int(http_code) < 300 and bool(res.get("success", True))
        if not ok:
            raise HubServiceError(res.get("error") or "取消订单失败", int(http_code) if http_code >= 400 else 409, "cancel_failed")
    else:
        # 源站 WooCommerce API 先查远端状态再改 cancelled，确保未发货
        post_id = woo_post_id(oid)
        base = str(site["url"]).rstrip("/")
        api_url = f"{base}/wp-json/wc/v3/orders/{post_id}"
        auth = (site["consumer_key"], site["consumer_secret"])
        headers = {"User-Agent": "WooCommerce API Client-Python/3.0.0", "Accept": "application/json", "Content-Type": "application/json"}
        r_get = requests.get(api_url, auth=auth, headers=headers, timeout=(10, 20))
        if r_get.status_code != 200:
            raise HubServiceError(f"读取源站订单状态失败 (HTTP {r_get.status_code})", 502)
        remote = r_get.json()
        if str(remote.get("status") or "").lower() not in {"pending", "processing"}:
            raise HubServiceError(f"源站订单已变更为 {remote.get('status')}，终止取消", 409)
        r_put = requests.put(api_url, auth=auth, headers=headers, json={"status": "cancelled"}, timeout=(10, 25))
        if r_put.status_code not in (200, 201):
            raise HubServiceError(f"源站 WooCommerce 取消失败 (HTTP {r_put.status_code})", 502)
        with pg_conn() as conn, conn.cursor() as cur:
            cur.execute("UPDATE orders SET status = 'cancelled' WHERE id = %s", (oid,))
            conn.commit()

    # 若附带取消原因，顺手写一条内部备注留痕（绝不发邮件给客户）
    if reason.strip():
        try:
            gateway_order_add_note(
                tenant,
                oid,
                f"[OpenBot自动取消] {reason.strip()}",
                idempotency_key=f"cancel-{oid}",
                dry_run=False,
                _skip_perm_check=True,
            )
        except Exception:
            pass

    with pg_conn() as conn, conn.cursor() as cur:
        write_audit(
            cur,
            tenant_id=tenant["id"],
            actor_type="openbot_token",
            actor_id=tenant["token_prefix"],
            action="order.cancel",
            target_ref=f"{site_dom}#{oid}",
            detail={"order_id": oid, "site": site_dom, "is_cod": is_cod, "reason": reason[:200]},
        )
        conn.commit()
    return {"ok": True, "order_id": oid, "site": site_dom, "status": "cancelled"}


def gateway_order_add_note(
    tenant: dict[str, Any],
    order_ref: str,
    note: str,
    *,
    idempotency_key: str = "",
    dry_run: bool = False,
    _skip_perm_check: bool = False,
) -> dict[str, Any]:
    """受控双写发货黄标内部备注：强制 customer_note=False, added_by_user=True + 幂等防重。"""
    if not _skip_perm_check and not tenant.get("allow_order_note"):
        raise HubServiceError("该租户未开通写发货黄标备注权限", 403, "note_disabled")
    clean_note = str(note or "").strip()
    if not clean_note:
        raise HubServiceError("备注内容不能为空", 400)
    idem = re.sub(r"[^a-zA-Z0-9_:-]+", "", str(idempotency_key or "").strip())[:64]
    final_note = f"{clean_note} [ref:{idem}]" if (idem and f"[ref:{idem}]" not in clean_note) else clean_note

    with pg_conn() as conn, conn.cursor() as cur:
        order, site = _assert_order_in_tenant_scope(cur, tenant, order_ref)
        oid = order["id"]
        site_dom = normalize_domain(order.get("source") or "")

        # 本地防重校验
        cur.execute("SELECT id, note FROM order_notes WHERE order_id = %s", (oid,))
        for existing in cur.fetchall():
            en = str(existing.get("note") or "").strip()
            if en == final_note or (idem and f"[ref:{idem}]" in en):
                return {"ok": True, "already_exists": True, "order_id": oid, "site": site_dom, "note": en}

    post_id = woo_post_id(oid)
    url = f"{str(site['url']).rstrip('/')}/wp-json/wc/v3/orders/{post_id}/notes"
    auth = (site["consumer_key"], site["consumer_secret"])
    headers = {"User-Agent": "WooCommerce API Client-Python/3.0.0", "Accept": "application/json", "Content-Type": "application/json"}

    # 远端幂等防重校验
    r_chk = requests.get(url, auth=auth, headers=headers, timeout=(10, 15))
    if r_chk.status_code == 200:
        for rn in r_chk.json() or []:
            en = str(rn.get("note") or "").strip()
            if (en == final_note or (idem and f"[ref:{idem}]" in en)) and not bool(rn.get("customer_note", False)):
                return {"ok": True, "already_exists": True, "order_id": oid, "site": site_dom, "woo_note_id": rn.get("id"), "note": en}

    if dry_run:
        return {"ok": True, "dry_run": True, "already_exists": False, "order_id": oid, "site": site_dom, "note": final_note, "customer_note": False}

    # 硬编码 customer_note=False, added_by_user=True，确保发货列表黄标立即可见且绝不发客户邮件
    r_post = requests.post(
        url,
        auth=auth,
        headers=headers,
        json={"note": final_note, "customer_note": False, "added_by_user": True},
        timeout=(10, 25),
    )
    if r_post.status_code not in (200, 201):
        raise HubServiceError(f"源站写入备注失败 (HTTP {r_post.status_code})", 502)
    created = r_post.json()
    woo_note_id = created.get("id")

    # 同步写入本地 cfworks.vip order_notes 表
    from fulfillment_common import get_conn
    from sync_utils import upsert_order_notes_in_transaction

    local_note = dict(created)
    local_note.update(
        {
            "_local_order_id": oid,
            "note": created.get("note", final_note),
            "date_created": created.get("date_created", datetime.now(timezone.utc).isoformat()),
            "customer_note": False,
            "author": f"{tenant['display_name']} (OpenBot)",
            "added_by_user": True,
        }
    )
    fconn = get_conn()
    try:
        upsert_order_notes_in_transaction([local_note], fconn)
        fconn.commit()
    finally:
        fconn.close()

    with pg_conn() as conn, conn.cursor() as cur:
        write_audit(
            cur,
            tenant_id=tenant["id"],
            actor_type="openbot_token",
            actor_id=tenant["token_prefix"],
            action="order.add_note",
            target_ref=f"{site_dom}#{oid}",
            detail={"order_id": oid, "site": site_dom, "woo_note_id": woo_note_id, "customer_note": False},
        )
        conn.commit()
    return {"ok": True, "already_exists": False, "order_id": oid, "site": site_dom, "woo_note_id": woo_note_id, "customer_note": False}


def gateway_mail_scan(tenant: dict[str, Any], hours: int = 24, only_unreplied: bool = True) -> dict[str, Any]:
    since = datetime.now(timezone.utc) - timedelta(hours=max(1, min(int(hours or 24), 168)))
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute(
            """
            SELECT m.id, m.mail_account_id, a.email_address AS mailbox, m.folder, m.direction,
                   m.provider_msg_id, m.thread_key, m.sender_email, m.sender_name, m.to_emails,
                   m.subject, m.snippet, m.body_text, m.in_reply_to, m.references_hdr,
                   m.occurred_at, m.classification, m.handled_at, m.escalated_at
            FROM openbot_mail_messages m
            JOIN openbot_mail_accounts a ON a.id = m.mail_account_id
            WHERE m.tenant_id = %s AND m.occurred_at >= %s
            ORDER BY m.occurred_at ASC
            """,
            (tenant["id"], since),
        )
        rows = [dict(r) for r in cur.fetchall()]

    threads: dict[str, dict[str, Any]] = {}
    for m in rows:
        tk = m["thread_key"]
        t = threads.setdefault(
            tk,
            {
                "thread_key": tk,
                "mailbox": m["mailbox"],
                "subject": m["subject"],
                "customer_email": "",
                "customer_name": "",
                "classification": m["classification"],
                "last_inbound_at": None,
                "last_outbound_at": None,
                "last_inbound_msg_id": "",
                "unreplied": False,
                "escalated": False,
                "messages": [],
            },
        )
        t["messages"].append(
            {
                "provider_msg_id": m["provider_msg_id"],
                "direction": m["direction"],
                "folder": m["folder"],
                "sender_email": m["sender_email"],
                "sender_name": m["sender_name"],
                "subject": m["subject"],
                "body_text": m["body_text"][:4000],
                "in_reply_to": m["in_reply_to"],
                "occurred_at": _iso(m["occurred_at"]),
                "classification": m["classification"],
                "handled": bool(m["handled_at"]),
                "escalated": bool(m["escalated_at"]),
            }
        )
        if m["direction"] == "inbound" and m["classification"] in {"customer", "bounce"}:
            t["customer_email"] = m["sender_email"]
            t["customer_name"] = m["sender_name"]
            t["classification"] = m["classification"]
            t["last_inbound_at"] = m["occurred_at"]
            t["last_inbound_msg_id"] = m["provider_msg_id"]
            t["handled"] = bool(m["handled_at"])
            t["escalated"] = bool(m["escalated_at"])
        elif m["direction"] == "outbound":
            t["last_outbound_at"] = m["occurred_at"]

    out_threads = []
    for t in threads.values():
        if not t["last_inbound_at"]:
            continue
        replied = bool(t.get("handled")) or bool(t["last_outbound_at"] and t["last_outbound_at"] >= t["last_inbound_at"])
        t["unreplied"] = not replied
        t["last_inbound_at"] = _iso(t["last_inbound_at"])
        t["last_outbound_at"] = _iso(t["last_outbound_at"])
        if only_unreplied and not t["unreplied"]:
            continue
        # 严格按本租户白名单站点自动匹配该客户历史订单
        if t["customer_email"]:
            try:
                t["matched_orders"] = gateway_orders_query(tenant, t["customer_email"], limit=5).get("orders", [])
            except Exception:
                t["matched_orders"] = []
        else:
            t["matched_orders"] = []
        out_threads.append(t)

    out_threads.sort(key=lambda x: x["last_inbound_at"] or "", reverse=True)
    return {"ok": True, "tenant": tenant["slug"], "unreplied_count": sum(1 for x in out_threads if x["unreplied"]), "threads": out_threads}


def gateway_mail_send_reply(
    tenant: dict[str, Any],
    *,
    to_email: str,
    from_email: str,
    subject: str,
    body_text: str,
    in_reply_to: str = "",
    references: str = "",
    thread_key: str = "",
    msg_id: str = "",
    dry_run: bool = False,
) -> dict[str, Any]:
    if not tenant.get("allow_mail_send"):
        raise HubServiceError("该租户未开通自动回信权限", 403, "mail_send_disabled")
    to_addr = str(to_email or "").strip()
    from_addr = str(from_email or "").strip().lower()
    if "@" not in to_addr or "@" not in from_addr:
        raise HubServiceError("收件人或发件人邮箱格式无效", 400)
    from_dom = normalize_domain(from_addr.split("@", 1)[1])

    with pg_conn() as conn, conn.cursor() as cur:
        # 校验发件域名归属本租户站点白名单或邮箱品牌域
        cur.execute("SELECT brand_domains_json FROM openbot_mail_accounts WHERE tenant_id = %s", (tenant["id"],))
        extra_doms: set[str] = set()
        for r in cur.fetchall():
            for d in _json_loads(r["brand_domains_json"], []):
                extra_doms.add(normalize_domain(d))
        allowed_from_domains = set(tenant["bound_domains"]) | extra_doms
        if from_dom not in allowed_from_domains:
            raise HubServiceError(f"发件域名 {from_dom} 不在您的白名单站点范围内，已拦截", 403, "from_domain_forbidden")

        cur.execute("SELECT * FROM openbot_smtp_profiles WHERE tenant_id = %s AND enabled = TRUE ORDER BY id", (tenant["id"],))
        profiles = [dict(r) for r in cur.fetchall()]
        if not profiles:
            raise HubServiceError("尚未在 cfworks.vip 配置可用的 Brevo / SMTP 发信通道", 400, "smtp_missing")

        chosen = None
        fallback = None
        for p in profiles:
            doms = {normalize_domain(d) for d in _json_loads(p["domains_json"], [])}
            if from_dom in doms:
                chosen = p
                break
            if not doms and fallback is None:
                fallback = p
        prof = chosen or fallback or profiles[0]
        smtp_pass = decrypt_secret(prof["password_ciphertext"])

    if dry_run:
        return {"ok": True, "dry_run": True, "from_email": from_addr, "to_email": to_addr, "smtp_profile": prof["name"], "smtp_host": prof["smtp_host"]}

    msg = MIMEText(body_text, "plain", "utf-8")
    from_name = (prof.get("default_from_name") or from_dom).strip()
    msg["From"] = email.utils.formataddr((str(email.header.Header(from_name, "utf-8")), from_addr))
    msg["To"] = to_addr
    msg["Subject"] = str(email.header.Header(subject, "utf-8"))
    msg["Date"] = email.utils.formatdate(localtime=True)
    generated_mid = email.utils.make_msgid(domain=from_dom)
    msg["Message-ID"] = generated_mid
    if in_reply_to:
        msg["In-Reply-To"] = in_reply_to
        msg["References"] = references or in_reply_to

    rcpts = [to_addr]
    bcc = (prof.get("bcc_email") or "").strip()
    if bcc and bcc.lower() != to_addr.lower():
        rcpts.append(bcc)

    port = int(prof["smtp_port"] or 587)
    if port == 465:
        with smtplib.SMTP_SSL(prof["smtp_host"], port, timeout=20) as server:
            server.login(prof["smtp_user"], smtp_pass)
            server.sendmail(from_addr, rcpts, msg.as_string())
    else:
        with smtplib.SMTP(prof["smtp_host"], port, timeout=20) as server:
            server.ehlo()
            server.starttls(context=ssl.create_default_context())
            server.ehlo()
            server.login(prof["smtp_user"], smtp_pass)
            server.sendmail(from_addr, rcpts, msg.as_string())

    # 更新本租户线程已处理水位线（仅标记当前时间前的入站信，绝不吞后续新回复！）
    with pg_conn() as conn, conn.cursor() as cur:
        if thread_key:
            cur.execute(
                """
                UPDATE openbot_mail_messages
                SET handled_at = NOW(), next_heal_at = NULL
                WHERE tenant_id = %s AND thread_key = %s AND direction = 'inbound' AND handled_at IS NULL
                """,
                (tenant["id"], thread_key),
            )
            cur.execute("SELECT id FROM openbot_mail_accounts WHERE tenant_id = %s ORDER BY id LIMIT 1", (tenant["id"],))
            acc_row = cur.fetchone()
            if acc_row:
                cur.execute(
                    """
                    INSERT INTO openbot_mail_messages
                        (tenant_id, mail_account_id, folder, direction, provider_msg_id, thread_key,
                         sender_email, to_emails, subject, snippet, body_text, in_reply_to, occurred_at, classification, handled_at)
                    VALUES (%s, %s, 'SENT', 'outbound', %s, %s, %s, %s, %s, %s, %s, %s, NOW(), 'own_sent', NOW())
                    ON CONFLICT (mail_account_id, provider_msg_id) DO NOTHING
                    """,
                    (tenant["id"], acc_row["id"], generated_mid, thread_key, from_addr, to_addr, subject, body_text[:240], body_text[:16000], in_reply_to),
                )
        write_audit(
            cur,
            tenant_id=tenant["id"],
            actor_type="openbot_token",
            actor_id=tenant["token_prefix"],
            action="mail.send_reply",
            target_ref=to_addr,
            detail={"from": from_addr, "subject": subject[:120], "message_id": generated_mid, "smtp_profile": prof["name"]},
        )
        conn.commit()
    return {"ok": True, "message_id": generated_mid, "from_email": from_addr, "to_email": to_addr, "smtp_profile": prof["name"]}


def gateway_mail_mark_escalated(tenant: dict[str, Any], *, thread_key: str, msg_id: str, reason: str = "") -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute(
            """
            UPDATE openbot_mail_messages
            SET escalated_at = NOW(), handled_at = NOW(), next_heal_at = NULL
            WHERE tenant_id = %s AND (provider_msg_id = %s OR (thread_key = %s AND %s = ''))
            """,
            (tenant["id"], msg_id, thread_key, msg_id),
        )
        updated = cur.rowcount
        write_audit(cur, tenant_id=tenant["id"], actor_type="openbot_token", actor_id=tenant["token_prefix"], action="mail.mark_escalated", target_ref=msg_id or thread_key, detail={"reason": reason[:200]})
        conn.commit()
    return {"ok": True, "updated": updated}


def gateway_social_scan(tenant: dict[str, Any], hours: int = 72, include_replied: bool = False) -> dict[str, Any]:
    since = datetime.now(timezone.utc) - timedelta(hours=max(1, min(int(hours or 72), 336)))
    with pg_conn() as conn, conn.cursor() as cur:
        sql = """
            SELECT * FROM openbot_social_threads
            WHERE tenant_id = %s AND permanently_skipped = FALSE AND updated_at >= %s
        """
        if not include_replied:
            sql += " AND unreplied = TRUE"
        sql += " ORDER BY updated_at DESC LIMIT 50"
        cur.execute(sql, (tenant["id"], since))
        threads = [dict(r) for r in cur.fetchall()]
        out = []
        for t in threads:
            cur.execute(
                """
                SELECT direction, external_msg_id, sender_name, body_text, occurred_at
                FROM openbot_social_messages
                WHERE tenant_id = %s AND thread_key = %s
                ORDER BY occurred_at DESC LIMIT 12
                """,
                (tenant["id"], t["thread_key"]),
            )
            msgs = [
                {
                    "direction": m["direction"],
                    "msg_id": m["external_msg_id"],
                    "sender_name": m["sender_name"],
                    "text": m["body_text"],
                    "occurred_at": _iso(m["occurred_at"]),
                }
                for m in reversed(cur.fetchall())
            ]
            out.append(
                {
                    "thread_key": t["thread_key"],
                    "platform": t["platform"],
                    "channel_key": t["channel_key"],
                    "peer_id": t["peer_id"],
                    "peer_username": t["peer_username"],
                    "peer_name": t["peer_name"],
                    "source_site": t["source_site"],
                    "unreplied": bool(t["unreplied"]),
                    "last_inbound_at": _iso(t["last_inbound_at"]),
                    "last_inbound_text": t["last_inbound_text"],
                    "messages": msgs,
                }
            )
    return {"ok": True, "tenant": tenant["slug"], "unreplied_count": sum(1 for x in out if x["unreplied"]), "threads": out}


def gateway_social_send_reply(tenant: dict[str, Any], *, thread_key: str, text: str, zh_summary: str = "", special_alert: bool = False) -> dict[str, Any]:
    if not tenant.get("allow_social_send"):
        raise HubServiceError("该租户未开通社媒自动回复权限", 403, "social_send_disabled")
    if not thread_key or not text.strip():
        raise HubServiceError("thread_key 与回复内容不能为空", 400)
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute("SELECT 1 FROM openbot_social_threads WHERE tenant_id = %s AND thread_key = %s", (tenant["id"], thread_key))
        if not cur.fetchone():
            raise HubServiceError("目标社媒会话不属于当前租户，已拦截", 403, "social_thread_forbidden")

    ok, code, res = _internal_http(
        SOCIAL_HUB_URL,
        "POST",
        "/internal/tenant-send-reply",
        {
            "tenant_id": tenant["id"],
            "tenant_slug": tenant["slug"],
            "thread_key": thread_key,
            "text": text,
            "zh_summary": zh_summary,
            "special_alert": bool(special_alert),
        },
        timeout=20.0,
    )
    if not ok:
        raise HubServiceError(res.get("error", f"社媒发送失败 (HTTP {code})"), 502)

    with pg_conn() as conn, conn.cursor() as cur:
        write_audit(cur, tenant_id=tenant["id"], actor_type="openbot_token", actor_id=tenant["token_prefix"], action="social.send_reply", target_ref=thread_key, detail={"len": len(text)})
        conn.commit()
    return {"ok": True, **res}


def gateway_social_mark_ignored(tenant: dict[str, Any], *, thread_key: str, permanent_skip: bool = False, reason: str = "") -> dict[str, Any]:
    with pg_conn() as conn, conn.cursor() as cur:
        cur.execute(
            """
            UPDATE openbot_social_threads
            SET unreplied = FALSE, permanently_skipped = CASE WHEN %s THEN TRUE ELSE permanently_skipped END,
                ignored_reason = %s, next_heal_at = NULL, updated_at = NOW()
            WHERE tenant_id = %s AND thread_key = %s
            """,
            (bool(permanent_skip), str(reason or "")[:160], tenant["id"], thread_key),
        )
        if cur.rowcount == 0:
            raise HubServiceError("目标社媒会话不存在或不属于当前租户", 404)
        write_audit(cur, tenant_id=tenant["id"], actor_type="openbot_token", actor_id=tenant["token_prefix"], action="social.mark_ignored", target_ref=thread_key, detail={"permanent_skip": bool(permanent_skip), "reason": reason[:120]})
        conn.commit()
    return {"ok": True, "thread_key": thread_key}
