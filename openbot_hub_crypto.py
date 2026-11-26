#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""OpenBot 多租户接入中心：统一加密、Token 哈希、域名归一化与 Webhook 签名模块。"""

from __future__ import annotations

import hashlib
import hmac
import ipaddress
import json
import os
import re
import secrets
import socket
import time
import urllib.error
import urllib.request
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

from cryptography.fernet import Fernet, InvalidToken

MASTER_KEY_PATH = Path(os.getenv("OPENBOT_HUB_MASTER_KEY_FILE", "/etc/openbot-hub/master.key"))
INTERNAL_TOKEN_PATH = Path(os.getenv("OPENBOT_HUB_INTERNAL_TOKEN_FILE", "/etc/openbot-hub/internal.token"))


class HubCryptoError(RuntimeError):
    """加解密或安全校验失败异常。"""


def _load_fernet() -> Fernet:
    env_key = os.getenv("OPENBOT_HUB_MASTER_KEY", "").strip()
    if env_key:
        raw_key = env_key
    elif MASTER_KEY_PATH.is_file():
        raw_key = MASTER_KEY_PATH.read_text(encoding="ascii").strip()
    else:
        raise HubCryptoError("服务器缺少 OpenBot 主加密密钥文件")
    try:
        return Fernet(raw_key.encode("ascii"))
    except Exception as exc:
        raise HubCryptoError("OpenBot 主加密密钥格式无效") from exc


def load_internal_token() -> str:
    env_tok = os.getenv("OPENBOT_HUB_INTERNAL_TOKEN", "").strip()
    if env_tok:
        return env_tok
    if INTERNAL_TOKEN_PATH.is_file():
        return INTERNAL_TOKEN_PATH.read_text(encoding="ascii").strip()
    return ""


def encrypt_secret(plaintext: str) -> str:
    val = str(plaintext or "").strip()
    if not val:
        return ""
    return _load_fernet().encrypt(val.encode("utf-8")).decode("ascii")


def decrypt_secret(ciphertext: str | None) -> str:
    val = str(ciphertext or "").strip()
    if not val:
        return ""
    try:
        return _load_fernet().decrypt(val.encode("ascii")).decode("utf-8")
    except (InvalidToken, ValueError, UnicodeError) as exc:
        raise HubCryptoError("密文解密失败") from exc


def mask_secret(plaintext: str) -> str:
    val = str(plaintext or "").strip()
    if not val:
        return ""
    if len(val) <= 8:
        return "****" + val[-2:]
    if val.startswith("whsec_"):
        return f"whsec_****{val[-4:]}"
    if ":" in val and val.split(":", 1)[0].isdigit():
        # Telegram Bot Token 格式脱敏
        bot_id = val.split(":", 1)[0]
        return f"{bot_id}:****{val[-4:]}"
    return f"{val[:3]}****{val[-4:]}"


def mask_url(url: str) -> str:
    val = str(url or "").strip()
    if not val:
        return ""
    parsed = urlparse(val)
    if not parsed.scheme or not parsed.hostname:
        return "****"
    tail = val[-6:] if len(val) > 12 else "****"
    return f"{parsed.scheme}://{parsed.hostname}/.../****{tail}"


def validate_webhook_url(url: str) -> str:
    """校验 OpenBot Webhook URL 必须为公网 HTTPS 地址，阻止 SSRF 访问内网。"""
    val = str(url or "").strip()
    parsed = urlparse(val)
    if parsed.scheme != "https":
        raise ValueError("Webhook URL 必须使用 https:// 协议")
    host = (parsed.hostname or "").strip().lower()
    if not host or host in {"localhost", "127.0.0.1", "0.0.0.0", "::1"} or host.endswith(".local"):
        raise ValueError("Webhook URL 禁止指向本地或内网地址")
    if parsed.username is not None or parsed.password is not None:
        raise ValueError("Webhook URL 不允许包含嵌入账密")
    # 校验若直接填写 IP，不得为私有/保留段
    try:
        ip_obj = ipaddress.ip_address(host)
        if ip_obj.is_private or ip_obj.is_loopback or ip_obj.is_link_local or ip_obj.is_reserved:
            raise ValueError("Webhook URL 禁止指向内网 IP")
    except ValueError as exc:
        if "禁止指向" in str(exc):
            raise
    # 对域名做一次轻量解析，拦截解析到私网 IP 的 SSRF 尝试
    try:
        infos = socket.getaddrinfo(host, parsed.port or 443, proto=socket.IPPROTO_TCP)
        for info in infos:
            ip_str = info[4][0]
            ip_obj = ipaddress.ip_address(ip_str)
            if ip_obj.is_private or ip_obj.is_loopback or ip_obj.is_link_local or ip_obj.is_reserved:
                raise ValueError("Webhook 域名解析到内网地址，已拦截")
    except socket.gaierror:
        # DNS 临时波动时不误杀合法 signal.openbot.run 域名
        if host not in {"signal.openbot.run", "signal2.openbot.run", "api.openbot.run"}:
            raise ValueError(f"Webhook 域名无法解析: {host}")
    return val


def generate_api_token() -> tuple[str, str, str]:
    """生成免 SSH 客户端专属 Bearer Token，返回 (明文, 前缀, SHA-256 哈希)。"""
    raw = "obk_live_" + secrets.token_urlsafe(32)
    prefix = raw[:16]
    digest = hashlib.sha256(raw.encode("utf-8")).hexdigest()
    return raw, prefix, digest


def hash_api_token(raw_token: str) -> str:
    return hashlib.sha256(str(raw_token or "").strip().encode("utf-8")).hexdigest()


def normalize_domain(raw: str) -> str:
    s = str(raw or "").strip().lower()
    if not s:
        return ""
    if "://" in s:
        s = s.split("://", 1)[1]
    s = s.split("/", 1)[0].split(":", 1)[0].strip().rstrip(".")
    if s.startswith("www."):
        s = s[4:]
    return s


def make_tenant_slug(user_id: int, username: str) -> str:
    clean = re.sub(r"[^a-z0-9]+", "_", str(username or "").strip().lower()).strip("_")
    if clean and len(clean) >= 2 and re.match(r"^[a-z]", clean):
        return clean[:24]
    return f"u{int(user_id)}"


def sign_openbot_webhook(secret: str, timestamp: str, delivery_id: str, body_bytes: bytes) -> str:
    """按 OpenBot 官方规范计算 HMAC-SHA256 签名。"""
    mac = hmac.new(secret.encode("utf-8"), digestmod=hashlib.sha256)
    mac.update(f"{timestamp}.{delivery_id}.".encode("utf-8"))
    mac.update(body_bytes)
    return f"sha256={mac.hexdigest()}"


def post_openbot_webhook(
    *,
    url: str,
    secret: str,
    event_type: str,
    data: dict[str, Any],
    delivery_id: str | None = None,
    occurred_at: str | None = None,
    user_agent: str = "cfworks-openbot-hub/1.0",
    timeout: float = 12.0,
) -> tuple[int, str, str]:
    """发送标准 OpenBot 签名 Webhook 并返回 (HTTP状态码, 描述, delivery_id)。"""
    now_iso = occurred_at or datetime.now(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")
    ts_str = str(int(time.time()))
    did = delivery_id or f"obhub-{ts_str}-{secrets.token_hex(4)}"
    payload = {
        "type": event_type,
        "occurredAt": now_iso,
        "data": data,
    }
    body_bytes = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    sig = sign_openbot_webhook(secret, ts_str, did, body_bytes)
    req = urllib.request.Request(
        url,
        data=body_bytes,
        method="POST",
        headers={
            "Content-Type": "application/json",
            "x-openbot-timestamp": ts_str,
            "x-openbot-delivery-id": did,
            "x-openbot-signature": sig,
            "User-Agent": user_agent,
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return int(resp.status), "ok", did
    except urllib.error.HTTPError as exc:
        body_hint = ""
        try:
            body_hint = exc.read().decode("utf-8", "replace")[:160]
        except Exception:
            pass
        return int(exc.code), f"http_{exc.code}: {body_hint}".strip(": "), did
    except Exception as exc:
        return 0, f"{exc.__class__.__name__}: {str(exc)[:140]}", did
