#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""OpenBot 多租户接入中心：Flask 蓝图（Web 控制台 + 超管总控 + 免 SSH Bearer Token 网关）。"""

from __future__ import annotations

from functools import wraps

from flask import Blueprint, jsonify, render_template, request
from flask_login import current_user, login_required

import openbot_hub_service as svc

openbot_hub_bp = Blueprint("openbot_hub", __name__)


@openbot_hub_bp.app_context_processor
def inject_openbot_hub_perms():
    """向所有模板注入导航栏可见性变量，零侵入 app.py。"""
    try:
        if not current_user.is_authenticated:
            return {"can_use_openbot": False, "is_openbot_super_admin": False}
        is_super = getattr(current_user, "username", None) == "admin"
        allowed = is_super or bool(getattr(current_user, "can_use_openbot", lambda: False)())
        return {"can_use_openbot": allowed, "is_openbot_super_admin": is_super}
    except Exception:
        return {"can_use_openbot": False, "is_openbot_super_admin": False}


def _is_super_admin() -> bool:
    return bool(current_user.is_authenticated and getattr(current_user, "username", None) == "admin")


def _can_use_openbot() -> bool:
    if not current_user.is_authenticated:
        return False
    return _is_super_admin() or bool(getattr(current_user, "can_use_openbot", lambda: False)())


def _require_ajax():
    if request.headers.get("X-Requested-With") != "XMLHttpRequest":
        return jsonify({"ok": False, "error": "CSRF 校验失败，请通过页面操作"}), 403
    return None


def openbot_web_required(fn):
    @wraps(fn)
    @login_required
    def wrapped(*args, **kwargs):
        if not _can_use_openbot():
            if request.path.startswith("/api/"):
                return jsonify({"ok": False, "error": "您尚未开通 OpenBot 自动化接入权限，请联系管理员在用户管理中开启"}), 403
            return render_template("openbot_hub.html", forbidden_openbot=True), 403
        return fn(*args, **kwargs)

    return wrapped


def openbot_super_admin_required(fn):
    @wraps(fn)
    @login_required
    def wrapped(*args, **kwargs):
        if not _is_super_admin():
            return jsonify({"ok": False, "error": "仅超级管理员可访问团队总控台"}), 403
        return fn(*args, **kwargs)

    return wrapped


def openbot_token_required(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        try:
            client_ip = request.headers.get("X-Forwarded-For", request.remote_addr or "").split(",")[0].strip()
            tenant = svc.authenticate_bearer_token(request.headers.get("Authorization", ""), client_ip=client_ip)
            return fn(tenant, *args, **kwargs)
        except svc.HubServiceError as exc:
            return jsonify({"ok": False, "error": str(exc), "code": exc.code}), exc.status_code
        except Exception as exc:
            return jsonify({"ok": False, "error": f"内部错误: {exc.__class__.__name__}"}), 500

    return wrapped


def _handle_json_call(fn):
    try:
        return jsonify(fn())
    except svc.HubServiceError as exc:
        return jsonify({"ok": False, "error": str(exc), "code": exc.code}), exc.status_code
    except ValueError as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"ok": False, "error": f"操作失败: {str(exc)[:220]}"}), 500


# ======================== 1. Web 页面入口 ========================

@openbot_hub_bp.route("/openbot-hub", methods=["GET"])
@openbot_web_required
def hub_page():
    return render_template("openbot_hub.html", forbidden_openbot=False)


# ======================== 2. Web 控制台个人租户 AJAX API ========================

@openbot_hub_bp.route("/api/openbot-hub/me", methods=["GET"])
@openbot_web_required
def api_me():
    return _handle_json_call(lambda: svc.get_tenant_dashboard(current_user.id))


@openbot_hub_bp.route("/api/openbot-hub/sites", methods=["POST"])
@openbot_web_required
def api_save_sites():
    bad = _require_ajax()
    if bad:
        return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(lambda: svc.save_tenant_sites(current_user.id, body.get("sites") or []))


@openbot_hub_bp.route("/api/openbot-hub/webhooks/<channel>", methods=["POST"])
@openbot_web_required
def api_save_webhook(channel: str):
    bad = _require_ajax()
    if bad:
        return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(lambda: svc.save_webhook_route(current_user.id, channel, body))


@openbot_hub_bp.route("/api/openbot-hub/webhooks/<channel>/test", methods=["POST"])
@openbot_web_required
def api_test_webhook(channel: str):
    bad = _require_ajax()
    if bad:
        return bad
    return _handle_json_call(lambda: svc.test_webhook_route(current_user.id, channel))


@openbot_hub_bp.route("/api/openbot-hub/tokens", methods=["POST"])
@openbot_web_required
def api_create_token():
    bad = _require_ajax()
    if bad:
        return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(lambda: svc.create_api_token(current_user.id, body.get("name") or "OpenBot桌面端"))


@openbot_hub_bp.route("/api/openbot-hub/tokens/<int:token_id>", methods=["DELETE"])
@openbot_web_required
def api_revoke_token(token_id: int):
    bad = _require_ajax()
    if bad:
        return bad
    return _handle_json_call(lambda: svc.revoke_api_token(current_user.id, token_id))


@openbot_hub_bp.route("/api/openbot-hub/mail/accounts", methods=["POST"])
@openbot_web_required
def api_save_mail_account():
    bad = _require_ajax()
    if bad:
        return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(lambda: svc.save_mail_account(current_user.id, body))


@openbot_hub_bp.route("/api/openbot-hub/mail/accounts/<int:account_id>", methods=["DELETE"])
@openbot_web_required
def api_delete_mail_account(account_id: int):
    bad = _require_ajax()
    if bad:
        return bad
    return _handle_json_call(lambda: svc.delete_mail_account(current_user.id, account_id))


@openbot_hub_bp.route("/api/openbot-hub/mail/accounts/<int:account_id>/test", methods=["POST"])
@openbot_web_required
def api_test_mail_account(account_id: int):
    bad = _require_ajax()
    if bad:
        return bad
    return _handle_json_call(lambda: svc.test_mail_account_imap(current_user.id, account_id))


@openbot_hub_bp.route("/api/openbot-hub/mail/accounts/<int:account_id>/sync-now", methods=["POST"])
@openbot_web_required
def api_sync_mail_account(account_id: int):
    bad = _require_ajax()
    if bad:
        return bad
    return _handle_json_call(lambda: svc.sync_mail_account_now(current_user.id, account_id))


@openbot_hub_bp.route("/api/openbot-hub/mail/smtp", methods=["POST"])
@openbot_web_required
def api_save_smtp():
    bad = _require_ajax()
    if bad:
        return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(lambda: svc.save_smtp_profile(current_user.id, body))


@openbot_hub_bp.route("/api/openbot-hub/mail/smtp/<int:profile_id>", methods=["DELETE"])
@openbot_web_required
def api_delete_smtp(profile_id: int):
    bad = _require_ajax()
    if bad:
        return bad
    return _handle_json_call(lambda: svc.delete_smtp_profile(current_user.id, profile_id))


@openbot_hub_bp.route("/api/openbot-hub/mail/smtp/<int:profile_id>/test", methods=["POST"])
@openbot_web_required
def api_test_smtp(profile_id: int):
    bad = _require_ajax()
    if bad:
        return bad
    return _handle_json_call(lambda: svc.test_smtp_profile(current_user.id, profile_id))


@openbot_hub_bp.route("/api/openbot-hub/social/settings", methods=["POST"])
@openbot_web_required
def api_social_settings():
    bad = _require_ajax()
    if bad:
        return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(lambda: svc.save_social_settings(current_user.id, body))


@openbot_hub_bp.route("/api/openbot-hub/social/tg-bot", methods=["POST"])
@openbot_web_required
def api_save_tg_bot():
    bad = _require_ajax()
    if bad:
        return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(lambda: svc.save_tg_bot_channel(current_user.id, body))


@openbot_hub_bp.route("/api/openbot-hub/social/channels/<int:channel_id>", methods=["DELETE"])
@openbot_web_required
def api_delete_social_channel(channel_id: int):
    bad = _require_ajax()
    if bad:
        return bad
    return _handle_json_call(lambda: svc.delete_social_channel(current_user.id, channel_id))


@openbot_hub_bp.route("/api/openbot-hub/social/wa/<action>", methods=["GET", "POST"])
@openbot_web_required
def api_wa_action(action: str):
    if request.method == "POST":
        bad = _require_ajax()
        if bad:
            return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(lambda: svc.wa_bridge_action(current_user.id, action, body))


@openbot_hub_bp.route("/api/openbot-hub/social/tg-user/<action>", methods=["GET", "POST"])
@openbot_web_required
def api_tg_user_action(action: str):
    if request.method == "POST":
        bad = _require_ajax()
        if bad:
            return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(lambda: svc.tg_user_bridge_action(current_user.id, action, body))


# ======================== 3. 超管团队总控台 AJAX API ========================

@openbot_hub_bp.route("/api/openbot-hub/admin/overview", methods=["GET"])
@openbot_super_admin_required
def api_admin_overview():
    return _handle_json_call(svc.get_admin_overview)


@openbot_hub_bp.route("/api/openbot-hub/admin/users/<int:target_user_id>/toggle", methods=["POST"])
@openbot_super_admin_required
def api_admin_toggle_user(target_user_id: int):
    bad = _require_ajax()
    if bad:
        return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(
        lambda: svc.admin_toggle_user_openbot(
            current_user.username,
            target_user_id,
            bool(body.get("enabled")),
            bool(body.get("auto_bind_sites", False)),
        )
    )


@openbot_hub_bp.route("/api/openbot-hub/admin/tenants/<int:tenant_id>/permissions", methods=["POST"])
@openbot_super_admin_required
def api_admin_update_perms(tenant_id: int):
    bad = _require_ajax()
    if bad:
        return bad
    body = request.get_json(silent=True) or {}
    return _handle_json_call(lambda: svc.admin_update_tenant_permissions(current_user.username, tenant_id, body))


# ======================== 4. 免 SSH 同事端受控网关 API（Bearer Token） ========================

@openbot_hub_bp.route("/api/openbot/v1/health", methods=["GET"])
@openbot_token_required
def gw_health(tenant):
    return jsonify(
        {
            "ok": True,
            "tenant": tenant["slug"],
            "display_name": tenant["display_name"],
            "bound_domains": sorted(tenant["bound_domains"]),
            "permissions": {
                "allow_mail_send": bool(tenant["allow_mail_send"]),
                "allow_order_cancel_cod": bool(tenant["allow_order_cancel_cod"]),
                "allow_order_cancel_paid": bool(tenant["allow_order_cancel_paid"]),
                "allow_order_note": bool(tenant["allow_order_note"]),
                "allow_social_send": bool(tenant["allow_social_send"]),
            },
        }
    )


@openbot_hub_bp.route("/api/openbot/v1/cfworks/pull", methods=["GET"])
@openbot_token_required
def gw_cfworks_pull(tenant):
    limit = request.args.get("limit", 50, type=int)
    return _handle_json_call(lambda: svc.gateway_cfworks_pull(tenant, limit=limit))


@openbot_hub_bp.route("/api/openbot/v1/cfworks/ack", methods=["POST"])
@openbot_token_required
def gw_cfworks_ack(tenant):
    body = request.get_json(silent=True) or {}
    return _handle_json_call(
        lambda: svc.gateway_cfworks_ack(
            tenant,
            ack_all=bool(body.get("ack_all")),
            up_to_id=str(body.get("up_to_id") or "").strip(),
            event_ids=body.get("event_ids"),
        )
    )


@openbot_hub_bp.route("/api/openbot/v1/orders/query", methods=["GET"])
@openbot_token_required
def gw_orders_query(tenant):
    q = request.args.get("q", "").strip()
    limit = request.args.get("limit", 15, type=int)
    return _handle_json_call(lambda: svc.gateway_orders_query(tenant, q, limit=limit))


@openbot_hub_bp.route("/api/openbot/v1/orders/cancel", methods=["POST"])
@openbot_token_required
def gw_order_cancel(tenant):
    body = request.get_json(silent=True) or {}
    return _handle_json_call(
        lambda: svc.gateway_order_cancel(
            tenant,
            str(body.get("order_id") or "").strip(),
            reason=str(body.get("reason") or "").strip(),
            dry_run=bool(body.get("dry_run", False)),
        )
    )


@openbot_hub_bp.route("/api/openbot/v1/orders/note", methods=["POST"])
@openbot_token_required
def gw_order_note(tenant):
    body = request.get_json(silent=True) or {}
    return _handle_json_call(
        lambda: svc.gateway_order_add_note(
            tenant,
            str(body.get("order_id") or "").strip(),
            str(body.get("note") or "").strip(),
            idempotency_key=str(body.get("idempotency_key") or "").strip(),
            dry_run=bool(body.get("dry_run", False)),
        )
    )


@openbot_hub_bp.route("/api/openbot/v1/mail/scan", methods=["GET"])
@openbot_token_required
def gw_mail_scan(tenant):
    hours = request.args.get("hours", 24, type=int)
    only_unreplied = request.args.get("only_unreplied", "1").lower() not in {"0", "false", "no"}
    return _handle_json_call(lambda: svc.gateway_mail_scan(tenant, hours=hours, only_unreplied=only_unreplied))


@openbot_hub_bp.route("/api/openbot/v1/mail/send-reply", methods=["POST"])
@openbot_token_required
def gw_mail_send_reply(tenant):
    body = request.get_json(silent=True) or {}
    return _handle_json_call(
        lambda: svc.gateway_mail_send_reply(
            tenant,
            to_email=str(body.get("to_email") or "").strip(),
            from_email=str(body.get("from_email") or "").strip(),
            subject=str(body.get("subject") or "").strip(),
            body_text=str(body.get("body_text") or ""),
            in_reply_to=str(body.get("in_reply_to") or "").strip(),
            references=str(body.get("references") or "").strip(),
            thread_key=str(body.get("thread_key") or "").strip(),
            msg_id=str(body.get("msg_id") or "").strip(),
            dry_run=bool(body.get("dry_run", False)),
        )
    )


@openbot_hub_bp.route("/api/openbot/v1/mail/mark-escalated", methods=["POST"])
@openbot_token_required
def gw_mail_mark_escalated(tenant):
    body = request.get_json(silent=True) or {}
    return _handle_json_call(
        lambda: svc.gateway_mail_mark_escalated(
            tenant,
            thread_key=str(body.get("thread_key") or "").strip(),
            msg_id=str(body.get("msg_id") or "").strip(),
            reason=str(body.get("reason") or "").strip(),
        )
    )


@openbot_hub_bp.route("/api/openbot/v1/social/scan", methods=["GET"])
@openbot_token_required
def gw_social_scan(tenant):
    hours = request.args.get("hours", 72, type=int)
    include_replied = request.args.get("include_replied", "0").lower() in {"1", "true", "yes"}
    return _handle_json_call(lambda: svc.gateway_social_scan(tenant, hours=hours, include_replied=include_replied))


@openbot_hub_bp.route("/api/openbot/v1/social/send-reply", methods=["POST"])
@openbot_token_required
def gw_social_send_reply(tenant):
    body = request.get_json(silent=True) or {}
    return _handle_json_call(
        lambda: svc.gateway_social_send_reply(
            tenant,
            thread_key=str(body.get("thread_key") or "").strip(),
            text=str(body.get("text") or ""),
            zh_summary=str(body.get("zh_summary") or "").strip(),
            special_alert=bool(body.get("special_alert", False)),
        )
    )


@openbot_hub_bp.route("/api/openbot/v1/social/mark-ignored", methods=["POST"])
@openbot_token_required
def gw_social_mark_ignored(tenant):
    body = request.get_json(silent=True) or {}
    return _handle_json_call(
        lambda: svc.gateway_social_mark_ignored(
            tenant,
            thread_key=str(body.get("thread_key") or "").strip(),
            permanent_skip=bool(body.get("permanent_skip", False)),
            reason=str(body.get("reason") or "").strip(),
        )
    )
