"""Request identity and the deliberately small SQL surface of the legacy reader."""

from __future__ import annotations

import re
from typing import Any

FROZEN_LEGACY_PARTNER_USER_IDS = frozenset({10, 11, 18})
LEGACY_VISIBLE_ORDERS_VIEW = "legacy_partner_visible_orders"
DENIED = "当前账号仅可查看本人已核实的历史记录"
_ORDER_FIELDS = (
    "id,number,source,date_created,status,currency,total,shipping_total,"
    "carrier_status,carrier_status_at,delivery_confirmed,is_undelivered,"
    "undelivered_at,shipping_loss_amount,is_problem_return,problem_return_at,"
    "product_loss_amount,refunds"
)
_STATEMENT_FIELDS = (
    "id,partner_id,period_year,period_month,status,total_orders,total_gross_pln,"
    "total_net_pln,partner_profit_pln,our_receivable_pln,currency"
)
_SNAPSHOT_FIELDS = (
    "statement_id,order_id,order_number,status_at_gen,total_at_gen,shipping_at_gen,"
    "shipping_loss_at_gen,is_undelivered_at_gen,currency_at_gen,date_created"
)


def frozen_user_id(value: Any) -> int | None:
    if value is None:
        return None
    try:
        uid = int(value)
    except (ValueError, TypeError) as exc:
        raise PermissionError(DENIED) from exc
    return uid if uid in FROZEN_LEGACY_PARTNER_USER_IDS else None


def request_user_id() -> int | None:
    # user_loader itself uses this adapter. Never resolve current_user here.
    from flask import g, has_request_context, session

    if not has_request_context():
        return None
    session_id = frozen_user_id(session.get("_user_id"))
    loaded = getattr(g, "_login_user", None)
    loaded_id = frozen_user_id(getattr(loaded, "id", None))
    if session_id and loaded_id and session_id != loaded_id:
        raise PermissionError(DENIED)
    return session_id or loaded_id


def is_frozen_legacy_partner_user(user: Any = None) -> bool:
    if user is None:
        return request_user_id() is not None
    return bool(getattr(user, "is_authenticated", False) and
                frozen_user_id(getattr(user, "id", None)) is not None)


def is_readonly_allowed_mutation_path(path: str) -> bool:
    return path in {"/login", "/logout", "/api/user/preferences", "/api/users/change-password"}


# A full match is intentional. No arbitrary expressions, functions, CTEs,
# secondary relations, comments embedded in identifiers, or statement batches.
_IDENT = r'(?:"[a-z_][a-z_0-9]*"|[a-z_][a-z_0-9]*)'
_COLUMN = rf'(?:{_IDENT}\s*\.\s*)?{_IDENT}'
_FIELD = rf'(?:\*|{_COLUMN}|(?:count|sum|min|max|avg)\s*\(\s*(?:\*|{_COLUMN})\s*\))'
_PROJECTION = rf'{_FIELD}(?:\s+as\s+{_IDENT})?'
_BIND = r'(?:\?|%s)'
_FILTER = rf'{_COLUMN}\s*=\s*{_BIND}'
_SORT = rf'{_COLUMN}(?:\s+(?:asc|desc))?'
_READ = re.compile(
    rf'(?P<head>select\s+(?:distinct\s+)?{_PROJECTION}(?:\s*,\s*{_PROJECTION})*\s+from\s+)'
    rf'(?:(?:"public"|public)\s*\.\s*)?"?(?P<table>orders|history_pending|history_recon|reconciliation_statements|reconciliation_statement_orders)"?'
    rf'(?P<alias>\s+(?:as\s+)?(?!where\b|order\b|limit\b|group\b){_IDENT})?'
    rf'(?P<tail>(?:\s+where\s+{_FILTER}(?:\s+and\s+{_FILTER})*)?'
    rf'(?:\s+group\s+by\s+{_COLUMN}(?:\s*,\s*{_COLUMN})*)?'
    rf'(?:\s+order\s+by\s+{_SORT}(?:\s*,\s*{_SORT})*)?'
    rf'(?:\s+limit\s+{_BIND}(?:\s+offset\s+{_BIND})?)?)',
    re.ASCII | re.IGNORECASE,
)
_AUTH_READ = re.compile(
    r'select (?:\*|can_view_reconciliation|can_view_shipping) from users where id\s*=\s*\?'
    r'|select partner_id from partner_users where user_id\s*=\s*\?'
    r'|select preference_key, preference_value from user_preferences where user_id\s*=\s*\?'
)
_PASSWORD = "update users set password_hash = ? where id = ?"
_PREFERENCE = (
    "insert or replace into user_preferences (user_id, preference_key, preference_value) "
    "values (?, ?, ?)"
)


def _single_sql(sql: str) -> str:
    if not isinstance(sql, str):
        raise PermissionError(DENIED)
    # Only strip leading comments, never splice tokens. Reject ambiguous lexing.
    text = sql.strip()
    while text.startswith(("--", "/*")):
        if text.startswith("--"):
            text = re.split(r"[\r\n]", text, maxsplit=1)[-1].lstrip() if re.search(r"[\r\n]", text) else ""
        else:
            comment, end, text = text[2:].partition("*/")
            if not end or "/*" in comment:
                raise PermissionError(DENIED)
            text = text.lstrip()
    return text.removesuffix(";").rstrip()


def _self_write(normalized: str, params) -> bool:
    from flask import has_request_context, request

    if not has_request_context() or request.method != "POST":
        return False
    uid = request_user_id()
    if uid is None:
        return False
    if normalized == _PASSWORD:
        return (request.endpoint == "change_own_password" and request.path == "/api/users/change-password"
                and len(params) == 2 and str(params[1]) == str(uid))
    if normalized == _PREFERENCE:
        return (request.endpoint == "user_preferences_api" and request.path == "/api/user/preferences"
                and len(params) == 3 and str(params[0]) == str(uid) and params[1] == "source_display_mode")
    return False


def check_db_write_allowed_for_legacy_partner(sql: str, params=()) -> None:
    text = _single_sql(sql)
    normalized = " ".join(text.lower().split())
    if _READ.fullmatch(text) or _AUTH_READ.fullmatch(normalized):
        return
    if re.fullmatch(r"pragma busy_timeout=[0-9]+", normalized) or _self_write(normalized, params):
        return
    raise PermissionError(DENIED)


def rewrite_orders_sql_for_legacy_partner(sql: str, code_spans_fn=None, *, params=(), postgres=True) -> str:
    """Compile only the reader's SQL grammar. Rebuild the FROM clause by identity.

    The inner projection prevents SELECT * from returning customer data, live
    notes or the scope keys. The session ID is validated against three integers.
    """
    uid = request_user_id()
    if uid is None:
        raise PermissionError(DENIED)
    text = _single_sql(sql)
    normalized = " ".join(text.lower().split())
    if _AUTH_READ.fullmatch(normalized):
        if len(params) != 1 or str(params[0]) != str(uid):
            raise PermissionError(DENIED)
        return text
    match = _READ.fullmatch(text)
    if not match:
        if re.fullmatch(r"pragma busy_timeout=[0-9]+", normalized) or _self_write(normalized, params):
            return text
        raise PermissionError(DENIED)

    schema = "public." if postgres else "main."
    table = match["table"].lower()
    statements = schema + "legacy_partner_statement_access"
    if postgres and uid == 18:
        # Keep the same ceiling even if the preceding view version is restored.
        statements = (
            f"(SELECT s.* FROM {statements} s "
            f"JOIN {schema}legacy_partner_statement_evidence e "
            "ON e.user_id=s.user_id AND e.statement_id=s.id AND e.partner_id=s.partner_id "
            f"JOIN {schema}legacy_partner_statement_manifest m ON m.statement_id=s.id "
            "AND e.header_sha256=m.header_sha256 AND e.rows_sha256=m.rows_sha256 "
            "AND e.snapshot_rows=m.snapshot_rows "
            "WHERE s.snapshot_count IS NULL OR e.allow_details)"
        )
    if table == "orders":
        inner = (
            f"SELECT {_ORDER_FIELDS} FROM {schema}{LEGACY_VISIBLE_ORDERS_VIEW} "
            f"WHERE id IN (SELECT order_id FROM {schema}legacy_partner_order_access WHERE user_id={uid})"
        )
    elif table in ("history_pending", "history_recon"):
        # These virtual relations are sealed here. They never call live
        # shipping handlers or expose the entire country's financial data.
        fields = ", ".join("v." + name for name in _ORDER_FIELDS.split(","))
        projection = ""
        if table == "history_pending":
            criteria = ("u.can_view_shipping AND v.status IN ('processing','partial-shipped','offline') "
                        "AND NOT COALESCE(v.delivery_confirmed,FALSE) AND NOT COALESCE(v.is_undelivered,FALSE)")
        else:
            projection = (", a.partner_id, substr(v.date_created,1,4) AS period_year, "
                          "substr(v.date_created,6,2) AS period_month")
            criteria = (f"u.can_view_reconciliation AND EXISTS (SELECT 1 FROM {schema}partner_users pu "
                        "WHERE pu.user_id = a.user_id AND pu.partner_id = a.partner_id)")
            if postgres and uid == 18:
                # A header-only allowance must never imply order-level finance access.
                criteria += (
                    f" AND EXISTS (SELECT 1 FROM {statements} st "
                    f"JOIN {schema}reconciliation_statement_orders so ON so.statement_id=st.id "
                    "WHERE st.user_id=a.user_id AND st.partner_id=a.partner_id "
                    "AND st.snapshot_count IS NOT NULL AND so.order_id=a.order_id "
                    "AND so.date_created=a.date_created)"
                )
        inner = (
            f"SELECT {fields}{projection} FROM {schema}{LEGACY_VISIBLE_ORDERS_VIEW} v "
            f"JOIN {schema}legacy_partner_order_access a ON a.order_id = v.id "
            f"JOIN {schema}users u ON u.id = a.user_id WHERE a.user_id={uid} AND {criteria}"
        )
    elif table == "reconciliation_statements":
        snapshot = "snapshot_count" if postgres else "total_orders AS snapshot_count"
        inner = (f"SELECT {_STATEMENT_FIELDS},{snapshot} FROM {statements} AS scoped_statements "
                 f"WHERE user_id={uid}")
    else:
        available = " AND snapshot_count IS NOT NULL" if postgres else ""
        inner = (
            f"SELECT {_SNAPSHOT_FIELDS} FROM {schema}reconciliation_statement_orders "
            f"WHERE statement_id IN (SELECT id FROM {statements} AS scoped_statements WHERE user_id={uid}{available})"
        )
    alias = match["alias"] or f" AS {table}"
    return f"{match['head']}({inner}){alias}{match['tail']}"
