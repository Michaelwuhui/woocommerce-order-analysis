"""波兰旧合作仓账号（金毅 #10、金谷 #11、钱品宏 #18）历史存量订单只读与捷克仓订单隔离模块。

设计边界（2026-12-16 Michael 亲批方案 A）：
1. 目标受限账号仅保留既有波兰仓历史订单、物流与对账的只读查看权限，关闭一切发货/打单/改单/同步写权限。
2. 目标受限账号仅可查看切仓截止线（2026-12-16 12:00:00）前的既有历史波兰仓订单，
   自动过滤并物理隐藏所有捷克 02 仓订单（含 2026-12-16 当日切仓新品/新 SKU 单及截止线后的全部新单）。
3. 内部管理员、各站点负责人、财务、澳洲发货及无请求上下文的后台同步守护进程 100% 不受影响。
"""

from __future__ import annotations

import re
from typing import Any, Callable, Iterable

FROZEN_LEGACY_PARTNER_USER_IDS: frozenset[int] = frozenset({10, 11, 18})
LEGACY_VISIBLE_ORDERS_VIEW = "legacy_partner_visible_orders"

_READONLY_ALLOWED_POST_PATHS: frozenset[str] = frozenset({
    "/login",
    "/logout",
    "/api/user/preferences",
    "/api/users/change-password",
})

_SQL_RESERVED_AFTER_TABLE = (
    r"WHERE|GROUP|ORDER|LIMIT|OFFSET|LEFT|RIGHT|INNER|OUTER|CROSS|FULL|NATURAL|"
    r"JOIN|ON|USING|UNION|INTERSECT|EXCEPT|HAVING|WINDOW|FOR|FETCH"
)

_ORDERS_TABLE_REF_RE = re.compile(
    r"\b(?P<kw>FROM|JOIN)\s+(?:public\.)?orders\b"
    r"(?P<alias>\s+AS\s+[A-Za-z_][\w$]*|\s+(?!(" + _SQL_RESERVED_AFTER_TABLE + r")\b)[A-Za-z_][\w$]*)?",
    flags=re.IGNORECASE,
)

_READ_QUERY_PREFIX_RE = re.compile(r"^\s*(?:WITH|SELECT)\b", flags=re.IGNORECASE)
_WRITE_QUERY_PREFIX_RE = re.compile(
    r"^\s*(?:INSERT|UPDATE|DELETE|ALTER|DROP|TRUNCATE|CREATE|REPLACE)\b",
    flags=re.IGNORECASE,
)
_ALLOWED_WRITE_TABLE_RE = re.compile(
    r"^\s*(?:INSERT\s+(?:OR\s+\w+\s+)?INTO|UPDATE|DELETE\s+FROM)\s+(?:public\.)?user_preferences\b",
    flags=re.IGNORECASE,
)


def is_frozen_legacy_partner_user(user: Any = None) -> bool:
    """判断给定用户对象（或当前 Flask 请求会话）是否属于冻结只读的波兰旧合作仓账号。
    注意：严禁在此处直接解引用 flask_login.current_user，以免在 user_loader 首次查库时递归借连接耗尽连接池。
    """
    if user is not None:
        if not getattr(user, "is_authenticated", False):
            return False
        try:
            return int(getattr(user, "id", 0) or 0) in FROZEN_LEGACY_PARTNER_USER_IDS
        except (TypeError, ValueError):
            return False
    try:
        from flask import g, has_request_context, session
        if not has_request_context():
            return False
        loaded = getattr(g, "_login_user", None)
        if loaded is not None:
            if not getattr(loaded, "is_authenticated", False):
                return False
            return int(getattr(loaded, "id", 0) or 0) in FROZEN_LEGACY_PARTNER_USER_IDS
        raw_uid = session.get("_user_id")
        if not raw_uid:
            return False
        return int(raw_uid) in FROZEN_LEGACY_PARTNER_USER_IDS
    except Exception:
        return False


def is_readonly_allowed_mutation_path(path: str) -> bool:
    p = (path or "").rstrip("/")
    return p in _READONLY_ALLOWED_POST_PATHS or (path or "") in _READONLY_ALLOWED_POST_PATHS


def rewrite_orders_sql_for_legacy_partner(
    sql: str,
    code_spans_fn: Callable[[str], Iterable[tuple[int, int]]] | None = None,
) -> str:
    """在冻结只读合伙人的 Web 请求上下文中，将 SELECT 查询中的 orders 表透明替换为存量可见视图。"""
    if not sql or "orders" not in sql.lower():
        return sql
    if not _READ_QUERY_PREFIX_RE.match(sql):
        return sql

    def _repl(match: re.Match[str]) -> str:
        kw = match.group("kw")
        alias = match.group("alias")
        if alias:
            return f"{kw} {LEGACY_VISIBLE_ORDERS_VIEW}{alias}"
        return f"{kw} {LEGACY_VISIBLE_ORDERS_VIEW} AS orders"

    if code_spans_fn is None:
        return _ORDERS_TABLE_REF_RE.sub(_repl, sql)

    spans = list(code_spans_fn(sql))
    if not spans:
        return sql
    parts: list[str] = []
    cursor = 0
    for start, end in spans:
        if start > cursor:
            parts.append(sql[cursor:start])
        parts.append(_ORDERS_TABLE_REF_RE.sub(_repl, sql[start:end]))
        cursor = end
    if cursor < len(sql):
        parts.append(sql[cursor:])
    return "".join(parts)


def check_db_write_allowed_for_legacy_partner(sql: str) -> None:
    """数据库游标级兜底防写保护：阻止冻结只读合伙人执行非个人偏好类的数据库写语句。"""
    if not _WRITE_QUERY_PREFIX_RE.match(sql or ""):
        return
    try:
        from flask import has_request_context, request
        if has_request_context() and is_readonly_allowed_mutation_path(request.path):
            return
    except Exception:
        pass
    if _ALLOWED_WRITE_TABLE_RE.match(sql or ""):
        return
    raise PermissionError("当前账号已切换为历史订单只读模式，禁止执行写操作")
