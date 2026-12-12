"""订单系统客户信息（PII）按站点严格隔离权限服务模块。

设计口径：
1. 全局客户信息可见白名单（返回 None，无站点限制）：
   - 内置超级管理员（username == 'admin'）
   - 老板本人账号（username == 'michael'）
   - 拥有用户管理权限的全局管理员（role == 'admin' 且 can_manage_users == 1，如 Nada 王录）
2. 其他所有用户（包括站点负责人、普通仓库发货员、财务只读等）：
   - 仅可查看「本人负责的站点（sites.manager == TRIM(users.name)）」与「后台显式授权的国家/站点（user_country_permissions ∪ user_site_permissions）」并集，剔除 user_site_exclusions 排除站点。
   - 站点负责人保留首页大盘汇总统计、全站订单数量/金额/商品视图，但非本人负责站点的客户姓名、邮箱、电话、地址、往来邮件、订单详情与导出全部脱敏/拦截。
   - 仓库发货专员继续按国家授权查看和导出对应国家发货单，不受影响。
   - 财务/合伙人等无站点授权的 viewer 仍可看销售报表与大盘汇总，但无法获取具体客户隐私信息。
"""

from __future__ import annotations

from typing import Any, Iterable

FULL_CUSTOMER_ACCESS_USERNAMES = frozenset({"admin", "michael"})


def _row_val(row: Any, key: str, idx: int = 0) -> Any:
    """兼容 sqlite3.Row / dict / tuple 取值。"""
    if isinstance(row, dict):
        return row.get(key)
    try:
        return row[key]
    except (KeyError, TypeError, IndexError):
        return row[idx]


def _table_exists(conn: Any, table_name: str) -> bool:
    """兼容 SQLite 与 PostgreSQL 检查表是否存在。"""
    if hasattr(conn, "_raw"):
        row = conn.execute(
            "SELECT 1 FROM information_schema.tables WHERE table_schema = 'public' AND table_name = ?",
            (table_name,),
        ).fetchone()
        return row is not None
    row = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?",
        (table_name,),
    ).fetchone()
    return row is not None


def has_full_customer_info_access(user: Any, conn: Any = None) -> bool:
    """判断用户是否拥有查看全站所有客户信息（PII）的全局白名单权限。"""
    if not user or not getattr(user, "is_authenticated", False):
        return False

    username = str(getattr(user, "username", "") or "").strip().lower()
    if username in FULL_CUSTOMER_ACCESS_USERNAMES:
        return True

    is_admin_fn = getattr(user, "is_admin", None)
    is_admin = bool(is_admin_fn() if callable(is_admin_fn) else getattr(user, "role", None) == "admin")
    if not is_admin:
        return False

    # 若已持有数据库连接，优先复用当前连接直接查询，避免在单进程连接池上限较小时嵌套借用新连接引发自锁等待
    if conn is not None and getattr(user, "id", None) is not None:
        try:
            row = conn.execute(
                "SELECT can_manage_users FROM users WHERE id = ?",
                (user.id,),
            ).fetchone()
            if row is not None:
                return bool(_row_val(row, "can_manage_users", 0))
        except Exception:
            pass

    can_manage_fn = getattr(user, "can_manage_users", None)
    if callable(can_manage_fn):
        try:
            return bool(can_manage_fn(conn=conn))
        except TypeError:
            try:
                return bool(can_manage_fn())
            except Exception:
                pass
        except Exception:
            pass
    elif isinstance(can_manage_fn, (bool, int)) and bool(can_manage_fn):
        return True

    return False


def get_user_customer_info_sources(
    user: Any,
    conn: Any = None,
    *,
    conn_factory: Any = None,
) -> list[str] | None:
    """返回当前用户被允许查看客户隐私信息（PII）的站点 URL 列表。

    返回值约定（与 get_user_allowed_sources 保持完全一致）：
    - None：全局无限制，可查看全站所有客户信息。
    - list[str]：仅限这些站点 URL 的客户信息（空列表表示不可查看任何客户明细）。
    """
    if not user or not getattr(user, "is_authenticated", False):
        return []

    own_conn = False
    if conn is None and conn_factory is not None:
        conn = conn_factory()
        own_conn = True

    try:
        if has_full_customer_info_access(user, conn=conn):
            return None

        if conn is None:
            return []

        user_id = getattr(user, "id", None)
        user_name = str(getattr(user, "name", "") or "").strip()

        granted_countries: set[str] = set()
        if user_id is not None and _table_exists(conn, "user_country_permissions"):
            granted_countries = {
                str(_row_val(r, "country", 0) or "").strip()
                for r in conn.execute(
                    "SELECT country FROM user_country_permissions WHERE user_id = ?",
                    (user_id,),
                ).fetchall()
                if _row_val(r, "country", 0)
            }

        excluded_ids: set[int] = set()
        if user_id is not None and _table_exists(conn, "user_site_exclusions"):
            excluded_ids = {
                int(_row_val(r, "site_id", 0))
                for r in conn.execute(
                    "SELECT site_id FROM user_site_exclusions WHERE user_id = ?",
                    (user_id,),
                ).fetchall()
                if _row_val(r, "site_id", 0) is not None
            }

        explicit_ids: set[int] = set()
        if user_id is not None and _table_exists(conn, "user_site_permissions"):
            explicit_ids = {
                int(_row_val(r, "site_id", 0))
                for r in conn.execute(
                    "SELECT site_id FROM user_site_permissions WHERE user_id = ?",
                    (user_id,),
                ).fetchall()
                if _row_val(r, "site_id", 0) is not None
            }

        urls: list[str] = []
        seen: set[str] = set()
        for row in conn.execute("SELECT id, url, country, manager FROM sites").fetchall():
            sid = int(_row_val(row, "id", 0))
            url = str(_row_val(row, "url", 1) or "").strip()
            country = str(_row_val(row, "country", 2) or "").strip()
            manager = str(_row_val(row, "manager", 3) or "").strip()
            if not url or sid in excluded_ids:
                continue

            is_managed = bool(user_name and manager and manager == user_name)
            is_country_granted = bool(country and country in granted_countries)
            is_explicit_granted = sid in explicit_ids

            if is_managed or is_country_granted or is_explicit_granted:
                if url not in seen:
                    seen.add(url)
                    urls.append(url)
        return urls
    finally:
        if own_conn and conn is not None:
            conn.close()


def can_view_order_customer_info(
    source_url: str | None,
    customer_sources: Iterable[str] | None,
) -> bool:
    """校验某条订单的来源站点是否在用户的客户隐私可见范围内。"""
    if customer_sources is None:
        return True
    src = str(source_url or "").strip()
    if not src:
        return False
    return src in set(customer_sources)


def mask_order_customer_fields(order_dict: dict[str, Any]) -> dict[str, Any]:
    """对非本人负责站点的订单字典做彻底服务端脱敏，防止客户 PII 进入前端源码。"""
    order_dict["customer_hidden"] = True
    order_dict["customer_name"] = ""
    order_dict["customer_email"] = ""
    order_dict["customer_phone"] = ""
    order_dict["customer_address"] = ""
    order_dict["customer_address_2"] = ""
    order_dict["customer_inpost_id"] = ""
    order_dict["customer_social"] = ""
    order_dict["customer_note"] = ""
    order_dict["dpd_address"] = ""
    order_dict["billing"] = "{}"
    order_dict["shipping"] = "{}"
    order_dict["customer_risk"] = None
    return order_dict


def customer_scope_sql_clause(
    customer_sources: list[str] | None,
    column: str = "source",
) -> tuple[str | None, list[Any]]:
    """生成用于 SQL WHERE 的站点范围条件与参数列表。

    - customer_sources is None -> (None, []) 表示无需追加限制
    - customer_sources == []   -> ('1=0', []) 表示无任何可见站点
    - 否则返回 (f'{column} IN (?, ...)', list(customer_sources))
    """
    if customer_sources is None:
        return None, []
    if not customer_sources:
        return "1=0", []
    placeholders = ", ".join(["?"] * len(customer_sources))
    return f"{column} IN ({placeholders})", list(customer_sources)
