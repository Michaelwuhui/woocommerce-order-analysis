"""Frozen legacy partners: historical reads only."""

from __future__ import annotations

import json
import re
from contextlib import closing
from html import escape
from urllib.parse import urlencode

from flask import Response, jsonify, request

import db_backend
from legacy_partner_scope import (
    DENIED,
    frozen_user_id,
    request_user_id,
)


_ACCOUNT_ENDPOINTS = {
    ("login", "/login", "GET"),
    ("login", "/login", "POST"),
    ("logout", "/logout", "GET"),
    ("user_preferences_api", "/api/user/preferences", "GET"),
    ("user_preferences_api", "/api/user/preferences", "POST"),
    ("change_own_password", "/api/users/change-password", "POST"),
}

_ORDER_PAGES = {"dashboard", "orders", "shipping"}

_ORDER_COLUMNS = (
    "id, number, source, date_created, status, currency, total, "
    "shipping_total, carrier_status, carrier_status_at, "
    "delivery_confirmed, is_undelivered, undelivered_at, "
    "shipping_loss_amount, is_problem_return, problem_return_at, "
    "product_loss_amount, refunds"
)


def _deny():
    return jsonify(error=DENIED, readonly=True), 403


def _missing():
    return jsonify(error="历史记录不存在或无权查看"), 404


def historical_sources(connection_factory, user_id):
    uid = frozen_user_id(user_id)
    if uid is None:
        raise PermissionError(DENIED)

    active = request_user_id()
    if active is not None and active != uid:
        raise PermissionError(DENIED)

    with closing(connection_factory()) as conn:
        if active is not None:
            rows = conn.execute(
                "SELECT DISTINCT source FROM orders ORDER BY source"
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT DISTINCT source "
                "FROM legacy_partner_order_access "
                "WHERE user_id = ? ORDER BY source",
                (uid,),
            ).fetchall()
    return [row["source"] for row in rows]


def _paging():
    page = min(max(request.args.get("page", 1, type=int), 1), 100000)
    size = min(max(request.args.get("per_page", 50, type=int), 1), 100)
    return size, (page - 1) * size


def _safe_refunds(value):
    if not value:
        return []

    try:
        rows = json.loads(value) if isinstance(value, str) else value
    except (TypeError, ValueError):
        return []

    if not isinstance(rows, list):
        return []

    result = []
    for item in rows:
        if not isinstance(item, dict):
            continue

        refund_id = item.get("id")
        amount = item.get("total")

        if not re.fullmatch(r"[1-9][0-9]{0,18}", str(refund_id)):
            continue
        if not re.fullmatch(r"-?[0-9]{1,14}(?:[.][0-9]{1,6})?", str(amount)):
            continue

        result.append({"id": refund_id, "total": amount})

    return result


def _order_dict(row):
    result = dict(row)
    result["refunds"] = _safe_refunds(result.get("refunds"))
    return result


def _orders(conn, *, report=None):
    size, offset = _paging()
    source = request.args.get("source", "").strip()
    search = request.args.get("search", "").strip()
    relation = {"pending": "history_pending", "recon": "history_recon"}.get(report, "orders")
    filters = []
    params = []

    def add(key, value):
        if value:
            filters.append(key + " = ?")
            params.append(value)

    add("source", source)
    add("number", search)
    add("status", request.args.get("status", "").strip())
    if report == "recon":
        partner = request.args.get("partner_id", type=int)
        if not partner or partner < 1:
            return jsonify(error="缺少合伙人编号"), 400
        add("partner_id", partner)
        for key, lower, upper in (("year", 2000, 2026), ("month", 1, 12)):
            if key in request.args:
                value = request.args.get(key, type=int)
                if value is None or not lower <= value <= upper:
                    return jsonify(error="账期无效"), 400
                add("period_" + key, f"{value:02d}")
    base = " FROM " + relation + (" WHERE " + " AND ".join(filters) if filters else "")
    sql = f"SELECT {_ORDER_COLUMNS}" + base + " ORDER BY date_created DESC, id DESC LIMIT ? OFFSET ?"
    rows = [_order_dict(row) for row in conn.execute(sql, (*params, size, offset)).fetchall()]
    if report:
        count = conn.execute("SELECT COUNT(*)" + base, params).fetchone()[0]
        return jsonify(orders=rows, total=count, page=offset // size + 1, per_page=size, readonly=True)
    return rows


def _order_detail(conn, order_id):
    row = conn.execute(
        f"SELECT {_ORDER_COLUMNS} FROM orders WHERE id = ?",
        (order_id,),
    ).fetchone()

    if row is None:
        return _missing()

    return jsonify(_order_dict(row))


def _statements(conn):
    size, offset = _paging()

    sql = "SELECT * FROM reconciliation_statements"
    params = []
    filters = []

    for argument, column in (
        ("partner_id", "partner_id"),
        ("year", "period_year"),
    ):
        if argument in request.args:
            value = request.args.get(argument, type=int)
            if value is None:
                return jsonify(error="筛选参数无效"), 400
            filters.append(f"{column} = ?")
            params.append(value)

    if filters:
        sql += " WHERE " + " AND ".join(filters)

    sql += (
        " ORDER BY period_year DESC, period_month DESC, id DESC "
        "LIMIT ? OFFSET ?"
    )
    params.extend((size, offset))

    return [dict(row) for row in conn.execute(sql, params).fetchall()]


def _statement_detail(conn, stmt_id, snapshot=False):
    statement = conn.execute(
        "SELECT * FROM reconciliation_statements WHERE id = ?",
        (stmt_id,),
    ).fetchone()

    if statement is None:
        return _missing()

    if not snapshot:
        return jsonify(dict(statement))

    if statement["snapshot_count"] is None:
        return _missing()
    size, offset = _paging()

    rows = conn.execute(
        "SELECT * FROM reconciliation_statement_orders "
        "WHERE statement_id = ? "
        "ORDER BY date_created, order_id LIMIT ? OFFSET ?",
        (stmt_id, size, offset),
    ).fetchall()

    return jsonify(
        orders=[dict(row) for row in rows],
        count=statement["snapshot_count"],
        readonly=True,
    )


def _page(title, rows, columns):
    # Independent HTML avoids invoking live application context processors,
    # dashboard statistics, shipment polling and business action buttons.
    headings = "".join(
        f"<th>{escape(label)}</th>" for _, label in columns
    )

    body = []
    for row in rows:
        cells = []
        for field, _ in columns:
            value = row.get(field)
            display = "" if value is None else str(value)
            cells.append(f"<td>{escape(display)}</td>")
        body.append("<tr>" + "".join(cells) + "</tr>")

    if not body:
        body.append(
            f'<tr><td colspan="{len(columns)}">'
            "暂无符合条件的历史记录</td></tr>"
        )

    page = min(max(request.args.get("page", 1, type=int), 1), 100000)

    def link(n):
        return "?" + escape(urlencode({**request.args.to_dict(), "page": n}))

    search_form = ""
    if request.endpoint in _ORDER_PAGES:
        value = escape(request.args.get("search", ""))
        source = escape(request.args.get("source", ""))
        search_form = (f'<form method="get"><label>完整订单号 <input name="search" value="{value}"></label> '
                       f'<label>站点 <input name="source" value="{source}"></label> '
                       '<button type="submit">查询</button> <a href="/orders">重置</a></form>')
    html = f"""<!doctype html>
    <html lang="zh-CN"><head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width,initial-scale=1">
    <title>{escape(title)}</title>
    <style>
    body{{font:15px system-ui;margin:32px;color:#17263b}}
    nav{{display:flex;gap:20px;margin-bottom:24px}}
    table{{border-collapse:collapse;width:100%}}
    th,td{{padding:10px;border-bottom:1px solid #dde3ea;text-align:left}}
    th{{background:#f3f6fa}}
    form{{display:flex;flex-wrap:wrap;gap:12px;align-items:center;margin-bottom:20px}}
    input,button{{padding:7px;border:1px solid #9ba9b8;border-radius:4px}}
    a{{color:#1759a7}}
    .notice{{padding:12px;background:#fff5da;margin-bottom:20px}}
    </style></head><body>
    <nav><a href="/orders">历史订单</a>
    <a href="/partner-reconciliation">历史账单</a>
    <a href="/logout">退出</a></nav>
    <h1>{escape(title)}</h1>
    <div class="notice">只读模式 · 华沙时间 2026-12-16 12:00 前
    已核实的历史权益</div>
    {search_form}
    <div style="overflow:auto"><table>
    <thead><tr>{headings}</tr></thead>
    <tbody>{''.join(body)}</tbody></table></div>
    <p><a href="{link(max(1, page-1))}">上一页</a>
    · 第 {page} 页 ·
    <a href="{link(page+1)}">下一页</a></p>
    </body></html>"""

    return Response(html, mimetype="text/html")


def _dispatch(conn):
    endpoint = request.endpoint
    args = request.view_args or {}

    if endpoint in ("get_pending_orders", "api_recon_orders"):
        report = "pending" if endpoint == "get_pending_orders" else "recon"
        return _orders(conn, report=report)

    if endpoint in _ORDER_PAGES:
        return _page(
            "历史订单",
            _orders(conn),
            (
                ("number", "订单号"),
                ("source", "站点"),
                ("date_created", "下单时间"),
                ("status", "状态"),
                ("currency", "币种"),
                ("total", "金额"),
                ("carrier_status", "历史物流状态"),
                ("is_undelivered", "退件"),
                ("shipping_loss_amount", "退件运费损失"),
            ),
        )

    if endpoint == "get_order_details":
        return _order_detail(conn, args["order_id"])

    if endpoint == "partner_reconciliation_page":
        rows = _statements(conn)
        if isinstance(rows, tuple):
            return rows

        return _page(
            "历史账单",
            rows,
            (
                ("period_year", "年份"),
                ("period_month", "月份"),
                ("total_orders", "原账成功单数"),
                ("snapshot_count", "可核明细数"),
                ("currency", "币种"),
                ("total_net_pln", "净额"),
                ("partner_profit_pln", "合伙人利润"),
                ("status", "账单状态"),
            ),
        )

    if endpoint == "api_list_statements":
        rows = _statements(conn)
        return rows if isinstance(rows, tuple) else jsonify(rows)

    if endpoint == "api_get_statement":
        return _statement_detail(conn, args["stmt_id"])

    if endpoint == "api_get_statement_snapshot_orders":
        return _statement_detail(conn, args["stmt_id"], snapshot=True)

    return _deny()


def handle_frozen_request(user, connection_factory):
    uid = request_user_id()

    if (
        uid is None
        or not getattr(user, "is_authenticated", False)
        or frozen_user_id(getattr(user, "id", None)) != uid
    ):
        return _deny()

    method = "GET" if request.method == "HEAD" else request.method

    if (request.endpoint, request.path, method) in _ACCOUNT_ENDPOINTS:
        return None

    if method != "GET":
        return _deny()

    readable = _ORDER_PAGES | {
        "api_recon_orders",
        "get_pending_orders",
        "get_order_details",
        "partner_reconciliation_page",
        "api_list_statements",
        "api_get_statement",
        "api_get_statement_snapshot_orders",
    }

    if request.endpoint not in readable:
        return _deny()

    try:
        with closing(connection_factory()) as conn:
            result = _dispatch(conn)

        if isinstance(result, Response):
            result.headers["Cache-Control"] = "private, no-store"

        return result

    except PermissionError:
        return _deny()

    except db_backend.Error:
        return jsonify(
            error="历史权益数据暂不可用",
            readonly=True,
        ), 503
