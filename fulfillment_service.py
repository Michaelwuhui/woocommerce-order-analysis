"""Domain service for durable multi-warehouse fulfillment.

The service owns allocation, legal state transitions, shortage/manual-review
flags, shipments and aggregate completion.  External HTTP calls live in the
worker/adapters so database transactions never remain open across the network.
"""

from __future__ import annotations

import hashlib
import html
import json
import re
import db_backend as sqlite3
import unicodedata
import uuid
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from typing import Any

from fulfillment_common import json_dump, json_load, utcnow
from inv_common import record_movement
import reconciliation_inventory as rec_inventory
from reconciliation_core import order_config as rec_order_config
from managed_transfer_catalog import (
    JYJG_TRANSIT_ROUTING_POLICY,
    JYJG_TRANSIT_ROUTING_SETTING,
)


ACTIVE_ORDER_STATUSES = {"processing", "offline", "on-hold", "partial-shipped", "shipped"}
MANUAL_PARTNER_AVAILABLE = 2_147_483_647
TRUE_VALUES = {"1", "true", "yes", "on"}
EXCLUSIVE_SKU_ROUTING = "exclusive_mapped_skus"
MANAGED_WMS_ROUTING = "managed_wms_skus"
MANAGED_TRANSFER_ROUTING = JYJG_TRANSIT_ROUTING_POLICY
MANAGED_PRODUCT_ISOLATION_SETTING = "oms_managed_product_isolation_enabled"
MANAGED_PRODUCT_FAMILIES_SETTING = "oms_managed_product_families"
JOINT_DISPATCH_SETTING = "oms_joint_dispatch_groups"
DEFAULT_MANAGED_PRODUCT_FAMILIES = (
    "fumot-eco-4in1-80k",
    "fumot-leopard-40k",
    "fumot-randm-tornado-9000",
    "fumot-randm-tornado-15000",
)
PLANNABLE_FULFILLMENT_STATUSES = {
    "planned",
    "ready_to_pick",
    "ready_to_submit",
    "stock_shortage",
    "manual_hold",
}

FULFILLMENT_TRANSITIONS = {
    "planned": {"ready_to_pick", "ready_to_submit", "stock_shortage", "manual_hold", "cancelled", "superseded"},
    "stock_shortage": {"ready_to_pick", "ready_to_submit", "manual_hold", "cancel_pending", "cancelled", "superseded"},
    "manual_hold": {"ready_to_pick", "ready_to_submit", "stock_shortage", "cancel_pending", "cancelled", "superseded"},
    "ready_to_pick": {"picking", "packed", "shipped", "manual_hold", "cancelled", "superseded"},
    "picking": {"packed", "shipped", "stock_shortage", "manual_hold", "cancel_pending"},
    "packed": {"shipped", "manual_hold", "cancel_pending"},
    "ready_to_submit": {"submitting", "stock_shortage", "manual_hold", "cancel_pending", "cancelled", "superseded"},
    "submitting": {"accepted", "submission_unknown", "rejected", "failed_retryable", "failed_terminal"},
    "submission_unknown": {"accepted", "ready_to_submit", "manual_review", "failed_retryable"},
    "failed_retryable": {"ready_to_submit", "submitting", "manual_review", "failed_terminal"},
    "accepted": {"picking", "packed", "shipped", "stock_shortage", "manual_hold", "cancel_pending"},
    "rejected": {"ready_to_submit", "manual_review", "cancelled"},
    "cancel_pending": {"cancelled", "cancel_rejected", "manual_review"},
    "cancel_rejected": {"accepted", "picking", "packed", "shipped", "manual_review"},
    "shipped": {"delivered", "exception", "returning", "manual_review"},
    "exception": {"shipped", "delivered", "returning", "returned", "manual_review"},
    "returning": {"returned", "delivered", "manual_review"},
    "manual_review": {"ready_to_pick", "ready_to_submit", "accepted", "picking", "packed", "shipped", "cancelled"},
    "delivered": set(),
    "returned": set(),
    "cancelled": set(),
    "failed_terminal": {"manual_review"},
    "superseded": set(),
}

SHIPMENT_TRANSITIONS = {
    "label_pending": {"label_ready", "shipped", "cancelled", "exception"},
    "label_ready": {"shipped", "cancelled", "exception"},
    "shipped": {"in_transit", "pickup_ready", "delivered", "returned", "undelivered", "exception", "expired", "cancelled"},
    "not_found": {"shipped", "in_transit", "exception", "expired"},
    "in_transit": {"pickup_ready", "delivered", "undelivered", "exception", "expired", "returning", "returned"},
    "pickup_ready": {"in_transit", "delivered", "undelivered", "exception", "expired", "returning", "returned"},
    "undelivered": {"in_transit", "delivered", "returning", "returned", "exception"},
    "exception": {"in_transit", "pickup_ready", "delivered", "returning", "returned"},
    "expired": {"in_transit", "delivered", "returning", "returned"},
    "returning": {"returned", "delivered", "exception"},
    "delivered": set(),
    "returned": set(),
    "cancelled": set(),
}

SHIPMENT_PROGRESS = {
    "label_pending": 0,
    "label_ready": 1,
    "not_found": 1,
    "shipped": 2,
    "in_transit": 3,
    "pickup_ready": 4,
    "undelivered": 4,
    "exception": 4,
    "expired": 4,
    "returning": 5,
    "returned": 6,
    "delivered": 7,
    "cancelled": 7,
}

COUNTRY_ZH = {
    "DE": "德国",
    "HU": "匈牙利",
    "SK": "斯洛伐克",
    "CZ": "捷克",
    "PL": "波兰",
    "BG": "保加利亚",
    "AT": "奥地利",
    "HR": "克罗地亚",
    "SI": "斯洛文尼亚",
    "RO": "罗马尼亚",
    "GR": "希腊",
    "EL": "希腊",
    "IT": "意大利",
}


class DomainError(RuntimeError):
    def __init__(self, message: str, code: str = "domain_error"):
        super().__init__(message)
        self.code = code


def _hash(value: Any) -> str:
    return hashlib.sha256(json_dump(value).encode("utf-8")).hexdigest()


def _uuid() -> str:
    return str(uuid.uuid4())


def _setting_enabled(
    conn: sqlite3.Connection,
    key: str,
    *,
    default: bool = False,
) -> bool:
    row = conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
    if not row:
        return default
    return str(row["value"] or "").strip().lower() in TRUE_VALUES


def _managed_family_codes(conn: sqlite3.Connection) -> set[str]:
    row = conn.execute(
        "SELECT value FROM settings WHERE key=?",
        (MANAGED_PRODUCT_FAMILIES_SETTING,),
    ).fetchone()
    if not row or not row["value"]:
        return set(DEFAULT_MANAGED_PRODUCT_FAMILIES)
    try:
        configured = json.loads(row["value"])
    except (TypeError, ValueError):
        return set(DEFAULT_MANAGED_PRODUCT_FAMILIES)
    if not isinstance(configured, list):
        return set(DEFAULT_MANAGED_PRODUCT_FAMILIES)
    return {str(value).strip().lower() for value in configured if str(value).strip()}


def managed_product_family(conn: sqlite3.Connection, item: dict) -> str | None:
    """Return the reserved fulfillment family for a WooCommerce order line.

    These four families belong to managed WMS warehouses even before their
    variant-level SKU/barcode mapping is complete.  A positive match prevents
    the legacy Poland partner fallback from claiming the item.  Matching is
    deliberately narrow: brand/family terms plus an exact puff-count token are
    required, so Tornado 9000 cannot accidentally match Tornado 90000.
    """
    if not _setting_enabled(conn, MANAGED_PRODUCT_ISOLATION_SETTING, default=False):
        return None
    enabled = _managed_family_codes(conn)
    raw = " ".join(
        str(item.get(key) or "") for key in ("name", "parent_name", "sku")
    ).upper()
    text = re.sub(r"[^A-Z0-9]+", " ", raw).strip()
    compact = text.replace(" ", "")

    def has_number(value: str) -> bool:
        return bool(re.search(rf"(?<!\d){re.escape(value)}(?!\d)", raw))

    if "fumot-eco-4in1-80k" in enabled:
        if "FUMOT" in text and "ECO" in text and "4IN1" in compact and (
            has_number("80000") or "80K" in text.split()
        ):
            return "fumot-eco-4in1-80k"
    if "fumot-leopard-40k" in enabled:
        if "FUMOT" in text and "LEOPARD" in text and (
            has_number("40000") or "40K" in text.split()
        ):
            return "fumot-leopard-40k"
    if "fumot-randm-tornado-9000" in enabled:
        if "TORNADO" in text and ("RANDM" in text or "FUMOT" in text) and has_number("9000"):
            return "fumot-randm-tornado-9000"
    if "fumot-randm-tornado-15000" in enabled:
        if "TORNADO" in text and ("RANDM" in text or "FUMOT" in text) and has_number("15000"):
            return "fumot-randm-tornado-15000"
    return None


def order_contains_managed_product(conn: sqlite3.Connection, order_id: str) -> bool:
    row = conn.execute("SELECT line_items FROM orders WHERE id=?", (order_id,)).fetchone()
    if not row:
        return False
    items = json_load(row["line_items"], []) or []
    return any(
        isinstance(item, dict) and managed_product_family(conn, item)
        for item in items
    )


MANAGED_FAMILY_SKU_PREFIXES = {
    "fumot-eco-4in1-80k": "80K-",
    "fumot-leopard-40k": "40K-",
    "fumot-randm-tornado-9000": "9K-",
    "fumot-randm-tornado-15000": "15K-",
}


def _normalize_flavor(value: Any) -> str:
    """Normalize separators/case without translating a flavor name."""

    text = html.unescape(str(value or ""))
    text = unicodedata.normalize("NFKD", text)
    text = "".join(char for char in text if not unicodedata.combining(char))
    # Supplier inventory uses e.g. "Blueberry On Ice" while WooCommerce uses
    # "Blueberry Ice".  Treat this wording-only difference as the same flavor.
    text = re.sub(r"\bON[\s_-]+ICE\b", "ICE", text.upper())
    return re.sub(r"[^A-Z0-9]+", "", text.upper())


def _managed_flavor_candidates(item: dict) -> list[str]:
    candidates: list[str] = []
    for meta in item.get("meta_data") or []:
        if not isinstance(meta, dict) or str(meta.get("key") or "").startswith("_"):
            continue
        value = meta.get("display_value") or meta.get("value")
        if value not in (None, ""):
            candidates.append(str(value))
    name = html.unescape(str(item.get("name") or ""))
    if " - " in name:
        candidates.append(name.rsplit(" - ", 1)[-1])
    return candidates


def _resolve_managed_catalog_sku(
    conn: sqlite3.Connection,
    site_id: int,
    family: str,
    item: dict,
) -> int | None:
    """Resolve a managed line to one of the explicitly transferred SKUs.

    A match is persisted by Woo product/variation id. Unknown flavors stay
    unmapped and therefore visibly short; they never fall back to unlimited
    partner inventory.
    """

    prefix = MANAGED_FAMILY_SKU_PREFIXES.get(family)
    if not prefix:
        return None
    wanted = {
        normalized
        for normalized in (
            _normalize_flavor(value) for value in _managed_flavor_candidates(item)
        )
        if normalized
    }
    if not wanted:
        return None
    matches = [
        row
        for row in conn.execute(
            "SELECT id,sku_code,flavor FROM inv_skus WHERE is_active=1 AND sku_code LIKE ?",
            (f"{prefix}%",),
        ).fetchall()
        if _normalize_flavor(row["flavor"]) in wanted
    ]
    if len(matches) != 1:
        return None
    sku_id = int(matches[0]["id"])
    product_id = item.get("product_id")
    variation_id = item.get("variation_id") or 0
    if product_id not in (None, ""):
        conn.execute(
            '''INSERT INTO inv_site_sku_map
               (site_id,wc_product_id,wc_variation_id,wc_sku,raw_name,
                sku_id,qty_per_item,is_active)
               VALUES (?,?,?,?,?,?,1,1)
               ON CONFLICT(site_id,wc_product_id,wc_variation_id) DO UPDATE SET
                 wc_sku=excluded.wc_sku,raw_name=excluded.raw_name,
                 sku_id=excluded.sku_id,qty_per_item=1,is_active=1,
                 updated_at=CURRENT_TIMESTAMP''',
            (
                site_id,
                product_id,
                variation_id,
                item.get("sku") or "",
                item.get("name") or item.get("parent_name") or "",
                sku_id,
            ),
        )
    return sku_id


def _integration_config(value: Any) -> dict:
    config = json_load(value, {}) or {}
    return config if isinstance(config, dict) else {}


def _table_exists(conn: sqlite3.Connection, name: str) -> bool:
    return bool(conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,)
    ).fetchone())


def joint_dispatch_group(conn: sqlite3.Connection, warehouse_id: int) -> dict | None:
    """Return the configured physical-dispatch group for one stock warehouse."""
    row = conn.execute("SELECT value FROM settings WHERE key=?", (JOINT_DISPATCH_SETTING,)).fetchone()
    groups = json_load(row["value"], {}) if row else {}
    if not isinstance(groups, dict):
        return None
    warehouse = conn.execute(
        "SELECT id,code,name FROM warehouses WHERE id=?", (warehouse_id,)
    ).fetchone()
    if not warehouse:
        return None
    code = str(warehouse["code"] or "")
    for key, raw in groups.items():
        config = raw if isinstance(raw, dict) else {"warehouse_codes": raw}
        codes = [str(value) for value in config.get("warehouse_codes") or []]
        if code not in codes:
            continue
        if len(codes) < 2:
            return None
        marks = ",".join("?" for _ in codes)
        rows = conn.execute(
            f"SELECT id,code,name FROM warehouses WHERE is_active=1 AND code IN ({marks})",
            codes,
        ).fetchall()
        by_code = {str(item["code"]): dict(item) for item in rows}
        members = [by_code[item] for item in codes if item in by_code]
        if len(members) < 2:
            return None
        return {
            "key": str(key),
            "label": str(config.get("label") or key),
            "warehouses": members,
            "warehouse_ids": [int(item["id"]) for item in members],
        }
    return None


def joint_dispatch_fulfillments(
    conn: sqlite3.Connection, fulfillment_id: str, *, pristine_only: bool = False
) -> list[dict]:
    """Resolve active internal fulfillments that share one physical dispatch."""
    source = conn.execute(
        "SELECT * FROM oms_fulfillments WHERE id=?", (fulfillment_id,)
    ).fetchone()
    if not source:
        raise DomainError("履约单不存在", "fulfillment_not_found")
    group = joint_dispatch_group(conn, source["warehouse_id"])
    if not group or source["mode"] != "internal":
        return [dict(source)]
    marks = ",".join("?" for _ in group["warehouse_ids"])
    rows = conn.execute(
        f'''SELECT * FROM oms_fulfillments
            WHERE order_id=? AND revision=? AND mode='internal'
              AND status NOT IN ('cancelled','superseded')
              AND warehouse_id IN ({marks})''',
        (source["order_id"], source["revision"], *group["warehouse_ids"]),
    ).fetchall()
    by_warehouse = {int(row["warehouse_id"]): dict(row) for row in rows}
    members = [
        by_warehouse[warehouse_id]
        for warehouse_id in group["warehouse_ids"]
        if warehouse_id in by_warehouse
    ]
    if len(members) < 2:
        return [dict(source)]
    if pristine_only:
        allowed = {"ready_to_pick", "picking", "packed", "accepted"}
        if any(member["status"] not in allowed for member in members):
            return [dict(source)]
        member_ids = [member["id"] for member in members]
        member_marks = ",".join("?" for _ in member_ids)
        linked = conn.execute(
            f"SELECT 1 FROM oms_shipments WHERE fulfillment_id IN ({member_marks}) LIMIT 1",
            member_ids,
        ).fetchone()
        if linked:
            return [dict(source)]
    for member in members:
        member["dispatch_group"] = group["key"]
        member["dispatch_group_label"] = group["label"]
    return members


def shipment_fulfillment_ids(conn: sqlite3.Connection, shipment_id: str) -> list[str]:
    if _table_exists(conn, "oms_shipment_fulfillments"):
        rows = conn.execute(
            "SELECT fulfillment_id FROM oms_shipment_fulfillments WHERE shipment_id=? ORDER BY role DESC,created_at",
            (shipment_id,),
        ).fetchall()
        if rows:
            return [str(row["fulfillment_id"]) for row in rows]
    row = conn.execute(
        "SELECT fulfillment_id FROM oms_shipments WHERE id=?", (shipment_id,)
    ).fetchone()
    return [str(row["fulfillment_id"])] if row else []


def _actor(actor: dict | None) -> tuple[str, str | None, str | None]:
    actor = actor or {}
    return (
        actor.get("type") or "system",
        str(actor.get("id")) if actor.get("id") is not None else None,
        actor.get("name"),
    )


def _warehouse_routing_policy(conn: sqlite3.Connection, warehouse_id: int) -> str | None:
    row = conn.execute(
        "SELECT config_json FROM oms_warehouse_integrations WHERE warehouse_id=?",
        (warehouse_id,),
    ).fetchone()
    return _integration_config(row["config_json"] if row else None).get("routing_policy")


def _movement_recorded(
    conn: sqlite3.Connection,
    movement_type: str,
    ref_id: str,
) -> bool:
    return bool(
        conn.execute(
            '''SELECT 1 FROM inv_movements
               WHERE movement_type=? AND ref_type='oms_fulfillment_item'
                 AND ref_id=? LIMIT 1''',
            (movement_type, ref_id),
        ).fetchone()
    )


def _apply_managed_transfer_stock_once(
    conn: sqlite3.Connection,
    *,
    warehouse_id: int,
    sku_id: int,
    quantity: int,
    movement_type: str,
    ref_id: str,
    order_id: str,
    actor: dict | None,
    note: str,
) -> None:
    """Apply one idempotent reservation/release/outbound movement."""

    quantity = int(quantity)
    if quantity <= 0 or _movement_recorded(conn, movement_type, ref_id):
        return
    stock = conn.execute(
        "SELECT on_hand,reserved FROM inv_stock WHERE warehouse_id=? AND sku_id=?"
        + (" FOR UPDATE" if hasattr(conn, "_raw") else ""),
        (warehouse_id, sku_id),
    ).fetchone()
    # Receipt/stocktake approval may run while a shipper allocates this SKU.
    # Recheck idempotency and quantities only after acquiring the stock-row lock.
    if _movement_recorded(conn, movement_type, ref_id):
        return
    on_hand = int(stock["on_hand"] if stock else 0)
    reserved = int(stock["reserved"] if stock else 0)
    if movement_type == "reserve":
        if on_hand - reserved < quantity:
            raise DomainError("临时中转仓可用库存不足，请重新分仓", "stock_changed")
        qty_delta, reserved_delta = 0, quantity
    elif movement_type == "release":
        if reserved < quantity:
            raise DomainError("临时中转仓预留库存异常，请人工对账", "reservation_mismatch")
        qty_delta, reserved_delta = 0, -quantity
    elif movement_type == "sale_out":
        if on_hand < quantity or reserved < quantity:
            raise DomainError("临时中转仓出库库存异常，请人工对账", "reservation_mismatch")
        qty_delta, reserved_delta = -quantity, -quantity
    else:
        raise DomainError("不支持的临时仓库存流水", "invalid_stock_movement")
    _, actor_id, actor_name = _actor(actor)
    record_movement(
        conn,
        warehouse_id=warehouse_id,
        sku_id=sku_id,
        movement_type=movement_type,
        qty_delta=qty_delta,
        reserved_delta=reserved_delta,
        ref_type="oms_fulfillment_item",
        ref_id=ref_id,
        order_id=order_id,
        operator_id=int(actor_id) if actor_id and str(actor_id).isdigit() else None,
        operator_name=actor_name,
        note=note,
    )


def _release_managed_transfer_reservations(
    conn: sqlite3.Connection,
    fulfillment: sqlite3.Row,
    *,
    actor: dict | None,
    reason: str | None,
) -> None:
    if rec_inventory.release(conn, fulfillment):
        return
    if _warehouse_routing_policy(conn, fulfillment["warehouse_id"]) != MANAGED_TRANSFER_ROUTING:
        return
    items = conn.execute(
        "SELECT * FROM oms_fulfillment_items WHERE fulfillment_id=?",
        (fulfillment["id"],),
    ).fetchall()
    for item in items:
        remaining = max(
            0,
            int(item["allocated_qty"])
            - int(item["fulfilled_qty"])
            - int(item["cancelled_qty"]),
        )
        reserve_ref = f"{item['id']}:reserve"
        if not remaining or not _movement_recorded(conn, "reserve", reserve_ref):
            continue
        _apply_managed_transfer_stock_once(
            conn,
            warehouse_id=fulfillment["warehouse_id"],
            sku_id=item["sku_id"],
            quantity=remaining,
            movement_type="release",
            ref_id=f"{item['id']}:release",
            order_id=fulfillment["order_id"],
            actor=actor,
            note=reason or "履约取消或重新分仓释放预留",
        )


def _consume_managed_transfer_stock(
    conn: sqlite3.Connection,
    fulfillment: sqlite3.Row,
    item: sqlite3.Row,
    shipment_id: str,
    quantity: int,
    *,
    actor: dict | None,
) -> None:
    if rec_inventory.ship(conn, fulfillment, item, shipment_id, quantity):
        return
    if _warehouse_routing_policy(conn, fulfillment["warehouse_id"]) != MANAGED_TRANSFER_ROUTING:
        return
    reserve_ref = f"{item['id']}:reserve"
    if not _movement_recorded(conn, "reserve", reserve_ref):
        raise DomainError("临时中转仓履约缺少库存预留记录", "reservation_missing")
    _apply_managed_transfer_stock_once(
        conn,
        warehouse_id=fulfillment["warehouse_id"],
        sku_id=item["sku_id"],
        quantity=quantity,
        movement_type="sale_out",
        ref_id=f"{item['id']}:shipment:{shipment_id}",
        order_id=fulfillment["order_id"],
        actor=actor,
        note="录入运单号后确认临时中转仓出库",
    )


def record_event(
    conn: sqlite3.Connection,
    aggregate_type: str,
    aggregate_id: str,
    event_type: str,
    *,
    from_status: str | None = None,
    to_status: str | None = None,
    actor: dict | None = None,
    correlation_id: str | None = None,
    reason: str | None = None,
    payload: Any = None,
) -> int:
    actor_type, actor_id, actor_name = _actor(actor)
    cur = conn.execute(
        '''INSERT INTO oms_domain_events
           (aggregate_type, aggregate_id, event_type, from_status, to_status,
            actor_type, actor_id, actor_name, correlation_id, reason, payload_json)
           VALUES (?,?,?,?,?,?,?,?,?,?,?)''',
        (
            aggregate_type,
            aggregate_id,
            event_type,
            from_status,
            to_status,
            actor_type,
            actor_id,
            actor_name,
            correlation_id,
            reason,
            json_dump(payload) if payload is not None else None,
        ),
    )
    return cur.lastrowid


def enqueue_job(
    conn: sqlite3.Connection,
    job_type: str,
    aggregate_type: str,
    aggregate_id: str,
    idempotency_key: str,
    payload: Any = None,
    *,
    available_at: str | None = None,
    max_attempts: int = 10,
) -> int:
    payload_json = json_dump(payload or {})
    conn.execute(
        '''INSERT INTO oms_integration_jobs
           (job_type, aggregate_type, aggregate_id, idempotency_key,
            payload_json, payload_hash, status, max_attempts, available_at)
           VALUES (?,?,?,?,?,?,'pending',?,COALESCE(?,CURRENT_TIMESTAMP))
           ON CONFLICT(idempotency_key) DO NOTHING''',
        (
            job_type,
            aggregate_type,
            aggregate_id,
            idempotency_key,
            payload_json,
            _hash(payload or {}),
            max_attempts,
            available_at,
        ),
    )
    row = conn.execute(
        "SELECT id FROM oms_integration_jobs WHERE idempotency_key=?", (idempotency_key,)
    ).fetchone()
    return row["id"]


def transition_fulfillment(
    conn: sqlite3.Connection,
    fulfillment_id: str,
    to_status: str,
    *,
    actor: dict | None = None,
    reason: str | None = None,
    correlation_id: str | None = None,
    extra_updates: dict | None = None,
) -> dict:
    row = conn.execute("SELECT * FROM oms_fulfillments WHERE id=?", (fulfillment_id,)).fetchone()
    if not row:
        raise DomainError("履约单不存在", "fulfillment_not_found")
    current = row["status"]
    if current == to_status:
        return dict(row)
    if to_status not in FULFILLMENT_TRANSITIONS.get(current, set()):
        raise DomainError(f"非法履约状态转换: {current} → {to_status}", "illegal_transition")

    if to_status in {"cancelled", "superseded"}:
        _release_managed_transfer_reservations(
            conn,
            row,
            actor=actor,
            reason=reason,
        )

    updates = {"status": to_status, "updated_at": utcnow(), "row_version": row["row_version"] + 1}
    if to_status == "accepted":
        updates["accepted_at"] = utcnow()
    elif to_status == "shipped":
        updates["shipped_at"] = utcnow()
    elif to_status == "delivered":
        updates["delivered_at"] = utcnow()
    elif to_status == "cancelled":
        updates["cancelled_at"] = utcnow()
    updates.update(extra_updates or {})
    allowed_columns = {
        "status", "updated_at", "row_version", "accepted_at", "shipped_at",
        "delivered_at", "cancelled_at", "submitted_at", "external_pick_code",
        "external_label_url", "payload_hash", "last_error_code",
        "last_error_message", "retry_count", "next_retry_at",
    }
    updates = {k: v for k, v in updates.items() if k in allowed_columns}
    assignments = ", ".join(f"{key}=?" for key in updates)
    conn.execute(
        f"UPDATE oms_fulfillments SET {assignments} WHERE id=? AND row_version=?",
        (*updates.values(), fulfillment_id, row["row_version"]),
    )
    if conn.execute("SELECT changes()").fetchone()[0] != 1:
        raise DomainError("履约单被其他操作更新，请刷新后重试", "optimistic_lock")
    if to_status == "cancelled":
        conn.execute(
            """UPDATE oms_fulfillment_items SET cancelled_qty=allocated_qty-fulfilled_qty,
               updated_at=CURRENT_TIMESTAMP WHERE fulfillment_id=?""", (fulfillment_id,),
        )
    record_event(
        conn,
        "fulfillment",
        fulfillment_id,
        "status_changed",
        from_status=current,
        to_status=to_status,
        actor=actor,
        correlation_id=correlation_id,
        reason=reason,
    )
    return dict(conn.execute("SELECT * FROM oms_fulfillments WHERE id=?", (fulfillment_id,)).fetchone())


def transition_shipment(
    conn: sqlite3.Connection,
    shipment_id: str,
    to_status: str,
    *,
    actor: dict | None = None,
    reason: str | None = None,
    correlation_id: str | None = None,
    allow_correction: bool = False,
) -> dict:
    row = conn.execute("SELECT * FROM oms_shipments WHERE id=?", (shipment_id,)).fetchone()
    if not row:
        raise DomainError("包裹不存在", "shipment_not_found")
    current = row["status"]
    if current == to_status:
        return dict(row)
    legal = to_status in SHIPMENT_TRANSITIONS.get(current, set())
    if not legal and not allow_correction:
        # Tracking feeds are often out of order.  Older events are retained by
        # add_tracking_event but are not allowed to regress the current state.
        if SHIPMENT_PROGRESS.get(to_status, -1) <= SHIPMENT_PROGRESS.get(current, -1):
            return dict(row)
        raise DomainError(f"非法包裹状态转换: {current} → {to_status}", "illegal_transition")

    delivered_at = utcnow() if to_status == "delivered" else row["delivered_at"]
    shipped_at = row["shipped_at"] or (utcnow() if SHIPMENT_PROGRESS.get(to_status, 0) >= 2 else None)
    conn.execute(
        "UPDATE oms_shipments SET status=?, shipped_at=?, delivered_at=?, updated_at=? WHERE id=?",
        (to_status, shipped_at, delivered_at, utcnow(), shipment_id),
    )
    record_event(
        conn,
        "shipment",
        shipment_id,
        "status_changed",
        from_status=current,
        to_status=to_status,
        actor=actor,
        correlation_id=correlation_id,
        reason=reason,
    )
    return dict(conn.execute("SELECT * FROM oms_shipments WHERE id=?", (shipment_id,)).fetchone())


def _resolve_sku(conn: sqlite3.Connection, site_id: int, item: dict) -> int | None:
    product_id = item.get("product_id")
    variation_id = item.get("variation_id") or 0
    wc_sku = (item.get("sku") or "").strip()
    canonical = None
    if wc_sku:
        canonical = conn.execute(
            """SELECT id AS sku_id FROM inv_skus
               WHERE is_active=1 AND sku_code NOT LIKE 'MANUAL-PL-%'
                 AND (UPPER(sku_code)=UPPER(?) OR UPPER(barcode)=UPPER(?))
               LIMIT 1""",
            (wc_sku, wc_sku),
        ).fetchone()
    row = conn.execute(
        '''SELECT m.sku_id, k.sku_code
           FROM inv_site_sku_map m
           LEFT JOIN inv_skus k ON k.id=m.sku_id
           WHERE m.site_id=? AND m.wc_product_id=? AND m.wc_variation_id=? AND m.is_active=1''',
        (site_id, product_id, variation_id),
    ).fetchone()
    if row and canonical and str(row["sku_code"] or "").startswith("MANUAL-PL-"):
        conn.execute(
            """UPDATE inv_site_sku_map
                  SET sku_id=?, wc_sku=?, updated_at=CURRENT_TIMESTAMP
                WHERE site_id=? AND wc_product_id=? AND wc_variation_id=?""",
            (canonical["sku_id"], wc_sku, site_id, product_id, variation_id),
        )
        return canonical["sku_id"]
    if not row and variation_id:
        row = conn.execute(
            '''SELECT sku_id FROM inv_site_sku_map
               WHERE site_id=? AND wc_product_id=? AND wc_variation_id=0 AND is_active=1''',
            (site_id, product_id),
        ).fetchone()
    if not row and wc_sku:
        row = conn.execute(
            '''SELECT m.sku_id, k.sku_code
               FROM inv_site_sku_map m
               LEFT JOIN inv_skus k ON k.id=m.sku_id
               WHERE m.site_id=? AND UPPER(m.wc_sku)=UPPER(?) AND m.is_active=1 LIMIT 1''',
            (site_id, wc_sku),
        ).fetchone()
        if row and canonical and str(row["sku_code"] or "").startswith("MANUAL-PL-"):
            return canonical["sku_id"]
    if not row and canonical:
        return canonical["sku_id"]
    if not row and wc_sku:
        row = conn.execute(
            "SELECT id AS sku_id FROM inv_skus WHERE is_active=1 AND (UPPER(sku_code)=UPPER(?) OR UPPER(barcode)=UPPER(?)) LIMIT 1",
            (wc_sku, wc_sku),
        ).fetchone()
    return row["sku_id"] if row else None


def _ensure_manual_partner_sku(
    conn: sqlite3.Connection,
    site_id: int,
    market: str,
    item: dict,
) -> int | None:
    """Create a lightweight identity for Poland-partner fulfillment.

    PL/CZ/HU operators do not maintain stock quantities in this OMS.  We still
    need a durable internal item identity because fulfillment items reference
    ``inv_skus``.  These auto-created records are deliberately *not*
    WMS-ready: barcode and WMS names stay empty, so they can never leak into a
    Hungary WMS submission without an explicit product mapping.
    """

    if market not in {"PL", "CZ", "HU"}:
        return None
    product_id = item.get("product_id")
    variation_id = item.get("variation_id") or 0
    if product_id in (None, ""):
        return None

    # Respect an intentionally disabled mapping instead of silently
    # reactivating it as a manual-partner item.
    existing_map = conn.execute(
        """SELECT sku_id, is_active FROM inv_site_sku_map
           WHERE site_id=? AND wc_product_id=? AND wc_variation_id=?""",
        (site_id, product_id, variation_id),
    ).fetchone()
    if existing_map:
        return existing_map["sku_id"] if existing_map["is_active"] else None

    warehouse = conn.execute(
        """SELECT w.id
           FROM warehouses w
           JOIN oms_warehouse_integrations wi ON wi.warehouse_id=w.id
           JOIN inv_market_warehouses mw
             ON mw.warehouse_id=w.id AND mw.market_code=? AND mw.is_active=1
           WHERE w.is_active=1 AND w.country='PL'
             AND wi.is_enabled=1 AND wi.inventory_authority='manual_partner'
           ORDER BY mw.priority, w.id LIMIT 1""",
        (market,),
    ).fetchone()
    if not warehouse:
        return None

    sku_code = f"MANUAL-PL-{site_id}-{product_id}-{variation_id}"
    name = item.get("name") or item.get("parent_name") or sku_code
    conn.execute(
        """INSERT OR IGNORE INTO inv_skus
           (sku_code, name, barcode, is_active, notes)
           VALUES (?, ?, NULL, 1, ?)""",
        (
            sku_code,
            name,
            "系统自动建立：仅用于波兰合作仓人工履约，不代表库存数量，也不可直接提交匈牙利 WMS",
        ),
    )
    sku = conn.execute(
        "SELECT id FROM inv_skus WHERE sku_code=? AND is_active=1",
        (sku_code,),
    ).fetchone()
    if not sku:
        return None
    sku_id = sku["id"]
    conn.execute(
        """INSERT OR IGNORE INTO inv_site_sku_map
           (site_id, wc_product_id, wc_variation_id, wc_sku, raw_name,
            sku_id, qty_per_item, is_active)
           VALUES (?, ?, ?, ?, ?, ?, 1, 1)""",
        (
            site_id,
            product_id,
            variation_id,
            item.get("sku") or "",
            name,
            sku_id,
        ),
    )
    mapped = conn.execute(
        """SELECT sku_id, is_active FROM inv_site_sku_map
           WHERE site_id=? AND wc_product_id=? AND wc_variation_id=?""",
        (site_id, product_id, variation_id),
    ).fetchone()
    if not mapped or not mapped["is_active"]:
        return None
    sku_id = mapped["sku_id"]
    conn.execute(
        """INSERT OR IGNORE INTO oms_sku_warehouses
           (sku_id, warehouse_id, is_primary, is_enabled, product_type, notes)
           VALUES (?, ?, 1, 1, 'P', ?)""",
        (
            sku_id,
            warehouse["id"],
            "系统自动归属波兰合作仓；库存与缺货由合作方人工反馈",
        ),
    )
    return sku_id


def sync_order_items(conn: sqlite3.Connection, order_id: str) -> list[dict]:
    order = conn.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    if not order:
        raise DomainError("订单不存在", "order_not_found")
    site = conn.execute("SELECT id, country FROM sites WHERE url=?", (order["source"],)).fetchone()
    if not site:
        raise DomainError("订单站点不存在", "site_not_found")
    line_items = json_load(order["line_items"], []) or []
    active_keys = []
    for index, item in enumerate(line_items):
        line_id = str(item.get("id") if item.get("id") is not None else f"idx-{index}")
        active_keys.append(line_id)
        qty = int(item.get("quantity") or 0)
        reserved_family = managed_product_family(conn, item)
        sku_id = _resolve_sku(conn, site["id"], item)
        if reserved_family:
            managed_sku_id = _resolve_managed_catalog_sku(
                conn,
                site["id"],
                reserved_family,
                item,
            )
            if managed_sku_id:
                sku_id = managed_sku_id
        if not sku_id and not reserved_family:
            sku_id = _ensure_manual_partner_sku(
                conn,
                site["id"],
                (site["country"] or "").upper(),
                item,
            )
        conn.execute(
            '''INSERT INTO oms_order_items
               (order_id, woo_line_item_id, line_index, wc_product_id,
                wc_variation_id, wc_sku, sku_id, name, ordered_qty, raw_json)
               VALUES (?,?,?,?,?,?,?,?,?,?)
               ON CONFLICT(order_id, woo_line_item_id) DO UPDATE SET
                 line_index=excluded.line_index, wc_product_id=excluded.wc_product_id,
                 wc_variation_id=excluded.wc_variation_id, wc_sku=excluded.wc_sku,
                 sku_id=excluded.sku_id, name=excluded.name,
                 ordered_qty=excluded.ordered_qty, raw_json=excluded.raw_json,
                 updated_at=CURRENT_TIMESTAMP''',
            (
                order_id,
                line_id,
                index,
                item.get("product_id"),
                item.get("variation_id") or 0,
                item.get("sku") or "",
                sku_id,
                item.get("name") or item.get("parent_name") or "未命名商品",
                qty,
                json_dump(item),
            ),
        )
    if active_keys:
        placeholders = ",".join("?" for _ in active_keys)
        # 未分配且未被任何履约明细引用的旧商品行可直接清理；曾被历史修订引用的旧行将订购数归零，防止重算时重复分仓
        conn.execute(
            f"""DELETE FROM oms_order_items
                WHERE order_id=? AND woo_line_item_id NOT IN ({placeholders})
                  AND allocated_qty=0
                  AND NOT EXISTS (
                      SELECT 1 FROM oms_fulfillment_items fi
                      WHERE fi.order_item_id = oms_order_items.id
                  )""",
            (order_id, *active_keys),
        )
        conn.execute(
            f"""UPDATE oms_order_items
                SET ordered_qty=0, cancelled_qty=0, allocated_qty=0, shortage_qty=0,
                    updated_at=CURRENT_TIMESTAMP
                WHERE order_id=? AND woo_line_item_id NOT IN ({placeholders})""",
            (order_id, *active_keys),
        )
    return [dict(r) for r in conn.execute(
        "SELECT * FROM oms_order_items WHERE order_id=? AND ordered_qty>0 ORDER BY line_index, id", (order_id,)
    ).fetchall()]


def _candidate_warehouses(
    conn: sqlite3.Connection,
    market: str,
    sku_id: int,
    *,
    managed_family: bool = False,
) -> list[dict]:
    explicit = conn.execute(
        '''SELECT sw.warehouse_id, wi.provider, wi.is_enabled, wi.config_json
           FROM oms_sku_warehouses sw
           LEFT JOIN oms_warehouse_integrations wi ON wi.warehouse_id=sw.warehouse_id
           WHERE sw.sku_id=? AND sw.is_enabled=1''',
        (sku_id,),
    ).fetchall()
    explicit_ids = {r["warehouse_id"] for r in explicit}
    hungary_routing_enabled = _setting_enabled(
        conn, "oms_hungary_wms_routing_enabled", default=True
    )
    exclusive_ids = {
        r["warehouse_id"]
        for r in explicit
        if r["provider"] == "poland_wms"
        and _integration_config(r["config_json"]).get("routing_policy") == EXCLUSIVE_SKU_ROUTING
    }
    managed_wms_marker = any(
        r["provider"] == "poland_wms"
        and _integration_config(r["config_json"]).get("routing_policy") == MANAGED_WMS_ROUTING
        for r in explicit
    )
    managed_transfer_ids = {
        r["warehouse_id"]
        for r in explicit
        if _integration_config(r["config_json"]).get("routing_policy")
        == MANAGED_TRANSFER_ROUTING
    }
    if managed_family or managed_wms_marker:
        # The four managed families may be stocked by both external WMS
        # warehouses. They are exclusive only against the legacy manual
        # Poland partner, not against each other. Market preference/cost then
        # chooses between the enabled PL WMS and HU WMS candidates.
        explicit_ids = {
            r["warehouse_id"]
            for r in explicit
            if r["provider"] in {"poland_wms", "hungary_wms"}
            or r["warehouse_id"] in managed_transfer_ids
        }
        if not _setting_enabled(
            conn, JYJG_TRANSIT_ROUTING_SETTING, default=False
        ):
            explicit_ids -= managed_transfer_ids
        if not _setting_enabled(conn, "oms_new_pl_wms_routing_enabled", default=False):
            explicit_ids -= {
                r["warehouse_id"] for r in explicit if r["provider"] == "poland_wms"
            }
        if not hungary_routing_enabled:
            explicit_ids -= {
                r["warehouse_id"] for r in explicit if r["provider"] == "hungary_wms"
            }
        if not explicit_ids:
            return []
    elif exclusive_ids:
        # An explicitly assigned new-Poland-WMS SKU must never silently leak
        # to the manual partner or Hungary.  Before go-live it remains a
        # visible shortage instead.
        if not _setting_enabled(conn, "oms_new_pl_wms_routing_enabled", default=False):
            return []
        explicit_ids = exclusive_ids
    elif not hungary_routing_enabled:
        # Pausing Hungary routing also releases legacy Hungary-only mappings
        # so ordinary products can follow the current manual-partner fallback.
        explicit_ids = {
            r["warehouse_id"] for r in explicit if r["provider"] != "hungary_wms"
        }

    rows = conn.execute(
        '''SELECT mw.warehouse_id, mw.priority, w.name, w.code, w.country,
                   COALESCE(wi.provider, 'internal') AS provider,
                   COALESCE(wi.inventory_authority, 'local') AS inventory_authority,
                   wi.config_json,
                   sw.is_primary, sw.wms_product_name_zh, sw.wms_product_name_en,
                   sw.wms_product_image, sw.product_type,
                  (SELECT MIN(sc.amount) FROM oms_shipping_costs sc
                   WHERE sc.market_code=? AND sc.warehouse_id=mw.warehouse_id
                     AND sc.is_active=1
                     AND (sc.effective_from IS NULL OR sc.effective_from<=date('now'))
                     AND (sc.effective_to IS NULL OR sc.effective_to>=date('now'))) AS shipping_cost
           FROM inv_market_warehouses mw
           JOIN warehouses w ON w.id=mw.warehouse_id AND w.is_active=1
           LEFT JOIN oms_warehouse_integrations wi ON wi.warehouse_id=w.id
           LEFT JOIN oms_sku_warehouses sw ON sw.sku_id=? AND sw.warehouse_id=w.id
           WHERE mw.market_code=? AND mw.is_active=1
             AND COALESCE(wi.is_enabled,1)=1
           ORDER BY mw.priority, mw.id''',
        (market, sku_id, market),
    ).fetchall()
    result = []
    for row in rows:
        d = dict(row)
        if d["provider"] == "hungary_wms" and not hungary_routing_enabled:
            continue
        config = _integration_config(d.get("config_json"))
        d["routing_policy"] = (
            config.get("routing_policy")
            or (
                MANAGED_WMS_ROUTING
                if managed_family and d["provider"] in {"poland_wms", "hungary_wms"}
                else None
            )
        )
        if d["provider"] == "poland_wms":
            if not _setting_enabled(conn, "oms_new_pl_wms_routing_enabled", default=False):
                continue
        if explicit_ids and d["warehouse_id"] not in explicit_ids:
            continue
        if not explicit_ids:
            # A stock record is also a valid implicit product/warehouse map.
            stock_exists = conn.execute(
                "SELECT 1 FROM inv_stock WHERE warehouse_id=? AND sku_id=?",
                (d["warehouse_id"], sku_id),
            ).fetchone()
            ext_exists = conn.execute(
                "SELECT 1 FROM oms_external_stock WHERE warehouse_id=? AND sku_id=?",
                (d["warehouse_id"], sku_id),
            ).fetchone()
            manual_partner_default = (
                market in {"PL", "CZ", "HU"}
                and d["inventory_authority"] == "manual_partner"
            )
            if not stock_exists and not ext_exists and not manual_partner_default:
                continue
        if d["inventory_authority"] == "external_wms":
            stock = conn.execute(
                '''SELECT COALESCE(SUM(available_quantity),0) AS available
                   FROM oms_external_stock WHERE warehouse_id=? AND sku_id=?''',
                (d["warehouse_id"], sku_id),
            ).fetchone()
            d["available"] = max(0, int(stock["available"] if stock else 0))
            d["availability_mode"] = "external_wms"
        elif d["inventory_authority"] == "manual_partner":
            # The partner confirms shortages outside the OMS.  Treat the
            # mapped product as allocatable and surface later exceptions as a
            # manual hold instead of inventing quantity-level stock.
            d["available"] = MANUAL_PARTNER_AVAILABLE
            d["availability_mode"] = "partner_reported"
        else:
            stock = conn.execute(
                '''SELECT COALESCE(on_hand-reserved,0) AS available
                   FROM inv_stock WHERE warehouse_id=? AND sku_id=?''',
                (d["warehouse_id"], sku_id),
            ).fetchone()
            d["available"] = max(0, int(stock["available"] if stock else 0))
            d["availability_mode"] = "local_stock"
        result.append(d)

    def rank(c: dict):
        country = (c.get("country") or "").upper()
        if c.get("routing_policy") == MANAGED_TRANSFER_ROUTING:
            return (-2, c["priority"], c["warehouse_id"])
        if c.get("routing_policy") == EXCLUSIVE_SKU_ROUTING:
            return (-1, c["priority"], c["warehouse_id"])
        if market == "PL":
            site_preference = 0 if country == "PL" else 1
            return (site_preference, c["priority"], c["warehouse_id"])
        if market == "HU":
            site_preference = 0 if country == "HU" else 1
            return (site_preference, c["priority"], c["warehouse_id"])
        if market == "CZ":
            # Known costs win. Unknown cost falls back to route priority and is
            # explicitly surfaced in plan_reason.
            known = 0 if c.get("shipping_cost") is not None else 1
            cost = float(c["shipping_cost"]) if c.get("shipping_cost") is not None else 0.0
            return (known, cost, c["priority"], c["warehouse_id"])
        return (c["priority"], c["warehouse_id"])

    return sorted(result, key=rank)


def _upsert_order_state(
    conn: sqlite3.Connection,
    order_id: str,
    *,
    revision: int,
    plan_hash: str,
    aggregate_status: str,
    has_shortage: bool,
    manual_review: bool = False,
    manual_reason: str | None = None,
    completion_sync_status: str = "not_ready",
) -> None:
    conn.execute(
        '''INSERT INTO oms_order_fulfillment_state
           (order_id, revision, plan_hash, aggregate_status, has_shortage,
            manual_review, manual_reason, completion_sync_status, last_planned_at)
           VALUES (?,?,?,?,?,?,?,?,?)
           ON CONFLICT(order_id) DO UPDATE SET
             revision=excluded.revision, plan_hash=excluded.plan_hash,
             aggregate_status=excluded.aggregate_status,
             has_shortage=excluded.has_shortage,
             manual_review=excluded.manual_review,
             manual_reason=excluded.manual_reason,
             completion_sync_status=excluded.completion_sync_status,
             last_planned_at=excluded.last_planned_at,
             updated_at=CURRENT_TIMESTAMP''',
        (
            order_id,
            revision,
            plan_hash,
            aggregate_status,
            1 if has_shortage else 0,
            1 if manual_review else 0,
            manual_reason,
            completion_sync_status,
            utcnow(),
        ),
    )


MONEY_QUANTUM = Decimal("0.01")
SHIPMENT_NOTIFICATION_TEMPLATE_VERSION = "ast-v2-cod-allocation"


def _money_decimal(value: Any) -> Decimal:
    try:
        return Decimal(str(value if value not in (None, "") else "0"))
    except (InvalidOperation, TypeError, ValueError):
        return Decimal("0")


def _money_text(value: Any) -> str:
    return format(_money_decimal(value).quantize(MONEY_QUANTUM), "f")


def _allocated_merchandise_by_warehouse(
    assignments: dict[int, list[dict]],
    items: list[dict],
) -> dict[int, Decimal]:
    """Allocate Woo line gross totals by fulfillment quantity.

    WooCommerce line ``total`` is the after-discount merchandise amount and
    ``total_tax`` is added because COD collects the customer's gross payable
    amount.  Rounding is performed per order line, with the final warehouse
    receiving that line's remainder so no cent is lost or duplicated.
    """

    result = {
        int(warehouse_id): Decimal("0.00")
        for warehouse_id in assignments
    }
    quantities_by_item: dict[int, dict[int, int]] = defaultdict(lambda: defaultdict(int))
    for warehouse_id, lines in assignments.items():
        for line in lines:
            quantities_by_item[int(line["order_item_id"])][int(warehouse_id)] += int(line["qty"])

    items_by_id = {int(item["id"]): item for item in items}
    for order_item_id, warehouse_quantities in quantities_by_item.items():
        item = items_by_id.get(order_item_id)
        if not item:
            raise DomainError("分仓商品行不存在，无法计算 COD 金额", "financial_item_missing")
        raw = json_load(item["raw_json"], {}) or {}
        if "total" not in raw:
            raise DomainError(
                f"商品“{item['name']}”缺少 WooCommerce 最终金额，无法安全计算 COD",
                "line_amount_missing",
            )
        ordered_qty = int(item["ordered_qty"] or raw.get("quantity") or 0)
        if ordered_qty <= 0:
            raise DomainError(
                f"商品“{item['name']}”数量无效，无法安全计算 COD",
                "line_quantity_invalid",
            )
        line_gross = _money_decimal(raw.get("total")) + _money_decimal(raw.get("total_tax"))
        allocated_qty = sum(warehouse_quantities.values())
        allocated_gross = (
            line_gross * Decimal(allocated_qty) / Decimal(ordered_qty)
        ).quantize(MONEY_QUANTUM)
        remaining = allocated_gross
        ordered_warehouses = sorted(warehouse_quantities)
        for position, warehouse_id in enumerate(ordered_warehouses):
            if position == len(ordered_warehouses) - 1:
                share = remaining
            else:
                share = (
                    line_gross
                    * Decimal(warehouse_quantities[warehouse_id])
                    / Decimal(ordered_qty)
                ).quantize(MONEY_QUANTUM)
                remaining -= share
            result[warehouse_id] += share
    return {
        warehouse_id: amount.quantize(MONEY_QUANTUM)
        for warehouse_id, amount in result.items()
    }


def _financial_terms_by_warehouse(
    conn: sqlite3.Connection,
    order: sqlite3.Row | dict,
    assignments: dict[int, list[dict]],
    items: list[dict],
) -> dict[int, dict]:
    """Snapshot customer charges without mixing in warehouse settlement fees."""

    ids = sorted({int(warehouse_id) for warehouse_id in assignments})
    if not ids:
        return {}
    placeholders = ",".join("?" for _ in ids)
    countries = {
        int(row["id"]): (row["country"] or "").upper()
        for row in conn.execute(
            f"SELECT id, country FROM warehouses WHERE id IN ({placeholders})",
            ids,
        ).fetchall()
    }
    assigned_countries = set(countries.values())
    is_cod = str(order["payment_method"] or "").lower() == "cod"
    split_pl_hu = {"PL", "HU"}.issubset(assigned_countries)
    order_total = _money_decimal(order["total"]).quantize(MONEY_QUANTUM)
    shipping_total = _money_decimal(order["shipping_total"]).quantize(MONEY_QUANTUM)
    currency = order["currency"] or "EUR"
    merchandise = _allocated_merchandise_by_warehouse(assignments, items)

    # Customer shipping is an order-level charge.  Poland collects it for a
    # PL+HU split; a single-warehouse order collects its own complete total.
    poland_ids = [warehouse_id for warehouse_id in ids if countries.get(warehouse_id) == "PL"]
    shipping_collector_id = poland_ids[0] if poland_ids else ids[0]
    merchandise_total = sum(merchandise.values(), Decimal("0.00"))
    residual = (order_total - merchandise_total).quantize(MONEY_QUANTUM)

    cod_by_warehouse = {
        warehouse_id: merchandise.get(warehouse_id, Decimal("0.00"))
        for warehouse_id in ids
    }
    if is_cod:
        cod_by_warehouse[shipping_collector_id] += residual
        if any(amount < 0 for amount in cod_by_warehouse.values()):
            raise DomainError(
                "分仓 COD 金额出现负数；订单总额与商品金额不一致，已阻止发货",
                "cod_allocation_negative",
            )
        allocated_total = sum(cod_by_warehouse.values(), Decimal("0.00")).quantize(MONEY_QUANTUM)
        if allocated_total != order_total:
            raise DomainError(
                "分仓 COD 金额合计与 WooCommerce 订单总额不一致，已阻止发货",
                "cod_allocation_mismatch",
            )

    result = {}
    for warehouse_id in ids:
        country = countries.get(warehouse_id, "")
        customer_shipping = shipping_total if warehouse_id == shipping_collector_id else Decimal("0.00")
        order_adjustment = (
            residual - shipping_total
            if warehouse_id == shipping_collector_id
            else Decimal("0.00")
        )
        if not is_cod:
            role, cod_amount = "not_applicable", "0.00"
        else:
            cod_amount = _money_text(cod_by_warehouse[warehouse_id])
            role = "collector" if _money_decimal(cod_amount) > 0 else "instruction_only"
        if split_pl_hu and country == "PL":
            notes = "波兰仓代收本仓商品金额和订单全部客户运费"
        elif split_pl_hu and country == "HU":
            notes = "匈牙利仓仅代收本仓商品金额；仓储费与运输费按供应商月结账单核对"
        elif country == "HU":
            notes = "匈牙利单仓代收订单全部应付金额；仓储费与运输费按供应商月结账单核对"
        elif is_cod:
            notes = "单仓代收订单全部应付金额"
        else:
            notes = "非货到付款订单"
        result[warehouse_id] = {
            "payment_method": order["payment_method"] or "",
            "cod_collection_role": role,
            "cod_amount": cod_amount,
            "cod_currency": currency,
            "merchandise_amount": _money_text(merchandise.get(warehouse_id, 0)),
            "customer_shipping_amount": _money_text(customer_shipping),
            "order_adjustment_amount": _money_text(order_adjustment),
            "source_order_total": _money_text(order_total),
            "source_shipping_total": _money_text(shipping_total),
            "allocation_method": (
                "woo_line_gross_residual_to_poland"
                if split_pl_hu
                else "woo_line_gross_residual_to_single_warehouse"
            ),
            "settlement_mode": "monthly_statement" if country == "HU" else "internal",
            "fee_currency": currency,
            "reconciliation_status": "unbilled",
            "notes": notes,
        }
    return result


def _source_items_match_synced(conn: sqlite3.Connection, order: sqlite3.Row | dict) -> bool:
    source = json_load(order["line_items"], []) or []
    expected = []
    for index, item in enumerate(source):
        qty = int(item.get("quantity") or 0)
        if qty <= 0:
            continue
        line_id = str(item.get("id") if item.get("id") is not None else f"idx-{index}")
        expected.append((
            line_id,
            int(item.get("product_id") or 0),
            int(item.get("variation_id") or 0),
            qty,
        ))
    actual = [
        (
            str(row["woo_line_item_id"]),
            int(row["wc_product_id"] or 0),
            int(row["wc_variation_id"] or 0),
            int(row["ordered_qty"] or 0),
        )
        for row in conn.execute(
            '''SELECT woo_line_item_id,wc_product_id,wc_variation_id,ordered_qty
               FROM oms_order_items WHERE order_id=? AND ordered_qty>0 ORDER BY line_index,id''',
            (order["id"],),
        ).fetchall()
    ]
    return expected == actual


def plan_order(
    conn: sqlite3.Connection,
    order_id: str,
    *,
    actor: dict | None = None,
    commit: bool = True,
) -> dict:
    order = conn.execute(
        "SELECT * FROM orders WHERE id=?" + (" FOR UPDATE" if hasattr(conn, "_raw") else ""),
        (order_id,),
    ).fetchone()
    if not order:
        raise DomainError("订单不存在", "order_not_found")
    site = conn.execute("SELECT id, country, url FROM sites WHERE url=?", (order["source"],)).fetchone()
    if not site:
        raise DomainError("订单站点不存在", "site_not_found")
    market = (site["country"] or "").upper()
    if market not in {"PL", "CZ", "HU"}:
        raise DomainError(f"站点市场 {market or '未知'} 尚未启用双仓履约", "market_not_enabled")
    if order["status"] not in ACTIVE_ORDER_STATUSES:
        raise DomainError(f"订单状态 {order['status']} 不允许创建履约单", "order_not_plannable")

    from reconciliation_core import apply_site_profile
    apply_site_profile(conn, order_id)

    old_state = conn.execute(
        "SELECT * FROM oms_order_fulfillment_state WHERE order_id=?", (order_id,)
    ).fetchone()
    if old_state and old_state["aggregate_status"] == "cancelled":
        # Includes cancellation awaiting WooCommerce confirmation and orders
        # with no allocations. A queued planning job must not restart them.
        if commit:
            conn.commit()
        return {"order_id": order_id, "revision": old_state["revision"],
                "aggregate_status": "cancelled", "action": "locked_noop"}
    old_revision = int(old_state["revision"] if old_state else 0)
    current_fulfillments = conn.execute(
        "SELECT id, status FROM oms_fulfillments WHERE order_id=? AND revision=?",
        (order_id, old_revision),
    ).fetchall() if old_revision else []

    if any(f["status"] not in PLANNABLE_FULFILLMENT_STATUSES for f in current_fulfillments):
        if _source_items_match_synced(conn, order):
            if commit:
                conn.commit()
            return {
                "order_id": order_id,
                "revision": old_revision,
                "aggregate_status": old_state["aggregate_status"] if old_state else "fulfillment_in_progress",
                "action": "locked_noop",
            }
        raise DomainError("履约已开始且订单商品已变化，不能自动重新分仓；请转人工处理", "fulfillment_already_started")

    items = sync_order_items(conn, order_id)

    reusable_reservations: dict[tuple[int, int], int] = defaultdict(int)
    if old_revision:
        reserved_rows = conn.execute(
            '''SELECT f.warehouse_id,fi.sku_id,
                      SUM(CASE
                            WHEN fi.allocated_qty-fi.fulfilled_qty-fi.cancelled_qty > 0
                            THEN fi.allocated_qty-fi.fulfilled_qty-fi.cancelled_qty
                            ELSE 0
                          END) AS qty
               FROM oms_fulfillments f
               JOIN oms_fulfillment_items fi ON fi.fulfillment_id=f.id
               WHERE f.order_id=? AND f.revision=?
                 AND f.status IN ('planned','ready_to_pick','ready_to_submit',
                                  'stock_shortage','manual_hold')
               GROUP BY f.warehouse_id,fi.sku_id''',
            (order_id, old_revision),
        ).fetchall()
        for reserved in reserved_rows:
            if not rec_order_config(conn, order_id) and _warehouse_routing_policy(conn, reserved["warehouse_id"]) == MANAGED_TRANSFER_ROUTING:
                reusable_reservations[(reserved["warehouse_id"], reserved["sku_id"])] += int(
                    reserved["qty"] or 0
                )

    owned_warehouse_order = rec_inventory.fewest_warehouse_order(conn, order_id, items, market)
    availability = {}
    assignments: dict[int, list[dict]] = defaultdict(list)
    shortages = []
    plan_reasons = set()
    for item in items:
        qty = max(0, int(item["ordered_qty"] or 0) - int(item["cancelled_qty"] or 0))
        if qty <= 0:
            continue
        if not item["sku_id"]:
            shortages.append({
                "order_item_id": item["id"], "sku_id": None, "name": item["name"],
                "qty": qty, "reason": "sku_unmapped",
            })
            continue
        raw_item = json_load(item.get("raw_json"), {}) or {}
        reserved_family = managed_product_family(conn, raw_item)
        candidates = _candidate_warehouses(
            conn,
            market,
            item["sku_id"],
            managed_family=bool(reserved_family),
        )
        candidates = rec_inventory.candidates(conn, order_id, item["sku_id"], candidates, qty)
        if owned_warehouse_order:
            candidates.sort(key=lambda c: owned_warehouse_order.index(c["warehouse_id"]) if c["warehouse_id"] in owned_warehouse_order else len(owned_warehouse_order))
        if not candidates:
            shortages.append({
                "order_item_id": item["id"], "sku_id": item["sku_id"], "name": item["name"],
                "qty": qty, "reason": "warehouse_mapping_missing",
            })
            continue
        if candidates[0].get("routing_policy") == MANAGED_TRANSFER_ROUTING:
            plan_reasons.add("managed_transfer_stock")
        elif candidates[0].get("routing_policy") == MANAGED_WMS_ROUTING:
            plan_reasons.add("managed_wms_route")
        elif candidates[0].get("routing_policy") == EXCLUSIVE_SKU_ROUTING:
            plan_reasons.add("exclusive_sku_route")
        elif market == "CZ":
            plan_reasons.add("shipping_cost" if candidates[0].get("shipping_cost") is not None else "route_priority_fallback")
        else:
            plan_reasons.add("site_preference")
        if candidates[0].get("availability_mode") == "partner_reported":
            plan_reasons.add("partner_reported_availability")
        remaining = qty
        for candidate in candidates:
            key = (candidate["warehouse_id"], item["sku_id"])
            if key not in availability:
                availability[key] = candidate["available"] + reusable_reservations.get(key, 0)
            take = min(remaining, availability[key])
            if take <= 0:
                continue
            assignments[candidate["warehouse_id"]].append({
                "order_item_id": item["id"],
                "sku_id": item["sku_id"],
                "qty": take,
                "candidate": candidate,
            })
            availability[key] -= take
            remaining -= take
            if remaining <= 0:
                break
        if remaining:
            shortages.append({
                "order_item_id": item["id"], "sku_id": item["sku_id"], "name": item["name"],
                "qty": remaining, "reason": "out_of_stock",
            })

    financial_terms = _financial_terms_by_warehouse(conn, order, assignments, items)
    canonical_plan = {
        "order_id": order_id,
        "market": market,
        "assignments": [
            {
                "warehouse_id": warehouse_id,
                "lines": sorted(
                    ({"order_item_id": line["order_item_id"], "sku_id": line["sku_id"], "qty": line["qty"]}
                     for line in lines),
                    key=lambda x: (x["order_item_id"], x["sku_id"]),
                ),
            }
            for warehouse_id, lines in sorted(assignments.items())
        ],
        "shortages": sorted(shortages, key=lambda x: (x["order_item_id"], x["reason"])),
        "reason": sorted(plan_reasons),
        "financial_terms": [
            {"warehouse_id": warehouse_id, **financial_terms[warehouse_id]}
            for warehouse_id in sorted(financial_terms)
        ],
    }
    rec_config = rec_order_config(conn, order_id)
    if rec_config:
        canonical_plan["source_configuration"] = rec_config
        canonical_plan["source_batches"] = [
            {"warehouse_id": wid, "order_item_id": line["order_item_id"],
             "batches": line["candidate"].get("rec_batches", [])}
            for wid, lines in sorted(assignments.items()) for line in lines
        ]
    plan_hash = _hash(canonical_plan)
    if old_state and old_state["plan_hash"] == plan_hash:
        if commit:
            conn.commit()
        return {
            **canonical_plan,
            "revision": old_revision,
            "plan_hash": plan_hash,
            "action": "noop",
        }

    revision = old_revision + 1
    if current_fulfillments:
        for fulfillment in current_fulfillments:
            transition_fulfillment(
                conn,
                fulfillment["id"],
                "superseded",
                actor=actor,
                reason=f"分仓计划更新为 revision {revision}",
            )

    conn.execute(
        "UPDATE oms_order_items SET allocated_qty=0, shortage_qty=0, updated_at=CURRENT_TIMESTAMP WHERE order_id=?",
        (order_id,),
    )
    shortage_by_item = defaultdict(int)
    for shortage in shortages:
        shortage_by_item[shortage["order_item_id"]] += shortage["qty"]
    for item_id, qty in shortage_by_item.items():
        conn.execute("UPDATE oms_order_items SET shortage_qty=? WHERE id=?", (qty, item_id))

    created = []
    has_shortage = bool(shortages)
    for warehouse_id, lines in sorted(assignments.items()):
        integration = conn.execute(
            "SELECT * FROM oms_warehouse_integrations WHERE warehouse_id=?", (warehouse_id,)
        ).fetchone()
        provider = integration["provider"] if integration else "internal"
        mode = (
            "external_wms"
            if integration
            and (
                integration["inventory_authority"] == "external_wms"
                or provider in {"hungary_wms", "poland_wms"}
            )
            else "internal"
        )
        status = "stock_shortage" if has_shortage else ("ready_to_submit" if mode == "external_wms" else "ready_to_pick")
        fid = _uuid()
        invoice_code = build_invoice_code(order, integration, revision) if mode == "external_wms" else None
        idem = f"fulfillment:{order_id}:{warehouse_id}:r{revision}"
        actor_type, actor_id, actor_name = _actor(actor)
        conn.execute(
            '''INSERT INTO oms_fulfillments
               (id, order_id, warehouse_id, revision, status, mode, provider,
                external_warehouse_code, external_invoice_code, channel_code,
                idempotency_key, plan_hash, operator_id, operator_name)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',
            (
                fid,
                order_id,
                warehouse_id,
                revision,
                status,
                mode,
                provider,
                integration["external_code"] if integration else None,
                invoice_code,
                integration["channel_code"] if integration else None,
                idem,
                plan_hash,
                int(actor_id) if actor_id and str(actor_id).isdigit() else None,
                actor_name,
            ),
        )
        finance = financial_terms[warehouse_id]
        conn.execute(
            '''INSERT INTO oms_fulfillment_financials
               (fulfillment_id, payment_method, cod_collection_role, cod_amount,
                cod_currency, merchandise_amount, customer_shipping_amount,
                order_adjustment_amount, source_order_total, source_shipping_total,
                allocation_method, settlement_mode, fee_currency,
                reconciliation_status, notes)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
               ON CONFLICT(fulfillment_id) DO UPDATE SET
                 payment_method=excluded.payment_method,
                 cod_collection_role=excluded.cod_collection_role,
                 cod_amount=excluded.cod_amount,
                 cod_currency=excluded.cod_currency,
                 merchandise_amount=excluded.merchandise_amount,
                 customer_shipping_amount=excluded.customer_shipping_amount,
                 order_adjustment_amount=excluded.order_adjustment_amount,
                 source_order_total=excluded.source_order_total,
                 source_shipping_total=excluded.source_shipping_total,
                 allocation_method=excluded.allocation_method,
                 settlement_mode=excluded.settlement_mode,
                 fee_currency=excluded.fee_currency,
                 reconciliation_status=excluded.reconciliation_status,
                 notes=excluded.notes,
                 updated_at=CURRENT_TIMESTAMP''',
            (
                fid,
                finance["payment_method"],
                finance["cod_collection_role"],
                finance["cod_amount"],
                finance["cod_currency"],
                finance["merchandise_amount"],
                finance["customer_shipping_amount"],
                finance["order_adjustment_amount"],
                finance["source_order_total"],
                finance["source_shipping_total"],
                finance["allocation_method"],
                finance["settlement_mode"],
                finance["fee_currency"],
                finance["reconciliation_status"],
                finance["notes"],
            ),
        )
        allocated_by_item = defaultdict(int)
        for line in lines:
            sku = conn.execute(
                "SELECT sku_code, barcode, name FROM inv_skus WHERE id=?", (line["sku_id"],)
            ).fetchone()
            sw = line["candidate"]
            raw = conn.execute("SELECT raw_json FROM oms_order_items WHERE id=?", (line["order_item_id"],)).fetchone()
            cur = conn.execute(
                '''INSERT INTO oms_fulfillment_items
                   (fulfillment_id, order_item_id, sku_id, allocated_qty,
                    sku_code_snapshot, barcode_snapshot, name_snapshot, raw_json)
                   VALUES (?,?,?,?,?,?,?,?)''',
                (
                    fid,
                    line["order_item_id"],
                    line["sku_id"],
                    line["qty"],
                    sku["sku_code"] if sku else None,
                    sku["barcode"] if sku else None,
                    sku["name"] if sku else None,
                    raw["raw_json"] if raw else None,
                ),
            )
            fulfillment_item_id = int(cur.lastrowid)
            owned = rec_inventory.reserve(conn, order_id, fulfillment_item_id, warehouse_id, line["sku_id"], line["qty"])
            if not owned and sw.get("routing_policy") == MANAGED_TRANSFER_ROUTING:
                _apply_managed_transfer_stock_once(
                    conn,
                    warehouse_id=warehouse_id,
                    sku_id=line["sku_id"],
                    quantity=line["qty"],
                    movement_type="reserve",
                    ref_id=f"{fulfillment_item_id}:reserve",
                    order_id=order_id,
                    actor=actor,
                    note="临时中转仓分仓成功后预留库存",
                )
            allocated_by_item[line["order_item_id"]] += line["qty"]
        for item_id, qty in allocated_by_item.items():
            conn.execute(
                "UPDATE oms_order_items SET allocated_qty=allocated_qty+?, updated_at=CURRENT_TIMESTAMP WHERE id=?",
                (qty, item_id),
            )
        record_event(
            conn,
            "fulfillment",
            fid,
            "created",
            to_status=status,
            actor=actor,
            payload={
                "revision": revision,
                "warehouse_id": warehouse_id,
                "financial_terms": finance,
            },
        )
        created.append(fid)
        if (
            provider in {"hungary_wms", "poland_wms"}
            and mode == "external_wms"
            and not has_shortage
            and integration
            and integration["auto_submit"]
        ):
            job_type = (
                "SUBMIT_HU_FULFILLMENT"
                if provider == "hungary_wms"
                else "SUBMIT_PL_FULFILLMENT"
            )
            enqueue_job(
                conn,
                job_type,
                "fulfillment",
                fid,
                f"submit:{idem}",
                {"fulfillment_id": fid},
            )

    aggregate = "stock_shortage" if has_shortage else ("allocated" if created else "allocation_blocked")
    manual_reason = "订单存在缺货或未映射商品，需联系客户处理" if has_shortage else None
    _upsert_order_state(
        conn,
        order_id,
        revision=revision,
        plan_hash=plan_hash,
        aggregate_status=aggregate,
        has_shortage=has_shortage,
        manual_review=has_shortage,
        manual_reason=manual_reason,
    )
    record_event(
        conn,
        "order",
        order_id,
        "fulfillment_planned",
        from_status=old_state["aggregate_status"] if old_state else "unallocated",
        to_status=aggregate,
        actor=actor,
        payload=canonical_plan,
    )
    if commit:
        conn.commit()
    return {
        **canonical_plan,
        "revision": revision,
        "plan_hash": plan_hash,
        "fulfillment_ids": created,
        "aggregate_status": aggregate,
        "action": "planned",
    }


def build_invoice_code(order: sqlite3.Row | dict, integration: sqlite3.Row | dict | None, revision: int) -> str:
    raw = str(order["id"])
    safe = re.sub(r"[^A-Za-z0-9]", "", raw)
    external = re.sub(r"[^A-Za-z0-9]", "", (integration["external_code"] if integration else "HU01") or "HU01")
    # Keep it compact for undocumented WMS length limits while remaining
    # deterministic across retries.
    return f"OMS{safe}{external}R{revision}"[:48]


def build_wms_payload(conn: sqlite3.Connection, fulfillment_id: str) -> dict:
    fulfillment = conn.execute(
        '''SELECT f.*, wi.config_json, o.total, o.currency, o.payment_method,
                  o.billing, o.shipping, o.line_items, o.source,
                   w.country AS warehouse_country,
                   ff.cod_collection_role, ff.cod_amount,
                   ff.cod_currency, ff.settlement_mode,
                   ff.merchandise_amount, ff.customer_shipping_amount,
                   ff.order_adjustment_amount, ff.allocation_method
           FROM oms_fulfillments f
           JOIN orders o ON o.id=f.order_id
           LEFT JOIN warehouses w ON w.id=f.warehouse_id
           LEFT JOIN oms_warehouse_integrations wi ON wi.warehouse_id=f.warehouse_id
           LEFT JOIN oms_fulfillment_financials ff ON ff.fulfillment_id=f.id
           WHERE f.id=?''',
        (fulfillment_id,),
    ).fetchone()
    if not fulfillment:
        raise DomainError("履约单不存在", "fulfillment_not_found")
    if fulfillment["mode"] != "external_wms":
        raise DomainError("该履约单不是外部 WMS 模式", "not_external_wms")
    if fulfillment["provider"] != "hungary_wms":
        raise DomainError(
            "该外部仓尚未安装独立 API 适配器，禁止套用匈牙利 WMS 协议",
            "external_wms_adapter_unavailable",
        )
    config = json_load(fulfillment["config_json"], {}) or {}
    shipping = json_load(fulfillment["shipping"], {}) or {}
    billing = json_load(fulfillment["billing"], {}) or {}
    address = shipping if shipping.get("address_1") else billing
    country_code = (address.get("country") or "").upper()
    country_zh = COUNTRY_ZH.get(country_code)
    if not country_zh:
        raise DomainError(f"WMS 不支持或无法转换国家代码: {country_code or '空'}", "country_not_supported")
    email = address.get("email") or billing.get("email")
    phone = address.get("phone") or billing.get("phone")
    if not email:
        raise DomainError("欧洲 WMS 发货要求邮箱，当前订单缺少邮箱", "email_missing")
    if not phone:
        raise DomainError("WMS 发货要求收件人电话", "phone_missing")
    consignee = " ".join(filter(None, [address.get("first_name"), address.get("last_name")])).strip()
    if not consignee:
        raise DomainError("WMS 发货要求收件人姓名", "consignee_missing")

    rows = conn.execute(
        '''SELECT fi.*, sw.wms_product_name_zh, sw.wms_product_name_en,
                  sw.wms_product_image, sw.product_type, oi.raw_json
           FROM oms_fulfillment_items fi
           JOIN oms_order_items oi ON oi.id=fi.order_item_id
           LEFT JOIN oms_sku_warehouses sw
             ON sw.sku_id=fi.sku_id AND sw.warehouse_id=?
           WHERE fi.fulfillment_id=? ORDER BY fi.id''',
        (fulfillment["warehouse_id"], fulfillment_id),
    ).fetchall()
    details = []
    declared_value = Decimal("0")
    for row in rows:
        raw = json_load(row["raw_json"], {}) or {}
        name_zh = (row["wms_product_name_zh"] or "").strip()
        name_en = (row["wms_product_name_en"] or row["name_snapshot"] or "").strip()
        barcode = (row["barcode_snapshot"] or row["sku_code_snapshot"] or "").strip()
        if not name_zh:
            raise DomainError(
                f"SKU {row['sku_code_snapshot'] or row['sku_id']} 缺少 WMS 中文品名",
                "wms_product_name_zh_missing",
            )
        if not name_en:
            raise DomainError("WMS 商品英文规格不能为空", "wms_product_name_en_missing")
        if not barcode:
            raise DomainError("WMS 商品编码不能为空", "wms_barcode_missing")
        details.append({
            "productName": name_zh,
            "productSkuName": name_en,
            "productSkuBarcode": barcode,
            "productSkuImage": row["wms_product_image"] or raw.get("image", {}).get("src") or "",
            "quantity": int(row["allocated_qty"]),
        })
        try:
            line_total = Decimal(str(raw.get("total") or "0"))
            line_qty = Decimal(str(raw.get("quantity") or 1))
            declared_value += (line_total / max(line_qty, Decimal("1"))) * int(row["allocated_qty"])
        except (InvalidOperation, TypeError, ValueError, ZeroDivisionError):
            pass

    is_cod = (fulfillment["payment_method"] or "").lower() == "cod"
    role = fulfillment["cod_collection_role"]
    if not is_cod:
        total = "0.00"
    elif role == "collector":
        if fulfillment["allocation_method"] == "legacy_requires_replan":
            raise DomainError(
                "该履约单仍使用旧 COD 金额规则，请重新分仓后再提交 WMS",
                "cod_replan_required",
            )
        total = _money_text(fulfillment["cod_amount"])
    elif role == "instruction_only":
        total = "0.00"
    else:
        raise DomainError(
            "履约单缺少明确的 COD 收款责任，已阻止提交 WMS",
            "cod_financial_terms_missing",
        )
    address_1 = (address.get("address_1") or "").strip()
    address_2 = (address.get("address_2") or "").strip()
    if not address_1:
        raise DomainError("WMS 发货要求详细地址", "address_missing")
    product_types = {row["product_type"] for row in rows if row["product_type"]}
    product_type = next(iter(product_types)) if len(product_types) == 1 else (config.get("product_type") or "P")

    return {
        "storehouseCode": fulfillment["external_warehouse_code"] or "HU01",
        "invoiceCode": fulfillment["external_invoice_code"],
        "packType": int(config.get("pack_type", 0)),
        "comments": "",  # Italy forbids comments; the safe cross-country default is blank.
        "invoicePrice": total,
        "currency": fulfillment["currency"] or "EUR",
        "consignee": consignee,
        "tel": phone,
        "contry": country_zh,
        "province": address.get("state") or "",
        "city": address.get("city") or "",
        "district": "",
        "detail": address_1,
        "zipCode": address.get("postcode") or "",
        "email": email,
        "channelCode": fulfillment["channel_code"] or "欧洲直发-25",
        "productType": product_type,
        "addressExt1": address_2,
        "addressExt2": "",
        "ordersDeclaredCurrency": fulfillment["currency"] or "EUR",
        "ordersDeclaredValue": format(declared_value.quantize(Decimal("0.01")), "f"),
        "invoiceDetailsCreateRequests": details,
    }


def build_poland_wms_payload(
    conn: sqlite3.Connection,
    fulfillment_id: str,
    *,
    customer_id: str,
    customer_userid: str,
) -> dict:
    """Build the form payload for the new Poland warehouse's HuaLei API.

    HuaLei's ``orderInvoiceParam`` is both the customs declaration and the
    only documented per-SKU picking information.  Consequently every routed
    SKU must have an explicit warehouse mapping; guessed names or codes are
    rejected before any external request is made.
    """

    fulfillment = conn.execute(
        '''SELECT f.*, wi.config_json, wi.channel_code,
                  o.total, o.currency, o.payment_method, o.billing, o.shipping,
                  o.source,
                  ff.cod_collection_role, ff.cod_amount, ff.cod_currency,
                  ff.merchandise_amount, ff.allocation_method
           FROM oms_fulfillments f
           JOIN orders o ON o.id=f.order_id
           JOIN oms_warehouse_integrations wi ON wi.warehouse_id=f.warehouse_id
           LEFT JOIN oms_fulfillment_financials ff ON ff.fulfillment_id=f.id
           WHERE f.id=?''',
        (fulfillment_id,),
    ).fetchone()
    if not fulfillment:
        raise DomainError("履约单不存在", "fulfillment_not_found")
    if fulfillment["mode"] != "external_wms" or fulfillment["provider"] != "poland_wms":
        raise DomainError("该履约单不是新波兰仓外部履约单", "not_poland_wms")
    if not customer_id or not customer_userid:
        raise DomainError("新波兰仓认证标识缺失", "poland_wms_auth_ids_missing")

    config = _integration_config(fulfillment["config_json"])
    product_id = str(
        config.get("product_id") or fulfillment["channel_code"] or ""
    ).strip()
    if not product_id:
        raise DomainError(
            "新波兰仓运输方式 product_id 尚未配置",
            "poland_wms_product_id_missing",
        )

    shipping = json_load(fulfillment["shipping"], {}) or {}
    billing = json_load(fulfillment["billing"], {}) or {}
    address = shipping if shipping.get("address_1") else billing
    country = str(address.get("country") or "").strip().upper()
    if country not in {"PL", "CZ", "HU"}:
        raise DomainError(
            f"新波兰仓专属路由当前仅支持 PL/CZ/HU，订单国家为 {country or '空'}",
            "poland_wms_country_not_supported",
        )
    consignee = " ".join(
        filter(None, [address.get("first_name"), address.get("last_name")])
    ).strip()
    phone = str(address.get("phone") or billing.get("phone") or "").strip()
    address_text = " ".join(
        filter(None, [address.get("address_1"), address.get("address_2")])
    ).strip()
    postcode = str(address.get("postcode") or "").strip()
    if not consignee:
        raise DomainError("新波兰仓要求收件人姓名", "consignee_missing")
    if not phone:
        raise DomainError("新波兰仓要求收件电话", "phone_missing")
    if not address_text:
        raise DomainError("新波兰仓要求收件地址", "address_missing")
    if not postcode:
        raise DomainError("新波兰仓要求邮编", "postcode_missing")

    rows = conn.execute(
        '''SELECT fi.*, sw.wms_product_name_zh, sw.wms_product_name_en,
                  sw.wms_product_image, sw.product_type, oi.raw_json
           FROM oms_fulfillment_items fi
           JOIN oms_order_items oi ON oi.id=fi.order_item_id
           LEFT JOIN oms_sku_warehouses sw
             ON sw.sku_id=fi.sku_id AND sw.warehouse_id=?
           WHERE fi.fulfillment_id=? ORDER BY fi.id''',
        (fulfillment["warehouse_id"], fulfillment_id),
    ).fetchall()
    if not rows:
        raise DomainError("新波兰仓履约单没有商品", "fulfillment_items_missing")

    declarations = []
    images = []
    for row in rows:
        raw = json_load(row["raw_json"], {}) or {}
        name_zh = str(row["wms_product_name_zh"] or "").strip()
        name_en = str(row["wms_product_name_en"] or "").strip()
        sku_code = str(row["barcode_snapshot"] or row["sku_code_snapshot"] or "").strip()
        if not name_zh:
            raise DomainError(
                f"SKU {row['sku_code_snapshot'] or row['sku_id']} 缺少新波兰仓中文品名",
                "poland_wms_product_name_zh_missing",
            )
        if not name_en:
            raise DomainError(
                f"SKU {row['sku_code_snapshot'] or row['sku_id']} 缺少新波兰仓英文品名",
                "poland_wms_product_name_en_missing",
            )
        if not sku_code:
            raise DomainError(
                f"SKU {row['sku_id']} 缺少新波兰仓配货编码/条码",
                "poland_wms_sku_code_missing",
            )
        allocated = int(row["allocated_qty"])
        try:
            ordered_qty = max(1, int(raw.get("quantity") or 1))
            line_gross = _money_decimal(raw.get("total")) + _money_decimal(raw.get("total_tax"))
            declared_amount = (line_gross / ordered_qty * allocated).quantize(MONEY_QUANTUM)
        except (TypeError, ValueError, InvalidOperation, ZeroDivisionError):
            declared_amount = Decimal("0.00")
        image = (
            row["wms_product_image"]
            or (raw.get("image") or {}).get("src")
            or ""
        )
        if image:
            images.append(str(image))
        declaration = {
            "invoice_amount": _money_text(declared_amount),
            "invoice_pcs": allocated,
            "invoice_title": name_en,
            "sku": name_zh,
            "sku_code": sku_code,
            "invoice_imgurl": str(image),
            "invoice_currency": fulfillment["currency"] or "EUR",
        }
        if config.get("invoice_unit_code"):
            declaration["invoiceunit_code"] = str(config["invoice_unit_code"])
        if config.get("origin_country"):
            declaration["origin_country"] = str(config["origin_country"])
        declarations.append(declaration)

    is_cod = str(fulfillment["payment_method"] or "").lower() == "cod"
    if not is_cod:
        cod_amount = "0.00"
    elif fulfillment["cod_collection_role"] == "collector":
        if fulfillment["allocation_method"] == "legacy_requires_replan":
            raise DomainError(
                "该履约单仍使用旧 COD 分配规则，请重新分仓",
                "cod_replan_required",
            )
        cod_amount = _money_text(fulfillment["cod_amount"])
    elif fulfillment["cod_collection_role"] == "instruction_only":
        cod_amount = "0.00"
    else:
        raise DomainError(
            "新波兰仓履约单缺少明确的 COD 收款责任",
            "cod_financial_terms_missing",
        )

    payload = {
        "buyerid": "",
        "order_piece": int(config.get("order_piece") or 1),
        "order_returnsign": str(config.get("order_returnsign") or "N"),
        "trade_type": str(config.get("trade_type") or "ZYXT"),
        "duty_type": str(config.get("duty_type") or "Other"),
        "consignee_name": consignee,
        "consignee_companyname": address.get("company") or "",
        "consignee_address": address_text,
        "consignee_telephone": phone,
        "consignee_mobile": phone,
        "country": country,
        "consignee_state": address.get("state") or "",
        "consignee_city": address.get("city") or "",
        "consignee_suburb": "",
        "consignee_postcode": postcode,
        "consignee_email": address.get("email") or billing.get("email") or "",
        "consignee_type": str(config.get("consignee_type") or "02"),
        "customer_id": str(customer_id),
        "customer_userid": str(customer_userid),
        "order_customerinvoicecode": fulfillment["external_invoice_code"],
        "product_id": product_id,
        "product_imagepath": ";".join(dict.fromkeys(images)),
        "order_transactionurl": fulfillment["source"] or "",
        "order_cargoamount": _money_text(fulfillment["merchandise_amount"]),
        "order_codamount": cod_amount,
        "order_codcurrency": fulfillment["cod_currency"] or fulfillment["currency"] or "EUR",
        "cargo_type": str(config.get("cargo_type") or "P"),
        "store_name": fulfillment["source"] or "",
        "ecommerce_platform_name": "WooCommerce",
        "orderInvoiceParam": declarations,
    }
    if config.get("battery_type"):
        payload["battery_type"] = str(config["battery_type"])
    if config.get("customs_declaration"):
        payload["customs_declaration"] = str(config["customs_declaration"])
    return payload


def create_shipment(
    conn: sqlite3.Connection,
    fulfillment_id: str,
    tracking_number: str,
    *,
    carrier_slug: str = "custom",
    carrier_name: str | None = None,
    label_url: str | None = None,
    external_shipment_id: str | None = None,
    tracking_source: str = "manual",
    actor: dict | None = None,
    initial_status: str = "shipped",
    commit: bool = True,
) -> dict:
    tracking_number = (tracking_number or "").strip()
    if not tracking_number:
        raise DomainError("运单号不能为空", "tracking_missing")
    fulfillment = conn.execute("SELECT * FROM oms_fulfillments WHERE id=?", (fulfillment_id,)).fetchone()
    if not fulfillment:
        raise DomainError("履约单不存在", "fulfillment_not_found")
    if rec_order_config(conn, fulfillment["order_id"]):
        conn.execute("SELECT id FROM orders WHERE id=?" + (" FOR UPDATE" if hasattr(conn,"_raw") else ""), (fulfillment["order_id"],)).fetchone()
        fulfillment = conn.execute("SELECT * FROM oms_fulfillments WHERE id=?",(fulfillment_id,)).fetchone()
    existing = conn.execute(
        "SELECT * FROM oms_shipments WHERE carrier_slug=? AND tracking_number=?",
        (carrier_slug, tracking_number),
    ).fetchone()
    if existing:
        if fulfillment_id not in shipment_fulfillment_ids(conn, existing["id"]):
            raise DomainError("该运单号已属于其他履约单", "tracking_conflict")
        return dict(existing)

    if rec_order_config(conn, fulfillment["order_id"]) and fulfillment["status"] not in {"ready_to_pick","picking","packed","accepted","shipped"}:
        raise DomainError("货权履约当前状态不能出库", "owned_fulfillment_not_shippable")
    members = joint_dispatch_fulfillments(conn, fulfillment_id, pristine_only=True)
    owner = members[0]

    shipment_id = _uuid()
    conn.execute(
        '''INSERT INTO oms_shipments
           (id, fulfillment_id, external_shipment_id, carrier_slug, carrier_name,
            tracking_number, label_url, status, tracking_source, shipped_at)
           VALUES (?,?,?,?,?,?,?,?,?,?)''',
        (
            shipment_id,
            owner["id"],
            external_shipment_id,
            carrier_slug or "custom",
            carrier_name or carrier_slug or "WMS动态物流",
            tracking_number,
            label_url,
            initial_status,
            tracking_source,
            utcnow() if SHIPMENT_PROGRESS.get(initial_status, 0) >= 2 else None,
        ),
    )
    if _table_exists(conn, "oms_shipment_fulfillments"):
        for index, member in enumerate(members):
            conn.execute(
                '''INSERT OR IGNORE INTO oms_shipment_fulfillments
                   (shipment_id,fulfillment_id,role) VALUES (?,?,?)''',
                (shipment_id, member["id"], "primary" if index == 0 else "companion"),
            )
    for member in members:
        items = conn.execute(
            "SELECT * FROM oms_fulfillment_items WHERE fulfillment_id=?", (member["id"],)
        ).fetchall()
        for item in items:
            remaining = max(
                0,
                int(item["allocated_qty"])
                - int(item["fulfilled_qty"])
                - int(item["cancelled_qty"]),
            )
            if remaining and SHIPMENT_PROGRESS.get(initial_status, 0) >= 2:
                _consume_managed_transfer_stock(
                    conn,
                    member,
                    item,
                    shipment_id,
                    remaining,
                    actor=actor,
                )
                conn.execute(
                    "INSERT INTO oms_shipment_items (shipment_id, fulfillment_item_id, quantity) VALUES (?,?,?)",
                    (shipment_id, item["id"], remaining),
                )
                conn.execute(
                    "UPDATE oms_fulfillment_items SET fulfilled_qty=fulfilled_qty+?, updated_at=CURRENT_TIMESTAMP WHERE id=?",
                    (remaining, item["id"]),
                )
        if SHIPMENT_PROGRESS.get(initial_status, 0) >= 2 and member["status"] != "shipped":
            transition_fulfillment(conn, member["id"], "shipped", actor=actor, reason="联合发货已生成运单")
    record_event(
        conn,
        "shipment",
        shipment_id,
        "created",
        to_status=initial_status,
        actor=actor,
        payload={
            "tracking_number": tracking_number,
            "carrier_slug": carrier_slug,
            "fulfillment_ids": [member["id"] for member in members],
            "joint_dispatch": len(members) > 1,
        },
    )
    conn.execute(
        '''INSERT INTO oms_shipment_notifications
           (shipment_id, channel, template_version, status)
           VALUES (?, 'email', ?, 'pending')
           ON CONFLICT(shipment_id, channel, template_version) DO NOTHING''',
        (shipment_id, SHIPMENT_NOTIFICATION_TEMPLATE_VERSION),
    )
    if SHIPMENT_PROGRESS.get(initial_status, 0) >= 2:
        _enqueue_shipment_side_effects(conn, owner, shipment_id, "created")
    if commit:
        conn.commit()
    result = dict(conn.execute("SELECT * FROM oms_shipments WHERE id=?", (shipment_id,)).fetchone())
    result["fulfillment_ids"] = [member["id"] for member in members]
    result["joint_dispatch"] = len(members) > 1
    return result


def _enqueue_shipment_side_effects(conn, fulfillment, shipment_id: str, suffix: str) -> None:
    enqueue_job(
        conn,
        "SYNC_SHIPMENT_TO_WOOCOMMERCE",
        "shipment",
        shipment_id,
        f"woo-shipment:{shipment_id}:v1",
        {"shipment_id": shipment_id},
    )
    enqueue_job(
        conn,
        "POLL_SHIPMENT_TRACKING",
        "shipment",
        shipment_id,
        f"track:{shipment_id}:initial",
        {"shipment_id": shipment_id},
    )
    enqueue_job(
        conn,
        "RECOMPUTE_ORDER_STATUS",
        "order",
        fulfillment["order_id"],
        f"recompute:{fulfillment['order_id']}:{shipment_id}:{suffix}",
        {"order_id": fulfillment["order_id"]},
    )


def mark_shipment_shipped(
    conn: sqlite3.Connection,
    shipment_id: str,
    *,
    actor: dict | None = None,
    reason: str = "仓库确认出库",
    commit: bool = True,
) -> dict:
    shipment = conn.execute("SELECT * FROM oms_shipments WHERE id=?", (shipment_id,)).fetchone()
    if not shipment:
        raise DomainError("包裹不存在", "shipment_not_found")
    fulfillment = conn.execute(
        "SELECT * FROM oms_fulfillments WHERE id=?", (shipment["fulfillment_id"],)
    ).fetchone()
    if SHIPMENT_PROGRESS.get(shipment["status"], 0) < 2:
        transition_shipment(conn, shipment_id, "shipped", actor=actor, reason=reason)
    existing_items = conn.execute(
        "SELECT COUNT(*) AS n FROM oms_shipment_items WHERE shipment_id=?", (shipment_id,)
    ).fetchone()["n"]
    if not existing_items:
        items = conn.execute(
            "SELECT * FROM oms_fulfillment_items WHERE fulfillment_id=?", (fulfillment["id"],)
        ).fetchall()
        for item in items:
            remaining = max(0, int(item["allocated_qty"]) - int(item["fulfilled_qty"]) - int(item["cancelled_qty"]))
            if remaining:
                _consume_managed_transfer_stock(
                    conn,
                    fulfillment,
                    item,
                    shipment_id,
                    remaining,
                    actor=actor,
                )
                conn.execute(
                    "INSERT INTO oms_shipment_items (shipment_id, fulfillment_item_id, quantity) VALUES (?,?,?)",
                    (shipment_id, item["id"], remaining),
                )
                conn.execute(
                    "UPDATE oms_fulfillment_items SET fulfilled_qty=fulfilled_qty+?, updated_at=CURRENT_TIMESTAMP WHERE id=?",
                    (remaining, item["id"]),
                )
    if fulfillment["status"] != "shipped":
        transition_fulfillment(conn, fulfillment["id"], "shipped", actor=actor, reason=reason)
    _enqueue_shipment_side_effects(conn, fulfillment, shipment_id, "shipped")
    if commit:
        conn.commit()
    return dict(conn.execute("SELECT * FROM oms_shipments WHERE id=?", (shipment_id,)).fetchone())


def add_tracking_event(
    conn: sqlite3.Connection,
    shipment_id: str,
    provider: str,
    normalized_status: str,
    *,
    raw_status: str | None = None,
    event_at: str | None = None,
    location: str | None = None,
    description: str | None = None,
    external_event_id: str | None = None,
    raw_payload: Any = None,
    correlation_id: str | None = None,
    commit: bool = True,
) -> dict:
    shipment = conn.execute("SELECT * FROM oms_shipments WHERE id=?", (shipment_id,)).fetchone()
    if not shipment:
        raise DomainError("包裹不存在", "shipment_not_found")
    canonical = {
        "provider": provider,
        "raw_status": raw_status,
        "normalized_status": normalized_status,
        "event_at": event_at,
        "location": location,
        "description": description,
    }
    fingerprint = external_event_id or _hash(canonical)
    payload_hash = _hash(raw_payload) if raw_payload is not None else None
    conn.execute(
        '''INSERT INTO oms_tracking_events
           (shipment_id, provider, external_event_id, event_fingerprint,
            raw_status, normalized_status, event_at, location, description,
            payload_hash, raw_payload)
           VALUES (?,?,?,?,?,?,?,?,?,?,?)
           ON CONFLICT(shipment_id, event_fingerprint) DO NOTHING''',
        (
            shipment_id,
            provider,
            external_event_id,
            fingerprint,
            raw_status,
            normalized_status,
            event_at,
            location,
            description,
            payload_hash,
            json_dump(raw_payload) if raw_payload is not None else None,
        ),
    )
    before = shipment["status"]
    updated = transition_shipment(
        conn,
        shipment_id,
        normalized_status,
        reason=f"{provider}:{raw_status or normalized_status}",
        correlation_id=correlation_id,
    )
    fulfillment = conn.execute(
        "SELECT * FROM oms_fulfillments WHERE id=?", (shipment["fulfillment_id"],)
    ).fetchone()
    if updated["status"] == "delivered":
        for linked_id in shipment_fulfillment_ids(conn, shipment_id):
            linked = conn.execute(
                "SELECT * FROM oms_fulfillments WHERE id=?", (linked_id,)
            ).fetchone()
            if not linked or linked["status"] != "shipped":
                continue
            if _table_exists(conn, "oms_shipment_fulfillments"):
                open_shipments = conn.execute(
                    '''SELECT COUNT(*) AS n
                       FROM oms_shipment_fulfillments sf
                       JOIN oms_shipments s ON s.id=sf.shipment_id
                       WHERE sf.fulfillment_id=? AND s.status NOT IN ('delivered','cancelled')''',
                    (linked_id,),
                ).fetchone()["n"]
            else:
                open_shipments = conn.execute(
                    "SELECT COUNT(*) AS n FROM oms_shipments WHERE fulfillment_id=? AND status NOT IN ('delivered','cancelled')",
                    (linked_id,),
                ).fetchone()["n"]
            if open_shipments == 0:
                transition_fulfillment(
                    conn,
                    linked_id,
                    "delivered",
                    reason="联合发货包裹妥投",
                    correlation_id=correlation_id,
                )
    if before != updated["status"]:
        enqueue_job(
            conn,
            "RECOMPUTE_ORDER_STATUS",
            "order",
            fulfillment["order_id"],
            f"recompute:{fulfillment['order_id']}:{shipment_id}:{updated['status']}:{fingerprint[:12]}",
            {"order_id": fulfillment["order_id"]},
        )
    if commit:
        conn.commit()
    return updated


def recompute_order_status(
    conn: sqlite3.Connection,
    order_id: str,
    *,
    actor: dict | None = None,
    commit: bool = True,
    enqueue_completion: bool = True,
) -> dict:
    state = conn.execute(
        "SELECT * FROM oms_order_fulfillment_state WHERE order_id=?", (order_id,)
    ).fetchone()
    if not state:
        raise DomainError("订单尚未建立履约计划", "order_not_planned")
    revision = state["revision"]
    fulfillments = conn.execute(
        "SELECT * FROM oms_fulfillments WHERE order_id=? AND revision=? AND status!='superseded'",
        (order_id, revision),
    ).fetchall()
    if not fulfillments:
        aggregate = "cancelled" if state["aggregate_status"] == "cancelled" else "allocation_blocked"
    elif all(f["status"] == "cancelled" for f in fulfillments):
        aggregate = "cancelled"
    elif state["manual_review"] or state["has_shortage"]:
        aggregate = "manual_review" if state["manual_review"] else "stock_shortage"
    else:
        shipments = conn.execute(
            '''SELECT s.* FROM oms_shipments s JOIN oms_fulfillments f ON f.id=s.fulfillment_id
               WHERE f.order_id=? AND f.revision=? AND s.status!='cancelled' ''',
            (order_id, revision),
        ).fetchall()
        shipped_count = sum(1 for s in shipments if SHIPMENT_PROGRESS.get(s["status"], 0) >= 2)
        delivered_count = sum(1 for s in shipments if s["status"] == "delivered")
        active_fulfillments = [f for f in fulfillments if f["status"] != "cancelled"]
        if shipments and delivered_count == len(shipments) and all(f["status"] == "delivered" for f in active_fulfillments):
            aggregate = "delivered"
        elif delivered_count:
            aggregate = "partially_delivered"
        elif shipments and shipped_count == len(shipments) and all(
            f["status"] in {"shipped", "delivered"} for f in active_fulfillments
        ):
            aggregate = "shipped"
        elif shipped_count:
            aggregate = "partially_shipped"
        elif any(f["status"] in {"picking", "packed", "accepted", "submitting"} for f in active_fulfillments):
            aggregate = "fulfillment_in_progress"
        else:
            aggregate = "allocated"

    old = state["aggregate_status"]
    completion_status = state["completion_sync_status"]
    if enqueue_completion and aggregate == "delivered" and completion_status not in {"pending", "synced"}:
        completion_status = "pending"
        enqueue_job(
            conn,
            "COMPLETE_WOOCOMMERCE_ORDER",
            "order",
            order_id,
            f"woo-complete:{order_id}:r{revision}",
            {"order_id": order_id, "revision": revision},
        )
    conn.execute(
        '''UPDATE oms_order_fulfillment_state
           SET aggregate_status=?, completion_sync_status=?, updated_at=CURRENT_TIMESTAMP
           WHERE order_id=?''',
        (aggregate, completion_status, order_id),
    )
    if old != aggregate:
        record_event(
            conn,
            "order",
            order_id,
            "aggregate_status_changed",
            from_status=old,
            to_status=aggregate,
            actor=actor,
        )
    if commit:
        conn.commit()
    return {
        "order_id": order_id,
        "revision": revision,
        "from_status": old,
        "aggregate_status": aggregate,
        "completion_sync_status": completion_status,
    }


def mark_manual_review(
    conn: sqlite3.Connection,
    order_id: str,
    reason: str,
    *,
    actor: dict | None = None,
    commit: bool = True,
) -> None:
    state = conn.execute(
        "SELECT * FROM oms_order_fulfillment_state WHERE order_id=?", (order_id,)
    ).fetchone()
    if not state:
        _upsert_order_state(
            conn,
            order_id,
            revision=0,
            plan_hash="",
            aggregate_status="manual_review",
            has_shortage=False,
            manual_review=True,
            manual_reason=reason,
        )
    else:
        conn.execute(
            '''UPDATE oms_order_fulfillment_state
               SET aggregate_status='manual_review', manual_review=1,
                   manual_reason=?, updated_at=CURRENT_TIMESTAMP WHERE order_id=?''',
            (reason, order_id),
        )
    record_event(
        conn,
        "order",
        order_id,
        "manual_review_required",
        from_status=state["aggregate_status"] if state else None,
        to_status="manual_review",
        actor=actor,
        reason=reason,
    )
    if commit:
        conn.commit()


def completion_guard(conn: sqlite3.Connection, order_id: str) -> tuple[bool, str | None]:
    """Return whether a new-domain order may be marked completed.

    Legacy orders without an OMS state remain governed by the old workflow.
    """

    state = conn.execute(
        "SELECT aggregate_status, completion_sync_status FROM oms_order_fulfillment_state WHERE order_id=?",
        (order_id,),
    ).fetchone()
    if not state:
        return True, None
    if state["aggregate_status"] != "delivered":
        return False, f"所有包裹尚未妥投（当前履约状态: {state['aggregate_status']}）"
    return True, None
