"""客户信息（PII）按站点严格隔离模块单元测试。"""

from __future__ import annotations

import sqlite3
from dataclasses import dataclass

import customer_privacy_scope as cps


@dataclass
class _FakeUser:
    id: int
    username: str
    name: str
    role: str
    _can_manage_users: bool = False
    is_authenticated: bool = True

    def is_admin(self) -> bool:
        return self.role == "admin"

    def can_manage_users(self) -> bool:
        return self._can_manage_users


def _make_db() -> sqlite3.Connection:
    conn = sqlite3.connect(":memory:")
    conn.row_factory = sqlite3.Row
    conn.executescript(
        """
        CREATE TABLE users (
            id INTEGER PRIMARY KEY,
            username TEXT,
            name TEXT,
            role TEXT,
            can_manage_users INTEGER DEFAULT 0
        );
        CREATE TABLE sites (
            id INTEGER PRIMARY KEY,
            url TEXT,
            country TEXT,
            manager TEXT
        );
        CREATE TABLE user_country_permissions (
            id INTEGER PRIMARY KEY,
            user_id INTEGER,
            country TEXT
        );
        CREATE TABLE user_site_permissions (
            id INTEGER PRIMARY KEY,
            user_id INTEGER,
            site_id INTEGER
        );
        CREATE TABLE user_site_exclusions (
            id INTEGER PRIMARY KEY,
            user_id INTEGER,
            site_id INTEGER
        );
        INSERT INTO sites (id, url, country, manager) VALUES
            (1, 'https://fiona-pl.pl', 'PL', '付肖肖'),
            (2, 'https://fiona-au.com', 'AU', '付肖肖'),
            (3, 'https://jane-pl.pl', 'PL', '张晴'),
            (4, 'https://michael-cz.cz', 'CZ', '吴辉');
        INSERT INTO user_country_permissions (user_id, country) VALUES
            (10, 'PL'),
            (10, 'CZ');
        INSERT INTO user_site_exclusions (user_id, site_id) VALUES
            (3, 2);
        """
    )
    return conn


def test_global_whitelist_users_have_full_access():
    conn = _make_db()
    admin = _FakeUser(1, "admin", "管理员", "admin", _can_manage_users=True)
    michael = _FakeUser(2, "michael", "吴辉", "viewer", _can_manage_users=False)
    nada = _FakeUser(6, "Nada", "王录", "admin", _can_manage_users=True)

    assert cps.get_user_customer_info_sources(admin, conn=conn) is None
    assert cps.get_user_customer_info_sources(michael, conn=conn) is None
    assert cps.get_user_customer_info_sources(nada, conn=conn) is None


def test_site_manager_only_sees_own_managed_sites_minus_exclusions():
    conn = _make_db()
    # 付肖肖是 role='admin' 但无 can_manage_users，站点 2 被排除，只应看到站点 1
    fiona = _FakeUser(3, "fiona", "付肖肖", "admin", _can_manage_users=False)
    scope = cps.get_user_customer_info_sources(fiona, conn=conn)
    assert scope == ["https://fiona-pl.pl"]
    assert cps.can_view_order_customer_info("https://fiona-pl.pl", scope) is True
    assert cps.can_view_order_customer_info("https://jane-pl.pl", scope) is False
    assert cps.can_view_order_customer_info("https://fiona-au.com", scope) is False


def test_warehouse_shipper_retains_country_scope():
    conn = _make_db()
    jinyi = _FakeUser(10, "jinyi", "金毅", "user", _can_manage_users=False)
    scope = set(cps.get_user_customer_info_sources(jinyi, conn=conn))
    assert scope == {"https://fiona-pl.pl", "https://jane-pl.pl", "https://michael-cz.cz"}


def test_finance_viewer_without_sites_sees_no_customer_pii():
    conn = _make_db()
    viewer = _FakeUser(7, "谦格", "谦格", "viewer", _can_manage_users=False)
    scope = cps.get_user_customer_info_sources(viewer, conn=conn)
    assert scope == []
    assert cps.can_view_order_customer_info("https://fiona-pl.pl", scope) is False


def test_mask_order_customer_fields_and_sql_clause():
    od = {
        "id": "1-100",
        "customer_name": "Jan Kowalski",
        "customer_email": "jan@example.com",
        "dpd_address": "Warsaw 1",
        "billing": '{"email":"jan@example.com"}',
        "shipping": '{"phone":"123456"}',
        "customer_risk": {"level": "high"},
    }
    cps.mask_order_customer_fields(od)
    assert od["customer_hidden"] is True
    assert od["customer_name"] == ""
    assert od["customer_email"] == ""
    assert od["dpd_address"] == ""
    assert od["billing"] == "{}"
    assert od["shipping"] == "{}"
    assert od["customer_risk"] is None

    assert cps.customer_scope_sql_clause(None) == (None, [])
    assert cps.customer_scope_sql_clause([]) == ("1=0", [])
    sql, params = cps.customer_scope_sql_clause(["https://a.com", "https://b.com"], column="o.source")
    assert sql == "o.source IN (?, ?)"
    assert params == ["https://a.com", "https://b.com"]
