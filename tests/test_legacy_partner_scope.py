from types import SimpleNamespace
from unittest.mock import Mock

import pytest
from flask import Flask, g, session

import db_backend
import legacy_partner_scope as scope


@pytest.fixture
def app():
    instance = Flask(__name__)
    instance.secret_key = "synthetic-test-only"
    instance.testing = True

    instance.add_url_rule(
        "/api/user/preferences",
        "user_preferences_api",
        lambda: "",
        methods=["GET", "POST"],
    )
    instance.add_url_rule(
        "/api/users/change-password",
        "change_own_password",
        lambda: "",
        methods=["POST"],
    )
    return instance


def identify(uid):
    session["_user_id"] = str(uid)
    g._login_user = SimpleNamespace(
        id=uid,
        is_authenticated=True,
    )


@pytest.mark.parametrize("uid", [10, 11, 18])
def test_frozen_identity_before_and_after_loader(app, uid):
    with app.test_request_context("/orders"):
        session["_user_id"] = str(uid)

        assert scope.is_frozen_legacy_partner_user()
        assert scope.request_user_id() == uid

        identify(uid)
        assert scope.is_frozen_legacy_partner_user(g._login_user)


@pytest.mark.parametrize("uid", [1, 2, 9, 12, 17, 19, 100])
def test_staff_not_frozen(app, uid):
    with app.test_request_context("/orders"):
        identify(uid)
        assert not scope.is_frozen_legacy_partner_user()

        sql = "UPDATE orders SET status = ?"
        assert db_backend._guard_request_sql(sql, ("ok",)) == sql


def test_background_has_no_frozen_scope():
    assert not scope.is_frozen_legacy_partner_user()

    sql = "INSERT INTO orders (id) VALUES (?)"
    assert db_backend._guard_request_sql(sql, ("synthetic",)) == sql


@pytest.mark.parametrize("uid", [10, 11, 18])
@pytest.mark.parametrize("sql", [
    "SELECT * FROM orders",
    "SELECT count(*) AS n FROM orders",
    "SELECT sum(total) AS amount FROM orders",
    'SELECT id FROM "orders"',
    'SELECT id FROM "public"."orders"',
    "SELECT o.id FROM public.orders AS o WHERE o.id = ?",
    "/* history */ SELECT id FROM orders",
    "-- history\nSELECT id FROM orders",
    "SELECT DISTINCT source FROM orders ORDER BY source",
])
def test_orders_are_always_scoped(app, uid, sql):
    with app.test_request_context("/orders"):
        identify(uid)

        rewritten = db_backend._guard_request_sql(sql, ("x",))

        assert "legacy_partner_visible_orders" in rewritten
        assert "legacy_partner_order_access" in rewritten
        assert f"user_id={uid}" in rewritten


@pytest.mark.parametrize("sql", [
    "UPDATE orders SET status='completed'",
    "INSERT INTO orders (id) VALUES ('x')",
    "DELETE FROM orders",
    "TRUNCATE orders",
    "DROP TABLE orders",
    "CREATE TABLE x(id int)",
    "COPY orders TO STDOUT",
    "CALL ship_order()",
    "DO $$ BEGIN END $$",
    "SELECT nextval('orders_id_seq')",
    "SELECT set_config('role','admin',true)",
    "SELECT * FROM orders FOR UPDATE",
    "SELECT * INTO other_table FROM orders",
    "SELECT * FROM orders; DELETE FROM orders",
    "WITH x AS (DELETE FROM orders RETURNING *) SELECT * FROM x",
    "WITH x AS (SELECT * FROM orders) SELECT * FROM x",
    "SELECT * FROM orders, orders_archive",
    "SELECT * FROM other_schema.orders",
    'SELECT * FROM "orders_archive"',
    "SELECT * FROM orders_archive",
    "SELECT * FROM shipping_logs",
    "SELECT * FROM oms_shipments",
    "SELECT * FROM oms_fulfillments",
    "SELECT * FROM reconciliation_statement_versions",
    "SELECT * FROM partner_receipts",
    "SELECT * FROM report_cache",
    "SELECT * FROM legacy_partner_order_evidence",
    "SELECT * FROM legacy_partner_site_grants",
    "SELECT * FROM legacy_partner_visible_orders",
    "SELECT * FROM legacy_partner_order_access",
    "SELECT * FROM orders UNION SELECT * FROM orders_archive",
    "/* hidden */ DELETE FROM orders",
    "PRAGMA writable_schema=ON",
    "ATTACH DATABASE 'anything' AS another",
])
def test_unsupported_sql_fails_closed(app, sql):
    with app.test_request_context("/orders"):
        identify(18)

        with pytest.raises(PermissionError):
            db_backend._guard_request_sql(sql)


def test_user_loader_cannot_read_another_account(app):
    with app.test_request_context("/orders"):
        identify(18)

        good = "SELECT * FROM users WHERE id = ?"

        assert db_backend._guard_request_sql(good, (18,)) == good

        with pytest.raises(PermissionError):
            db_backend._guard_request_sql(good, (10,))


def test_conflicting_frozen_identity_denied(app):
    with app.test_request_context("/orders"):
        identify(18)
        session["_user_id"] = "10"

        with pytest.raises(PermissionError):
            scope.request_user_id()


def test_statement_is_scoped(app):
    with app.test_request_context("/api/reconciliation/statements"):
        identify(11)

        for sql in (
            "SELECT * FROM reconciliation_statements",
            "SELECT * FROM reconciliation_statement_orders "
            "WHERE statement_id = ?",
        ):
            result = db_backend._guard_request_sql(sql, (123,))
            assert "legacy_partner_statement_access" in result
            assert "user_id=11" in result


def test_policy_exception_never_calls_driver(app, monkeypatch):
    with app.test_request_context("/orders"):
        identify(10)

        connection = Mock()
        raw = Mock()
        cursor = db_backend.PgCompatCursor(connection, raw)

        def broken(*args, **kwargs):
            raise RuntimeError("synthetic policy failure")

        monkeypatch.setattr(
            scope,
            "rewrite_orders_sql_for_legacy_partner",
            broken,
        )

        with pytest.raises(RuntimeError):
            cursor.execute("SELECT * FROM orders")

        connection.compile.assert_not_called()
        raw.execute.assert_not_called()


def test_identity_exception_never_calls_driver(app, monkeypatch):
    with app.test_request_context("/orders"):
        identify(18)

        raw = Mock()
        connection = Mock()
        cursor = db_backend.PgCompatCursor(connection, raw)

        def broken():
            raise RuntimeError("synthetic identity failure")

        monkeypatch.setattr(scope, "is_frozen_legacy_partner_user", broken)

        with pytest.raises(RuntimeError):
            cursor.execute("SELECT id FROM orders")

        raw.execute.assert_not_called()


def test_executemany_and_driver_extensions_blocked(app):
    with app.test_request_context("/orders"):
        identify(18)

        raw = Mock()
        connection = Mock()
        cursor = db_backend.PgCompatCursor(connection, raw)

        with pytest.raises(PermissionError):
            cursor.executemany(
                "UPDATE orders SET status=?",
                [("x",)],
            )

        with pytest.raises(PermissionError):
            cursor.copy("COPY orders TO STDOUT")

        with pytest.raises(PermissionError):
            cursor.stream("SELECT * FROM orders")

        raw.executemany.assert_not_called()
        connection.compile.assert_not_called()


def test_preferences_do_not_open_business_writes(app):
    with app.test_request_context(
        "/api/user/preferences",
        method="POST",
    ):
        identify(18)

        sql = (
            "INSERT OR REPLACE INTO user_preferences "
            "(user_id, preference_key, preference_value) "
            "VALUES (?, ?, ?)"
        )

        assert db_backend._guard_request_sql(
            sql, (18, "source_display_mode", "short")
        ) == sql

        for params in (
            (10, "source_display_mode", "short"),
            (18, "can_ship", "1"),
        ):
            with pytest.raises(PermissionError):
                db_backend._guard_request_sql(sql, params)

        with pytest.raises(PermissionError):
            db_backend._guard_request_sql(
                "UPDATE orders SET status=?",
                ("completed",),
            )


def test_password_write_only_for_self(app):
    with app.test_request_context(
        "/api/users/change-password",
        method="POST",
    ):
        identify(10)

        sql = "UPDATE users SET password_hash = ? WHERE id = ?"

        assert db_backend._guard_request_sql(
            sql, ("synthetic-hash", 10)
        ) == sql

        with pytest.raises(PermissionError):
            db_backend._guard_request_sql(sql, ("synthetic-hash", 18))

        with pytest.raises(PermissionError):
            db_backend._guard_request_sql(
                "UPDATE users SET can_ship = ? WHERE id = ?",
                (1, 10),
            )


def test_sqlite_frozen_execution_paths(app, monkeypatch):
    monkeypatch.setattr(db_backend, "is_postgres_backend", lambda: False)

    with app.test_request_context("/orders"):
        identify(18)
        conn = db_backend.connect(":memory:")

        try:
            for operation in (
                lambda: conn.execute("DELETE FROM orders"),
                lambda: conn.cursor().execute("DELETE FROM orders"),
                lambda: conn.executemany(
                    "UPDATE orders SET status=?", [("x",)]
                ),
                lambda: conn.executescript("DELETE FROM orders;"),
            ):
                with pytest.raises(PermissionError):
                    operation()
        finally:
            conn.close()
