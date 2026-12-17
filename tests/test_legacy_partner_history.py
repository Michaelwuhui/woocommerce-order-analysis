from types import SimpleNamespace

import pytest
from flask import Flask, g, session

import db_backend
from legacy_partner_history import handle_frozen_request


@pytest.fixture
def web():
    app = Flask(__name__)
    app.secret_key = "synthetic-test-only"
    app.testing = True

    def unreachable(**kwargs):
        raise AssertionError("live business handler was reached")

    routes = [
        ("/", "dashboard"),
        ("/orders", "orders"),
        ("/shipping", "shipping"),
        ("/api/shipping/pending", "get_pending_orders"),
        ("/api/reconciliation/orders", "api_recon_orders"),
        ("/api/order/<order_id>", "get_order_details"),
        ("/partner-reconciliation", "partner_reconciliation_page"),
        ("/api/reconciliation/statements", "api_list_statements"),
        (
            "/api/reconciliation/statements/<int:stmt_id>",
            "api_get_statement",
        ),
        (
            "/api/reconciliation/statements/<int:stmt_id>/snapshot-orders",
            "api_get_statement_snapshot_orders",
        ),
        (
            "/api/reconciliation/statements/<int:stmt_id>/export",
            "api_export_statement",
        ),
        (
            "/api/reconciliation/statements/<int:stmt_id>/dispute",
            "api_dispute_statement",
        ),
        ("/api/reconciliation/overview", "api_reconciliation_overview"),
        ("/api/shipping/export/list", "export_shipping_list"),
        ("/api/shipping/ship", "ship_order"),
        ("/api/order/<order_id>/emails", "order_emails"),
        ("/api/sales-board", "sales_board"),
    ]

    for path, endpoint in routes:
        app.add_url_rule(
            path,
            endpoint,
            unreachable,
            methods=["GET", "POST", "PUT", "PATCH", "DELETE"],
        )

    return app


@pytest.fixture
def history_db():
    import sqlite3

    conn = sqlite3.connect(
        ":memory:",
        factory=db_backend._HistorySQLiteConnection,
    )
    conn.row_factory = sqlite3.Row

    conn.executescript("""
        CREATE TABLE legacy_partner_visible_orders (
            id TEXT PRIMARY KEY,
            number TEXT,
            source TEXT,
            date_created TEXT,
            status TEXT,
            currency TEXT,
            total REAL,
            shipping_total REAL,
            carrier_status TEXT,
            carrier_status_at TEXT,
            delivery_confirmed INTEGER,
            is_undelivered INTEGER,
            undelivered_at TEXT,
            shipping_loss_amount REAL,
            is_problem_return INTEGER,
            problem_return_at TEXT,
            product_loss_amount REAL,
            refunds TEXT,
            billing TEXT
        );

        CREATE TABLE legacy_partner_order_access (
            user_id INTEGER,
            order_id TEXT,
            source TEXT
        );

        CREATE TABLE legacy_partner_statement_access (
            user_id INTEGER,
            id INTEGER,
            partner_id INTEGER,
            period_year INTEGER,
            period_month INTEGER,
            status TEXT,
            total_orders INTEGER,
            total_gross_pln REAL,
            total_net_pln REAL,
            partner_profit_pln REAL,
            our_receivable_pln REAL,
            currency TEXT
        );

        CREATE TABLE reconciliation_statement_orders (
            statement_id INTEGER,
            order_id TEXT,
            order_number TEXT,
            status_at_gen TEXT,
            total_at_gen REAL,
            shipping_at_gen REAL,
            shipping_loss_at_gen REAL,
            is_undelivered_at_gen INTEGER,
            currency_at_gen TEXT,
            date_created TEXT
        );

        INSERT INTO legacy_partner_visible_orders
            (id, number, source, date_created, status, currency,
             total, is_undelivered, shipping_loss_amount, refunds, billing)
        VALUES
            ('A', 'A-1', 'site-a.invalid', '2026-12-15 10:00:00',
             'completed', 'PLN', 100, 1, 15,
             '[{"id":1,"total":"-12","reason":"private"}]',
             'private-a'),
            ('B', 'B-1', 'site-b.invalid', '2026-12-15 10:00:00',
             'completed', 'PLN', 200, 0, 0, '[]', 'private-b');

        INSERT INTO legacy_partner_order_access VALUES
            (10, 'A', 'site-a.invalid'),
            (10, 'B', 'site-b.invalid'),
            (11, 'B', 'site-b.invalid'),
            (18, 'A', 'site-a.invalid');

        INSERT INTO legacy_partner_statement_access VALUES
            (18, 101, 5, 2026, 11, 'locked', 1, 100, 85, 20, 65, 'PLN'),
            (11, 102, 6, 2026, 11, 'locked', 1, 200, 200, 40, 160, 'PLN');

        INSERT INTO reconciliation_statement_orders VALUES
            (101, 'A', 'A-1', 'completed', 100, 0, 15, 1, 'PLN',
             '2026-12-15 10:00:00'),
            (102, 'B', 'B-1', 'completed', 200, 0, 0, 0, 'PLN',
             '2026-12-15 10:00:00');
    """)

    yield conn
    conn.close()


def call(web, conn, uid, path, method="GET"):
    with web.test_request_context(path, method=method):
        user = SimpleNamespace(id=uid, is_authenticated=True)
        session["_user_id"] = str(uid)
        g._login_user = user

        factory = lambda: SimpleNamespace(
            execute=conn.execute,
            close=lambda: None,
        )

        result = handle_frozen_request(user, factory)
        assert result is not None
        return web.make_response(result)


@pytest.mark.parametrize(
    "uid, visible, hidden",
    [(18, "A", "B"), (11, "B", "A")],
)
def test_independent_order_scope(web, history_db, uid, visible, hidden):
    good = call(web, history_db, uid, f"/api/order/{visible}")
    bad = call(web, history_db, uid, f"/api/order/{hidden}")

    assert good.status_code == 200
    assert good.get_json()["id"] == visible
    assert "billing" not in good.get_json()
    assert bad.status_code == 404


def test_account_18_cannot_expand_with_source_filter(web, history_db):
    response = call(
        web, history_db, 18, "/orders?source=site-b.invalid"
    )

    assert response.status_code == 200
    assert b"B-1" not in response.data


def test_valid_old_refund_and_return(web, history_db):
    response = call(web, history_db, 18, "/api/order/A")
    data = response.get_json()

    assert data["is_undelivered"] == 1
    assert data["shipping_loss_amount"] == 15
    assert data["refunds"] == [{"id": 1, "total": "-12"}]
    assert "private" not in response.get_data(as_text=True)


def test_arbitrary_refund_text_and_unrelated_search_are_hidden(web, history_db):
    history_db.execute("""UPDATE legacy_partner_visible_orders SET refunds=?
                          WHERE id='A'""", ('[{"id":"private","total":"-12"},{"id":3,"total":"private"}]',))
    assert call(web,history_db,18,"/api/order/A").json['refunds']==[]
    assert b'A-1' not in call(web,history_db,18,"/orders?search=B-1").data
    assert b'B-1' not in call(web,history_db,18,"/orders?search=A-1").data


def test_own_old_statement_only(web, history_db):
    good = call(
        web, history_db, 18, "/api/reconciliation/statements/101"
    )
    bad = call(
        web, history_db, 18, "/api/reconciliation/statements/102"
    )

    assert good.status_code == 200
    assert good.get_json()["partner_id"] == 5
    assert bad.status_code == 404


def test_snapshot_cannot_cross_partner(web, history_db):
    good = call(
        web, history_db, 18,
        "/api/reconciliation/statements/101/snapshot-orders",
    )
    bad = call(
        web, history_db, 18,
        "/api/reconciliation/statements/102/snapshot-orders",
    )

    assert good.status_code == 200
    assert good.get_json()["orders"][0]["order_id"] == "A"
    assert bad.status_code == 404


@pytest.mark.parametrize("uid", [10, 11, 18])
@pytest.mark.parametrize("path,method", [
    ("/api/reconciliation/statements/101/dispute", "POST"),
    ("/api/reconciliation/statements/101/export", "GET"),
    ("/api/reconciliation/overview", "GET"),
    ("/api/shipping/export/list", "GET"),
    ("/api/shipping/ship", "POST"),
    ("/api/order/A/emails", "GET"),
    ("/api/sales-board", "GET"),
    ("/orders", "PUT"),
    ("/orders", "PATCH"),
    ("/orders", "DELETE"),
])
def test_sensitive_routes_denied(web, history_db, uid, path, method):
    result = call(web, history_db, uid, path, method)

    assert result.status_code == 403
    assert result.get_json()["readonly"] is True


def test_missing_scope_fails_closed(web, history_db):
    history_db.execute("DROP TABLE legacy_partner_order_access")

    response = call(web, history_db, 18, "/api/order/A")

    assert response.status_code == 503
    assert b"private-a" not in response.data
