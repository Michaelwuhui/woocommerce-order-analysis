"""Sequential actions must remain ordered even within one Windows clock tick."""
from decimal import Decimal
from collections import defaultdict

import reconciliation_core
import pytest
from reconciliation_core import rows, dec
from reconciliation_ledger import financial_correction, recognize
from test_reconciliation_v2 import setup
from test_reconciliation_postgres import pg, add_order


def test_legacy_snapshot_blocks_duplicate_recognition(setup):
    db = setup["db"]
    _, shipment = setup["order"]()
    setup["bill"](shipment)
    db.execute("CREATE TABLE IF NOT EXISTS reconciliation_statement_orders(statement_id INTEGER,order_id TEXT)")
    db.execute("INSERT INTO reconciliation_statement_orders(statement_id,order_id) VALUES(9,'1-100')")
    with pytest.raises(reconciliation_core.ReconciliationError, match="旧对账单"):
        recognize(db, "1-100", 1)
    assert not db.execute("SELECT 1 FROM rec_actions WHERE kind='economic_recognized'").fetchone()


def test_two_revisions_in_one_tick_keep_the_last_value(setup, monkeypatch):
    db = setup["db"]
    _, shipment = setup["order"]()
    setup["bill"](shipment)
    check_order(db, monkeypatch)


def test_postgres_two_revisions_in_one_tick(pg, monkeypatch):
    from fulfillment_service import plan_order, create_shipment
    from reconciliation_ledger import record_bill

    data, connect = pg
    db = connect()
    try:
        add_order(data, db, "1-100", 12)
        order = plan_order(db, "1-100")
        shipment = create_shipment(db, order["fulfillment_ids"][0], "SYNTHETIC-CLOCK")
        record_bill(db, shipment["id"], {
            "provider_id": data["carrier"], "currency":"PLN","outbound":"8","reverse":"0",
            "collection_fee":"2","collected":"385","remitted":"375","collected_at":"2026-09-21",
            "remitted_at":"2026-09-21","reference":"LAB-CLOCK","proof":"synthetic"
        },1)
        check_order(db, monkeypatch)
    finally:
        db.rollback()
        db.close()


def check_order(db,monkeypatch):
    # Use the same instant and reverse lexical order of external references.
    tick = reconciliation_core.now()
    monkeypatch.setattr(reconciliation_core, "now", lambda: tick)
    initial = recognize(db, "1-100", 1)
    financial_correction(db, "1-100", {"fx":{"CNY/PLN":"1"}}, "Z", "test one", 1)
    changed = recognize(db, "1-100", 1)
    financial_correction(db, "1-100", {"fx":{"CNY/PLN":".5"}}, "A", "test two", 1)
    final = recognize(db, "1-100", 1)
    assert initial["totals"] != changed["totals"]
    assert initial["totals"] == final["totals"]
    recognize(db, "1-100", 1)
    totals = defaultdict(Decimal)
    for r in rows(db, "SELECT * FROM rec_entries"):
        totals[r["party_id"],r["category"],r["currency"]] += dec(r["amount"])
    assert totals == {(r["party_id"],r["category"],r["currency"]):dec(r["amount"])
                      for r in final["totals"]}
    for kind, count in [("financial_correction",2),("economic_recognized",3)]:
        stamps = [r["created_at"] for r in rows(db,
                  "SELECT created_at FROM rec_actions WHERE order_id=? AND kind=?", ("1-100",kind))]
        assert len(stamps) == len(set(stamps)) == count


def test_reversed_clock_and_idempotent_carrier_receipts(setup, monkeypatch):
    from reconciliation_ledger import latest_bills

    _, shipment = setup['order']()
    db = setup['db']
    monkeypatch.setattr(reconciliation_core, 'now', lambda: '2026-12-16T11:45:00.000000+00:00')
    setup['bill'](shipment, reference='Z')
    monkeypatch.setattr(reconciliation_core, 'now', lambda: '2026-12-16T11:44:59.000000+00:00')
    for _ in range(2):
        setup['bill'](shipment, reference='A', remitted='375', remitted_at='2026-09-22')
    assert latest_bills(db, '1-100')[shipment['id']]['remitted'] == '375.00'
    assert db.execute("SELECT count(*) FROM rec_actions WHERE kind='bill_verified'").fetchone()[0] == 2


def test_postgres_concurrent_corrections_compose_without_loss(pg, monkeypatch):
    from concurrent.futures import ThreadPoolExecutor
    from threading import Barrier
    import json

    data, connect = pg
    db = connect()
    try:
        add_order(data, db, '1-locked', 12)
        db.commit()
    finally:
        db.close()
    monkeypatch.setattr(reconciliation_core, 'now', lambda: '2026-12-16T11:00:00.000000+00:00')
    both = Barrier(2)

    def correct(ref):
        conn = connect()
        try:
            both.wait(timeout=10)
            financial_correction(conn, '1-locked', {'fx': {ref: '2'}}, ref, 'fixture', 1)
            conn.commit()
        finally:
            conn.close()

    with ThreadPoolExecutor(max_workers=2) as pool:
        list(pool.map(correct, ['EUR/PLN', 'USD/PLN']))
    db = connect()
    try:
        changes = rows(db, "SELECT created_at,data FROM rec_actions WHERE order_id='1-locked' "
                           "AND kind='financial_correction' ORDER BY created_at")
        assert len(changes) == 2 and changes[0]['created_at'] < changes[1]['created_at']
        assert json.loads(changes[-1]['data'])['values']['fx'] == {'EUR/PLN': '2','USD/PLN': '2'}
    finally:
        db.close()
