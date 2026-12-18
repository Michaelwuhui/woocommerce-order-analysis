import pytest
from test_v1_history_postgres import v1pg, call, web, install
from scripts.legacy_scope_review import compare, snapshot, Snapshot


def test_reader_partner_assignment_cannot_grant_finance(v1pg, web):
    c = v1pg
    c.execute('INSERT INTO partner_users(partner_id,user_id) VALUES(61,18)')
    c.execute("INSERT INTO user_country_permissions(user_id,country) VALUES (18,'PL')")
    c.execute("INSERT INTO legacy_partner_site_grants VALUES(18,61,'https://demo-a.invalid',61,'history')")
    assert call(web, c, 18, '/api/order/a').status_code == 200
    path = '/api/reconciliation/statements/61'
    orders = '/api/reconciliation/orders?partner_id=61&year=2026&month=12'
    assert call(web, c, 18, path).status_code == 404
    assert call(web, c, 18, orders).json['total'] == 0
    # Exercise the old view's automatic enrollment on the same synthetic rows.
    from pathlib import Path

    ddl = (Path('sql') / 'legacy_partner_visible_orders.sql').read_text(encoding='utf8')
    before = (
        ddl.split('BEGIN;', 1)[1]
        .rsplit('COMMIT;', 1)[0]
        .replace('AND pu.user_id IN (10,11) AND rights.complete', 'AND rights.complete')
    )
    c._raw.execute(before)
    assert c.execute('SELECT 1 FROM legacy_partner_statement_access WHERE user_id=18 AND id=61').fetchone()
    assert call(web, c, 18, path).status_code == 404
    assert call(web, c, 18, orders).json['total'] == 0
    install(c)
    c.execute(
        """INSERT INTO legacy_partner_statement_evidence
        SELECT 18,statement_id,partner_id,header_sha256,rows_sha256,snapshot_rows,false,'original-rights'
        FROM legacy_partner_statement_manifest WHERE statement_id=61"""
    )
    assert call(web, c, 18, path).status_code == 200
    assert call(web, c, 18, path + '/snapshot-orders').status_code == 404
    assert call(web, c, 18, orders).json['total'] == 0
    assert call(web, c, 18, '/api/reconciliation/statements/62').status_code == 404


def test_detect_same_count_change_and_audit_rollback(v1pg, web):
    c = v1pg
    c.execute('UPDATE users SET can_ship=false,can_manage_inventory=false,can_manage_users=false')
    baseline = snapshot(c)
    install(c)
    assert compare(baseline, snapshot(c))['consistent']
    c.execute('SAVEPOINT trial')
    c.execute('DELETE FROM legacy_partner_site_grants WHERE user_id=11')
    c.execute("INSERT INTO legacy_partner_site_grants VALUES (11,62,'https://demo-b.invalid',61,'changed')")
    report = compare(baseline, snapshot(c))
    assert not report['consistent']
    r = report['accounts'][11]
    assert r['counts']['order'] == 1 and ('order', 'a') in r['removed'] and ('order', 'b') in r['added']
    assert ('statement', '61') in r['removed'] and ('detail', '61') in r['removed']
    c.execute('ROLLBACK TO SAVEPOINT trial')
    assert compare(baseline, snapshot(c))['consistent']
    for uid in (10, 11, 18):
        assert call(web, c, uid, '/api/shipping/ship', 'POST').status_code == 403


def test_review_catches_finance_changes_without_reporting_amounts(v1pg):
    c = v1pg
    before = snapshot(c)
    c.execute('UPDATE reconciliation_statements SET total_net_pln=92314 WHERE id=61')
    c.execute('UPDATE reconciliation_statement_orders SET total_at_gen=65432 WHERE statement_id=61')
    result = compare(before, snapshot(c))
    assert not result['consistent']
    for uid in (10, 11):
        r = result['accounts'][uid]
        assert ('statement', '61') in r['added'] and ('detail', '61') in r['removed']
    assert '92314' not in str(result) and '65432' not in str(result)


def test_dangerous_baseline_also_fails(v1pg):
    c = v1pg
    c.execute('UPDATE users SET can_ship=true WHERE id=11')
    c.execute(
        'INSERT INTO oms_warehouse_user_permissions(user_id,warehouse_id,can_view,can_ship) VALUES(18,61,true,true)'
    )
    b = snapshot(c)
    report = compare(b, b)
    assert not report['consistent']
    assert ('risk', 'privileged') in report['accounts'][11]['unsafe']
    assert ('risk', 'warehouse') in report['accounts'][18]['unsafe']


def test_missing_identity_is_unknown(v1pg, monkeypatch):
    c = v1pg
    b = snapshot(c)
    with pytest.raises(ValueError):
        compare(Snapshot(frozenset()), b)
    c.execute('DELETE FROM users WHERE id=18')
    with pytest.raises(ValueError):
        snapshot(c)
    monkeypatch.delenv('REC_TEST_POSTGRES')
    with pytest.raises(PermissionError):
        snapshot(c)
