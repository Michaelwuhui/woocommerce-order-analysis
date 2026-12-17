"""The statement header, its saved rows, and its HTTP view share one scope."""
import ast
import json
from pathlib import Path

import pytest
from partner_statement_sources import read_version
from test_partner_statement_sources import assign, db, order, routes, snapshot


def endpoints(db):
    app, ns = routes(db)
    tree = ast.parse((Path(__file__).resolve().parents[1]/'app.py').read_text('utf-8'))
    funcs = [n for n in tree.body if isinstance(n, ast.FunctionDef) and
             n.name in ('_snapshot_statement_orders', 'api_resolve_dispute')]
    exec(compile(ast.Module(body=funcs, type_ignores=[]), 'snapshot_api', 'exec'), ns)
    ns['_calc_partner_recon_detail'] = lambda *a, **k: {
        'total_orders': 999, 'total_gross_pln': 99999, 'total_net_pln': 88888, 'actual_cost_pln': 9000}
    ns['_compute_statement_split'] = lambda *a, **k: (80,60,60)
    ns['_lookup_partner_rate'] = lambda *a: (2, '2026-12')
    ns['_build_product_source_statement'] = lambda *a, **k: snapshot(db, month=12)
    return app.test_client()


def generate(db):
    db.commit()
    client = endpoints(db)
    result = client.post('/api/reconciliation/statements/generate',
                         json={'partner_id':1, 'year':2026, 'month':12, 'mode':'actual'})
    assert result.status_code == 200, result.json
    return client, result.json['id']


def test_scoped_header_rows_and_view_dont_rejoin_the_parent_total(db):
    order(db, date='2026-12-17 01:00:00')
    db.execute("INSERT INTO warehouses VALUES (22,'OTHER','UNRELATED','CZ')")
    assign(db, 'o1', 11, 1)
    assign(db, 'o1', 12, 22)
    order(db, ident='private', date='2026-12-17 02:00:00', warehouse=22)
    client, sid = generate(db)
    statement = db.execute('SELECT * FROM reconciliation_statements WHERE id=?',(sid,)).fetchone()
    assert statement['total_orders'] == 1
    assert statement['total_gross_pln'] == 100
    details = read_version(db, sid, details=True)
    assert details['restricted_scope'] and not details['settlement']['ready']
    assert details['business_detail']['total_gross_pln'] == 100
    results = db.execute('SELECT * FROM reconciliation_statement_orders').fetchall()
    assert len(results)==1 and results[0]['order_id']=='o1'
    assert results[0]['total_at_gen']==100
    db.execute("UPDATE orders SET total=87654 WHERE id='o1'")
    reply = client.get(f'/api/reconciliation/statements/{sid}/snapshot-orders')
    assert reply.status_code == 200, reply.status_code
    assert reply.json['count'] == 1 and reply.json['orders'][0]['total_now'] is None
    assert '87654' not in json.dumps(reply.json)


def test_unknown_only_draft_cant_be_confirmed_or_regenerated_from_site_totals(db):
    order(db, date='2026-12-17 01:00:00')
    client, sid = generate(db)
    assert db.execute('SELECT COUNT(*) FROM reconciliation_statement_orders').fetchone()[0] == 0
    assert db.execute('SELECT total_gross_pln FROM reconciliation_statements').fetchone()[0] == 0
    db.execute("UPDATE reconciliation_statements SET status='disputed' WHERE id=?", (sid,))
    db.commit()
    reply=client.post(f'/api/reconciliation/statements/{sid}/resolve-dispute',
                      json={'regenerate':True,'note':'synthetic'})
    assert reply.status_code==409
    assert db.execute('SELECT status FROM reconciliation_statements').fetchone()[0]=='disputed'


@pytest.mark.parametrize('cost',[{'unit_cost':' '}, {'unit_cost':-1}, {'unit_cost':3,'warehouse_id':77},
                                 {'unit_cost':3,'effective_date':'2027-05-01'}])
def test_cost_without_usable_evidence_cannot_be_recognized(db,cost):
    order(db, date='2026-12-17 01:00:00')
    for key in (11,12):
        assign(db,'o1',key,1)
    result=snapshot(db,month=12,lookup=lambda *args:cost)
    assert not result['settlement']['ready']
    assert result['settlement']['net']==0


def test_missing_terms_do_not_assume_historical_shares(db):
    order(db, date='2026-12-17 01:00:00')
    db.execute('UPDATE partners SET partner_profit_ratio=NULL')
    for key in (11,12):
        assign(db,'o1',key,1)
    result=snapshot(db,month=12)
    assert not result['settlement']['ready']
    assert result['settlement']['net']==0
