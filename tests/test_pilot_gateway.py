"""Test OMS tenant reads entirely in the loopback fixture. No real bot, credentials or endpoints."""

from contextlib import contextmanager
import json
from types import SimpleNamespace

import pytest
from psycopg.rows import dict_row
from pilot_cases import bench, guard
from test_parcels_postgres import add_member
import openbot_hub_service as hub

pytestmark = guard


@pytest.fixture
def client(bench, monkeypatch):
    c, ctx, x = bench
    add_member(c)
    c.execute("UPDATE users SET can_use_openbot=true WHERE id=65")
    c.execute("INSERT INTO openbot_tenants(id,user_id,slug) VALUES(81,65,'demo')")
    for site in [1, 2]:
        domain = f'site{site}.invalid'
        c.execute(
            "INSERT INTO openbot_tenant_sites(tenant_id,domain,site_id) VALUES (81,?,?)", (domain, site)
        )
        c.execute(
            """INSERT INTO orders(id,woo_id,source,number,status,billing,line_items)
            VALUES(?,9901,?,'9901','processing',?,'[]')""",
            (
                f'{site}-9901',
                'https://' + domain,
                json.dumps(dict(email='demo@example.invalid', phone='123456789')),
            ),
        )
        c.execute(
            """INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,carrier_slug)
             VALUES(?,9901,?,?,'demo')""",
            (f'{site}-9901', 'https://' + domain, 'SHIP' + str(site)),
        )
        c.execute("INSERT INTO order_notes(order_id,note) VALUES(?,?)", (f'{site}-9901', 'NOTE' + str(site)))
    c.execute(
        """INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number)
             VALUES('1-9901',9901,'https://site2.invalid','OUTSIDE')"""
    )
    for num, kind, domain in [
        (1, 'order.cod_alert', 'site1.invalid'),
        (2, 'order.cod_alert', 'site2.invalid'),
        (3, 'order.cod_alert', ''),
        (4, 'stock.changed', ''),
    ]:
        c.execute(
            """INSERT INTO openbot_cfworks_outbox(tenant_id,event_id,kind,site_domain,payload_json)
            VALUES(81,?,?,?,'{}')""",
            ('event-' + str(num), kind, domain),
        )

    @contextmanager
    def local_conn():
        yield SimpleNamespace(cursor=lambda: c._raw.cursor(row_factory=dict_row), commit=lambda: None)

    monkeypatch.setattr(hub, 'pg_conn', local_conn)
    sites = [dict(site_id=n, domain=f'site{n}.invalid') for n in [1, 2]]
    t = dict(
        id=81,
        user_id=65,
        bound_domains={r['domain'] for r in sites},
        bound_sites=sites,
        slug='demo',
        subscribe_shared_stock=True,
        allow_order_note=True,
        allow_order_cancel_cod=True,
    )
    return c, t


@pytest.mark.parametrize('q', ['#9901', '1-9901', 'demo@example.invalid', '123456789'])
def test_same_number_two_sites_only_visible_rows_and_log(q, client):
    c, t = client
    result = hub.gateway_orders_query(t, q)
    (row,) = result['orders']
    assert result['count'] == 1 and row['id'] == '1-9901'
    assert row['tracking_number'] == 'SHIP1' and row['shipping_logs'][0]['carrier'] == 'demo'
    assert row['notes'][0]['note'] == 'NOTE1'
    assert not any(term in str(result) for term in ('NOTE2', 'SHIP2', 'OUTSIDE'))
    assert not hub.gateway_orders_query(t, '2-9901')['count']
    with c._raw.cursor(row_factory=dict_row) as cur:
        order, site = hub._assert_order_in_tenant_scope(cur, t, '9901')
        assert order['id'] == '1-9901' and site['id'] == 1
        c.execute('INSERT INTO user_site_permissions(user_id,site_id) VALUES(65,2)')
        with pytest.raises(hub.HubServiceError) as error:
            hub._assert_order_in_tenant_scope(cur, t, '9901')
        assert error.value.status_code == 409
        assert hub._assert_order_in_tenant_scope(cur, t, '2-9901')[1]['id'] == 2


@pytest.mark.parametrize(
    'issue', ['revoked', 'archived', 'unbound', 'renamed', 'excluded', 'miskeyed', 'reauthorized']
)
def test_recheck_grant_and_source(client, issue):
    c, t = client
    if issue == 'revoked':
        c.execute('DELETE FROM user_site_permissions WHERE user_id=65')
    if issue == 'archived':
        c.execute("UPDATE sites SET api_status='archived' WHERE id=1")
    if issue == 'unbound':
        c.execute("DELETE FROM openbot_tenant_sites WHERE site_id=1")
    if issue == 'renamed':
        c.execute("UPDATE sites SET url='https://other.invalid' WHERE id=1")
    if issue == 'excluded':
        c.execute('INSERT INTO user_site_exclusions(user_id,site_id) VALUES(65,1)')
    if issue == 'miskeyed':
        c.execute("UPDATE orders SET woo_id=777 WHERE id='1-9901'")
    if issue == 'reauthorized':
        t['bound_sites'] = t['bound_sites'][1:]
    assert hub.gateway_orders_query(t, '9901')['orders'] == []
    with pytest.raises(hub.HubServiceError) as error:
        hub.gateway_order_cancel(t, '1-9901', dry_run=True)
    assert error.value.status_code in (403, 404)
    with pytest.raises(hub.HubServiceError) as error:
        hub.gateway_order_add_note(t, '1-9901', 'sample')
    assert error.value.status_code in (403, 404)
    assert c.execute('SELECT count(*) FROM order_notes').fetchone()[0] == 2


@pytest.mark.parametrize('reason', [10, 11, 18, 'disabled', 'partner', 'role'])
def test_deny_order_scope_including_shared_queue(client, reason):
    c, t = client
    if type(reason) is int:
        c.execute(
            "INSERT INTO users(id,name,username,role,password_hash,can_use_openbot) VALUES(?,?,?,'admin','disabled',true)",
            (reason, 'Test', 'frozen-' + str(reason)),
        )
        c.execute("INSERT INTO user_site_permissions(user_id,site_id) VALUES(?,1)", (reason,))
        c.execute("UPDATE openbot_tenants SET user_id=? WHERE id=81", (reason,))
        t['user_id'] = reason
    if reason == 'disabled':
        c.execute('UPDATE openbot_tenants SET enabled=false')
    if reason == 'role':
        c.execute('UPDATE users SET can_use_openbot=false WHERE id=65')
    if reason == 'partner':
        c.execute("INSERT INTO partners(id,name,code,currency) VALUES(99,'Example','demo99','PLN')")
        c.execute("INSERT INTO partner_users(partner_id,user_id) VALUES (99,65)")
    for fn in (
        lambda: hub.gateway_orders_query(t, '9901'),
        lambda: hub.gateway_cfworks_pull(t),
        lambda: hub.gateway_cfworks_ack(t, ack_all=True),
    ):
        with pytest.raises(hub.HubServiceError) as error:
            fn()
        assert error.value.status_code == 403


@pytest.mark.parametrize('how', ['all', 'ids', 'through', 'blocked'])
def test_event_reads_and_ack_use_same_scope(client, how):
    c, t = client
    result = hub.gateway_cfworks_pull(t)
    assert {r['event_id'] for r in result['events']} == {'event-1', 'event-4'}
    args = {
        'all': dict(ack_all=True),
        'ids': dict(event_ids=['event-1', 'event-2', 'event-3', 'event-4']),
        'through': dict(up_to_id='event-4'),
        'blocked': dict(up_to_id='event-2'),
    }[how]
    n = 0 if how == 'blocked' else 2
    assert hub.gateway_cfworks_ack(t, **args)['acked_count'] == n
    assert not c.execute(
        "SELECT 1 FROM openbot_cfworks_outbox WHERE acked AND event_id IN ('event-2','event-3')"
    ).fetchone()
    assert hub.gateway_cfworks_ack(t, **args)['acked_count'] == 0


def test_disabled_stock_and_multiple_waybills(client):
    c, t = client
    c.execute("UPDATE openbot_tenants SET subscribe_shared_stock=false WHERE id=81")
    assert hub.gateway_cfworks_pull(t)['count'] == 1
    c.execute(
        """INSERT INTO shipping_logs(order_id,woo_order_id,source,tracking_number,carrier_slug,is_partial)
            VALUES('1-9901',9901,'https://site1.invalid','SHIP3','other',true)"""
    )
    (row,) = hub.gateway_orders_query(t, '9901')['orders']
    assert not row['tracking_number'] and len(row['shipping_logs']) == 2
    c.execute("UPDATE orders SET billing='bad' WHERE id='1-9901'")
    assert hub.gateway_orders_query(t, '9901')['orders'][0]['email'] == ''


@pytest.mark.parametrize(
    'payload', [dict(order_id='2-9901'), dict(site_id=2), dict(site_domain='site2.invalid')]
)
def test_event_scope_conflict_never_acknowledged(client, payload):
    c, t = client
    c.execute(
        "UPDATE openbot_cfworks_outbox SET payload_json=?::jsonb WHERE event_id='event-1'",
        (json.dumps(payload),),
    )
    c.execute(
        """UPDATE openbot_cfworks_outbox SET payload_json='{"order_id":"1-9901"}' WHERE event_id='event-4'"""
    )
    assert hub.gateway_cfworks_pull(t)['events'] == []
    assert hub.gateway_cfworks_ack(t, ack_all=True)['acked_count'] == 0
    assert not c.execute("SELECT 1 FROM openbot_cfworks_outbox WHERE acked").fetchone()


def test_staff_manager_and_internal_admin_confirmed_sites(client):
    c, t = client
    c.execute("DELETE FROM user_site_permissions WHERE user_id=65")
    c.execute("UPDATE sites SET manager='Limited' WHERE id=2")
    assert hub.gateway_orders_query(t, '9901')['orders'][0]['id'] == '2-9901'
    c.execute('UPDATE openbot_tenants SET user_id=1 WHERE id=81')
    t['user_id'] = 1
    assert hub.gateway_orders_query(t, '9901')['count'] == 2
    c.execute('INSERT INTO user_site_exclusions(user_id,site_id) VALUES(1,1)')
    assert hub.gateway_orders_query(t, '9901')['orders'][0]['id'] == '2-9901'
