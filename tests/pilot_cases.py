"""Notebook-only checkout and review examples for the guarded lab."""

from copy import deepcopy
import os
from types import SimpleNamespace
import pytest
import db_backend
from desk_cases import setup_desk
from parcel_cases import sample
from parcel_store import lab
from parcel_seed import seed
from pilot_workbench import context
from test_parcels_postgres import actor

guard = pytest.mark.skipif(
    not (
        db_backend.is_postgres_backend()
        and os.getenv('WOO_DB_HOST') == '127.0.0.1'
        and os.getenv('WOO_DB_NAME_OVERRIDE') == 'woo_parcels_test_lab'
    ),
    reason='isolated PostgreSQL workbench only',
)


def setup(c):
    lab(c)
    ctx = seed(c)
    ctx.desk = setup_desk(ctx)
    ctx.cfg['targets'] = {}
    for site in (1, 2):
        c.execute('UPDATE sites SET manager=(SELECT name FROM users WHERE id=1) WHERE id=?', (site,))
        oid = sample(7700, site, 'home')
        rate = dict(
            version='模拟 1.0',
            delivery='配送样本',
            gateway='支付样本',
            delivery_version='1.0.2',
            gateway_version='2.0.1',
            pay_by_rate={k: ['card', 'cod'] for k in ('door:1', 'door:2', 'lock:4')},
            verified=True,
            rates={'door:1': 800, 'door:2': 700, 'lock:4': 600},
        )
        key = f'team{site}'
        ctx.cfg['targets'][key] = dict(
            channel='wecom', sites=[site], existing=True, verified=True, audience='site_managers', members=[1]
        )
        shop = dict(
            synthetic=True,
            currency='PLN',
            order=oid,
            catalog=[
                dict(label='练习本', price=1999, grams=100, line=oid['line_items'][0]),
                dict(
                    label='练习本 · 另一个站内链接',
                    price=1999,
                    grams=100,
                    line=dict(oid['line_items'][0], product_id=22),
                ),
            ],
            layouts=dict(classic=deepcopy(rate), blocks=deepcopy(rate)),
            samples=dict(
                classic=dict(shipping=oid['shipping'], paczkomat_id='LAB90K'),
                blocks=dict(shipping_address=oid['shipping'], extensions={'pickup_point': 'LAB90K'}),
            ),
            terms=ctx.terms,
            points=['LAB90K'],
            box=[150, 110, 35],
            packing=dict(verified=True, capacity=12, tare_grams=45, proof='BOX-SAMPLE-01'),
            tax=30,
            discount=50,
            free_min=8000,
            safety={'61': {'501': 1}, '62': {'501': 1}},
        )
        ctx.desk['sites'][str(site)]['workbench'] = dict(
            synthetic=True, shop=shop, target=key, as_of='2026-12-18T02:00:00Z'
        )
    ctx.app = SimpleNamespace(testing=True, config=dict(WOO_PARCEL_PILOT=ctx.cfg, WOO_PARCEL_DESK=ctx.desk))
    return ctx


@pytest.fixture
def bench(monkeypatch):
    monkeypatch.setenv('WOO_SYNC_VERSION_SITES', '1,2')
    monkeypatch.setenv('WOO_PARCEL_HISTORY_GUARD', 'lab')
    c = db_backend.connect()
    try:
        ctx = setup(c)
        yield c, ctx, context(ctx.app, c, actor(c), 1)
    finally:
        c.rollback()
        c.close()


def body(action, token, **kw):
    return dict(csrf='validated', confirmed='yes', action=action, token=token, **kw)
