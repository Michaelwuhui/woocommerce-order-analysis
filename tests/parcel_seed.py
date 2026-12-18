"""Seed only the guarded, empty PostgreSQL lab. This module is not a migration."""

from pathlib import Path
from types import SimpleNamespace

from parcel_cases import choice, config, sample
from parcel_store import lab
from reconciliation_core import save_object, configure_order
from reconciliation_inventory import bind_batch
from sync_utils import upsert_orders_in_transaction


def seed(c):
    lab(c)
    raw = c._raw
    raw.execute((Path(__file__).resolve().parents[1] / 'sql' / 'parcel_pilot.sql').read_text('utf8'))
    raw.execute(
        """
        INSERT INTO warehouses(id,name,code,country) VALUES (61,'Local','LAB-61','PL'),(62,'CZ lab','LAB-62','CZ')
        ON CONFLICT(id) DO NOTHING;
        INSERT INTO inv_skus(id,sku_code,name) VALUES (501,'NOTEBOOK','Synthetic notebook');
        INSERT INTO inv_site_sku_map(site_id,wc_product_id,wc_sku,sku_id)
            SELECT s,p,'NOTEBOOK',501 FROM generate_series(1,2) s CROSS JOIN generate_series(21,22) p;
        INSERT INTO oms_sku_warehouses(warehouse_id,sku_id) VALUES (61,501),(62,501);
        INSERT INTO inv_stock(warehouse_id,sku_id,on_hand) VALUES (61,501,10),(62,501,10);
        INSERT INTO inv_batches(id,warehouse_id,sku_id,batch_no,qty_received,qty_remaining)
        VALUES (501,61,501,'B1',10,10),(502,62,501,'B2',10,10);
    """
    )

    def create(kind, name, **kw):
        return save_object(c, kind, name, kw, 1)

    team = create('party', 'Team', internal=True, currency='PLN')
    owner = create('party', 'Owner', currency='PLN')
    contracts = {}
    for i, k in enumerate((team, owner)):
        capital = {k: '1'}
        pool = create(
            'pool', 'Pool' + str(i), ownership=capital, capital=capital, ownership_method='physical'
        )
        contracts[pool] = create(
            'contract',
            'Test' + str(i),
            pool_id=pool,
            template='joint',
            profit=capital,
            loss=capital,
            shipping=capital,
            currency='PLN',
            capital_status='unpaid',
            recognition='shipped',
            effective_from='2020-01-01',
            effective_to='2099-01-01',
        )
        bind_batch(c, 501 + i, pool, '2', 'PLN', 1)
    a, b = contracts
    cfg = config(a, b)
    terms = dict(
        our_party_id=team,
        currency='PLN',
        policy='manual',
        preferred_batches=[501, 502],
        reason='synthetic',
        contracts=contracts,
        no_service_fee=True,
        provider_mode='contracts',
    )
    return SimpleNamespace(cfg=cfg, terms=terms, pool=a, cz=b)


def reviewed(c, ctx, args):
    from parcel_store import approve_split

    reviewer = c.execute('SELECT id,username,role,name FROM users WHERE id=1').fetchone()
    approve_split(
        c,
        *args,
        reviewer=SimpleNamespace(**dict(reviewer), is_authenticated=True),
        freight_party=ctx.terms['our_party_id'],
        decision_ref='LAB-APPROVED-' + args[0],
    )


def place(c, ctx, woo=8001, site=1, mode='split', quantity=1, *, reviewed_split=True, **changes):
    lab(c)
    row = sample(woo, site, mode, quantity)
    row.update(changes)
    oid = f'{site}-{woo}'
    assert upsert_orders_in_transaction([row], c)['inserted'] == 1
    configure_order(c, oid, ctx.terms, 1)
    choices = {'31': choice(61, ctx.pool), '32': choice(62, ctx.cz)}
    if mode != 'split':
        choices = {'32' if mode == 'locker' else '31': choices['31' if mode == 'dpd' else '32']}
    args = oid, ctx.cfg['sites'][str(site)], choices
    if mode == 'split' and reviewed_split and 'shipping_lines' not in changes:
        reviewed(c, ctx, args)
    return args
