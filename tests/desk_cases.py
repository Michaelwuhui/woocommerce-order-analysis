"""Server-held synthetic snapshots shared by the isolated desk exercises."""

from copy import deepcopy

from parcel_cases import sample
from parcel_promise import digest
from parcel_seed import place


def setup_desk(ctx):
    def site():
        return dict(
            history=dict(start='2026-12-16T00:00:00Z', end='2026-12-18T00:00:00Z', orders=[], complete=False),
            uploads=[],
            receipts=[],
            proofs=[],
            packing={},
            freight_parties=[ctx.terms['our_party_id']],
        )

    return dict(scope='synthetic', prefixes={'1': 'ONE', '2': 'TWO'}, sites={'1': site(), '2': site()})


def history(desk, woo, status='completed', *, site=1, proof=True, upload=None, **changes):
    cfg = desk['sites'][str(site)]
    row = dict(sample(woo, site, 'home'), status=status)
    row.update(changes)
    cfg['history']['orders'].append(row)
    oid = f'{site}-{woo}'
    if proof:
        cfg['proofs'].append(
            dict(
                oid=oid, confirmed=True, source_hash=digest(row), status=status, evidence=f'LAB-{site}-{woo}'
            )
        )
    if upload:
        up = dict(
            oid=oid,
            account='lab-account',
            warehouse='CZ02',
            reference=desk['prefixes'][str(site)] + str(woo),
            tracking=f'TRK{site}{woo}',
        )
        cfg['uploads'].append(up)
        if upload != 'missing':
            cfg['receipts'].append(dict(up, status=upload, dispatched_gmt='2026-12-17T06:00:00Z'))
    return row


def order(c, ctx, desk, woo=8001, site=1, mode='home', qty=1, **kwargs):
    args = place(c, ctx, woo, site, mode, qty, reviewed_split=False, **kwargs)
    cfg = desk['sites'][str(site)]
    cfg['packing'][args[0]] = {
        str(line): dict(grams=330, mm=[250, 145, 45], confirmed=True) for line in args[2]
    }
    return args


def overlap(ctx, site=1, priority=True):
    rule = ctx.cfg['sites'][str(site)]
    rule['warehouses']['61']['inpost_home'] = True
    p = rule['packages']
    p['limits']['61']['inpost_home'] = deepcopy(p['limits']['61']['dpd_home'])
    if priority:
        p['pool_priority'] = dict(pools=[ctx.cz, ctx.pool], approved_ref='LAB-PRIORITY')
