"""Only fictitious products, contacts and shipping keys. No warehouse login."""

from copy import deepcopy


def config(pool='local', cz_pool='cz'):
    cap = dict(country='PL', max_grams=3000, max_mm=[500, 300, 200], max_cod='500.00')
    site = {
        'methods': {'door:1': 'dpd_home', 'door:2': 'inpost_home', 'lock:4': 'inpost_locker'},
        'warehouses': {'61': {'dpd_home': True}, '62': {'inpost_home': True, 'inpost_locker': True}},
        'cz02': {'warehouse': 62, 'pool': cz_pool, 'account': 'lab-account'},
        'packages': {
            'scope': 'synthetic',
            'split': True,
            'split_cod': True,
            'reviewers': [1],
            'cross_cod': dict(
                routes=['61/dpd_home', '62/inpost_locker'], confirmed=True, evidence='LAB-ONLY'
            ),
            'prepaid': ['card'],
            'limits': {
                '61': {'dpd_home': dict(cap, pools=[pool])},
                '62': {
                    'inpost_home': dict(cap, pools=[cz_pool]),
                    'inpost_locker': dict(
                        cap,
                        pools=[cz_pool],
                        points={
                            'LAB90K': dict(
                                active=True,
                                country='PL',
                                proof='TEST-POINT',
                                cod=True,
                                max_cod='500.00',
                                currency='PLN',
                            )
                        },
                    ),
                },
            },
        },
    }
    return {
        'users': [1, 2, 10, 11, 18, 80],
        'sites': {str(i): dict(deepcopy(site), url=f'https://site{i}.invalid') for i in (1, 2)},
    }


def choice(warehouse=61, pool=None):
    return dict(
        warehouse=warehouse, pool=pool or ('local' if warehouse == 61 else 'cz'), grams=330, mm=[250, 145, 45]
    )


def sample(woo=8001, site=1, mode='split', quantity=1):
    home = dict(
        first_name='Lab',
        last_name='Example',
        country='PL',
        address_1='Test 99',
        city='Sample',
        postcode='00-001',
    )
    locker = [dict(key='_paczkomat_id', value='LAB90K')]

    def item(i):
        return dict(
            id=i, quantity=quantity, product_id=i, variation_id=0, sku='NOTEBOOK', name='Sample notebook'
        )

    result = dict(
        id=woo,
        number=str(woo),
        source=f'https://site{site}.invalid',
        status='processing',
        currency='PLN',
        order_key=f'synthetic-{site}-{woo}',
        total='240.01',
        payment_method='cod',
        shipping=home,
        refunds=[],
        date_modified_gmt='2026-12-17T02:00:00',
        date_created_gmt='2026-12-17T01:50:00',
        date_modified='2026-12-17T03:00:00',
        date_created='2026-12-17T02:50:00',
        billing=dict(phone='000000000', email='buyer@example.invalid'),
        meta_data=[],
        line_items=[item(21)],
    )
    door = dict(id=31, method_id='door', instance_id=1)
    cabinet = dict(id=32, method_id='lock', instance_id=4)
    if mode == 'split':
        result['line_items'].append(item(22))
        door['v2_promise'] = dict(
            items={'21': quantity},
            shipping=home,
            meta_data=[],
            confirmed=True,
            confirmation_ref='A',
            cod='110.01',
        )
        cabinet['v2_promise'] = dict(
            items={'22': quantity},
            shipping={'country': 'PL'},
            meta_data=locker,
            confirmed=True,
            confirmation_ref='B',
            cod='130',
        )
        result['shipping_lines'] = [door, cabinet]
    elif mode == 'locker':
        result.update(shipping_lines=[cabinet], meta_data=locker, shipping={'country': 'PL'})
    else:
        result['shipping_lines'] = [dict(door, instance_id=2 if mode == 'home' else 1)]
    return result
