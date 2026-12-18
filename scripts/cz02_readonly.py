"""Check dedicated CZ02 configuration offline; --inventory opts into one read-only query."""

import argparse
import os
from pathlib import Path
import sys

if __name__ == '__main__':
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from cz02_api import Cz02Client
from parcel_promise import Hold


def main(args=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--inventory', action='store_true', help='Check CZ02 inventory without printing rows')
    flags = parser.parse_args(args)
    required = ('CZ02_API_ACCOUNT', 'CZ02_API_BASE_URL', 'CZ02_API_SALT')
    missing = [key for key in required if not os.environ.get(key)]
    if missing:
        print('cz02_config=missing fields=' + ','.join(missing))
        return 2
    try:
        api = Cz02Client(
            account=os.environ['CZ02_API_ACCOUNT'],
            base_url=os.environ['CZ02_API_BASE_URL'],
            salt=os.environ['CZ02_API_SALT'],
            app_key=os.environ.get('CZ02_API_APP_KEY'),
            owner_code=os.environ.get('CZ02_API_OWNER_CODE'),
        )
        try:
            if not flags.inventory:
                print('cz02_config=valid offline=true')
                return 0
            stock = api.inventory()
            print(f'cz02_inventory=ok warehouse=CZ02 rows={len(stock)}')
            return 0
        finally:
            api.close()
    except Hold as exc:
        print(f'cz02_check=blocked reason={exc}')
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
