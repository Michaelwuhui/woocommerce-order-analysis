"""Compare the exact Hong Kong working files with the reviewed before/after images."""

import argparse
import hashlib
import json
from pathlib import Path
import subprocess

ROOT = Path(__file__).resolve().parent
SOURCE = json.loads((ROOT / 'production.json').read_text('utf8'))
OVERLAY = ('app.py', 'product_recognition.py', 'templates/product_costs.html')


def check(path, stage, *, require_head=False):
    if require_head:
        head = subprocess.check_output(
            ['git', '--no-optional-locks', 'rev-parse', 'HEAD'], cwd=path, text=True
        ).strip()
        if head != SOURCE['head']:
            raise SystemExit('Production HEAD changed. Rebase first.')
    for name, expected in SOURCE[stage].items():
        target = path / name
        if target.is_symlink() or hashlib.sha256(target.read_bytes()).hexdigest() != expected:
            raise SystemExit('Production file changed: ' + name)


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('path', type=Path)
    parser.add_argument('stage', choices=('before', 'after'))
    args = parser.parse_args()
    check(args.path, args.stage, require_head=True)
    reverse = ['--reverse'] if args.stage == 'after' else []
    subprocess.run(
        ['git', '-c', 'core.autocrlf=false', 'apply', '--check', *reverse, ROOT / 'history.patch'],
        cwd=args.path,
        check=True,
    )
    print(args.stage, 'HEAD + working files + patch check passed')
