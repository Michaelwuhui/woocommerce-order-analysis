"""新建仅监听回环地址的一次性 PostgreSQL 17 环境，结束时关库并删除目录。"""

import argparse
from contextlib import contextmanager
import csv
import os
from pathlib import Path
import subprocess
import sys
import tempfile

import psycopg
from psycopg import sql

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
A = ROOT / 'phase1a'
sys.path.insert(0, str(A))
from phase1a.verify_lab import cluster


@contextmanager
def lab(schema):
    with tempfile.TemporaryDirectory(prefix='woo-1b-pg17-') as folder:
        root = Path(folder)
        if os.name == 'nt':
            owner = subprocess.check_output(['whoami'], text=True).strip()
            subprocess.run(
                ['icacls', root, '/inheritance:r', '/grant:r', owner + ':(OI)(CI)F', '*S-1-5-18:(OI)(CI)F'],
                check=True,
                stdout=subprocess.DEVNULL,
            )
        with cluster(root, schema.resolve()) as env:
            env['PYTHONPATH'] = str(ROOT)
            env['PGOPTIONS'] = '-c timezone=UTC'
            env['PYTHONUNBUFFERED'] = '1'
            env['PYTEST_DISABLE_PLUGIN_AUTOLOAD'] = '1'
            print('临时库', folder, env['PGHOST'], env['PGPORT'], flush=True)
            with psycopg.connect(
                host=env['PGHOST'],
                port=env['PGPORT'],
                dbname='postgres',
                user='postgres',
                password=env['PGPASSWORD'],
                autocommit=True,
            ) as db:
                assert (
                    170000 <= db.info.server_version < 180000 and db.execute('show fsync').fetchone()[0] == 'off'
                )
                print('数据库版本', db.info.server_version, flush=True)
                yield env, db
        print('数据库已停止', flush=True)
    assert not root.exists()
    print('临时目录已删除', flush=True)


def script(env, path, *, reject=False):
    result = subprocess.run(
        ['psql', '-X', '-q', '-v', 'ON_ERROR_STOP=1', '-f', path],
        env=env,
        cwd=path.parent,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.PIPE,
    )
    if reject:
        assert result.returncode and '受限账号有越权读取风险' in result.stderr.decode('utf8', errors='replace')
    elif result.returncode:
        raise RuntimeError(result.stderr.decode('utf8', errors='replace'))


def setup(env, db):
    db.execute('REVOKE ALL ON SCHEMA public FROM PUBLIC; GRANT USAGE ON SCHEMA public TO woo_analysis_app')
    db.execute('GRANT SELECT,UPDATE,INSERT,DELETE ON ALL TABLES IN SCHEMA public TO woo_analysis_app')
    db.execute('GRANT USAGE,SELECT ON ALL SEQUENCES IN SCHEMA public TO woo_analysis_app')
    db.execute(sql.SQL('ALTER ROLE woo_analysis_app PASSWORD {}').format(sql.Literal(env['PGPASSWORD'])))
    db.execute('CREATE ROLE woo_cz02_sync LOGIN INHERIT; GRANT phase1a_ingest TO woo_cz02_sync WITH INHERIT TRUE')
    for row in csv.DictReader((A / 'prefixes.csv').read_text('utf8').splitlines()):
        db.execute(
            """INSERT INTO public.sites(id,url,consumer_key,consumer_secret,country,api_status,
                      cod_on_hold_is_shipped,manager) VALUES (%s,%s,'fixture','fixture','PL','ok',1,%s)""",
            (row['site_id'], 'https://' + row['domain'], '负责人' + row['site_id']),
        )
    for _ in range(2):
        script(env, A / 'load_prefixes.sql')
        script(env, A / 'stock_routing.sql')
    db.execute('UPDATE phase1a.settings SET app_verified=true,enabled=true')
    db.execute('GRANT SELECT(consumer_secret) ON public.sites TO woo_cz02_sync')
    script(env, HERE / 'migration.sql', reject=True)
    db.execute('REVOKE SELECT(consumer_secret) ON public.sites FROM woo_cz02_sync')
    for _ in range(2):
        script(env, HERE / 'migration.sql')
    print('加固角色拒绝越权、两期迁移及库存路由重跑通过', flush=True)


def check_rollback(env, db):
    tables = ['site_flags', 'submissions', 'batches', 'woo_backfill_jobs', 'customer_holds', 'alert_dedup', 'audit']

    def snapshot(schema):
        return [db.execute(f'SELECT * FROM {schema}.{table} ORDER BY 1,2').fetchall() for table in tables]

    def check_stock(schema, enabled):
        for func in ('can_sync_stock(bigint)', 'stock_status()', 'manual_refresh_stock(bigint,jsonb,integer)'):
            assert db.execute("SELECT has_function_privilege('woo_analysis_app',%s,'EXECUTE')",
                              (schema + '.' + func,)).fetchone()[0] is enabled
        assert not db.execute("SELECT has_schema_privilege('woo_analysis_app','phase1a','USAGE')").fetchone()[0]
        assert stock == db.execute('SELECT * FROM public.oms_external_stock ORDER BY warehouse_id,sku_barcode').fetchall()

    before = snapshot('phase1b')
    stock = db.execute('SELECT * FROM public.oms_external_stock ORDER BY warehouse_id,sku_barcode').fetchall()
    check_stock('phase1b', True)
    receipts = db.execute('SELECT * FROM phase1a.receipts ORDER BY order_id').fetchall()
    for _ in range(2):
        script(env, HERE / 'rollback.sql')
    assert not db.execute("SELECT to_regnamespace('phase1b')").fetchone()[0]
    assert not db.execute("SELECT has_schema_privilege('woo_analysis_app','phase1b_disabled','USAGE')").fetchone()[
        0
    ]
    assert not db.execute("SELECT FROM pg_trigger WHERE tgname='phase1b_after_receipt'").fetchall()
    assert not db.execute("SELECT to_regclass('phase1a.cz02_in_transit')").fetchone()[0]
    assert before == snapshot('phase1b_disabled')
    check_stock('phase1b_disabled', False)
    script(env, HERE / 'migration.sql')
    check_stock('phase1b', True)
    assert before == snapshot('phase1b')
    assert receipts == db.execute('SELECT * FROM phase1a.receipts ORDER BY order_id').fetchall()
    print('两次回滚及恢复逐行核对通过', dict(zip(tables, map(len, before))), '一期回执', len(receipts))
    script(env, HERE / 'rollback.sql')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--schema', required=True, type=Path, help='只含结构的本地可信备份')
    parser.add_argument('--assets', type=Path, help='本地离线前端依赖目录')
    parser.add_argument('--evidence', type=Path, help='保存模拟界面截图及测试结果')
    parser.add_argument('--suite', choices=['all', '1a', '1b', 'migration'], default='all')
    args = parser.parse_args()
    if not __debug__ or not args.schema.is_file():
        parser.error('请启用断言并指定空库结构')
    if args.suite in ('all', '1a'):
        for suite in (
            ['-m', 'unittest', '-v', 'test_core', 'test_pg'],
            ['-m', 'unittest', '-v', 'test_repair'],
            [str(A / 'web_smoke.py')],
        ):
            with lab(args.schema) as (env, _):
                subprocess.run(
                    [sys.executable, '-B', *suite], cwd=ROOT if len(suite) == 1 else A, env=env, check=True
                )
    if args.suite != '1a':
        with lab(args.schema) as (env, db):
            setup(env, db)
            if args.suite != 'migration':
                command = [
                    sys.executable,
                    '-B',
                    '-m',
                    'pytest',
                    '-vv',
                    '-s',
                    '-p',
                    'no:cacheprovider',
                    'phase1b/tests',
                ]
                if args.assets:
                    env['CZ02_ASSETS'] = str(args.assets.resolve())
                if args.evidence:
                    args.evidence.mkdir(parents=True, exist_ok=True)
                    env['CZ02_EVIDENCE'] = str(args.evidence.resolve())
                    command.append('--junitxml=' + str(args.evidence.resolve() / 'phase1b.xml'))
                subprocess.run(command, env=env, cwd=ROOT, check=True)
            check_rollback(env, db)


if __name__ == '__main__':
    main()
