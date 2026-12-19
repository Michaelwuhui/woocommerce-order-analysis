"""Offline acceptance against a disposable schema-only lab. Run as a local non-root user."""
import argparse
from contextlib import contextmanager
from pathlib import Path
import io
import os
import secrets
import socket
import subprocess
import sys
import tempfile
import zipfile
import shutil

import psycopg
from check_baseline import OVERLAY, check

BASE = '334d37a2ea042c66c969073057c7a0f2fbcfd96a'
HERE = Path(__file__).resolve().parent


def run(argv, env, cwd=HERE, **kw):
    subprocess.run(argv, env=env, cwd=cwd, stdin=subprocess.DEVNULL, check=True, **kw)


@contextmanager
def cluster(root, schema):
    host = '127.0.0.1'
    with socket.socket() as sock:
        sock.bind((host,0))
        port = str(sock.getsockname()[1])
    token = secrets.token_urlsafe(28)
    env = {k:v for k,v in os.environ.items() if k.upper() in
           {'SYSTEMROOT','WINDIR','TEMP','TMP','PATH','USERPROFILE','APPDATA','LOCALAPPDATA','HOME','LANG','LC_ALL'}}
    env.update(PGUSER='postgres',PGHOST=host,PGPORT=port,PGDATABASE='postgres',PGPASSWORD=token,
               PGCLIENTENCODING='UTF8',PYTHONUTF8='1',PYTHONDONTWRITEBYTECODE='1',CZ02_TEST_DB='synthetic',
               WOO_DB_BACKEND='postgres',WOO_DB_HOST=host,WOO_DB_PORT=port,WOO_DB_NAME='postgres',
               WOO_DB_USER='woo_analysis_app',WOO_DB_PASSWORD=token,WOO_DB_POOL_MAX='4',FLASK_SECRET_KEY=secrets.token_hex())
    pg = root/'pg'
    pw = root/'pw'
    pw.write_text(token,encoding='ascii')
    quiet = dict(stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
    try:
        run(['initdb','-D',pg,'-E','UTF8','--locale=C','-U','postgres','--auth=scram-sha-256',
             '--pwfile='+str(pw)],env,stdout=subprocess.DEVNULL)
    finally:
        pw.unlink(missing_ok=True)
    ctl = ['pg_ctl','-D',pg,'-w']
    try:
        run([*ctl,'-l',root/'db.log','-o',f'-h {host} -p {port} -c fsync=off -c shared_buffers=32MB','start'],env,**quiet)
        with psycopg.connect(host=host,port=port,dbname='postgres',user='postgres',
                              password=token,autocommit=True) as db:
            if db.execute("show fsync").fetchone()[0]!='off':
                raise RuntimeError('unexpected instance')
            db.execute('create role woo_analysis_owner;create role woo_analysis_app login')
            psql=['psql','-X','-q','-v','ON_ERROR_STOP=1','-f']
            run([*psql,schema],env,stdout=subprocess.DEVNULL)
            db.execute("insert into warehouses(id,code,name,country) values(11,'CZ','捷克907-2仓','CZ')")
            for _ in range(2):
                run([*psql,HERE/'migration.sql'],env,stdout=subprocess.DEVNULL)
        yield env
        run([*psql,HERE/'rollback.sql'],env,stdout=subprocess.DEVNULL)
    finally:
        if (pg/'postmaster.pid').exists():
            run([*ctl,'-m','fast','stop'],env,stdout=subprocess.DEVNULL)


def verify(repo, schema, web, overlay):
    with tempfile.TemporaryDirectory(prefix='cz02-verify-') as tmp:
        root = Path(tmp)
        if os.name == 'nt':
            # initdb drops membership of Administrators. Grant the account itself.
            owner = subprocess.check_output(['whoami'], text=True).strip()
            subprocess.run(['icacls', root, '/inheritance:r', '/grant:r',
                            owner+':(OI)(CI)F', '*S-1-5-18:(OI)(CI)F'],
                           check=True, stdout=subprocess.DEVNULL)
        copy = root/'app'
        copy.mkdir()
        blob=subprocess.check_output(['git','-C',repo,'archive','--format=zip',BASE,'--','*.py','templates','static'])
        with zipfile.ZipFile(io.BytesIO(blob)) as src:
            src.extractall(copy)
        for name in OVERLAY:
            shutil.copyfile(overlay/name,copy/name)
        check(copy,'before')
        for args in (['--check'],[],['--check','--reverse']):
            subprocess.run(['git','-c','core.autocrlf=false','apply',*args,HERE/'history.patch'],cwd=copy,check=True)
        check(copy,'after')
        with cluster(root,schema) as env:
            env['PYTHONPATH']=str(copy)
            if web=='repair':
                run([sys.executable,'-B','-m','unittest','-v','test_repair'],env)
                for _ in range(2):
                    run(['psql','-X','-q','-v','ON_ERROR_STOP=1','-f',HERE/'load_prefixes.sql'],env)
            elif web:
                run([sys.executable,'-B',HERE/'web_smoke.py'],env,cwd=copy)
            else:
                run([sys.executable,'-B','-m','unittest','-v','test_core','test_pg'],env)
                (root/'prefixes.csv').write_text(
                    'site_id,domain,prefix,approved,basis,candidate\n7,example.invalid,example,YES,fixture,example\n',
                    encoding='utf-8-sig')
                for _ in range(2):
                    run(['psql','-X','-q','-v','ON_ERROR_STOP=1','-f',HERE/'load_prefixes.sql'],env,cwd=root)


if __name__=='__main__':
    p=argparse.ArgumentParser()
    p.add_argument('--repo',required=True,type=Path)
    p.add_argument('--schema',required=True,type=Path)
    p.add_argument('--overlay',required=True,type=Path,help='private snapshot of the three reviewed HK files')
    a=p.parse_args()
    if not a.schema.is_file() or not __debug__:
        p.error('trusted local schema-only dump and enabled assertions required')
    for web in ('repair',False,True):
        verify(a.repo.resolve(),a.schema.resolve(),web,a.overlay.resolve())
    print('PostgreSQL and HTTP fixture checks passed')
