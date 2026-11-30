"""Encrypted GitHub Actions handoff. Never logs the encryption key."""
import datetime as dt
from contextlib import closing
import json
import os
from pathlib import Path
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import zipfile

ROOT = Path(os.environ.get('NABZ_DATA_DIR', 'runtime')).resolve()
DB = 'TSETMC_LOCAL_HISTORY.db'
REPORT = re.compile(r'TSETMC_(FINAL|HEAVY|LIVE)_(\d{8})_(\d{4,6})\.xlsx')
# UTC daily handoffs: Tehran 03:17, 07:37, 12:55, 17:47, 22:37.
SLOTS = ((4,7),(9,25),(14,17),(19,7),(23,47))


def deadline(now):
    assert now.tzinfo is not None
    now = now.astimezone(dt.timezone.utc)
    for offset in (0,1):
        day = now.date() + dt.timedelta(days=offset)
        for h,m in SLOTS:
            boundary = dt.datetime.combine(day,dt.time(h,m),dt.timezone.utc)
            if boundary > now:
                return boundary
    raise AssertionError('No next handoff')


def service_gate(manual):
    """A manual /saveandstop persists across handoffs; explicit dispatch resumes."""
    with closing(sqlite3.connect(ROOT/DB,timeout=30)) as conn:
        if manual:
            with conn:
                conn.execute("DELETE FROM meta WHERE key=?",('v4_maintenance_pause',))
            return True
        row=conn.execute("SELECT value FROM meta WHERE key=?",('v4_maintenance_pause',)).fetchone()
        return not (row and row[0]=='1')


def seconds_remaining(now):
    end = deadline(now)
    return max(0, int((end-now).total_seconds())) if end else 0


def gh(*args):
    return subprocess.check_output(['gh',*args], text=True)


def artifacts(name):
    repo=os.environ['GITHUB_REPOSITORY']
    query='per_page=100' if name=='nabz-state-v4' else f'name={name}&per_page=100'
    pages=json.loads(gh('api','--paginate','--slurp',f'repos/{repo}/actions/artifacts?{query}'))
    rid=int(os.environ['GITHUB_REPOSITORY_ID'])
    return [a for p in pages for a in p['artifacts'] if (a['name']==name or (name=='nabz-state-v4' and re.fullmatch(r'nabz-state-v4-\d+-\d+',a['name']))) and (a.get('workflow_run') or {}).get('head_branch')=='main' and (a.get('workflow_run') or {}).get('head_repository_id')==rid and (a.get('workflow_run') or {}).get('repository_id')==rid]


def newest(items):
    if not items: return None
    latest=max(items,key=lambda a:a['id'])
    if latest['expired']: raise RuntimeError('Newest backup expired; refusing automatic rollback')
    return latest


def download(a,dest):
    # Download exact artifact by ID, not a possibly ambiguous run name.
    repo=os.environ['GITHUB_REPOSITORY']
    archive=dest/'artifact.zip'
    with archive.open('wb') as f:
        subprocess.run(['gh','api',f'repos/{repo}/actions/artifacts/{a["id"]}/zip'],stdout=f,check=True)
    with zipfile.ZipFile(archive) as z:
        for item in z.infolist():
            if item.is_dir(): continue
            name=Path(item.filename).name
            if name not in ('state.gpg','report.gpg') and not REPORT.fullmatch(name): continue
            target=dest/name
            if target.exists(): raise RuntimeError('Duplicate artifact member')
            with z.open(item) as source,target.open('xb') as output: shutil.copyfileobj(source,output)
    archive.unlink()


def gpg(src,dst,decrypt=False):
    key=os.environ.get('NABZ_DB_KEY','')
    if not key or '\n' in key: raise RuntimeError('Missing/invalid NABZ_DB_KEY')
    args=['gpg','--batch','--pinentry-mode','loopback','--passphrase-fd','0','-o',str(dst)]
    args+=['-d',str(src)] if decrypt else ['--symmetric','--cipher-algo','AES256',str(src)]
    subprocess.run(args,input=(key+'\n').encode(),check=True)


def check_db(path):
    if not path.is_file() or not path.stat().st_size: raise RuntimeError('Missing DB')
    with closing(sqlite3.connect(path.as_uri()+'?mode=ro',uri=True)) as c:
        if c.execute('PRAGMA quick_check').fetchall()!=[('ok',)]: raise RuntimeError('DB integrity failure')
        tables={r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        if not {'daily','meta','bot_users','bot_user_symbols','bot_user_categories'}<=tables: raise RuntimeError('Wrong database schema')
        print('Verified DB, users:',c.execute('SELECT COUNT(*) FROM bot_users').fetchone()[0])


def valid_report(p):
    try:
        with zipfile.ZipFile(p) as z: return 'xl/workbook.xml' in z.namelist() and z.testzip() is None
    except (OSError,zipfile.BadZipFile): return False


def latest_report(directory):
    items=[]
    for p in directory.glob('TSETMC_*.xlsx'):
        m=REPORT.fullmatch(p.name)
        if m: items.append((m[2],m[1]=='FINAL',m[3].ljust(6,'0'),p))
    return next((p for *_,p in sorted(items,reverse=True) if valid_report(p)),None)


def restore():
    ROOT.mkdir(parents=True,exist_ok=True)
    if any((ROOT/(DB+s)).exists() for s in ('','-wal','-shm')): raise RuntimeError('Refusing overwrite')
    migrate=os.environ.get('MIGRATE_V3')=='true'
    v4=artifacts('nabz-state-v4')
    if v4:
        a=newest(v4)
        if migrate: raise RuntimeError('V4 state already exists; leave migration unchecked')
    else:
        if not migrate: raise RuntimeError('No V4 backup. First run: explicitly select migrate_v3 after latest V3 run completes.')
        a=newest(artifacts('nabz-state-v3'))
        if not a: raise RuntimeError('No V3 backup found')
    print('Restoring artifact ID',a['id'],'run',a['workflow_run']['id'])
    with tempfile.TemporaryDirectory() as d:
        tmp=Path(d); download(a,tmp)
        gpg(tmp/'state.gpg',tmp/DB,True); check_db(tmp/DB)
        if v4 and (tmp/'report.gpg').exists():
            gpg(tmp/'report.gpg',tmp/'report.zip',True)
            with zipfile.ZipFile(tmp/'report.zip') as z:
                names=z.namelist()
                if len(names)!=1 or not REPORT.fullmatch(names[0]): raise RuntimeError('Invalid report archive')
                p=tmp/names[0]; p.write_bytes(z.read(names[0]))
                if not valid_report(p): raise RuntimeError('Invalid restored report')
                shutil.copy2(p,ROOT/p.name)
        elif not v4:
            run=a['workflow_run']['id']; repo=os.environ['GITHUB_REPOSITORY']
            pages=json.loads(gh('api','--paginate','--slurp',f'repos/{repo}/actions/runs/{run}/artifacts?per_page=100'))
            reports=[x for page in pages for x in page['artifacts'] if x['name'].startswith('tsetmc-reports-') and not x['expired']]
            if reports:
                dest=tmp/'reports'; dest.mkdir(); download(max(reports,key=lambda x:x['id']),dest)
                p=latest_report(dest)
                if p: shutil.copy2(p,ROOT/p.name)
            if not latest_report(ROOT): print('No valid Excel in V3 run; /report waits for next generated report')
        shutil.copy2(tmp/DB,ROOT/DB)
    (ROOT/'.restored').touch()


def seal():
    dest=Path('handoff'); dest.mkdir(exist_ok=False)
    with tempfile.TemporaryDirectory() as d:
        tmp=Path(d); snap=tmp/'snapshot.db'
        source=sqlite3.connect((ROOT/DB).as_uri()+'?mode=ro',uri=True,timeout=30)
        target=sqlite3.connect(snap)
        try: source.backup(target)
        finally: target.close(); source.close()
        check_db(snap); gpg(snap,dest/'state.gpg')
        report=latest_report(ROOT)
        if report:
            archive=tmp/'report.zip'
            with zipfile.ZipFile(archive,'w',compression=zipfile.ZIP_STORED) as z: z.write(report,report.name)
            gpg(archive,dest/'report.gpg')
        else: print('No valid Excel to carry forward')
    # Only reports created in this run, not repeated off-hours report uploads.
    out=Path('new-reports'); out.mkdir(exist_ok=True)
    cutoff=(ROOT/'.restored').stat().st_mtime
    for p in ROOT.glob('TSETMC_*.xlsx'):
        if p.stat().st_mtime>cutoff and REPORT.fullmatch(p.name) and valid_report(p): shutil.copy2(p,out/p.name)


def notify_stop(saved):
    if not (ROOT/'.saveandstop').exists(): return
    import requests
    token=os.environ.get('TELEGRAM_BOT_TOKEN','')
    admin=os.environ.get('TELEGRAM_CHAT_ID','')
    if not token or not admin.isdigit():
        print('Stop notification not configured'); return
    message = ('✅ توقف امن: دیتابیس رمزگذاری و در GitHub ذخیره شد. اکنون می‌توانید کد جدید را جایگزین و Run بعدی را اجرا کنید.'
               if saved else '⚠️ توقف انجام شد اما ذخیره GitHub تأیید نشد؛ آخرین نسخه پشتیبان را بررسی کنید.')
    if os.environ.get('GITHUB_SERVER_URL') and os.environ.get('GITHUB_REPOSITORY') and os.environ.get('GITHUB_RUN_ID'):
        message += '\n'+os.environ['GITHUB_SERVER_URL']+'/'+os.environ['GITHUB_REPOSITORY']+'/actions/runs/'+os.environ['GITHUB_RUN_ID']
    try:
        session=requests.Session(); session.trust_env=False
        r=session.post(f'https://api.telegram.org/bot{token}/sendMessage',data={'chat_id':admin,'text':message},timeout=20)
        print('Stop notification delivered' if r.ok and r.json().get('ok') else 'Stop notification failed; check Actions steps')
    except Exception:
        print('Stop notification failed; check Actions steps')


if __name__=='__main__':
    os.umask(0o077)
    action=sys.argv[1]
    if action=='restore': restore()
    elif action=='seal': seal()
    elif action=='notify': notify_stop(os.environ.get('STATE_SAVED')=='success')
    elif action=='gate': print('1' if service_gate(os.environ.get('GITHUB_EVENT_NAME')=='workflow_dispatch') else '0')
    elif action=='seconds':
        now=dt.datetime.now(dt.timezone.utc); print(seconds_remaining(now))
    else: raise SystemExit('Unknown command')
