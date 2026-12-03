"""Read-only runner diagnostics. Never logs user identifiers, tokens or chart data."""
import argparse
import datetime as dt
import json
import os
from pathlib import Path
import shutil
import sqlite3
import time
import urllib.parse
import urllib.request

ROOT = Path(os.environ.get('NABZ_DATA_DIR', 'runtime')).resolve()
DB = ROOT / 'TSETMC_LOCAL_HISTORY.db'


def cpu_sample():
    fields = Path('/proc/stat').read_text().splitlines()[0].split()
    v = [int(x) for x in fields[1:9]]
    return sum(v), v[3] + v[4]


def cpu_percent(old, new):
    total, idle = new[0] - old[0], new[1] - old[1]
    return round(max(0, min(100, 100 * (1 - idle / total))), 1) if total > 0 else None


def memory_info():
    values = {}
    for line in Path('/proc/meminfo').read_text().splitlines():
        key, value = line.split(':', 1)
        values[key] = int(value.split()[0])
    total = values['MemTotal']
    available = values['MemAvailable']
    return {'ram_total_mib': round(total / 1024), 'ram_available_mib': round(available / 1024),
            'ram_used_pct': round(100 * (1 - available / total), 1)}


def size_mib(path):
    try:
        return round(path.stat().st_size / 1048576, 2)
    except FileNotFoundError:
        return 0


def db_metrics(path, now=None):
    now = time.time() if now is None else now
    result = {'db_mib': size_mib(path), 'wal_mib': size_mib(Path(str(path)+'-wal'))}
    if not path.is_file():
        result['db_status'] = 'missing'; return result
    conn = None
    try:
        conn = sqlite3.connect(path.resolve().as_uri()+'?mode=ro', uri=True, timeout=1)
        conn.execute('PRAGMA query_only=ON')
        deadline = time.monotonic() + 2
        conn.set_progress_handler(lambda: int(time.monotonic() > deadline), 1000)
        tables = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        result['db_status'] = 'readable'
        if 'bot_users' in tables:
            result['users_seen_last_5m'] = conn.execute('SELECT COUNT(*) FROM bot_users WHERE last_seen>=?', (now-300,)).fetchone()[0]
        for table,prefix in [('bot_chart_jobs','chart'),('bot_flow_jobs_v1','flow')]:
            if table in tables:
                count,oldest=conn.execute(f'SELECT COUNT(*),MIN(created) FROM {table} WHERE done=0').fetchone()
                result[prefix+'_jobs_unfinished']=count
                result[prefix+'_oldest_wait_sec']=round(max(0,now-oldest)) if oldest is not None else 0
        for table, prefix in [('chart_source_cache_v1','history_cache'),('chart_image_cache_v1','image_cache')]:
            if table in tables:
                count, nbytes = conn.execute(f'SELECT COUNT(*), COALESCE(SUM(length(payload)),0) FROM {table}').fetchone()
                result[prefix+'_entries'] = count
                result[prefix+'_payload_mib'] = round(nbytes/1048576,2)
    except (sqlite3.Error, OSError):
        result['db_status'] = 'busy_or_schema_unavailable'
    finally:
        if conn is not None: conn.close()
    return result


def collect(old):
    new = cpu_sample()
    usage = shutil.disk_usage(ROOT if ROOT.exists() else ROOT.parent)
    values = {'utc': dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds'),
              'cpu_pct': cpu_percent(old,new), 'disk_free_mib': round(usage.free/1048576),
              'disk_used_pct': round(100*usage.used/usage.total,1), **memory_info(), **db_metrics(DB)}
    return new, values


def monitor(period, once=False):
    prev = cpu_sample()
    time.sleep(1)
    streak = 0
    while True:
        try:
            prev, data = collect(prev)
            print('NABZ_HEALTH '+json.dumps(data, ensure_ascii=True, sort_keys=True), flush=True)
            high = (data['ram_used_pct'] >= 90 or data['disk_used_pct'] >= 90 or
                    (data['cpu_pct'] is not None and data['cpu_pct'] >= 90))
            streak = streak + 1 if high else 0
            if streak == 2:
                print('::warning title=Nabz resource pressure::High CPU, RAM or disk usage in two consecutive samples.', flush=True)
        except (OSError, ValueError, KeyError, IndexError):
            print('NABZ_HEALTH metrics unavailable', flush=True)
        if once: return
        time.sleep(period)


def notify_failure():
    token = os.environ.get('TELEGRAM_BOT_TOKEN','').strip()
    admin = os.environ.get('TELEGRAM_CHAT_ID','').strip()
    # Positive numeric Telegram ID only: never send an error to a channel/group.
    if not token or not admin.isdigit() or int(admin) <= 0:
        print('NABZ_HEALTH admin notification not configured'); return
    repo = os.environ.get('GITHUB_REPOSITORY','')
    run = os.environ.get('GITHUB_RUN_ID','')
    message = '⚠️ یکی از مراحل اجرای نبض تابلو ناموفق بود. گزارش سلامت و وضعیت ذخیره دیتابیس را در Actions بررسی کنید.'
    if repo and run.isdigit(): message += '\nhttps://github.com/'+repo+'/actions/runs/'+run
    try:
        req = urllib.request.Request('https://api.telegram.org/bot'+token+'/sendMessage',
                                     data=urllib.parse.urlencode({'chat_id':admin,'text':message}).encode())
        with urllib.request.build_opener(urllib.request.ProxyHandler({})).open(req, timeout=15) as r:
            ok = json.load(r).get('ok')
        print('NABZ_HEALTH admin notification '+('sent' if ok else 'failed'))
    except Exception:
        # Never log exception strings: they may contain the token in the URL.
        print('NABZ_HEALTH admin notification failed')


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('action', choices=['monitor','once','notify-failure'])
    parser.add_argument('--period', type=int, default=300)
    args = parser.parse_args()
    if args.action == 'notify-failure': notify_failure()
    else: monitor(max(10,args.period), args.action == 'once')
