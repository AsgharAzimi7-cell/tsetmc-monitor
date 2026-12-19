import os, time, random, threading, requests, csv, json, argparse
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from datetime import datetime, timezone, timedelta
from collections import Counter
BASE_URL="https://cdn.tsetmc.com/api"
REQUEST_TIMEOUT=18
MAX_RETRIES=3
REQUEST_DELAY=(0.04,0.12)
HEADERS={"User-Agent":"Mozilla/5.0 (Linux; Android 16) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0 Mobile Safari/537.36","Accept":"application/json,text/plain,*/*","Accept-Language":"fa-IR,fa;q=0.9,en-US;q=0.7","Referer":"https://www.tsetmc.com/"}
TSETMC_PROXIES=[x.strip() for x in os.getenv("TSETMC_PROXIES", "").replace(",",";").split(";") if x.strip()]
primary=os.getenv("TSETMC_PROXY", "").strip()
if primary and primary not in TSETMC_PROXIES: TSETMC_PROXIES.insert(0,primary)
_http_local=threading.local()
_api_status_local=threading.local()
def tsetmc_session():
    current = getattr(_http_local, "session", None)
    if current is None:
        current = requests.Session()
        current.headers.update(HEADERS)
        _http_local.session = current
        _http_local.proxy_index = 0
        if TSETMC_PROXIES:
            first = TSETMC_PROXIES[0]
            current.proxies.update({"http": first, "https": first})
    return current

def _proxy_label(proxy):
    if not proxy:
        return "DIRECT"
    # Avoid exposing credentials in logs.
    return proxy.rsplit("@", 1)[-1]

def activate_proxy(index=0):
    http = tsetmc_session()
    http.proxies.clear()
    if not TSETMC_PROXIES:
        return None
    _http_local.proxy_index = index % len(TSETMC_PROXIES)
    proxy = TSETMC_PROXIES[_http_local.proxy_index]
    http.proxies.update({"http": proxy, "https": proxy})
    return proxy

def rotate_proxy():
    if len(TSETMC_PROXIES) <= 1:
        return TSETMC_PROXIES[0] if TSETMC_PROXIES else None
    return activate_proxy(getattr(_http_local, "proxy_index", 0) + 1)

def api_status_list():
    if not hasattr(_api_status_local, "items"):
        _api_status_local.items = []
    return _api_status_local.items

def reset_api_status():
    _api_status_local.items = []

def blocked_response(text):
    if not text:
        return False
    t = text.lower()
    markers = [
        "<html",
        "<!doctype html",
        "general error detected",
        "دسترسی شما",
        "مسدود",
    ]
    return any(x in t for x in markers)

def api_get(path, symbol="", endpoint="", allow_fail=True):
    url = path if path.startswith("http") else f"{BASE_URL}/{path.lstrip('/')}"
    last_error = None
    started = time.time()

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            r = tsetmc_session().get(url, timeout=REQUEST_TIMEOUT)
            if r.status_code in (429, 500, 502, 503, 504):
                raise RuntimeError(f"HTTP {r.status_code}")
            r.raise_for_status()

            if blocked_response(r.text):
                raise RuntimeError("Blocked/non-JSON TSETMC response")

            data = r.json()

            api_status_list().append({
                "Symbol": symbol,
                "Endpoint": endpoint or path,
                "Status": "OK",
                "HTTP": r.status_code,
                "Attempts": attempt,
                "Seconds": round(time.time() - started, 2),
                "Error": "",
            })

            time.sleep(random.uniform(*REQUEST_DELAY))
            return data

        except Exception as e:
            last_error = e
            if attempt < MAX_RETRIES:
                old_proxy = TSETMC_PROXIES[getattr(_http_local, "proxy_index", 0)] if TSETMC_PROXIES else None
                new_proxy = rotate_proxy()
                if new_proxy and new_proxy != old_proxy:
                    pass
                time.sleep(0.5 * attempt + random.random() * 0.3)

    api_status_list().append({
        "Symbol": symbol,
        "Endpoint": endpoint or path,
        "Status": "FAILED",
        "HTTP": "",
        "Attempts": MAX_RETRIES,
        "Seconds": round(time.time() - started, 2),
        "Error": type(last_error).__name__,
    })

    if allow_fail:
        return None

    raise RuntimeError(f"{endpoint or path}: {last_error}")

PATHS={"price":"ClosingPrice/GetClosingPriceInfo/{}","client":"ClientType/GetClientType/{}/1/0","book":"BestLimits/{}"}
def work(row):
    reset_api_status()
    result=[]
    for kind,path in PATHS.items():
        p=api_get(path.format(row['code']),row['symbol'],kind)
        status=api_status_list()[-1].copy()
        obj=p.get({'price':'closingPriceInfo','client':'clientType','book':'bestLimits'}[kind],p) if isinstance(p,dict) else p
        status.update(code=row['code'],route=getattr(_http_local,'proxy_index',0)+1,shape=type(obj).__name__)
        if kind=='price' and isinstance(obj,dict):
            for k in ('insCode','dEven','hEven','pClosing','pDrCotVal','qTotTran5J'): status[k]=obj.get(k)
        if kind=='client' and isinstance(obj,dict):
            for k,v in obj.items():
                if isinstance(v,(int,float)) and ('volume' in k.lower() or 'count' in k.lower()): status[k]=v
        if kind=='book' and isinstance(obj,list): status['levels']=len(obj)
        result.append(status)
    return result

def main():
    ap=argparse.ArgumentParser(); ap.add_argument('--case',default='25:1'); ap.add_argument('--route',type=int,default=1); args=ap.parse_args()
    if not 1<=args.route<=len(TSETMC_PROXIES): raise SystemExit('Proxy not configured')
    TSETMC_PROXIES[:]=TSETMC_PROXIES[args.route-1:]+TSETMC_PROXIES[:args.route-1]
    n,w=map(int,args.case.split(':')); rows=list(csv.DictReader(open('NABZ_SYMBOLS.csv',encoding='utf-8-sig')))[:n]
    start=time.monotonic(); results=[]
    with ThreadPoolExecutor(max_workers=w) as pool:
        for group in pool.map(work,rows): results.extend(group)
    report={'case':args.case,'start_route':args.route,'seconds':round(time.monotonic()-start,2),'symbols':len(rows),'requests':len(results),'success':sum(r['Status']=='OK' for r in results),'by_endpoint':{k:dict(Counter(r['Status'] for r in results if r['Endpoint']==k)) for k in PATHS},'details':results}
    Path('engine-result.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8'); print(json.dumps({k:v for k,v in report.items() if k!='details'},ensure_ascii=False))
if __name__=='__main__': main()
