import os,json,time,threading,hashlib
from pathlib import Path
from datetime import datetime,timezone
import requests
OUT=Path('brs-compare-result'); OUT.mkdir(exist_ok=True)
WATCH={'لابسا':63363116407864462,'فاراک':20865316761157979,'وسدید':41713045190742691,'پتایر':41935584690956944,'ثامید':18568733593280948,'غشان':31791737198597563,'دروز':40262275031537922,'کاوه':60350996279289099,'خزامیا':2589887561569709}
BASE='https://cdn.tsetmc.com/api/'
KEY=os.getenv('BRSAPI_KEY','')
def stamp(): return datetime.now(timezone.utc).isoformat()
def session():
 s=requests.Session(); s.trust_env=False; s.headers.update({'User-Agent':'Mozilla/5.0 Chrome/131.0.0.0 Safari/537.36','Accept':'application/json'}); return s
def fetch(s,url,params=None):
 r={'start':stamp()}; t=time.monotonic()
 try:
  a=s.get(url,params=params,timeout=(3,8),allow_redirects=False); r['http']=a.status_code
  if a.status_code==200: r['data']=a.json()
 except Exception as e: r['error']=type(e).__name__
 r.update(end=stamp(),seconds=round(time.monotonic()-t,3)); return r
def write(f,r): f.write(json.dumps(r,ensure_ascii=False)+'\n'); f.flush()
def brs(deadline):
 s=session(); previous=None; n=0
 with (OUT/'brs.jsonl').open('w',encoding='utf8') as f:
  while time.monotonic()<deadline and n<180:
   t=time.monotonic(); n+=1; r=fetch(s,'https://Api.BrsApi.ir/Tsetmc/AllSymbols.php',{'key':KEY,'type':1}); data=r.pop('data',None); r['cycle']=n
   if isinstance(data,list) and data and all(isinstance(x,dict) and 'id' in x for x in data):
    r['rows']=len(data); digest=hashlib.sha256(json.dumps(sorted(data,key=lambda x:str(x['id'])),sort_keys=True,ensure_ascii=False).encode()).hexdigest(); r['same']=digest==previous; previous=digest; r['watch']=[x for x in data if str(x['id']) in {str(v) for v in WATCH.values()}]; r['latest_time']=max((str(x.get('time','')) for x in data),default='')
   else: r['invalid']=True
   write(f,r); print('BRS',n,r.get('http'),r['seconds'],r.get('rows'),r.get('same'),flush=True)
   if r.get('invalid') and r.get('http')==200 or r.get('http') in (400,401,403,429): break
   time.sleep(max(0,min(deadline-time.monotonic(),5-(time.monotonic()-t))))
def tset(deadline):
 proxies=[x.strip() for x in os.getenv('TSETMC_PROXIES','').replace(',',';').split(';') if x.strip()]; p=os.getenv('TSETMC_PROXY','').strip()
 if p and p not in proxies: proxies.insert(0,p)
 s=session(); route=min(1,len(proxies)-1) if proxies else -1
 if route>=0: s.proxies.update(http=proxies[route],https=proxies[route])
 n=0; failures=0
 with (OUT/'tsetmc.jsonl').open('w',encoding='utf8') as f:
  while time.monotonic()<deadline:
   n+=1; t=time.monotonic()
   for symbol,code in WATCH.items():
    for field,path in [('price',f'ClosingPrice/GetClosingPriceInfo/{code}'),('client',f'ClientType/GetClientType/{code}/1/0'),('book',f'BestLimits/{code}')]:
     if time.monotonic()>=deadline: return
     r=fetch(s,BASE+path); r.update(symbol=symbol,code=code,field=field,cycle=n,route=route+1); write(f,r)
     failures=0 if r.get('http')==200 and 'data' in r else failures+1
     if r.get('http') in (403,429) or failures>=10: print('TSETMC stopped: blocked or repeated failures',flush=True); return
     time.sleep(.4)
   print('TSETMC cycle',n,round(time.monotonic()-t,2),flush=True)
   time.sleep(max(0,min(deadline-time.monotonic(),30-(time.monotonic()-t))))
if __name__=='__main__':
 if not KEY: raise SystemExit('BRSAPI_KEY missing')
 deadline=time.monotonic()+900
 threads=[threading.Thread(target=fn,args=(deadline,)) for fn in (brs,tset)]
 for t in threads:t.start()
 for t in threads:t.join()
