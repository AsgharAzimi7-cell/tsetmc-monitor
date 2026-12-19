import os,time,json,csv,hashlib
from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo
import requests
OUT=Path('brs-result'); OUT.mkdir(exist_ok=True)
KEY=os.environ.get('BRSAPI_KEY','')
if not KEY: raise SystemExit('BRSAPI_KEY missing')
s=requests.Session(); s.trust_env=False
s.headers.update({'User-Agent':'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36','Accept':'application/json'})
fields=['id','l18','time','pl','pc','tvol','tval','tno','Buy_CountI','Buy_CountN','Sell_CountI','Sell_CountN','Buy_I_Volume','Buy_N_Volume','Sell_I_Volume','Sell_N_Volume']+[f'{p}{i}' for p in ('zd','qd','pd','zo','qo','po') for i in range(1,6)]
def norm(x): return str(x).translate(str.maketrans('يك','یک')).strip()
watch={'لابسا','وسدید','فاراک','پتایر','ثامید','غشان','دروز','کاوه','خزامیا'}
def num(x):
    try: return float(x) if x is not None and x!='' else None
    except (ValueError,TypeError): return None
def run():
    previous=None; start=time.monotonic(); successes=0
    with (OUT/'summary.csv').open('w',newline='',encoding='utf-8-sig') as f, (OUT/'watch.csv').open('w',newline='',encoding='utf-8-sig') as w:
        cols=['cycle','received_tehran','seconds','http','rows','unique_ids','complete_rows','positive_volume','client_volume_equal','changed_rows','identical_payload','status']
        writer=csv.DictWriter(f,fieldnames=cols); writer.writeheader()
        ww=csv.DictWriter(w,fieldnames=['cycle','received_tehran']+fields); ww.writeheader()
        for i in range(11):
            time.sleep(max(0,start+i*30-time.monotonic())); t=time.monotonic(); now=datetime.now(ZoneInfo('Asia/Tehran')).isoformat(); r={'cycle':i+1,'received_tehran':now}; stop=False
            try:
                res=s.get('https://Api.BrsApi.ir/Tsetmc/AllSymbols.php',params={'key':KEY,'type':1},timeout=(5,20),allow_redirects=False); r['http']=res.status_code
                if res.status_code!=200:
                    r['status']='http_error'; stop=res.status_code in (401,403,429)
                else:
                    data=res.json()
                    if not isinstance(data,list) or not data or not all(isinstance(x,dict) and 'id' in x and 'l18' in x for x in data): r['status']='unexpected_schema'; stop=True
                    else:
                        rows=[{k:x.get(k) for k in fields} for x in data]; current={str(x['id']):x for x in rows}; r.update(rows=len(rows),unique_ids=len(current),complete_rows=sum(all(x[k] is not None and x[k]!='' for k in fields) for x in rows),positive_volume=sum((num(x['tvol']) or 0)>0 for x in rows),changed_rows='' if previous is None else sum(previous.get(k)!=v for k,v in current.items()),identical_payload='' if previous is None else current==previous,status='ok'); previous=current
                        def balanced(x):
                            a=[num(x[k]) for k in ('tvol','Buy_I_Volume','Buy_N_Volume','Sell_I_Volume','Sell_N_Volume')]; return None not in a and a[0]==a[1]+a[2]==a[3]+a[4]
                        r['client_volume_equal']=sum(balanced(x) for x in rows); successes+=1
                        (OUT/f'cycle_{i+1:02}.json').write_text(json.dumps(rows,ensure_ascii=False),encoding='utf-8')
                        for x in rows:
                            if norm(x['l18']) in watch: ww.writerow({'cycle':i+1,'received_tehran':now,**x})
            except Exception as e: r['status']=type(e).__name__ # never print URL or exception message containing key
            r['seconds']=round(time.monotonic()-t,3); writer.writerow(r); f.flush(); w.flush(); print(json.dumps(r,ensure_ascii=False),flush=True)
            if stop: break
    if not successes: raise SystemExit('No valid market response')
if __name__=='__main__': run()
