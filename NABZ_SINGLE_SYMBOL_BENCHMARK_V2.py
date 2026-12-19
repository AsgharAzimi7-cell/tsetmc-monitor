# -*- coding: utf-8 -*-
"""Independent TSETMC single-symbol benchmark. No bot, DB, secrets, or GitHub writes."""
import argparse, csv, json, math, os, re, statistics, threading, time, zipfile
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta
from pathlib import Path
import requests

BASE = 'https://cdn.tsetmc.com/api/'
TZ = timezone(timedelta(hours=3, minutes=30))
GROUPS = {'300','303','309'}
PATHS = {'price':'ClosingPrice/GetClosingPriceInfo/{code}', 'client':'ClientType/GetClientType/{code}/1/0', 'book':'BestLimits/{code}'}
FIELDS = {'rb':('buy_I_Volume','buyIVolume','n_buy_volume'), 'rs':('sell_I_Volume','sellIVolume','n_sell_volume'), 'lb':('buy_N_Volume','buyNVolume','l_buy_volume'), 'ls':('sell_N_Volume','sellNVolume','l_sell_volume'), 'rbc':('buy_CountI','buy_I_Count','buyICount','n_buy_count'), 'rsc':('sell_CountI','sell_I_Count','sellICount','n_sell_count'), 'lbc':('buy_CountN','buy_N_Count','buyNCount','l_buy_count'), 'lsc':('sell_CountN','sell_N_Count','sellNCount','l_sell_count')}
PRIORITY = ('لابسا','فاراک','وسدید','پتایر','ثامید','غشان','دروز','کاوه','خزامیا')
LOCAL = threading.local()
HEADERS = {'User-Agent':'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/140.0 Safari/537.36','Accept':'application/json,text/plain,*/*','Referer':'https://www.tsetmc.com/'}

def stamp(): return datetime.now(TZ).isoformat(timespec='milliseconds')
def field(d,*keys):
    if not isinstance(d,dict): return None
    for k in keys:
        if k in d and d[k] is not None: return d[k]
        v = [v for key,v in d.items() if str(key).casefold()==k.casefold() and v is not None]
        if len(v)==1: return v[0]
    return None

def number(v):
    if isinstance(v,bool) or v is None: return None
    try:
        if isinstance(v,str): v=v.replace(',','').replace('٬','')
        n=float(v)
        return int(n) if math.isfinite(n) and n>=0 and n==int(n) else None
    except (ValueError,TypeError,OverflowError): return None

def norm(s): return str(s).strip().replace('ي','ی').replace('ك','ک').replace('\u200c','')
def session():
    if not hasattr(LOCAL,'session'):
        LOCAL.session=requests.Session(); LOCAL.session.headers.update(HEADERS)
    return LOCAL.session

def write_csv(path, rows):
    if not rows: return
    keys=list(dict.fromkeys(k for row in rows for k in row))
    with path.open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=keys); w.writeheader(); w.writerows(rows)

# Historical IDs are for an explicit sample-only test, never proof of current market membership.
HISTORICAL_SAMPLE = [{'code': '20865316761157979', 'symbol': 'فاراک', 'group': 'unknown'}, {'code': '63363116407864462', 'symbol': 'لابسا', 'group': 'unknown'}, {'code': '41935584690956944', 'symbol': 'پتایر', 'group': 'unknown'}, {'code': '41713045190742691', 'symbol': 'وسدید', 'group': 'unknown'}, {'code': '40262275031537922', 'symbol': 'دروز', 'group': 'unknown'}, {'code': '31791737198597563', 'symbol': 'غشان', 'group': 'unknown'}, {'code': '60350996279289099', 'symbol': 'کاوه', 'group': 'unknown'}, {'code': '18568733593280948', 'symbol': 'ثامید', 'group': 'unknown'}, {'code': '8175784894140974', 'symbol': 'فزر', 'group': '303'}, {'code': '44013656953678055', 'symbol': 'شرانل', 'group': '303'}, {'code': '67141987086032267', 'symbol': 'موج', 'group': '305'}, {'code': '56375665074210467', 'symbol': 'فسوژ', 'group': '303'}, {'code': '49353447565507376', 'symbol': 'کاذر', 'group': '300'}, {'code': '60610861509165508', 'symbol': 'حکشتی', 'group': '300'}, {'code': '3722699128879020', 'symbol': 'حتاید', 'group': '300'}, {'code': '43552974795606067', 'symbol': 'خراسان', 'group': '300'}, {'code': '20966291817819448', 'symbol': 'فسدید', 'group': '309'}, {'code': '2318736941376687', 'symbol': 'خصدرا', 'group': '309'}, {'code': '50002340308486819', 'symbol': 'تاپکیش', 'group': '303'}, {'code': '24874570116421877', 'symbol': 'شتبریز', 'group': '300'}, {'code': '59612098290740355', 'symbol': 'آباد', 'group': '300'}, {'code': '23163370927660164', 'symbol': 'مایکت', 'group': '313'}, {'code': '2589887561569709', 'symbol': 'خزامیا', 'group': '300'}, {'code': '4942127026063388', 'symbol': 'کاما', 'group': '300'}, {'code': '68909035712962732', 'symbol': 'ثباغ', 'group': '303'}]

class DiscoveryBlocked(RuntimeError): pass

def group_code(v):
    t=str(v if v is not None else '').strip()
    return t[:-2] if t.endswith('.0') else t

def clean_universe(rows):
    unique={}
    for x in rows:
        code=str(x.get('code','')).strip(); name=norm(x.get('symbol','')); group=group_code(x.get('group',''))
        if code.isdigit() and int(code)>0 and name and group in GROUPS and not re.search(r'[2۲٢]$',name):
            unique[code]={'code':code,'symbol':name,'group':group}
    return sorted(unique.values(),key=lambda x:(PRIORITY.index(x['symbol']) if x['symbol'] in PRIORITY else len(PRIORITY),x['symbol'],x['code']))

def parse_cdn(p):
    raw=field(p,'marketwatch') if isinstance(p,dict) else p
    if not isinstance(raw,list): raise ValueError('CDN MarketWatch: expected marketwatch list')
    rows=[]
    for x in raw:
        if not isinstance(x,dict): continue
        ins=field(x,'instrument') or {}
        code=field(x,'insCode','ins_code') or field(ins,'insCode','ins_code')
        symbol=field(x,'lVal18AFC','lVal18','lva') or field(ins,'lVal18AFC','lVal18','lva')
        group=field(x,'yVal') or field(ins,'yVal')
        rows.append({'code':str(code or ''),'symbol':str(symbol or ''),'group':group_code(group)})
    return rows, {'raw_rows':len(raw),'groups':dict(Counter(r['group'] for r in rows)), 'first_row_keys':sorted(raw[0]) if raw and isinstance(raw[0],dict) else []}

def parse_legacy(text):
    parts=text.lstrip('\ufeff').split('@')
    if len(parts)<5: raise ValueError('Legacy MarketWatch: fewer than five sections')
    rows=[]
    for item in parts[2].split(';'):
        cells=item.split(',')
        if len(cells)>=23: rows.append({'code':cells[0].strip(),'symbol':cells[2].strip(),'group':group_code(cells[22])})
    return rows, {'raw_rows':len(rows),'groups':dict(Counter(r['group'] for r in rows))}

def discover_response(url,params=None):
    r=session().get(url,params=params,timeout=(8,25))
    if r.status_code in (403,429): raise DiscoveryBlocked('HTTP '+str(r.status_code)+'; stopping without alternate requests')
    if r.status_code!=200: raise ValueError('Discovery HTTP '+str(r.status_code))
    if re.search(r'captcha|access denied|too many requests|<html',r.text[:3000],re.I):
        raise DiscoveryBlocked('HTML/access restriction response; stopping without alternate requests')
    return r

def universe(cache,refresh,folder,sample_only=False):
    audit=[]
    def record(**d):
        audit.append(d); (folder/'discovery.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2),encoding='utf-8'); print('DISCOVERY',json.dumps(d,ensure_ascii=False),flush=True)
    if sample_only:
        rows=sorted(HISTORICAL_SAMPLE,key=lambda x:(PRIORITY.index(x['symbol']) if x['symbol'] in PRIORITY else len(PRIORITY),x['symbol']))
        record(source='historical_sample',symbols=len(rows),note='Historical IDs only; includes legacy watchlist instruments outside ordinary-share groups; NOT full market')
        return rows
    if cache.exists() and not refresh:
        with cache.open(encoding='utf-8-sig',newline='') as f: rows=clean_universe(list(csv.DictReader(f)))
        record(source='saved_csv',symbols=len(rows))
        if rows: return rows
        record(source='saved_csv',status='empty_or_invalid')
    params={'market':0,'industrialGroup':'','showTraded':'false','withBestLimits':'true','hEven':0,'RefID':0,**{f'paperTypes[{i}]':i+1 for i in range(9)}}
    routes=[('cdn',BASE+'ClosingPrice/GetMarketWatch',params,lambda r:parse_cdn(r.json())),('legacy','https://old.tsetmc.com/tsev2/data/MarketWatchInit.aspx?h=0&r=0',None,lambda r:parse_legacy(r.text))]
    best=[]
    for name,url,par,parse in routes:
        try:
            r=discover_response(url,par)
            raw,info=parse(r); rows=clean_universe(raw)
            record(source=name,http=r.status_code,ordinary_symbols=len(rows),**info)
            if len(rows)>len(best): best=rows
            if len(rows)>=250 and {x['group'] for x in rows}==GROUPS:
                write_csv(cache,rows); return rows
        except DiscoveryBlocked as e:
            record(source=name,status='blocked',detail=str(e)); raise
        except requests.RequestException as e:
            record(source=name,status=type(e).__name__)
        except ValueError as e:
            record(source=name,status=type(e).__name__,detail=str(e)[:300])
    if best:
        record(status='partial_universe',symbols=len(best),note='Not confirmed as full market; not saved as full universe')
        return best
    raise ValueError('No ordinary shares discovered. See discovery.json; run --sample-only for historical-ID benchmark.')

class Gate:
    def __init__(self,rps): self.lock=threading.Lock(); self.next=0.; self.interval=1/rps; self.stop=threading.Event(); self.reason=''; self.failures=0
    def acquire(self):
        with self.lock:
            if self.stop.is_set(): return False
            slot=max(time.monotonic(),self.next); self.next=slot+self.interval
        return not self.stop.wait(max(0,slot-time.monotonic()))
    def result(self,status):
        with self.lock:
            if status in ('http_403','http_429','blocked_response'):
                self.reason=status; self.stop.set()
            elif status in ('Timeout','ConnectTimeout','ReadTimeout','ConnectionError','ProxyError','SSLError') or status.startswith('http_5'):
                self.failures+=1
                if self.failures>=20: self.reason='20 consecutive transport/server failures'; self.stop.set()
            else: self.failures=0

def validate(kind,p,code,today):
    if kind=='price':
        obj=field(p,'closingPriceInfo'); obj=obj if isinstance(obj,dict) else p
        if not isinstance(obj,dict): return 'invalid_schema',{}
        ident=field(obj,'insCode')
        if ident is not None and str(ident)!=code: return 'identity_mismatch',{}
        vals={k:number(field(obj,k)) for k in ('dEven','hEven','pDrCotVal','pClosing','qTotTran5J','qTotCap','zTotTran','priceFirst','priceYesterday','priceMin','priceMax')}
        if any(vals[k] is None for k in ('pDrCotVal','pClosing','qTotTran5J','qTotCap','zTotTran')): return 'missing_fields',vals
        if vals['qTotTran5J']==0 and vals['zTotTran']==0 and vals['qTotCap']==0: return 'no_trades',vals
        if not vals['dEven']: return 'date_unknown',vals
        if vals['dEven']!=today: return 'other_day',vals
        h=vals['hEven']; valid_time=h is not None and 0<=h//10000<=23 and h//100%100<60 and h%100<60
        if not valid_time or min(vals[k] for k in ('pDrCotVal','pClosing','qTotTran5J','qTotCap','zTotTran'))<=0: return 'incomplete_trade',vals
        return 'today_valid',vals
    if kind=='client':
        obj=field(p,'clientType','clientTypeDto'); obj=p if obj is None else obj
        if isinstance(obj,list) and len(obj)==1: obj=obj[0]
        if not isinstance(obj,dict): return 'invalid_schema',{}
        ident=field(obj,'insCode')
        if ident is not None and str(ident)!=code: return 'identity_mismatch',{}
        vals={k:number(field(obj,*aliases)) for k,aliases in FIELDS.items()}
        if any(v is None for v in vals.values()): return 'missing_fields',vals
        buy=vals['rb']+vals['lb']; sell=vals['rs']+vals['ls']; vals['client_volume']=buy
        if buy!=sell: return 'side_mismatch',vals
        if any(vals[k]>0 and vals[k+'c']==0 for k in ('rb','rs','lb','ls')): return 'count_missing',vals
        return ('balanced_positive' if buy else 'balanced_zero'),vals
    obj=field(p,'bestLimits'); obj=p if isinstance(p,list) else obj
    if not isinstance(obj,list): return 'invalid_schema',{}
    if any(not isinstance(x,dict) for x in obj): return 'invalid_schema',{}
    # Original API fields, not invented zero quotes; empty list can be legitimate.
    return ('book_rows' if obj else 'book_empty'),{'book_levels':len(obj),'book_json':json.dumps(obj,ensure_ascii=False,separators=(',',':'))}

def run_symbol(row,kinds,gate,origin,today,timeout):
    out=[]
    for kind in kinds:
        base={'code':row['code'],'symbol':row['symbol'],'group':row['group'],'endpoint':kind}
        if not gate.acquire(): out.append({**base,'status':'not_attempted','attempted':0}); continue
        start=time.monotonic(); status='unknown'; vals={}; http=''; payload_keys=''
        try:
            r=session().get(BASE+PATHS[kind].format(code=row['code']),timeout=(min(4,timeout),timeout)); http=r.status_code
            if http!=200: status='http_'+str(http)
            else:
                try: p=r.json()
                except ValueError: status='blocked_response' if re.search(r'captcha|access denied|too many requests|<html',r.text[:3000],re.I) else 'non_json'
                else:
                    payload_keys=','.join(map(str,p.keys())) if isinstance(p,dict) else type(p).__name__
                    status,vals=validate(kind,p,row['code'],today)
        except requests.RequestException as e: status=type(e).__name__
        end=time.monotonic(); gate.result(status)
        out.append({**base,'status':status,'attempted':1,'http':http,'seconds':round(end-start,4),'end_offset':round(end-origin,4),'received_tehran':stamp(),'payload_keys':payload_keys,**vals})
    return out

def scenario(rows,workers,kinds,args,folder,label):
    gate=Gate(args.rps); start=time.monotonic(); today=int(datetime.now(TZ).strftime('%Y%m%d')); results=[]
    print(f'\n{label}: {len(rows)} symbols, {workers} workers, {len(kinds)} endpoints, global {args.rps:g} req/s',flush=True)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futures=[ex.submit(run_symbol,r,kinds,gate,start,today,args.timeout) for r in rows]
        for i,f in enumerate(as_completed(futures),1):
            results.extend(f.result())
            if i%50==0 or i==len(rows): print(f'  {i}/{len(rows)} symbols | {time.monotonic()-start:.1f}s',flush=True)
    elapsed=time.monotonic()-start
    write_csv(folder/(label+'_details.csv'),results)
    good={'price':{'today_valid'},'client':{'balanced_positive','balanced_zero'},'book':{'book_rows','book_empty'}}
    per={r['code']:{} for r in rows}
    for x in results: per[x['code']][x['endpoint']]=x
    both=allvalid=aligned=0; gap=[]
    for d in per.values():
        if all(d.get(k,{}).get('status') in good[k] for k in kinds): allvalid+=1
        if d.get('price',{}).get('status')=='today_valid' and d.get('client',{}).get('status')=='balanced_positive':
            both+=1; aligned+=d['price']['qTotTran5J']==d['client']['client_volume']; gap.append(abs(d['price']['end_offset']-d['client']['end_offset']))
    summary={'scenario':label,'symbols':len(rows),'workers':workers,'rps_cap':args.rps,'endpoints':','.join(kinds),'elapsed_sec':round(elapsed,3),'under_30s':elapsed<=30,'attempted':sum(x['attempted'] for x in results),'http_200':sum(x.get('http')==200 for x in results),'all_fields_valid_symbols':allvalid,'all_fields_valid_pct':round(100*allvalid/len(rows),2),'today_price_and_positive_client':both,'equal_volume_of_pairs':aligned,'pair_gap_p50_sec':round(statistics.median(gap),3) if gap else '', 'stop_reason':gate.reason}
    for k in kinds:
        sub=[x for x in results if x['endpoint']==k]; c=Counter(x['status'] for x in sub); valid=sum(c[s] for s in good[k]); times=[x['seconds'] for x in sub if x['attempted']]
        summary[k+'_valid']=valid; summary[k+'_coverage_pct']=round(100*valid/len(rows),2); summary[k+'_status_counts']=json.dumps(c,sort_keys=True); summary[k+'_p50_sec']=round(statistics.median(times),3) if times else ''; summary[k+'_p95_sec']=round(sorted(times)[math.ceil(.95*len(times))-1],3) if times else ''; summary[k+'_last_completion_sec']=max((x['end_offset'] for x in sub if x['attempted']),default='')
    print(json.dumps(summary,ensure_ascii=False),flush=True); return summary

def main():
    ap=argparse.ArgumentParser(); ap.add_argument('--rps',type=float,default=20,help='Shared request-start cap, never per worker; obey service limits'); ap.add_argument('--timeout',type=float,default=6); ap.add_argument('--fields',default='price,client,book'); ap.add_argument('--cases',default='25:4,100:8,250:12,all:8,all:12,all:16',help='symbols:workers; all means full saved universe'); ap.add_argument('--universe',type=Path,default=Path('NABZ_SYMBOLS.csv')); ap.add_argument('--refresh-universe',action='store_true'); ap.add_argument('--pause',type=float,default=10); ap.add_argument('--sample-only',action='store_true',help='Benchmark saved historical watchlist IDs without MarketWatch discovery'); args=ap.parse_args()
    if not 0<args.rps<=40 or not 1<=args.timeout<=30 or args.pause<0: ap.error('rps must be 0..40, timeout 1..30, pause nonnegative')
    kinds=list(dict.fromkeys(args.fields.split(',')))
    if not kinds or any(k not in PATHS for k in kinds): ap.error('fields: price,client,book')
    cases=[]
    try:
        for part in args.cases.split(','):
            size,w=part.split(':'); size=None if size=='all' else int(size); w=int(w)
            if not 1<=w<=24 or (size is not None and size<1): raise ValueError()
            cases.append((size,w))
    except ValueError: ap.error('cases must look like 25:4,all:12')
    folder=Path('NABZ_BENCH_'+datetime.now(TZ).strftime('%Y%m%d_%H%M%S')); folder.mkdir(exist_ok=False)
    summaries=[]; reason=''; started=stamp()
    try:
        t=time.monotonic(); rows=universe(args.universe,args.refresh_universe,folder,args.sample_only); print(f'Universe: {len(rows)} | discovery {time.monotonic()-t:.2f}s | groups: {dict(Counter(x["group"] for x in rows))}',flush=True); write_csv(folder/'universe.csv',rows)
        if args.sample_only and args.cases=='25:4,100:8,250:12,all:8,all:12,all:16': cases=[(None,w) for w in (4,8,12,16)]
        for i,(n,w) in enumerate(cases,1):
            if n is not None and n>len(rows): print(f'SKIP {n}: only {len(rows)} available',flush=True); continue
            s=scenario(rows[:n] if n else rows,w,kinds,args,folder,f'{i:02d}_{n or "all"}_{w}w'); summaries.append(s); write_csv(folder/'summary.csv',summaries)
            if s['stop_reason']: reason=s['stop_reason']; print('STOP: '+reason+'; no route switching or retry to bypass server limits.',flush=True); break
            if i<len(cases): time.sleep(args.pause)
    except KeyboardInterrupt: reason='user interrupted'
    except Exception as e:
        reason=type(e).__name__; detail=str(e)[:400] if isinstance(e,(ValueError,DiscoveryBlocked)) and not isinstance(e,requests.RequestException) else reason
        print('ERROR:',reason,detail,flush=True); (folder/'error.txt').write_text(detail,encoding='utf-8')
    finally:
        (folder/'run.json').write_text(json.dumps({'started_tehran':started,'finished_tehran':stamp(),'cases':args.cases,'rps':args.rps,'fields':kinds,'stop_reason':reason,'sample_only':args.sample_only,'note':'No future date substituted; price date validated separately. Client balance does not independently prove trading date. Book rows count is structural, not freshness. Direct network/system proxy only.'},ensure_ascii=False,indent=2),encoding='utf-8')
        archive=folder.with_suffix('.zip')
        with zipfile.ZipFile(archive,'w',zipfile.ZIP_DEFLATED) as z:
            for p in folder.iterdir(): z.write(p,p.name)
        print('\nSEND THIS FILE:',archive.resolve(),flush=True)

if __name__=='__main__': main()
