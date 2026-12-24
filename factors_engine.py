"""Factors — reproducible US equity cross-sectional research engine."""
from __future__ import annotations

import base64
import csv
import gzip
import hashlib
import html
import io
import itertools
import json
import math
import re
import time
import threading
import uuid
from concurrent.futures import ThreadPoolExecutor, wait, FIRST_COMPLETED
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import requests
import yfinance as yf
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

VERSION = '0.3.1'
ROOT = Path(__file__).resolve().parent
RESULTS = ROOT / 'results'
CACHE = ROOT / 'cache'
NY = ZoneInfo('America/New_York')
KST = timezone(timedelta(hours=9))
COLUMNS = ['No','Ticker','Company','Sector','Industry','Country','Market Cap','P/E','Price','Change','Volume','Perf Week','Perf Month','Perf Quart','Perf Half','Perf Year','Perf YTD','ROE','ROI','Gross Margin','Oper Margin','Profit Margin','EPS','Forward P/E','PEG','P/B','Debt/Equity','Current Ratio','Revenue','Net Income','Dividend Yield','Beta','52W High','52W Low','FCF','Shares Outstanding']
FACTORS = [c for c in COLUMNS[6:] if c != 'Change']
PERCENT = {'Change','Perf Week','Perf Month','Perf Quart','Perf Half','Perf Year','Perf YTD','ROE','ROI','Gross Margin','Oper Margin','Profit Margin','Dividend Yield'}
BIG = {'Market Cap','Volume','Revenue','Net Income','FCF','Shares Outstanding'}
SOURCE_URLS = ['https://www.nasdaqtrader.com/dynamic/SymDir/nasdaqlisted.txt','https://www.nasdaqtrader.com/dynamic/SymDir/otherlisted.txt']
UNIVERSE_LABELS = {'all':'미국 상장 보통주 전체','sp500':'S&P 500','nasdaq100':'Nasdaq 100','nasdaq':'NASDAQ 거래소 전체','russell2000':'Russell 2000'}
INDEX_HOLDINGS = {
    'sp500':('IVV','https://www.ishares.com/us/products/239726/ishares-core-s-p-500-etf/latest-holdings.csv',450,550),
    'nasdaq100':('IQQ','https://www.ishares.com/us/products/351653/ishares-nasdaq-100-etf/latest-holdings.csv',90,110),
    'russell2000':('IWM','https://www.ishares.com/us/products/239710/ishares-russell-2000-etf/latest-holdings.csv',1500,2200),
}
INDEXES = {'Dow Jones':'^DJI','S&P 500':'^GSPC','Nasdaq Composite':'^IXIC','Russell 2000':'^RUT'}
INFO_KEYS = {'ROE':'returnOnEquity','ROI':'returnOnAssets','Gross Margin':'grossMargins','Oper Margin':'operatingMargins','Profit Margin':'profitMargins','EPS':'trailingEps','PEG':'trailingPegRatio','P/B':'priceToBook','Debt/Equity':'debtToEquity','Current Ratio':'currentRatio','Revenue':'totalRevenue','Net Income':'netIncomeToCommon','Beta':'beta','FCF':'freeCashflow','Shares Outstanding':'sharesOutstanding'}
PRICE_FIELDS = ['Price','Change','Volume','Perf Week','Perf Month','Perf Quart','Perf Half','Perf Year','Perf YTD','52W High','52W Low','Dividend Yield','price_ok','Price fetched at','Price source']
PRICE_AUDIT_FIELDS = ['Price history mode','Price history full refresh at','Price history cached at','Price history split detected','Quote timestamp','Quote price fields','Quote chain sessions','Yahoo 52W return (provider, decimal)']
FUND_CACHE_FIELDS = set(INFO_KEYS.values())|{'sector','industry','country','currency','financialCurrency','marketCap','trailingPE','forwardPE','forwardEps','bookValue','pegRatio','quoteType','shortName','longName'}
FAST_HISTORY_COLUMNS = ['Open','High','Low','Close','Volume','Dividends','Stock Splits','Capital Gains']
KEY_FINANCIALS = ['Beta','P/E','EPS','ROE','ROI','P/B','Market Cap','Revenue','Net Income','FCF','Forward P/E','PEG']
DEFINITIONS = {'Price':'Completed regular-session close (USD), Yahoo split-adjusted price series, no dividend adjustment','Change':'Target session close / previous trading session close - 1','Volume':'Target-session volume, shares; bulk mode Yahoo regularMarketVolume (may differ from finalized daily-bar volume)','Perf Week':'Latest close / close 5 prior trading sessions - 1','Perf Month':'21 prior sessions','Perf Quart':'63 prior sessions','Perf Half':'126 prior sessions','Perf Year':'252 prior sessions','Perf YTD':'Latest close / last close of previous calendar year - 1','ROI':'ROA proxy (Yahoo returnOnAssets), not ROIC; explicitly labeled proxy','ROE':'Yahoo returnOnEquity, decimal','Beta':'Yahoo reported beta (provider definition); no substitute estimation','Dividend Yield':'Verified history: trailing 365-day cash distributions / target close; bulk direct: Yahoo trailingAnnualDividendRate / target close, provider definition (may differ). Zero only with explicit source value or complete history.','Market Cap':'Target close × provider current shares outstanding; fallback Yahoo snapshot marketCap; timing approximation','P/E':'Target close / positive trailing EPS; if EPS unavailable, positive Yahoo trailingPE snapshot fallback (audit records basis)','Forward P/E':'Target close / positive forward EPS; if unavailable, positive Yahoo forwardPE snapshot fallback','P/B':'Target close / positive current book value per share when available; else Yahoo priceToBook','PEG':'Yahoo trailingPegRatio; fallback pegRatio (provider methodology), latest snapshot; audit records field','Debt/Equity':'Yahoo reported percentage points, e.g. 49.73 = 49.73%','52W High':'Verified: highest daily High in last 365 calendar days; bulk: Yahoo fiftyTwoWeekHigh','52W Low':'Verified: lowest daily Low in last 365 calendar days; bulk: Yahoo fiftyTwoWeekLow','Revenue':'Latest vendor trailing revenue, USD if financial currency USD','Net Income':'Latest vendor net income to common, USD if financial currency USD','FCF':'Latest vendor free cash flow, USD if financial currency USD','Shares Outstanding':'Current vendor snapshot, shares; timing approximation'}

def now_iso(): return datetime.now(timezone.utc).isoformat(timespec='seconds')
def esc(v): return html.escape(str(v if v is not None else ''), quote=True)
def number(v):
    if v is None or isinstance(v, bool): return None
    try:
        f=float(v)
        return f if math.isfinite(f) else None
    except (ValueError,TypeError): return None

def parse_num(v):
    if isinstance(v,str):
        s=v.strip().replace(',','').replace('$','')
        if not s or s in {'-','—','N/A','nan','None'}: return None
        m=re.fullmatch(r'([-+]?[0-9.]+)\s*([KMBT%])?',s,re.I)
        if m:
            n=number(m[1]); return None if n is None else n*{'K':1e3,'M':1e6,'B':1e9,'T':1e12,'%':0.01,'':1}.get((m[2] or '').upper(),1)
    return number(v)

def atomic_json(path,value):
    path.parent.mkdir(parents=True,exist_ok=True)
    temp=path.with_suffix('.tmp')
    temp.write_text(json.dumps(value,ensure_ascii=False,allow_nan=False,default=str),encoding='utf-8')
    temp.replace(path)

def read_json(path,default=None):
    if not path.exists(): return default
    return json.loads(path.read_text(encoding='utf-8'))

def http_get(url,params=None):
    r=requests.get(url,params=params,headers={'User-Agent':'Factors/0.1 US equity research (personal use)'},timeout=(10,25)); r.raise_for_status(); return r

def refresh_universe(log=print,cache_path=None):
    rows={}; counts={}; timestamps={}
    for src in SOURCE_URLS:
        raw=http_get(src).text
        if 'Security Name' not in raw or 'Test Issue' not in raw or 'File Creation Time' not in raw:
            raise RuntimeError('Unexpected listing file: '+src)
        rows_in=list(csv.DictReader(io.StringIO(raw),delimiter='|'))
        count=0
        timestamps[src]=next((line for line in raw.splitlines() if line.startswith('File Creation Time')), '')
        for r in rows_in:
            ticker=(r.get('Symbol') or r.get('ACT Symbol') or '').strip()
            name=(r.get('Security Name') or '').strip()
            if not ticker or not name or ticker.startswith('File Creation Time') or r.get('Test Issue')!='N': continue
            if r.get('ETF')=='Y' or r.get('NextShares')=='Y': continue
            if not re.fullmatch(r'[A-Z0-9]+(?:[.-][A-Z0-9]+)?',ticker): continue
            # Exclude non-common equity classes and packaged securities; allow REITs, ADRs and ordinary SPAC shares.
            if re.search(r'\b(warrants?|rights|preferred (?:stock|shares)|preference shares|depositary shares each representing.*preferred|debentures?|senior notes?|exchange.traded notes?|bonds?)\b',name,re.I): continue
            if re.search(r'(?: - |, |\s)(?:units?)(?:$|[,;]|\s+consisting)',name,re.I): continue
            if re.search(r'\b(?:closed.end fund|exchange.traded fund|money market fund)\b',name,re.I): continue
            symbol=ticker.replace('.','-')
            rows[ticker]={'Ticker':ticker,'Yahoo Symbol':symbol,'Company':name,'Exchange':r.get('Exchange') or 'NASDAQ','Listing Source':src}
            count+=1
        counts[src]=count
        log(f'Listing: {src.split("/")[-1]} / {count:,} eligible')
    if len(rows)<1000: raise RuntimeError(f'Listing count {len(rows)} is implausible; refusing partial refresh.')
    payload={'retrieved_at':now_iso(),'sources':timestamps,'counts':counts,'rows':sorted(rows.values(),key=lambda x:x['Ticker'])}
    atomic_json(cache_path if cache_path is not None else CACHE/'latest_universe.json',payload)
    return payload

def validate_universe_scope(scope):
    if not isinstance(scope,str) or scope not in UNIVERSE_LABELS:
        raise ValueError('Unknown collection universe. Choose '+', '.join(UNIVERSE_LABELS))
    return scope

def universe_root(scope):
    return CACHE if validate_universe_scope(scope)=='all' else CACHE/'universe_scopes'/scope

def symbol_key(symbol):
    value=re.sub(r'[.\s-]+','-',str(symbol).strip().upper())
    return value if re.fullmatch(r'[A-Z0-9]+(?:-[A-Z0-9]+)?',value) else None

def parse_index_holdings(raw,minimum,maximum):
    """Read the fund's published share holdings; never treat cash or derivatives as constituents."""
    records=list(csv.reader(io.StringIO(raw.lstrip('\ufeff'))))
    as_of=None; header=None; members=set()
    for record in records:
        if len(record)>1 and record[0].strip().lower()=='fund holdings as of':
            try: as_of=datetime.strptime(record[1].strip(),'%b %d, %Y').date().isoformat()
            except ValueError: raise RuntimeError('Unrecognized fund holdings as-of date')
        if 'Ticker' in record and 'Asset Class' in record:
            header=record; continue
        if header is None or len(record)!=len(header): continue
        row=dict(zip(header,record))
        if row['Asset Class'].strip().lower()!='equity': continue
        ticker=symbol_key(row['Ticker'])
        if ticker: members.add(ticker)
    if header is None or not as_of or not minimum<=len(members)<=maximum:
        raise RuntimeError(f'Invalid or incomplete index holdings: {len(members)} equity symbols, date={as_of}')
    return members,as_of

def refresh_scoped_universe(scope,log=print,refresh=True):
    """Independent scope snapshot; on a failed refresh use only a previously validated same-scope list."""
    if validate_universe_scope(scope)=='all':
        return refresh_universe(log) if refresh else read_json(CACHE/'latest_universe.json')
    root=universe_root(scope); latest=root/'latest_universe.json'
    if not refresh: return read_json(latest)
    try:
        base=refresh_universe(log,cache_path=root/'listing_universe.json')
        if scope=='nasdaq':
            rows=[r for r in base['rows'] if r['Exchange']=='NASDAQ']
            if len(rows)<1000: raise RuntimeError('NASDAQ listing count is implausible')
            info={'membership_source':SOURCE_URLS[0],'membership_kind':'exchange listings','membership_as_of':None,'membership_raw_count':len(rows),'membership_matched_count':len(rows),'membership_unmatched':[],'membership_note':'NASDAQ 거래소 상장 보통주 목록이며 Nasdaq 100 또는 종합지수 공식 구성종목과 다릅니다.'}
        else:
            fund,url,minimum,maximum=INDEX_HOLDINGS[scope]
            members,as_of=parse_index_holdings(http_get(url).text,minimum,maximum)
            rows=[]; matched=set()
            for r in base['rows']:
                keys={symbol_key(r['Ticker']),symbol_key(r['Yahoo Symbol'])}&members
                if keys: rows.append(r); matched.update(keys)
            if len(matched)<max(minimum,math.ceil(.90*len(members))):
                raise RuntimeError(f'Insufficient listed symbol matches: {len(matched)}/{len(members)}')
            info={'membership_source':f'iShares {fund} equity holdings CSV: {url}','membership_kind':'index-tracking ETF holdings proxy','membership_as_of':as_of,'membership_raw_count':len(members),'membership_matched_count':len(rows),'membership_unmatched':sorted(members-matched),'membership_note':f'{fund} ETF 주식 보유종목을 지수 구성종목의 대용으로 사용하고 미국 상장 목록과 대조했습니다. 공식 지수와 종목 수·편입 시점이 다를 수 있습니다.'}
        payload=dict(base,rows=rows,retrieved_at=now_iso(),universe_scope=scope,**info)
        atomic_json(latest,payload)
        log(f'{UNIVERSE_LABELS[scope]}: matched {len(rows):,}/{info["membership_raw_count"]:,}; holdings as-of {info["membership_as_of"] or base["retrieved_at"]}')
        if info['membership_unmatched']: log('Unmatched holdings: '+', '.join(info['membership_unmatched']))
        return payload
    except Exception as exc:
        prior=read_json(latest)
        if not prior or prior.get('universe_scope')!=scope: raise RuntimeError(f'{UNIVERSE_LABELS[scope]} membership refresh failed; no validated scope cache: {exc}') from exc
        log(f'WARNING: {UNIVERSE_LABELS[scope]} refresh failed ({exc}); using same-scope snapshot from {prior["retrieved_at"]}')
        return dict(prior,membership_note=prior['membership_note']+' 최신 목록 갱신 실패로 이전에 검증한 목록을 사용합니다.',membership_cached=True)

def history(symbol,start,end):
    h=yf.Ticker(symbol).history(start=str(start),end=str(end),interval='1d',auto_adjust=False,actions=True,prepost=False,timeout=18,raise_errors=True)
    if h.empty or 'Close' not in h: raise RuntimeError(f'{symbol}: empty price history')
    h=h.copy(); h.index=pd.Index([x.date() for x in h.index]); h=h[~h.index.duplicated(keep='last')].sort_index(); return h

def validate_collection_mode(mode,days):
    if mode not in ('bulk','fast','fresh'): raise ValueError('Collection mode must be bulk, fast or fresh.')
    if isinstance(days,bool) or not isinstance(days,int) or not 1<=days<=14: raise ValueError('Financial cache days must be 1–14.')

def fast_path(symbol,kind):
    # Hash preserves share classes and avoids Windows reserved filenames and path traversal.
    return CACHE/'fast_v030'/kind/(hashlib.sha256(symbol.encode('utf-8')).hexdigest()+'.json.gz')

def fast_read(symbol,kind):
    path=fast_path(symbol,kind)
    if not path.is_file(): return None
    try:
        with gzip.open(path,'rt',encoding='utf-8') as f: payload=json.load(f)
        return payload if isinstance(payload,dict) and payload.get('symbol')==symbol and payload.get('schema')==1 else None
    except (OSError,ValueError,TypeError): return None

def fast_write(symbol,kind,payload,log=print):
    path=fast_path(symbol,kind); temp=path.with_name(path.name+'.'+uuid.uuid4().hex+'.tmp')
    try:
        path.parent.mkdir(parents=True,exist_ok=True)
        with gzip.open(temp,'wt',encoding='utf-8',compresslevel=3) as f:
            json.dump(dict(payload,symbol=symbol,schema=1),f,allow_nan=False,ensure_ascii=False,separators=(',',':'))
        temp.replace(path)
    except (OSError,ValueError,TypeError) as exc:
        log(f'WARNING: Cache write failed for {symbol} ({kind}): {exc}')
    finally:
        if temp.is_file():
            try: temp.unlink()
            except OSError: pass

def elapsed_days(timestamp):
    try:
        return (datetime.fromisoformat(now_iso())-datetime.fromisoformat(timestamp)).total_seconds()/86400
    except (ValueError,TypeError): return None

def valid_info(info):
    return isinstance(info,dict) and bool(info) and any(k in info for k in (*INFO_KEYS.values(),'trailingPE','marketCap','sector','quoteType','shortName','longName'))

def financial_snapshot(symbol,actual,days,request,log=print,force=False):
    """Return the raw input snapshot (not computed multiples), retaining its actual retrieval time."""
    p=fast_read(symbol,'financial') if not force else None
    if p and valid_info(p.get('info')):
        age=elapsed_days(p.get('fetched_at'))
        try: session_age=(actual-date.fromisoformat(p['session'])).days
        except (KeyError,ValueError,TypeError): session_age=-1
        # Stagger expiration slightly (up to 2 days earlier) to avoid all-symbol refresh bursts.
        ttl=days-int(hashlib.sha256(symbol.encode()).hexdigest()[:8],16)%3 if days>=5 else days
        if age is not None and 0<=age<ttl and 0<=session_age<ttl:
            return p,'cached'
    info=request(lambda:yf.Ticker(symbol).get_info())
    if not valid_info(info): raise RuntimeError('Fundamental response empty or invalid')
    subset={k:v for k,v in info.items() if k in FUND_CACHE_FIELDS and (v is None or isinstance(v,(str,bool,int,float,np.number)))}
    subset={k:(number(v) if isinstance(v,(float,np.number)) else v) for k,v in subset.items()}
    p={'info':subset,'fetched_at':now_iso(),'session':str(actual)}
    fast_write(symbol,'financial',p,log)
    return p,'fresh'

def decode_history(payload):
    try:
        h=pd.DataFrame(payload['rows'],columns=['Date',*payload['columns']]); h.index=pd.Index([date.fromisoformat(x) for x in h.pop('Date')]); h=h.sort_index()
        if h.empty or not h.index.is_unique or 'Close' not in h: return None
        return h
    except (ValueError,TypeError,KeyError): return None

def encode_history(h):
    columns=[c for c in FAST_HISTORY_COLUMNS if c in h]
    return {'columns':columns,'rows':[[str(d),*[number(x) for x in row]] for d,row in zip(h.index,h[columns].itertuples(index=False,name=None))]}

def overlap_matches(old,new):
    """Validate overlapping adjusted bars and actions before extending a series."""
    dates=old.index.intersection(new.index)
    if len(dates)<2 or dates[-1]!=old.index[-1]: return False
    if set(old.columns)!=set(new.columns): return False
    for col in old.columns:
        if not np.allclose(old.loc[dates,col].astype(float),new.loc[dates,col].astype(float),rtol=1e-6,atol=1e-7,equal_nan=True): return False
    # Missing overlapping sessions can indicate a partial response.
    return old.loc[(old.index>=new.index[0])&(old.index<=old.index[-1])].index.equals(dates)

def cached_price_history(symbol,target,request,log=print):
    """Use compact local daily bars, refresh 14 days of overlap, and periodically rebuild."""
    start=target-timedelta(days=410); end=target+timedelta(days=1)
    payload=fast_read(symbol,'prices'); old=decode_history(payload) if payload else None
    mode='full'; split=False; full_at=None; fetched_at=None; h=None
    if old is not None and old.index[-1]<=target:
        full_age=elapsed_days(payload.get('full_refresh_at'))
        # Drop old series on a long gap or after 14 calendar days since a full refresh.
        if full_age is not None and 0<=full_age<14 and target-old.index[-1]<=timedelta(days=30):
            if old.index[-1]==target:
                close_history(old,target)
                return old,{'Price history mode':'same-session bars cache','Price history full refresh at':payload['full_refresh_at'],'Price history cached at':payload['fetched_at'],'Price history split detected':bool(payload.get('split_detected'))}
            new=request(lambda:history(symbol,max(start,old.index[-1]-timedelta(days=14)),end))
            new=new[[c for c in FAST_HISTORY_COLUMNS if c in new]]
            split=bool((new.loc[new.index>old.index[-1],'Stock Splits'].fillna(0)!=0).any()) if 'Stock Splits' in new else False
            if not split and overlap_matches(old,new):
                h=pd.concat([old.loc[old.index<new.index[0]],new]).sort_index(); mode='incremental'; full_at=payload['full_refresh_at']
            else:
                mode='full rebuild (adjustment/overlap change)'; split=True
    if h is None:
        h=request(lambda:history(symbol,start,end)); h=h[[c for c in FAST_HISTORY_COLUMNS if c in h]]; full_at=now_iso()
        if old is not None and old.index[-1]<target:
            if 'Stock Splits' in h and (h.loc[h.index>old.index[-1],'Stock Splits'].fillna(0)!=0).any(): split=True
            elif not overlap_matches(old,h): split=True
    h=h.loc[(h.index>=start)&(h.index<=target)]
    close_history(h,target)  # Never cache a partial/non-target series as a valid current session.
    fetched_at=now_iso(); fast_write(symbol,'prices',dict(encode_history(h),full_refresh_at=full_at,fetched_at=fetched_at,split_detected=split),log)
    return h,{'Price history mode':mode,'Price history full refresh at':full_at,'Price history cached at':fetched_at,'Price history split detected':split}


BULK_PAGE_SIZE = 250
BULK_MAX_PAGES = 40
BULK_EXCHANGES = ['NMS','NGM','NCM','NYQ','ASE','PCX','BTS']
BULK_STATES = {'CLOSED','POST','POSTPOST','PRE','PREPRE'}


def bulk_quotes(wanted,request,log=print):
    """Yahoo's supported screener pages; no paid credentials, scraping loop or rate-limit bypass."""
    if not wanted: return {},0
    query=yf.EquityQuery('is-in',['exchange',*BULK_EXCHANGES]); found={}; seen=set(); pages=0
    for offset in range(0,BULK_PAGE_SIZE*BULK_MAX_PAGES,BULK_PAGE_SIZE):
        page=request(lambda:yf.screen(query,offset=offset,size=BULK_PAGE_SIZE,sortField='ticker',sortAsc=True)); pages+=1
        if not isinstance(page,dict) or not isinstance(page.get('quotes'),list): raise RuntimeError('Invalid Yahoo screener page')
        quotes=page['quotes']; before=len(seen)
        for q in quotes:
            if not isinstance(q,dict): continue
            symbol=q.get('symbol')
            if isinstance(symbol,str):
                seen.add(symbol)
                if symbol in wanted and symbol not in found: found[symbol]=q
        log(f'Bulk quote page {pages}: matched {len(found)}/{len(wanted)} cached symbols')
        if wanted.issubset(found) or not quotes or len(seen)==before: break
        total=number(page.get('total'))
        if total is not None and offset+len(quotes)>=total: break
        if len(quotes)<BULK_PAGE_SIZE: break
    return found,pages


def valid_bulk_quote(q,symbol,target):
    if not isinstance(q,dict) or q.get('symbol')!=symbol or q.get('quoteType')!='EQUITY' or q.get('currency')!='USD' or q.get('marketState') not in BULK_STATES: return None
    stamp=number(q.get('regularMarketTime'))
    try: dt=datetime.fromtimestamp(stamp,timezone.utc).astimezone(NY)
    except (ValueError,TypeError,OverflowError,OSError): return None
    if dt.date()!=target: return None
    vals={k:number(q.get(k)) for k in ('regularMarketPrice','regularMarketPreviousClose','regularMarketVolume','fiftyTwoWeekHigh','fiftyTwoWeekLow','trailingAnnualDividendRate')}
    if any(v is None for v in vals.values()): return None
    close=vals['regularMarketPrice']; prev=vals['regularMarketPreviousClose']; hi=vals['fiftyTwoWeekHigh']; lo=vals['fiftyTwoWeekLow']; dividend=vals['trailingAnnualDividendRate']
    if min(close,prev,hi,lo)<=0 or vals['regularMarketVolume']<=0 or dividend<0 or lo>hi or not lo*.99999<=close<=hi*1.00001: return None
    # If supplied, check the vendor's daily change is consistent with the current regular-session prices.
    pc=number(q.get('regularMarketChangePercent'))
    if pc is not None and not math.isclose(pc,(close/prev-1)*100,rel_tol=.002,abs_tol=.02): return None
    for a in q.get('corporateActions') or []:
        if not isinstance(a,dict): return None
        if 'split' in (str(a.get('header',''))+' '+str(a.get('meta',{}))).lower(): return None
    return dict(vals,timestamp=dt.isoformat())


def quote_price_snapshot(symbol,q,target,session_dates,log=print):
    """Return direct Yahoo price fields plus trading-session returns from a verified base.

    Quote closes remain separate from the historical OHLC/actions cache. No fabricated
    dividend event, high/low or split record is written to that cache.
    """
    quote=valid_bulk_quote(q,symbol,target)
    if quote is None: return None
    base=fast_read(symbol,'prices'); h=decode_history(base) if base else None
    if h is None: return None
    age=elapsed_days(base.get('full_refresh_at'))
    if age is None or not 0<=age<14: return None
    closes=pd.to_numeric(h['Close'],errors='coerce').dropna(); closes=closes[closes>0]
    if closes.empty: return None
    last=closes.index[-1]
    if last>=target or last not in session_dates or target not in session_dates: return None
    expected=[d for d in session_dates if last<d<=target]
    # Periodic history reconciliation, staggered across symbols (3–5 quote sessions).
    max_chain=3+int(hashlib.sha256(symbol.encode()).hexdigest()[:8],16)%3
    if not expected or len(expected)>max_chain: return None
    chain=fast_read(symbol,'quote_closes_v031') or {}
    records=chain.get('records',[]) if chain.get('base_fetched_at')==base.get('fetched_at') and chain.get('base_session')==str(last) else []
    if not isinstance(records,list): return None
    previous=float(closes.iloc[-1]); appended=[]
    # Use only contiguous, validated previous snapshot closes. Never fill missing sessions.
    prior_dates=expected[:-1]
    for i,d in enumerate(prior_dates):
        if i>=len(records) or not isinstance(records[i],dict): return None
        rec=records[i]; c=number(rec.get('close')); prev=number(rec.get('previous_close'))
        if rec.get('date')!=str(d) or c is None or c<=0 or prev is None or not math.isclose(previous,prev,rel_tol=1e-5,abs_tol=1e-5): return None
        appended.append((d,c)); previous=c
    current=quote['regularMarketPrice']; prev=quote['regularMarketPreviousClose']
    if not math.isclose(previous,prev,rel_tol=1e-5,abs_tol=1e-5): return None
    appended.append((target,current)); closes=pd.concat([closes,pd.Series(dict(appended),dtype=float)]).sort_index()
    if not closes.index.is_unique: return None
    # Keep the original trading-day return definitions (not Yahoo's calendar 52W change).
    values={'Price':current,'Change':current/previous-1,'Volume':quote['regularMarketVolume'],
            '52W High':quote['fiftyTwoWeekHigh'],'52W Low':quote['fiftyTwoWeekLow'],
            'Dividend Yield':quote['trailingAnnualDividendRate']/current}
    for name,offset in [('Perf Week',5),('Perf Month',21),('Perf Quart',63),('Perf Half',126),('Perf Year',252)]:
        values[name]=float(current/closes.iloc[-offset-1]-1) if len(closes)>offset else None
    old=closes.loc[closes.index<date(target.year,1,1)]; values['Perf YTD']=float(current/old.iloc[-1]-1) if len(old) else None
    # Persist only closes and previous-close validation, not the provider's dividend estimate as an event.
    fast_write(symbol,'quote_closes_v031',{'base_fetched_at':base['fetched_at'],'base_session':str(last),'records':records[:len(prior_dates)]+[{'date':str(target),'close':current,'previous_close':prev,'timestamp':quote['timestamp']}]},log)
    yr=number(q.get('fiftyTwoWeekChangePercent'))
    values.update({'price_ok':True,'Price fetched at':now_iso(),'Price source':'Yahoo Finance bulk regular-session quote + cached adjusted closes',
        'Price history mode':'bulk quote + cached closes','Price history full refresh at':base['full_refresh_at'],'Price history cached at':base['fetched_at'],
        'Quote timestamp':quote['timestamp'],'Quote chain sessions':len(expected),'Quote price fields':'Price, Change, Volume, 52W High/Low, Dividend Yield (Yahoo trailingAnnualDividendRate / close); period returns calculated from cached closes',
        'Yahoo 52W return (provider, decimal)':yr/100 if yr is not None else None})
    return values


def latest_session():
    now=datetime.now(NY); today=now.date(); h=history('SPY',today-timedelta(days=15),today+timedelta(days=1))
    # Conservatively wait beyond the usual US regular close. Holidays follow observed bars.
    eligible=[d for d in h.index if d<today or (d==today and (now.hour,now.minute)>=(16,15))]
    if not eligible: raise RuntimeError('No completed US trading session confirmed.')
    return max(eligible)

def close_history(h,target):
    h=h.loc[h.index<=target]; close=h['Close'].dropna(); close=close[close>0]
    if len(close)<2 or close.index[-1]!=target: raise RuntimeError('No target-session bar or previous close')
    c=float(close.iloc[-1]); result={'Price':c,'Change':c/float(close.iloc[-2])-1}
    result['Volume']=number(h.loc[target,'Volume']) if 'Volume' in h else None
    for name,offset in [('Perf Week',5),('Perf Month',21),('Perf Quart',63),('Perf Half',126),('Perf Year',252)]:
        result[name]=float(c/close.iloc[-offset-1]-1) if len(close)>offset else None
    old=close.loc[close.index<date(target.year,1,1)]; result['Perf YTD']=float(c/old.iloc[-1]-1) if len(old) else None
    window=h.loc[h.index>target-timedelta(days=365)]
    result['52W High']=number(window['High'].max()) if 'High' in window else None
    result['52W Low']=number(window['Low'].min()) if 'Low' in window else None
    result['Dividend Yield']=number(window['Dividends'].sum()/c) if 'Dividends' in window and h.index[0]<=target-timedelta(days=365) else None
    return result

def fundamentals(info,price):
    result={c:number(info.get(k)) for c,k in INFO_KEYS.items()}
    # Avoid silently mixing financial currencies with USD prices/absolute financial factors.
    if info.get('financialCurrency') not in ('USD',None):
        for c in ('Revenue','Net Income','FCF'): result[c]=None
    for c,k in [('Sector','sector'),('Industry','industry'),('Country','country')]: result[c]=info.get(k) or None
    if result['Country'] in ('United States','United States of America'): result['Country']='USA'
    p=number(price); shares=result['Shares Outstanding']; eps=result['EPS']; feps=number(info.get('forwardEps')); book=number(info.get('bookValue'))
    basis={}
    # Yahoo sometimes supplies pegRatio while trailingPegRatio is absent.
    # Preserve provider values and identify the field rather than manufacturing a ratio.
    if result['PEG'] is not None: basis['PEG']='Yahoo snapshot trailingPegRatio'
    elif (peg:=number(info.get('pegRatio'))) is not None:
        result['PEG']=peg; basis['PEG']='Yahoo snapshot pegRatio (provider methodology; not trailingPegRatio)'
    # EPS/book value in non-USD financial currency can be incomparable with USD share price.
    comparable=info.get('currency') in ('USD',None) and info.get('financialCurrency') in ('USD',None)
    if not comparable: eps=feps=book=None; result['EPS']=None
    result['Market Cap']=p*shares if p is not None and shares is not None and shares>0 and info.get('currency') in ('USD',None) else None
    if result['Market Cap'] is not None: basis['Market Cap']='target close * current shares'
    elif info.get('currency') in ('USD',None) and (cap:=number(info.get('marketCap'))) is not None and cap>0:
        result['Market Cap']=cap; basis['Market Cap']='Yahoo snapshot marketCap'
    for key,denom,raw in [('P/E',eps,'trailingPE'),('Forward P/E',feps,'forwardPE')]:
        result[key]=None
        if comparable and denom is not None and denom>0 and p is not None and p>0:
            result[key]=p/denom; basis[key]='target close / latest EPS'
        elif comparable and (denom is None or (p is None and denom>0)):
            q=number(info.get(raw))
            if q is not None and q>0:
                result[key]=q; basis[key]='Yahoo snapshot '+raw+' (not target-date recalculated)'
    if p is not None and book is not None and book>0: result['P/B']=p/book; basis['P/B']='target close / latest book value per share'
    elif result['P/B'] is not None: basis['P/B']='Yahoo snapshot priceToBook'
    result['Valuation basis']=json.dumps(basis,ensure_ascii=False)
    return result

def rate_error(e): return any(t in str(e).lower() for t in ('429','rate limit','too many requests','ratelimit'))
def connection_error(e): return any(t in str(e).lower() for t in ('dns','resolve host','connection','timed out','timeout','401','403','unauthorized','forbidden','502','503','504','ssl','certificate'))

def select_universe(rows,limit):
    """Zero means all; a positive integer requests the first N frozen listing rows."""
    if isinstance(limit,bool) or not isinstance(limit,int) or limit<0:
        raise ValueError('Collection count must be a positive integer, or 0 for all.')
    return rows[:limit] if limit else rows

def log_fields(item,index,total,log,status):
    def display(k):
        v=item.get(k)
        if v is None or (isinstance(v,(float,np.floating)) and not math.isfinite(v)): return 'MISSING'
        if k in PERCENT and isinstance(v,(int,float,np.number)): return f'{v:.6%}'
        if isinstance(v,(int,float,np.number)): return f'{v:,.8g}'
        return str(v).replace('\r',' ').replace('\n',' ')
    cols=COLUMNS[1:]; vals=[(k,display(k)) for k in cols]; filled=sum(v!='MISSING' for _,v in vals)
    ticker=item.get('Ticker','?'); log(f'[{index}/{total}] {ticker} | {status} | {filled}/35 fields | price_ok={bool(item.get("price_ok"))} | fund_ok={bool(item.get("fund_ok"))}')
    for j in range(0,len(vals),7): log(f'[{ticker}] '+' | '.join(f'{k}={v}' for k,v in vals[j:j+7]))
    if item.get('Errors'): log(f'[{ticker}] ERROR: '+'; '.join(item['Errors']))

def resolve_collection_session(requested,actual,today,log=print):
    if requested is None or requested==actual:
        return actual
    if requested>today:
        raise ValueError(f'Future date {requested} cannot be collected. Latest completed US session: {actual}.')
    if requested>actual:
        log(f'NOTICE: Requested date {requested} has no completed US session yet; using {actual}.')
        return actual
    # Resolve old holidays/weekends against observed trading bars, not today's date.
    h=history('SPY',requested-timedelta(days=15),requested+timedelta(days=1))
    eligible=[d for d in h.index if d<=requested and d<=actual]
    if not eligible: raise RuntimeError(f'No historical US trading session confirmed on or before {requested}.')
    resolved=max(eligible)
    if resolved!=requested: log(f'NOTICE: Requested date {requested} was not a trading session; using {resolved}.')
    return resolved

def read_checkpoint(path,log=print):
    states={}
    if path.is_file():
        with path.open(encoding='utf-8') as f:
            for line in f:
                try:
                    item=json.loads(line); states[item['Ticker']]=item
                except (ValueError,KeyError,TypeError): log('Skipped incomplete checkpoint record')
    return states

def collect(target=None,limit=0,delay=1.0,log=print,progress=lambda *a:None,stop=lambda:False,refresh=True,workers=1,historical_financials='latest',universe_scope='all',collection_mode='fresh',financial_cache_days=7):
    select_universe([],limit)
    validate_collection_mode(collection_mode,financial_cache_days)
    scope_root=universe_root(universe_scope)
    if isinstance(workers,bool) or not isinstance(workers,int) or not 1<=workers<=4: raise ValueError('Workers must be 1–4.')
    if historical_financials not in ('latest','archived'): raise ValueError('Historical financials mode must be latest or archived.')
    started=time.monotonic()
    if not math.isfinite(float(delay)) or float(delay)<.2: raise ValueError('Request delay must be at least 0.2 seconds.')
    log(f'Collection request: {UNIVERSE_LABELS[universe_scope]} | {"ALL" if limit==0 else limit} | delay={float(delay):g}s | date={target or "latest completed US session"}')
    requested=target
    actual=latest_session()
    target=resolve_collection_session(requested,actual,datetime.now(KST).date(),log)
    log(f'Confirmed trading session: {target}')
    historical=target<actual
    hybrid=historical and historical_financials=='latest'
    bulk=collection_mode=='bulk' and not historical
    fast=collection_mode in ('bulk','fast') and not historical
    log(f'Collection mode: {"bulk (Yahoo screener + cached closes)" if bulk else "fast (price + financial caches)" if fast else "fresh / historical policy"} | financial cache max {financial_cache_days} calendar days; historical policies unchanged')
    archived_session=scope_root/target.isoformat()
    price_session=scope_root/'historical_prices'/target.isoformat()
    # Historical reconstructions never overwrite or contaminate the original live snapshot.
    session=(scope_root/'historical_latest'/target.isoformat()/actual.isoformat() if hybrid else price_session) if historical else (scope_root/'bulk_live_v031'/target.isoformat() if bulk else archived_session)
    session.mkdir(parents=True,exist_ok=True)
    uvpath=session/'universe.json'
    universe_basis='session snapshot'
    if uvpath.exists():
        universe=read_json(uvpath); log('Resume: using frozen universe for this market session.')
        universe_basis=universe.get('historical_universe_basis','frozen historical reconstruction' if historical else 'session snapshot')
    else:
        if historical:
            universe=read_json(archived_session/'universe.json') or read_json(scope_root/'bulk_live_v031'/target.isoformat()/'universe.json')
            if universe: universe_basis='archived session listing'
            else:
                universe=read_json(price_session/'universe.json')
                if universe: universe_basis=universe.get('historical_universe_basis','frozen historical reconstruction')
                else:
                    universe=refresh_scoped_universe(universe_scope,log) if refresh and universe_scope!='all' else read_json(scope_root/'latest_universe.json')
                    if not universe and refresh: universe=refresh_scoped_universe(universe_scope,log)
                    universe_basis='current listing proxy; survivorship bias possible'
            if universe: universe=dict(universe,historical_universe_basis=universe_basis)
        else: universe=(read_json(archived_session/'universe.json') if bulk else None) or refresh_scoped_universe(universe_scope,log,refresh)
        if not universe: raise RuntimeError('No listing snapshot')
        atomic_json(uvpath,universe)
    rows=universe['rows']; selected=select_universe(rows,limit)
    total=len(selected); db=session/'checkpoint.jsonl'; states=read_checkpoint(db,log)
    archive=read_checkpoint(archived_session/'checkpoint.jsonl',log) if historical else {}
    historical_price_cache=read_checkpoint(price_session/'checkpoint.jsonl',log) if hybrid else {}
    if historical:
        # Bulk runs may have used verified individual history for some symbols. Only
        # those exact-bar records are eligible for strict historical archives.
        verified_bulk={}
        roots=[scope_root] if universe_scope=='all' else [CACHE,scope_root]
        for root in roots:
            for ticker,row in read_checkpoint(root/'bulk_live_v031'/target.isoformat()/'checkpoint.jsonl',log).items():
                if row.get('Target Date')==str(target) and row.get('price_ok') and row.get('Price history mode')!='bulk quote + cached closes': verified_bulk[ticker]=row
        archive={**verified_bulk,**archive}
    if universe_scope!='all' and historical:
        # Reuse only verified exact-date records from the original all-stock archive, without writing it.
        archive={**read_checkpoint(CACHE/target.isoformat()/'checkpoint.jsonl',log),**archive}
        if hybrid: historical_price_cache={**read_checkpoint(CACHE/'historical_prices'/target.isoformat()/'checkpoint.jsonl',log),**historical_price_cache}
    shared={}
    if fast:
        # Read other universes' SAME-session snapshots, never their historical-latest reconstructions.
        for other in UNIVERSE_LABELS:
            root=universe_root(other); paths=[]
            if other!=universe_scope or bulk: paths.append(root/target.isoformat()/'checkpoint.jsonl')
            if bulk and other!=universe_scope: paths.append(root/'bulk_live_v031'/target.isoformat()/'checkpoint.jsonl')
            for path in paths:
                for ticker,candidate in read_checkpoint(path,log).items():
                    if candidate.get('Target Date')!=str(target) or not candidate.get('price_ok'): continue
                    previous=shared.get(ticker,{})
                    rank=lambda x:(x.get('Price history mode')!='bulk quote + cached closes',bool(x.get('fund_ok')),not bool(x.get('Fundamental reused')),x.get('Fundamental fetched at') or '')
                    if not previous or rank(candidate)>rank(previous): shared[ticker]=candidate
        log(f'Same-session cross-universe cache: {len(shared):,} available price records')
    if historical:
        if hybrid:
            log(f'YAHOO LATEST SNAPSHOT MODE: prices={target}; fundamentals=latest query snapshot (latest completed session {actual}). Approximate mixed-date analysis, NOT point-in-time backtest.')
            log(f'Reusable historical prices: {len(historical_price_cache)} records. Current financials are stored separately from historical archives.')
        else: log('HISTORICAL MODE: fetching target-session prices; only exact-session archived fundamentals are used. Current financial snapshots are never backdated.')
        log(f'Historical universe: {universe_basis}; archive records: {len(archive)}')
    log(f'Universe: {UNIVERSE_LABELS[universe_scope]} | {len(rows):,} | selected: {total:,} | requested: {"ALL" if limit==0 else limit} | checkpoint: {db}')
    if limit and total<limit: log('WARNING: requested count exceeds available listing count; using all available rows.')
    if limit: log('Selected tickers: '+', '.join(x['Ticker'] for x in selected))
    # One bounded pool and global request gate; never retry a rate-limited job endlessly.
    state_lock=threading.Lock(); gate=threading.Lock(); halt=threading.Event(); next_request=0.0
    paused_reason=''; consecutive=0; cached=0; processed=0; request_count=0
    def paused(): return halt.is_set() or stop()
    class Paused(Exception): pass
    def request_once(fn):
        nonlocal next_request,request_count
        with gate:
            while time.monotonic()<next_request:
                if paused(): raise Paused()
                time.sleep(min(.05,max(0,next_request-time.monotonic())))
            if paused(): raise Paused()
            next_request=time.monotonic()+float(delay); request_count+=1
        return fn()
    def request(fn):
        try: return request_once(fn)
        except Exception as exc:
            # One bounded, interruptible retry for transient network failures only; never retry throttling/auth.
            if not fast or not connection_error(exc) or rate_error(exc) or any(x in str(exc).lower() for x in ('401','403','unauthorized','forbidden','certificate')): raise
            log('Transient connection failure; retrying once after 8 seconds: '+str(exc)[:160])
            until=time.monotonic()+8
            while time.monotonic()<until:
                if paused(): raise Paused()
                time.sleep(min(.1,max(0,until-time.monotonic())))
            return request_once(fn)
    quote_map={}; quote_pages=0; session_dates=[]; quote_candidates=set()
    if bulk:
        quote_candidates={r['Yahoo Symbol'] for r in selected if not states.get(r['Ticker'],{}).get('price_ok') and not shared.get(r['Ticker'],{}).get('price_ok') and fast_path(r['Yahoo Symbol'],'prices').is_file()}
        if quote_candidates:
            try:
                # One calendar request establishes the preceding market sessions. No guessed weekdays.
                hs=request_once(lambda:history('SPY',target-timedelta(days=25),target+timedelta(days=1)))
                session_dates=sorted(set(d for d in hs.index if d<=target))
                if not session_dates or session_dates[-1]!=target: raise RuntimeError('Bulk quote calendar unavailable')
                quote_map,quote_pages=bulk_quotes(quote_candidates,request_once,log)
                log(f'Yahoo bulk: {quote_pages} pages, {len(quote_map)}/{len(quote_candidates)} cached-symbol quotes; invalid or missing quotes fall back to history')
            except Paused:
                paused_reason='User paused'; halt.set()
            except Exception as exc:
                log('Bulk quote unavailable; normal history fallback: '+str(exc)[:220]); quote_map={}
                if rate_error(exc): paused_reason='Yahoo rate limit — checkpoint saved; resume later'; halt.set()
        else: log('Bulk quote skipped: no prior verified price caches require updating; first run seeds full history.')
    def save(item):
        with state_lock:
            states[item['Ticker']]=dict(item)
            with db.open('a',encoding='utf-8') as f:
                f.write(json.dumps(item,ensure_ascii=False,allow_nan=False,default=str)+'\n'); f.flush()
    def collect_one(i,listing):
        ticker=listing['Ticker']
        with state_lock: prior=dict(states.get(ticker,{}))
        if historical and not hybrid:
            archived=archive.get(ticker,{})
            if (archived.get('Target Date')==str(target) and archived.get('Yahoo Symbol')==listing['Yahoo Symbol']
                    and archived.get('price_ok') and archived.get('fund_ok')
                    and (not archived.get('Fundamental reused') or archived.get('Fundamental latest session')==str(target))):
                item=dict(archived)
                item['Fundamental source']='Exact-session archive: '+str(archived.get('Fundamental source') or 'unknown')
                item['Input Warning']='Archived session snapshot; exact filing-time availability is not verified.'
                if item!=prior: save(item)
                return i,item,'CACHED',None
            if prior.get('price_ok') and not prior.get('fund_ok'):
                item=dict(prior,fund_ok=False)
                item['Fundamental source']='Unavailable: no exact-session archive'
                item['Input Warning']='Historical price data only; financial snapshot unavailable, not backdated.'
                if item!=prior: save(item)
                return i,item,'CACHED',None
            # If a historical reconstruction contains a previous archived record, never
            # substitute a current quote or claim a historical filing-time snapshot.
            if prior.get('price_ok') and prior.get('fund_ok') and (not prior.get('Fundamental reused') or prior.get('Fundamental latest session')==str(target)):
                return i,prior,'CACHED',None
        def reusable_fund(candidate):
            if not candidate.get('fund_ok'): return False
            if not candidate.get('Fundamental reused'): return True
            age=elapsed_days(candidate.get('Fundamental fetched at'))
            return fast and age is not None and 0<=age<financial_cache_days
        if prior.get('price_ok') and reusable_fund(prior): return i,prior,'CACHED',None
        item=dict(prior); item.update(listing); item['Target Date']=str(target); item['Errors']=[]; phase='price'
        if item.get('fund_ok') and not reusable_fund(item):
            # Switching to fresh must not silently return earlier-day cached financial values.
            for key in [*INFO_KEYS,'Market Cap','P/E','Forward P/E','Sector','Industry','Country','Valuation basis','Fundamental fetched at','Fundamental latest session','Fundamental source','Fundamental mode','Fundamental reused','Fundamental age days','Quote Type','Financial currency']:
                item.pop(key,None)
            item['fund_ok']=False; item.pop('Input Warning',None)
        try:
            if fast and not item.get('price_ok'):
                candidate=shared.get(ticker,{})
                if candidate.get('Yahoo Symbol')==listing['Yahoo Symbol'] and candidate.get('price_ok'):
                    if reusable_fund(candidate):
                        item=dict(candidate,**{'Shared checkpoint reused':True,'Errors':[]}); save(item); return i,item,'CACHED',None
                    item.update({k:candidate[k] for k in PRICE_FIELDS+PRICE_AUDIT_FIELDS if k in candidate}); item['Shared checkpoint reused']=True; save(item)
            if hybrid and not item.get('price_ok'):
                # Reuse only timestamped price fields, never the archive's fundamental values.
                for candidate in (historical_price_cache.get(ticker,{}),archive.get(ticker,{})):
                    if candidate.get('Target Date')==str(target) and candidate.get('Yahoo Symbol')==listing['Yahoo Symbol'] and candidate.get('price_ok'):
                        item.update({k:candidate[k] for k in PRICE_FIELDS if k in candidate}); item['Price cache reused']=True; save(item); break
            if not item.get('price_ok'):
                symbol=listing['Yahoo Symbol']; direct=quote_price_snapshot(symbol,quote_map[symbol],target,session_dates,log) if bulk and symbol in quote_map else None
                if direct is not None:
                    item.update(direct); save(item)
                else:
                    if fast:
                        h,audit=cached_price_history(symbol,target,request,log); item.update(audit)
                    else:
                        h=request(lambda:history(symbol,target-timedelta(days=410),target+timedelta(days=1)))
                        if not historical:
                            close_history(h,target); ts=now_iso(); fast_write(symbol,'prices',dict(encode_history(h),full_refresh_at=ts,fetched_at=ts,split_detected=False),log)
                            item.update({'Price history mode':'full (fresh mode)','Price history full refresh at':ts,'Price history cached at':ts})
                    item.update(close_history(h,target)); item['price_ok']=True; item['Price fetched at']=item.get('Price history cached at') or now_iso(); item['Price source']='Yahoo Finance'; save(item)
            if historical and not hybrid:
                item['fund_ok']=False
                item['Fundamental source']='Unavailable: no exact-session archive'
                item['Input Warning']='Historical price data only; financial snapshot unavailable, not backdated.'
                save(item)
                return i,item,'OK',None
            if not item.get('fund_ok'):
                phase='fundamentals'
                if fast:
                    p,kind=financial_snapshot(listing['Yahoo Symbol'],actual,financial_cache_days,request,log,force=bool(item.get('Price history split detected'))); info=p['info']
                elif not historical:
                    p,kind=financial_snapshot(listing['Yahoo Symbol'],actual,financial_cache_days,request,log,force=True); info=p['info']
                else:
                    info=request(lambda:yf.Ticker(listing['Yahoo Symbol']).get_info()); p={'fetched_at':now_iso(),'session':str(actual)}; kind='fresh'
                if not valid_info(info): raise RuntimeError('Fundamental response empty or invalid')
                item.update(fundamentals(info,item.get('Price'))); item['Company']=info.get('longName') or info.get('shortName') or item['Company']; item['Quote Type']=info.get('quoteType'); item['Financial currency']=info.get('financialCurrency'); item['fund_ok']=True; item['Fundamental fetched at']=p['fetched_at']; item['Fundamental source']='Yahoo Finance latest snapshot' if hybrid else 'Yahoo Finance'; item['Fundamental mode']='latest snapshot (NOT point-in-time)' if hybrid else 'latest completed session snapshot'; item['Fundamental latest session']=p['session']; item['Fundamental reused']=kind=='cached'; item['Fundamental age days']=round(elapsed_days(p['fetched_at']) or 0,3)
                if kind=='cached':
                    item['Fundamental mode']='cached Yahoo snapshot (not re-queried)'; item['Input Warning']='Financial inputs reused within cache age limit; latest price-based values recalculated where raw denominators exist. Financial snapshot may predate target session.'
                    basis=json.loads(item['Valuation basis']); item['Valuation basis']=json.dumps({k:v+'; cached financial inputs from '+p['session'] for k,v in basis.items()},ensure_ascii=False)
                if hybrid: item['Input Warning']='Selected historical prices + financial snapshot fetched now; look-ahead bias possible. Not exact historical financials.'
                save(item)
            return i,item,'OK',None
        except Paused:
            return i,item,'PAUSED',None
        except Exception as exc:
            if rate_error(exc): halt.set()
            item['Errors']=[f'{phase}: {exc}'[:350]]; item['Last attempted at']=now_iso(); save(item)
            return i,item,'INCOMPLETE',exc
    log(f'Collection pool: {workers} worker(s) | global minimum request interval {delay:g}s')
    queue=iter(enumerate(selected,1)); pending={}
    def fill(pool):
        while len(pending)<workers and not paused():
            try: i,listing=next(queue)
            except StopIteration: break
            pending[pool.submit(collect_one,i,listing)]=listing['Ticker']
    with ThreadPoolExecutor(max_workers=workers,thread_name_prefix='factors') as pool:
        fill(pool)
        while pending:
            done,_=wait(pending,return_when=FIRST_COMPLETED)
            for f in done:
                ticker=pending.pop(f); i,item,status,exc=f.result()
                if status=='CACHED': cached+=1
                if status!='PAUSED': processed+=1
                if exc:
                    log(f'[{ticker}] ERROR {type(exc).__name__}: {exc}')
                    consecutive=consecutive+1 if connection_error(exc) else 0
                    if rate_error(exc): paused_reason='Yahoo rate limit — checkpoint saved; resume later'; halt.set()
                    elif consecutive>=5 and not paused_reason: paused_reason='5 consecutive network/provider failures — checkpoint saved; resume later'; halt.set()
                elif status=='OK': consecutive=0
                if fast and not limit and status in ('OK','CACHED'):
                    log(f'[{i}/{total}] {ticker} | {status} | price={item.get("Price history mode","checkpoint")} | financial={"cache" if item.get("Fundamental reused") else "snapshot"} | Beta={item.get("Beta")} | P/E={item.get("P/E")} | EPS={item.get("EPS")} | ROE={item.get("ROE")} | ROI={item.get("ROI")}')
                else: log_fields(item,i,total,log,status)
                progress(processed,total,ticker,status.lower())
            fill(pool)
    if stop() and not paused_reason: paused_reason='User paused'
    if paused_reason: log(paused_reason)
    output=[]
    for listing in selected:
        state=states.get(listing['Ticker'],listing); output.append(dict(state))
    meta={'mode':'live' if not limit else 'limited test','session':str(target),'requested_session':str(requested) if requested else 'latest completed session','universe_count':len(rows),'selected_count':total,'requested_count':limit if limit else 'ALL','universe_retrieved_at':universe['retrieved_at'],'listing_sources':universe['sources'],'price_ok':sum(bool(x.get('price_ok')) for x in output),'fund_ok':sum(bool(x.get('fund_ok')) for x in output),'paused_reason':paused_reason,'workers':workers,'request_interval_seconds':delay,'provider_calls':request_count,'cache_hits':cached,'elapsed_seconds':round(time.monotonic()-started,3),'collection_completed_at':datetime.now(timezone.utc).isoformat(timespec='microseconds'),'created_at':now_iso(),'source':'Nasdaq Trader symbol directories + Yahoo Finance (yfinance); latest snapshot; research use','complete':not paused_reason and all(x.get('price_ok') and x.get('fund_ok') for x in output)}
    if historical:
        meta.update(mode='historical reconstruction'+(' (limited test)' if limit else ''),historical=True,
                    universe_basis=universe_basis,price_complete=not paused_reason and total>0 and all(x.get('price_ok') for x in output),
                    source='Yahoo Finance historical daily bars + Nasdaq Trader listing snapshot + exact-session archived fundamentals only',
                    historical_note='과거 시세는 조회일 기준 분할조정 자료입니다. 재무는 동일 거래일 저장본만 사용하며 공시시점 기준 데이터는 검증하지 못했습니다. 저장본이 없으면 재무항목은 결측입니다. 당시 종목 목록이 없으면 현재 목록을 사용하므로 생존편향이 있을 수 있습니다.')
        if hybrid:
            times=sorted(x['Fundamental fetched at'] for x in output if x.get('Fundamental fetched at'))
            meta.update(mode='historical prices + Yahoo latest financials'+(' (limited test)' if limit else ''),historical_financials='latest',latest_completed_session=str(actual),collection_complete=meta['complete'],complete=False,
                        financial_snapshot_query_start=times[0] if times else None,financial_snapshot_query_end=times[-1] if times else None,
                        source='Yahoo Finance target-session prices + latest financial snapshots; mixed dates, not point-in-time',
                        historical_note='과거 기준일 시세와 현재 조회한 Yahoo 재무 스냅샷을 결합한 근사 분석입니다. BETA·ROE·ROI(ROA 대용)·EPS 등은 조회 시점 값이며, PER 등 가치지표는 기준일 주가와 최신 EPS 등을 결합하거나 Yahoo 조회값을 사용합니다. 당시 재무로 검증되지 않았으므로 백테스트에 사용하면 미래정보 편향이 생길 수 있습니다. 조회일 기준 분할조정 및 현재 종목 목록 사용에 따른 생존편향 가능성도 있습니다.')
            log(f'Historical coverage: price={meta["price_ok"]}/{total}; Yahoo latest financials={meta["fund_ok"]}/{total}; universe={universe_basis}')
        else:
            meta['historical_financials']='archived'
            log(f'Historical coverage: price={meta["price_ok"]}/{total}; archived financials={meta["fund_ok"]}/{total}; universe={universe_basis}')
    meta.update(universe_scope=universe_scope,universe_label=UNIVERSE_LABELS[universe_scope])
    meta.update(collection_mode='bulk' if bulk else 'fast' if fast else 'fresh',financial_cache_max_days=financial_cache_days if fast else 0,
                financial_cached_rows=sum(bool(x.get('Fundamental reused')) for x in output),
                incremental_price_rows=sum(x.get('Price history mode')=='incremental' for x in output),
                same_session_shared_rows=sum(bool(x.get('Shared checkpoint reused')) for x in output))
    if bulk:
        meta.update(bulk_quote_pages=quote_pages,bulk_quote_candidates=len(quote_candidates),bulk_quote_matches=len(quote_map),bulk_direct_rows=sum(x.get('Price history mode')=='bulk quote + cached closes' for x in output),bulk_history_fallback_rows=sum(bool(x.get('price_ok')) and x.get('Price history mode')!='bulk quote + cached closes' for x in output))
        meta['bulk_mode_note']='일괄 시세 모드: Yahoo 정규장 종가·거래량·52주 고저·직전 12개월 배당금 제공값을 우선 사용합니다. 기간 수익률은 기존과 동일한 거래일 수로 계산합니다. 52주 고저와 배당금은 공급자 정의로 기존 일봉 산출값과 다를 수 있습니다. 날짜·전일 종가·연속 거래일 검증 실패 시 개별 이력 조회로 자동 보완합니다. 일괄 자료는 별도 체크포인트에 저장되며 3~5일마다 검증 이력을 갱신합니다.'
        log(f'Bulk summary: {meta["bulk_quote_pages"]} pages | direct rows={meta["bulk_direct_rows"]}/{total} | verified history/checkpoint rows={meta["bulk_history_fallback_rows"]} | provider calls={request_count}')
    if fast:
        meta['fast_mode_note']='고속 모드: 재무 원시값은 최대 '+str(financial_cache_days)+'일 이내 조회본을 재사용하며 일부는 더 일찍 갱신합니다. 시세는 기준일 종가로 갱신하고 PER·시가총액 등은 가능한 경우 해당 종가와 저장 재무값으로 다시 계산합니다. 각 종목의 재무 조회일은 감사 시트에 표시합니다. 실시간 재무 전체 갱신은 새로 조회 모드를 사용하세요.'
        log(f'Fast cache summary: financial reused={meta["financial_cached_rows"]}/{total} | incremental price={meta["incremental_price_rows"]}/{total} | shared same-session={meta["same_session_shared_rows"]}/{total} | provider calls={request_count}')
    if universe_scope!='all':
        meta.update({k:v for k,v in universe.items() if k.startswith('membership_')})
        if historical and universe_basis!='archived session listing':
            meta['membership_note']=meta.get('membership_note','')+' 과거 기준일의 실제 편입 목록을 복원한 것이 아니므로 생존편향이 발생할 수 있습니다.'
        if universe.get('membership_as_of') and universe['membership_as_of']!=str(target):
            meta['membership_note']=meta.get('membership_note','')+' 보유종목 자료 기준일과 선택 거래일이 다릅니다.'
    meta['key_financial_coverage']={k:sum(number(x.get(k)) is not None for x in output) for k in KEY_FINANCIALS}
    log('Key financial coverage: '+' | '.join(f'{k}={v}/{total}' for k,v in meta['key_financial_coverage'].items()))
    log(f'Collection summary: requested={meta["requested_count"]} | selected={total} | price={meta["price_ok"]}/{total} | fundamentals={meta["fund_ok"]}/{total} | complete={meta["complete"]} | {paused_reason or "finished"}')
    return pd.DataFrame(output),meta

def load_excel(path,target=None):
    with pd.ExcelFile(path) as book:
        raw=pd.read_excel(book,sheet_name='Screener' if 'Screener' in book.sheet_names else 0,header=None,dtype=object)
    idx=next((i for i,row in raw.head(40).iterrows() if 'Ticker' in list(row) and 'Change' in list(row)),None)
    if idx is None: raise ValueError('No header row containing Ticker and Change in workbook.')
    frame=raw.iloc[idx+1:].copy(); frame.columns=[str(v).strip() for v in raw.iloc[idx]]; frame=frame.loc[:,~frame.columns.duplicated()]; frame=frame.reindex(columns=COLUMNS)
    frame=frame[frame['Ticker'].astype(str).str.fullmatch(r'[A-Za-z0-9][A-Za-z0-9.\-]*',na=False)&frame['Ticker'].notna()].copy()
    frame=frame.drop_duplicates('Ticker',keep='first'); frame['Ticker']=frame['Ticker'].astype(str).str.upper()
    for c in COLUMNS[6:]: frame[c]=frame[c].map(parse_num)
    # Flag questionable percentage values, but do not guess a global scale correction.
    bad=(frame['Dividend Yield'].abs()>1).fillna(False); flagged=int(bad.sum()); frame['Input Warning']=np.where(bad,'Dividend Yield >100%; excluded from analysis until verified','')
    m=re.search(r'(?<!\d)(20\d{2})[-_]?([01]\d)[-_]?([0-3]\d)(?!\d)',path.name)
    m2=re.search(r'(?<!\d)(\d{2})([01]\d)([0-3]\d)(?!\d)',path.name)
    if target is None:
        try: target=date(int(m[1]),int(m[2]),int(m[3])) if m else date(2000+int(m2[1]),int(m2[2]),int(m2[3])) if m2 else None
        except ValueError: target=None
    if target is None: raise ValueError('Imported workbook requires a verified session date.')
    return frame,{'mode':'imported workbook','session':str(target),'universe_count':len(frame),'selected_count':len(frame),'universe_retrieved_at':'not verified; supplied workbook','price_ok':int(frame['Change'].notna().sum()),'fund_ok':'not verified','complete':False,'source':path.name,'collection_completed_at':datetime.now(timezone.utc).isoformat(timespec='microseconds'),'created_at':now_iso(),'paused_reason':'','import_dividend_flagged':flagged}

def prep(frame):
    df=frame.reindex(columns=COLUMNS).copy(); df['No']=range(1,len(df)+1)
    for c in COLUMNS[6:]: df[c]=pd.to_numeric(df[c],errors='coerce').replace([np.inf,-np.inf],np.nan)
    return df

def analytic_frame(df,meta):
    out=df.copy()
    if meta.get('mode')=='imported workbook': out.loc[out['Dividend Yield'].abs()>1,'Dividend Yield']=np.nan
    return out

def sample(df,cols,trim):
    d=df.loc[:,cols].dropna().copy(); before=len(d)
    if trim and len(d):
        bounds={c:(d[c].quantile(trim),d[c].quantile(1-trim)) for c in cols}; keep=np.ones(len(d),dtype=bool)
        for c,(lo,hi) in bounds.items(): keep &= (d[c]>lo)&(d[c]<hi)
        d=d.loc[keep]
    return d,before

def fit(df,features,trim,min_n=30):
    d,before=sample(df,['Change',*features],trim); n=len(d)
    if n<min_n: return None,d
    X=d[features].to_numpy(dtype=float); y=d['Change'].to_numpy(dtype=float)
    mean=X.mean(axis=0); sd=X.std(axis=0); sy=y.std()
    if (sd<=0).any() or sy<=0: return None,d
    z=(X-mean)/sd; design=np.column_stack((np.ones(n),z)); coef,_,rank,_=np.linalg.lstsq(design,y,rcond=None)
    if rank!=len(features)+1: return None,d
    predicted=design@coef; ss=((y-y.mean())**2).sum(); r2=1-((y-predicted)**2).sum()/ss
    slopes=coef[1:]/sd; intercept=coef[0]-mean@slopes
    out={'factors':features,'n':n,'before':before,'r2':float(max(0,min(1,r2))),'adjusted_r2':float(1-(1-r2)*(n-1)/(n-len(features)-1)),'intercept':float(intercept),'slopes':[float(k) for k in slopes]}
    if len(features)==1: out['r']=float(np.corrcoef(X[:,0],y)[0,1])
    else:
        # Single-factor baselines on exactly the same sample, to avoid unequal-sample comparisons.
        out['same_sample_best_single_r2']=float(max(np.corrcoef(X[:,i],y)[0,1]**2 for i in range(len(features))))
        out['incremental_r2']=out['r2']-out['same_sample_best_single_r2']
    return out,d

def analyze(df,trim=.015,min_n=30,log=print):
    single=[]; pairs=[]; samples={}
    for name in FACTORS:
        f,d=fit(df,[name],trim,min_n)
        if f: single.append(f); samples[name]=d
    for a,b in itertools.combinations(FACTORS,2):
        f,_=fit(df,[a,b],trim,min_n)
        if f: pairs.append(f)
    single.sort(key=lambda f:f['r2'],reverse=True); pairs.sort(key=lambda f:f['r2'],reverse=True)
    log(f'Analysis trim {trim:.1%} per tail | {len(single)}/{len(FACTORS)} factor fits | {len(pairs)}/{math.comb(len(FACTORS),2)} pairs')
    return single,pairs,samples

def image_data(fig):
    buf=io.BytesIO(); fig.savefig(buf,format='png',dpi=110,bbox_inches='tight',facecolor=fig.get_facecolor()); plt.close(fig); return 'data:image/png;base64,'+base64.b64encode(buf.getvalue()).decode('ascii')

def bar_chart(single):
    if not single: return ''
    s=sorted(single,key=lambda r:r['r']); fig,ax=plt.subplots(figsize=(10,max(5,len(s)*.25)),facecolor='white'); names=[x['factors'][0] for x in s]; values=[x['r'] for x in s]
    ax.barh(names,values,color=['#2563eb' if v>=0 else '#dc2626' for v in values]); ax.axvline(0,color='#334155',lw=.9); ax.set_xlabel('Pearson correlation (r)'); ax.grid(axis='x',alpha=.2); ax.set_axisbelow(True); ax.spines[['top','right','left']].set_visible(False); fig.tight_layout(); return image_data(fig)

def scatter_chart(f,d):
    name=f['factors'][0]; x=d[name]; y=d['Change']*100; fig,ax=plt.subplots(figsize=(4.2,3),facecolor='white')
    ax.scatter(x,y,s=6,alpha=.25,color='#2563eb',linewidths=0); xs=np.array([x.min(),x.max()]); ax.plot(xs,100*(f['intercept']+f['slopes'][0]*xs),color='#dc2626',lw=1.6); ax.set_xlabel(name); ax.set_ylabel('Change (%)'); ax.grid(alpha=.15); ax.tick_params(labelsize=8); ax.set_title(f'r={f["r"]:+.3f}  R²={f["r2"]:.2%}  n={f["n"]:,}',fontsize=10); fig.tight_layout(); return image_data(fig)

def formula(f):
    return 'Change = '+f'{f["intercept"]:.6g}'+''.join(f' {"+" if b>=0 else "−"} ({abs(b):.6g} × {a})' for a,b in zip(f['factors'],f['slopes']))

CSS='''*{box-sizing:border-box}body{margin:0;background:#eef2f7;color:#172033;font:15px/1.65 system-ui,"Malgun Gothic",sans-serif}main{max-width:1350px;margin:28px auto;background:white;padding:35px;border-radius:12px}header{border-bottom:3px solid #224c81;padding-bottom:16px}h1{font-size:30px;margin:0}h2{margin:36px 0 12px;color:#173d72;border-left:5px solid #3369a9;padding-left:12px}h3{color:#274260}.muted{color:#687585}.note{background:#edf4fb;border-left:4px solid #467bb1;padding:14px;margin:18px 0}.warn{background:#fff4df;border-left-color:#d48929}.cards,.gallery{display:grid;grid-template-columns:repeat(auto-fit,minmax(235px,1fr));gap:12px}.card{border:1px solid #dbe3ec;border-radius:8px;padding:16px}.card img{width:100%;height:auto}.metric{font-size:24px;font-weight:700}table{border-collapse:collapse;width:100%;font-size:13px}td,th{padding:9px;border-bottom:1px solid #e1e8ef;text-align:right;white-space:nowrap}th{background:#f3f6fa;color:#42536a;position:sticky;top:0}td:first-child,th:first-child{text-align:left}td.code{text-align:left;white-space:normal;font-family:monospace}.scroll{overflow-x:auto}.pos{color:#1764a5}.neg{color:#c94043}img.chart{max-width:100%;height:auto;display:block;margin:auto}a{color:#2364a2}details{margin:15px 0}@media(max-width:600px){main{padding:15px;margin:0}.cards,.gallery{grid-template-columns:1fr}}'''

def page(title,subtitle,body): return '<!doctype html><html lang="ko"><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>'+esc(title)+'</title><style>'+CSS+'</style><main><header><div class="muted">FACTORS '+VERSION+'</div><h1>'+esc(title)+'</h1><div class="muted">'+esc(subtitle)+'</div></header>'+body+'</main></html>'
def table(headers,rows): return '<div class="scroll"><table><thead><tr>'+''.join('<th>'+esc(h)+'</th>' for h in headers)+'</tr></thead><tbody>'+''.join('<tr>'+''.join('<td>'+str(v)+'</td>' for v in row)+'</tr>' for row in rows)+'</tbody></table></div>'
def colored(n,fmt): return '<span class="'+('pos' if n>=0 else 'neg')+'">'+format(n,fmt)+'</span>'
def single_table(s): return table(['Factor','Pearson r','R²','조정 R²','회귀식 (소수 수익률)','정제 전 n','분석 n'],[[esc(f['factors'][0]),colored(f['r'],'+.4f'),f'{f["r2"]:.2%}',f'{f["adjusted_r2"]:.2%}',esc(formula(f)),f'{f["before"]:,}',f'{f["n"]:,}'] for f in s])
def pair_table(s): return table(['Factor pair','R²','조정 R²','동일표본 ΔR²','회귀식','분석 n'],[[esc(' + '.join(f['factors'])),f'{f["r2"]:.2%}',f'{f["adjusted_r2"]:.2%}',f'{f["incremental_r2"]:.2%}',esc(formula(f)),f'{f["n"]:,}'] for f in s])

def report_meta(meta):
    txt=f'기준 거래일 {meta["session"]} · 데이터: {meta["mode"]} · 전체 목록 {meta["universe_count"]:,} / 분석대상 {meta["selected_count"]:,} · 가격확보 {meta["price_ok"]:,} · 재무조회 {meta["fund_ok"]} · 생성 {meta["created_at"]}'
    warning='' if meta.get('complete') else '<div class="note warn">전체 조회 완료로 검증되지 않았습니다. 부분 수집 또는 가져온 자료입니다. '+esc(meta.get('paused_reason',''))+'</div>'
    if 'limited test' in meta.get('mode',''): warning+='<div class="note warn">제한 수집 테스트: 전체 미국 시장을 대표하지 않습니다. 소표본의 상관관계 및 회귀는 검증 목적으로만 해석하세요.</div>'
    if meta.get('historical'): warning+='<div class="note warn">'+esc(meta.get('historical_note',''))+'<br>종목 목록: '+esc(meta.get('universe_basis',''))+'</div>'
    if meta.get('historical_financials')=='latest': warning+='<div class="note warn">Yahoo 재무 조회 시각 (UTC): '+esc(meta.get('financial_snapshot_query_start') or '미확보')+' ~ '+esc(meta.get('financial_snapshot_query_end') or '미확보')+' · 조회 당시 최근 완료 거래일: '+esc(meta.get('latest_completed_session',''))+'</div>'
    if meta.get('key_financial_coverage'):
        warning+='<div class="note">핵심 지표 확보 수: '+esc(' · '.join(f'{k} {v}/{meta["selected_count"]}' for k,v in meta['key_financial_coverage'].items()))+'</div>'
    if meta.get('import_dividend_flagged'): warning+=f'<div class="note warn">배당수익률 100% 초과 {meta["import_dividend_flagged"]:,}건은 가져온 자료에서 분석 제외. 원자료 값은 보존됩니다.</div>'
    if meta.get('universe_label'):
        warning+='<div class="note">수집 대상: '+esc(meta['universe_label'])+'</div>'
    if meta.get('membership_source'):
        warning+='<div class="note">종목 목록 출처: '+esc(meta['membership_source'])+' · 기준일: '+esc(meta.get('membership_as_of') or meta.get('universe_retrieved_at',''))+' · 대조: '+esc(meta.get('membership_matched_count'))+'/'+esc(meta.get('membership_raw_count'))+'<br>'+esc(meta.get('membership_note',''))+'</div>'
    if meta.get('bulk_mode_note'):
        warning+='<div class="note warn">'+esc(meta['bulk_mode_note'])+'<br>일괄 페이지 '+esc(meta.get('bulk_quote_pages'))+' · 직접 시세 '+esc(meta.get('bulk_direct_rows'))+' · 개별 이력/기존 기록 '+esc(meta.get('bulk_history_fallback_rows'))+'</div>'
    if meta.get('fast_mode_note'):
        warning+='<div class="note warn">'+esc(meta['fast_mode_note'])+'<br>재무 재사용 '+esc(meta.get('financial_cached_rows'))+' · 증분 시세 '+esc(meta.get('incremental_price_rows'))+' · 지수 간 재사용 '+esc(meta.get('same_session_shared_rows'))+'</div>'
    return '<p class="muted">'+esc(txt)+'</p>'+warning

def corr_report(path,df,meta,clean,raw,trim,min_n):
    s,p,samples=clean; rs,rp,_=raw; missing=[c for c in FACTORS if c not in {f['factors'][0] for f in s}]
    body=report_meta(meta)+f'<div class="note">종속변수: 당일 Change. 정제: 각 완전표본에서 X와 Y 각각 양쪽 {trim:.1%} 분위수 및 경계 동일값 제거. 최소 표본 {min_n}. 상관은 인과·예측이 아니며, 동시점 가격·모멘텀은 당일 수익률과 기계적으로 겹칠 수 있습니다.</div>'
    body+='<h2>전체 팩터 상관도</h2>'+(f'<img class="chart" src="{bar_chart(s)}" alt="Pearson correlation chart">' if s else '<p>충분한 표본 없음.</p>')+'<h2>Part 1. 개별 팩터 분석</h2>'+single_table(s)
    if missing: body+='<div class="note warn">표본 부족/상수/공선성 등으로 분석하지 못한 팩터: '+esc(', '.join(missing))+'</div>'
    body+='<h2>1:1 산점도 및 회귀선</h2><div class="gallery">'+''.join(f'<div class="card"><b>{esc(f["factors"][0])}</b><img loading="lazy" src="{scatter_chart(f,samples[f["factors"][0]])}" alt="{esc(f["factors"][0])} scatter"></div>' for f in s)+'</div>'
    body+=f'<h2>Part 2. 2개 팩터 결합 — 상위 20 / {len(p)}</h2>'+pair_table(p[:20])+'<p class="muted">ΔR²는 동일 표본 내 가장 설명력 높은 단일 팩터 대비 추가 설명력입니다. 조합의 표본 수가 서로 다르므로 직접 비교에 주의해야 합니다. 406개 후보를 반복 검색하므로 표본내 최적 조합을 미래 전략으로 해석하지 마십시오.</p>'
    body+='<h2>Part 3. 이상치 미제거 결과</h2>'+single_table(rs)+'<details><summary>2개 팩터 상위 20 (미제거)</summary>'+pair_table(rp[:20])+'</details>'
    body+='<h2>데이터 확보율</h2>'+table(['항목','확보 수','확보율'],[[esc(c),f'{df[c].notna().sum():,}',f'{df[c].notna().mean():.1%}'] for c in COLUMNS[1:]])+'<p class="muted">출처: '+esc(meta['source'])+'</p>'
    path.write_text(page('미국 주식 팩터 분석 시각화 백서',meta['session']+' · 단일 및 다중 회귀',body),encoding='utf-8')

def market_info(target,log=print):
    result=[]
    for name,sym in INDEXES.items():
        try:
            h=history(sym,target-timedelta(days=12),target+timedelta(days=1)); r=close_history(h,target); result.append({'index':name,'symbol':sym,'price':r['Price'],'change':r['Change']})
        except Exception as e: log(f'{name}: index unavailable ({str(e)[:100]})'); result.append({'index':name,'symbol':sym,'price':None,'change':None})
    news=[]
    try:
        # News headlines, not unverifiable AI-generated explanations. Date-filter in NY time.
        q=f'US stock market Nasdaq S&P 500 after:{target-timedelta(days=1)} before:{target+timedelta(days=2)}'
        resp=http_get('https://news.google.com/rss/search',{'q':q,'hl':'en-US','gl':'US','ceid':'US:en'})
        for item in ET.fromstring(resp.content).findall('./channel/item'):
            title=item.findtext('title') or ''; link=item.findtext('link') or ''; source=item.findtext('source') or ''; pub=item.findtext('pubDate') or ''
            try: published=parsedate_to_datetime(pub).astimezone(NY)
            except Exception: continue
            if published.date()!=target or not title or not link.startswith(('https://','http://')): continue
            news.append({'title':title,'link':link,'source':source,'published':published.isoformat()})
            if len(news)>=15: break
    except Exception as e: log('News unavailable: '+str(e)[:150])
    return result,news

def daily_report(path,df,meta,clean,indices,news):
    s,p,_=clean; d=df[df['Change'].notna()]; n=len(d); up=int((d.Change>0).sum()); down=int((d.Change<0).sum()); flat=n-up-down
    body=report_meta(meta)+'<h2>Part 1. 미국 증시 마감</h2><div class="cards">'
    for x in indices:
        body+='<div class="card"><div class="muted">'+esc(x['index'])+'</div><div class="metric">'+(f'{x["price"]:,.2f}' if x.get('price') is not None else '미확보')+'</div>'+ (colored(x['change'],'+.2%') if x.get('change') is not None else '변동률 미확보')+'</div>'
    body+='</div><div class="note">'+(f'확보된 {n:,}종목 기준 상승 {up:,}, 하락 {down:,}, 보합 {flat:,}. 동일가중 평균 {d.Change.mean():+.2%}, 중앙값 {d.Change.median():+.2%}.' if n else '유효한 당일 주가 데이터 없음.')+'</div>'
    if n:
        sector=d.dropna(subset=['Sector']).groupby('Sector')['Change'].agg(['count','mean','median']).sort_values('mean',ascending=False)
        body+='<h3>섹터별 등락 (동일가중)</h3>'+(table(['섹터','표본','평균','중앙값'],[[esc(k),f'{int(r["count"]):,}',colored(r['mean'],'+.2%'),colored(r['median'],'+.2%')] for k,r in sector.iterrows()]) if len(sector) else '<p>섹터 분류 자료가 확보되지 않았습니다.</p>')
        for heading,sub in [('상승 상위',d.nlargest(10,'Change')),('하락 상위',d.nsmallest(10,'Change'))]: body+='<h3>'+heading+'</h3>'+table(['Ticker','기업','섹터','당일 수익률'],[[esc(r.Ticker),esc(r.Company),esc(r.Sector),colored(r.Change,'+.2%')] for r in sub.itertuples()])
    body+='<h3>당일 시장 관련 뉴스</h3>'
    body+=(''.join('<div class="card"><a href="'+esc(x['link'])+'" target="_blank" rel="noopener">'+esc(x['title'])+'</a><div class="muted">'+esc(x['source'])+' • '+esc(x['published'])+'</div></div>' for x in news) if news else '<p>해당 거래일 뉴스가 확보되지 않았습니다. 가격 변동의 원인을 단정하지 않습니다.</p>')
    body+='<p class="muted">Google News RSS 공개 헤드라인; 원문 검증과 인과 해석은 별도 필요.</p><h2>Part 2. 팩터 상관관계 교차 검증</h2>'
    if s:
        best=s[0]; body+='<div class="note">가장 높은 단일 표본내 설명력: '+esc(best['factors'][0])+f' (r={best["r"]:+.4f}, R²={best["r2"]:.2%}, n={best["n"]:,}). '+('값이 높은 종목이 상대적으로 상승하는 방향의 연관성.' if best['r']>0 else '값이 높은 종목이 상대적으로 하락하는 방향의 연관성.')+'</div>'+single_table(s[:10])
        for names,heading in [(['Beta','Perf Week','Perf Month','Perf Quart','Perf Half','Perf Year','Perf YTD'],'변동성·모멘텀'),(['ROE','ROI','Gross Margin','Oper Margin','Profit Margin','FCF','Dividend Yield','P/E'],'수익성·가치·현금흐름')]: body+='<h3>'+heading+'</h3>'+single_table([f for f in s if f['factors'][0] in names])
    else: body+='<p>분석 가능한 팩터 표본 부족.</p>'
    if p: body+='<h3>두 팩터 결합 상위 5</h3>'+pair_table(p[:5])
    body+='<h2>Part 3. 종합 해석 및 제약</h2><p>지수·섹터·당일 종목 수익률과 팩터 상관을 함께 확인할 수 있습니다. 헤드라인과 수치가 같은 방향인지는 추가 원문 검증이 필요하며, 단일 거래일의 단면 회귀는 뉴스의 인과적 영향이나 장래 수익률을 증명하지 않습니다. 서로 다른 결측 표본 및 상위 조합 선택 편향을 주의하십시오.</p><p class="muted">지수: Yahoo Finance 일별 종가. 뉴스: Google News RSS. 팩터: '+esc(meta['source'])+'.</p>'
    path.write_text(page('미국 증시 마감 시황 & 팩터 연계 분석',meta['session'],body),encoding='utf-8')

def export_workbook(path,df,original,meta,clean,raw):
    wb=Workbook(); ws=wb.active; ws.title='종목별 지표'; ws.freeze_panes='D2'; ws.sheet_view.showGridLines=False
    navy='173D72'; pale='E7EEF7'
    def cellval(v):
        if v is None or pd.isna(v): return None
        if isinstance(v,np.generic): return v.item()
        if isinstance(v,str) and v.startswith(('=','+','-','@')): return '\''+v
        return v
    def header(sheet,values,col=1):
        for j,c in enumerate(values,col):
            x=sheet.cell(1,j,c); x.fill=PatternFill('solid',fgColor=navy); x.font=Font(color='FFFFFF',bold=True); x.alignment=Alignment(horizontal='center',wrap_text=True); sheet.column_dimensions[get_column_letter(j)].width=max(12,min(48,len(str(c))+4))
        sheet.row_dimensions[1].height=31; sheet.freeze_panes='A2'; sheet.sheet_view.showGridLines=False
    header(ws,COLUMNS,2); ws.freeze_panes='D2'; ws.column_dimensions['A'].width=2; ws.column_dimensions['D'].width=38; ws.column_dimensions['E'].width=23; ws.column_dimensions['F'].width=30; ws.auto_filter.ref=f'B1:{get_column_letter(len(COLUMNS)+1)}{len(df)+1}'
    for i,row in enumerate(df.itertuples(index=False,name=None),2):
        for j,value in enumerate(row,2):
            cell=ws.cell(i,j,cellval(value)); c=COLUMNS[j-2]
            if c in PERCENT: cell.number_format='0.00%;[Red]-0.00%'
            elif c in BIG: cell.number_format='#,##0;[Red]-#,##0'
            elif c in COLUMNS[6:]: cell.number_format='0.00;[Red]-0.00'
    # Keep a hidden English-schema copy for backwards-compatible re-imports.
    screener=wb.copy_worksheet(ws); screener.title='Screener'; screener.sheet_state='hidden'
    quality=wb.create_sheet('Coverage'); header(quality,['Field','Available','Missing','Coverage','Definition']); quality.column_dimensions['E'].width=90
    for c in COLUMNS[1:]: quality.append([c,int(df[c].notna().sum()),int(df[c].isna().sum()),float(df[c].notna().mean()) if len(df) else 0,DEFINITIONS.get(c,'Provider/listing data')]); quality.cell(quality.max_row,4).number_format='0.0%'
    specs=wb.create_sheet('Metadata'); header(specs,['Property','Value']); specs.column_dimensions['B'].width=100
    for k,v in meta.items(): specs.append([k,cellval(json.dumps(v,ensure_ascii=False) if isinstance(v,(dict,list)) else v)])
    specs.append(['Analysis','Samplewise complete cases; strict interior quantile trim; no imputation']); specs.append(['Source links','https://nasdaqtrader.com/Trader.aspx?id=SymbolDirDefs']); specs.append(['Source links','https://ranaroussi.github.io/yfinance/'])
    audit=wb.create_sheet('Collection audit'); ac=['Ticker','Yahoo Symbol','Exchange','price_ok','fund_ok','Price fetched at','Fundamental fetched at','Financial currency','Quote Type','Errors','Input Warning','Price source','Fundamental source','Fundamental mode','Fundamental latest session','Valuation basis','Price cache reused',*PRICE_AUDIT_FIELDS,'Fundamental reused','Fundamental age days','Shared checkpoint reused']; header(audit,ac); audit.column_dimensions['J'].width=65; audit.column_dimensions['K'].width=65; audit.column_dimensions['P'].width=65
    for row in original.reindex(columns=ac).itertuples(index=False,name=None): audit.append([cellval('; '.join(map(str,x)) if isinstance(x,list) else x) for x in row])
    for label,results in [('Clean single',clean[0]),('Clean pairs',clean[1]),('Raw single',raw[0]),('Raw pairs',raw[1])]:
        sheet=wb.create_sheet(label); cols=['Factor 1','Factor 2','Pearson r','R²','Adjusted R²','Incremental R²','Before','N','Intercept','Slope 1','Slope 2','Equation']; header(sheet,cols); sheet.column_dimensions['L'].width=90
        for f in results:
            sheet.append([f['factors'][0],f['factors'][1] if len(f['factors'])==2 else None,f.get('r'),f['r2'],f['adjusted_r2'],f.get('incremental_r2'),f['before'],f['n'],f['intercept'],f['slopes'][0],f['slopes'][1] if len(f['slopes'])==2 else None,formula(f)])
            for j in (4,5,6): sheet.cell(sheet.max_row,j).number_format='0.00%'
            for j in (9,10,11): sheet.cell(sheet.max_row,j).number_format='0.000000E+00'
    wb.save(path)
    check=load_workbook(path,read_only=True)
    try:
        sheet=check['Screener']; first=list(sheet.iter_rows(min_row=1,max_row=1,values_only=True))[0]
        assert sheet.max_row==len(df)+1; assert first[2]=='Ticker'; assert first[10]=='Change'
    finally: check.close()

def explorer_report(path,df,meta):
    rows=json.loads(df.reindex(columns=COLUMNS[1:]).to_json(orient='records',double_precision=15))
    data=json.dumps({'rows':rows,'columns':COLUMNS[1:],'factors':FACTORS,'percent':sorted(PERCENT),'meta':{'session':meta['session'],'mode':meta['mode'],'complete':bool(meta.get('complete')),'historical_note':meta.get('historical_note',''),'universe_basis':meta.get('universe_basis',''),**{k:v for k,v in meta.items() if k.startswith(('membership_','bulk_')) or k in ('universe_label','universe_retrieved_at','fast_mode_note','financial_cached_rows','incremental_price_rows','same_session_shared_rows')}}},ensure_ascii=False,allow_nan=False).replace('<','\\u003c')
    template=(ROOT/'explorer_template.html').read_text(encoding='utf-8')
    path.write_text(template.replace('__FACTORS_DATA__',data),encoding='utf-8')

def run_reports(original,meta,trim=.015,min_n=30,online_news=True,log=print):
    target=date.fromisoformat(meta['session'])
    completed=meta.get('collection_completed_at')
    stamp=datetime.fromisoformat(completed).astimezone(KST) if completed else datetime.now(KST)
    run_name=f'{target:%Y%m%d}_{stamp:%H%M%S_%f}'
    if meta.get('universe_scope') in INDEX_HOLDINGS or meta.get('universe_scope')=='nasdaq': run_name+='_'+meta['universe_scope']
    out=RESULTS/run_name
    out.mkdir(parents=True,exist_ok=False)
    df=prep(original); adf=analytic_frame(df,meta)
    log('Computing 29 factor correlations and up to 406 two-factor combinations…')
    clean=analyze(adf,trim,min_n,log); raw=analyze(adf,0,min_n,log); meta=dict(meta,trim_per_tail=trim,min_n=min_n,version=VERSION)
    excel=out/f'Factors_Data_{target}.xlsx'; corr=out/f'Factors_Correlation_{target}.html'; daily=out/f'Factors_Daily_{target}.html'; explorer=out/f'Factors_Explorer_{target}.html'
    export_workbook(excel,df,original,meta,clean,raw); log(f'Excel verified: {excel.name}')
    corr_report(corr,adf,meta,clean,raw,trim,min_n); log(f'Correlation report: {corr.name}')
    indices,news=market_info(target,log) if online_news else ([{'index':k,'price':None,'change':None} for k in INDEXES],[])
    daily_report(daily,adf,meta,clean,indices,news); log(f'Daily report: {daily.name}')
    explorer_report(explorer,df,meta); log(f'Interactive explorer: {explorer.name}')
    atomic_json(out/'manifest.json',{'metadata':meta,'files':[excel.name,corr.name,daily.name,explorer.name],'news':news,'indices':indices})
    return {'folder':str(out),'relative_folder':out.relative_to(RESULTS).as_posix(),'files':[p.name for p in (excel,corr,daily,explorer)],'metadata':meta,'single':len(clean[0]),'pairs':len(clean[1])}
