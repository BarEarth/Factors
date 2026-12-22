"""Factors local dashboard and CLI. No cloud server or account credentials required."""
from __future__ import annotations
import argparse
import json
import os
import threading
import time
import traceback
import urllib.parse
import webbrowser
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from uuid import uuid4

import factors_engine as engine

BASE = Path(__file__).resolve().parent
INPUTS = BASE / 'inputs'
LOG_DIR = BASE / 'logs'
LOCK = threading.RLock()
STOP = threading.Event()
STATE = {'version':engine.VERSION,'status':'idle','message':'Ready','current':0,'total':0,'ticker':'','logs':[],'result':None,'log_file':None}
RUN_LOG = None

def new_run_log():
    global RUN_LOG
    LOG_DIR.mkdir(exist_ok=True)
    RUN_LOG=LOG_DIR/f'run_{datetime.now().strftime("%Y%m%d_%H%M%S_%f")}.log'
    RUN_LOG.touch(exist_ok=False)
    STATE['log_file']=str(RUN_LOG.relative_to(BASE)) if RUN_LOG.is_relative_to(BASE) else RUN_LOG.name
    return RUN_LOG

def log(message):
    line=f'[{datetime.now().strftime("%Y-%m-%d %H:%M:%S")}] {message}'
    with LOCK:
        STATE['logs'].append(line)
        STATE['logs']=STATE['logs'][-600:]
        LOG_DIR.mkdir(exist_ok=True)
        with (LOG_DIR/'factors.log').open('a',encoding='utf-8') as f: f.write(line+'\n')
        if RUN_LOG is not None:
            with RUN_LOG.open('a',encoding='utf-8') as f: f.write(line+'\n')
    print(line,flush=True)

def progress(current,total,ticker,status):
    with LOCK:
        elapsed=max(0,time.monotonic()-STATE.get('started_monotonic',time.monotonic())); eta=round(elapsed*(total-current)/current) if current>=10 and current<total else None
        STATE.update(current=current,total=total,ticker=ticker,message=status,elapsed_seconds=round(elapsed),estimated_remaining_seconds=eta)

def execute(options):
    try:
        limit=options.get('limit',20)
        engine.select_universe([],limit)
        trim=float(options.get('trim',1.5))/100; min_n=int(options.get('min_n',10 if options['mode']=='live' and limit else 30)); target=date.fromisoformat(options['date']) if options.get('date') else None
        if not 0<=trim<.2 or min_n<5: raise ValueError('Invalid trim/minimum sample size')
        log(f'Factors v{engine.VERSION} | mode={options["mode"]} | limit={limit if limit else "ALL"} | min_n={min_n} | trim={trim:.2%} | log={STATE["log_file"]}')
        if options['mode']=='import':
            path=INPUTS/options['filename']; path=path.resolve(); path.relative_to(INPUTS.resolve())
            log(f'Import {path.name}'); original,meta=engine.load_excel(path,target)
        else:
            delay=float(options.get('delay',0.6)); workers=options.get('workers',3)
            log('Confirming most recent completed US trading session…'); original,meta=engine.collect(target,limit,delay,log,progress,STOP.is_set,workers=workers,historical_financials=options.get('historical_financials','latest'),universe_scope=options.get('universe','all'),collection_mode=options.get('collection_mode','fast'),financial_cache_days=options.get('financial_cache_days',7))
        if 'Change' not in original or original['Change'].notna().sum()==0: raise RuntimeError('No valid target-session changes; no misleading empty reports generated. Check log and resume/import.')
        with LOCK: STATE.update(message='Generating Excel and HTML reports',estimated_remaining_seconds=None)
        result=engine.run_reports(original,meta,trim,min_n,not options.get('offline',False),log)
        status='done' if meta.get('complete') or meta.get('collection_complete') or options['mode']=='import' else 'partial'
        message='Reports generated' if status=='done' else 'Partial reports; resume collection to improve coverage'
        if meta.get('historical'):
            if meta.get('historical_financials')=='latest':
                message=f'기준일 {meta["session"]} 시세 {meta["price_ok"]}/{meta["selected_count"]}, Yahoo 최신 재무 {meta["fund_ok"]}/{meta["selected_count"]}. 과거 시세와 현재 재무를 결합한 근사 분석입니다.'
            else: message=f'과거 거래일 {meta["session"]} 분석 완료: 시세 {meta["price_ok"]}/{meta["selected_count"]}, 당시 저장 재무 {meta["fund_ok"]}/{meta["selected_count"]}. 현재 재무정보는 소급하지 않았습니다.'
            coverage=meta.get('key_financial_coverage',{})
            if coverage: message+=' 핵심 지표: '+', '.join(f'{k} {coverage[k]}/{meta["selected_count"]}' for k in ('Beta','P/E','EPS','ROE','ROI') if k in coverage)
            if meta.get('paused_reason'): message+=' 수집이 중단되었습니다. 재개하면 미완료 종목을 수집합니다.'
        with LOCK: STATE.update(status=status,message=message,result=result)
        log('Saved results to '+result['folder'])
    except Exception as exc:
        log(f'ERROR: {exc}'); log(traceback.format_exc());
        with LOCK: STATE.update(status='error',message=str(exc))

def start_job(options):
    with LOCK:
        if STATE['status']=='running': return False
        if options.get('mode')=='live':
            engine.select_universe([],options.get('limit',20)); engine.validate_universe_scope(options.get('universe','all')); engine.validate_collection_mode(options.get('collection_mode','fast'),options.get('financial_cache_days',7))
        new_run_log(); STOP.clear(); STATE.update(status='running',message='Preparing',current=0,total=0,ticker='',logs=[],result=None,started_monotonic=time.monotonic(),elapsed_seconds=0,estimated_remaining_seconds=None)
        threading.Thread(target=execute,args=(options,),daemon=True).start()
        return True

def previous_runs():
    items=[]
    if engine.RESULTS.exists():
        for path in sorted([*engine.RESULTS.glob('*/manifest.json'), *engine.RESULTS.glob('*/*/manifest.json')],key=lambda p:p.stat().st_mtime,reverse=True):
            try:
                r=engine.read_json(path); items.append({'folder':str(path.parent.relative_to(engine.RESULTS)).replace('\\','/'),'files':r['files'],'metadata':r['metadata']})
            except Exception: pass
            if len(items)>=40: break
    return items

class Handler(BaseHTTPRequestHandler):
    def log_message(self,*args): pass
    def send_bytes(self,body,mime='application/json',status=200,filename=None):
        self.send_response(status); self.send_header('Content-Type',mime); self.send_header('Content-Length',str(len(body))); self.send_header('Cache-Control','no-store')
        if filename: self.send_header('Content-Disposition','attachment; filename="'+filename+'"')
        self.end_headers(); self.wfile.write(body)
    def reply(self,payload,status=200): self.send_bytes(json.dumps(payload,ensure_ascii=False,default=str).encode('utf-8'),status=status)
    def do_GET(self):
        p=urllib.parse.urlparse(self.path); q=urllib.parse.parse_qs(p.query)
        try:
            if p.path=='/': self.send_bytes((BASE/'Factors.html').read_bytes(),'text/html; charset=utf-8')
            elif p.path=='/api/state':
                with LOCK: payload=dict(STATE,logs=list(STATE['logs']))
                self.reply(payload)
            elif p.path=='/api/log':
                with LOCK:
                    current=RUN_LOG
                    if current is None:
                        candidates=sorted(LOG_DIR.glob('run_*.log'),key=lambda p:p.stat().st_mtime,reverse=True)
                        current=candidates[0] if candidates else LOG_DIR/'factors.log'
                    body=current.read_bytes() if current.is_file() else b''
                self.send_bytes(body,'text/plain; charset=utf-8',filename=current.name if q.get('download')==['1'] else None)
            elif p.path=='/api/runs': self.reply(previous_runs())
            elif p.path=='/report':
                path=(engine.RESULTS/q.get('path',[''])[0]).resolve(); path.relative_to(engine.RESULTS.resolve())
                if not path.is_file() or path.suffix not in ('.html','.xlsx','.json'): raise ValueError('Unknown output')
                typ='text/html; charset=utf-8' if path.suffix=='.html' else 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' if path.suffix=='.xlsx' else 'application/json'
                self.send_bytes(path.read_bytes(),typ,filename=path.name if path.suffix=='.xlsx' else None)
            else: self.reply({'error':'Not found'},404)
        except Exception as e: self.reply({'error':str(e)},400)
    def do_POST(self):
        try:
            # Local-only HTTP server; reject cross-origin mutations.
            origin=self.headers.get('Origin'); host=self.headers.get('Host')
            if origin and origin!=f'http://{host}': return self.reply({'error':'Origin rejected'},403)
            p=urllib.parse.urlparse(self.path); length=int(self.headers.get('Content-Length','0'))
            if length>70*1024*1024: return self.reply({'error':'File too large (70 MB max)'},413)
            if p.path=='/api/upload':
                name=Path(urllib.parse.unquote(self.headers.get('X-Filename',''))).name
                if Path(name).suffix.lower()!='.xlsx' or not name: raise ValueError('Only .xlsx supported')
                content=self.rfile.read(length)
                if not content.startswith(b'PK'): raise ValueError('Invalid XLSX container')
                INPUTS.mkdir(exist_ok=True); filename=uuid4().hex[:8]+'_'+name; (INPUTS/filename).write_bytes(content); return self.reply({'filename':filename})
            payload=json.loads(self.rfile.read(length) or b'{}')
            if p.path=='/api/start':
                if payload.get('mode') not in ('live','import'): raise ValueError('Invalid job mode')
                if not start_job(payload): return self.reply({'error':'A job is already running'},409)
                self.reply({'ok':True})
            elif p.path=='/api/stop': STOP.set(); self.reply({'ok':True})
            elif p.path=='/api/open-folder':
                folder=engine.RESULTS.resolve(); folder.mkdir(exist_ok=True)
                if os.name=='nt': os.startfile(str(folder))
                else: webbrowser.open(folder.as_uri())
                self.reply({'ok':True})
            else: self.reply({'error':'Not found'},404)
        except Exception as e: self.reply({'error':str(e)},400)

def main():
    parser=argparse.ArgumentParser(description='Factors')
    parser.add_argument('--collect',action='store_true'); parser.add_argument('--import-xlsx',type=Path); parser.add_argument('--date'); parser.add_argument('--limit',type=int,default=20,help='Number of stocks, 0 for all'); parser.add_argument('--universe',choices=tuple(engine.UNIVERSE_LABELS),default='all',help='Collection universe'); parser.add_argument('--collection-mode',choices=('fast','fresh'),default='fast'); parser.add_argument('--financial-cache-days',type=int,choices=range(1,15),default=7); parser.add_argument('--delay',type=float,default=0.6); parser.add_argument('--workers',type=int,default=3,choices=range(1,5)); parser.add_argument('--trim',type=float,default=1.5); parser.add_argument('--min-n',type=int,default=None); parser.add_argument('--historical-financials',choices=('latest','archived'),default='latest',help='For a past date: latest Yahoo snapshot (approximation) or exact-session archive only'); parser.add_argument('--offline-news',action='store_true'); parser.add_argument('--port',type=int,default=8786); parser.add_argument('--no-browser',action='store_true'); args=parser.parse_args()
    if args.collect or args.import_xlsx:
        new_run_log(); target=date.fromisoformat(args.date) if args.date else None
        min_n=args.min_n if args.min_n is not None else (10 if args.collect and args.limit else 30)
        try:
            log(f'Factors v{engine.VERSION} | CLI | min_n={min_n} | log={STATE["log_file"]}')
            if args.import_xlsx: original,meta=engine.load_excel(args.import_xlsx,target)
            else: original,meta=engine.collect(target,args.limit,args.delay,log,workers=args.workers,historical_financials=args.historical_financials,universe_scope=args.universe,collection_mode=args.collection_mode,financial_cache_days=args.financial_cache_days)
            if 'Change' not in original or original['Change'].notna().sum()==0: raise RuntimeError('No usable target-session price data.')
            print(json.dumps(engine.run_reports(original,meta,args.trim/100,min_n,not args.offline_news,log),ensure_ascii=False,indent=2)); return
        except Exception as exc:
            log(f'ERROR: {exc}'); log(traceback.format_exc()); raise
    server=None
    for port in range(args.port,args.port+20):
        try: server=ThreadingHTTPServer(('127.0.0.1',port),Handler); break
        except OSError: continue
    if not server: raise RuntimeError('No available local port')
    url=f'http://127.0.0.1:{server.server_port}/'; print(f'Factors v{engine.VERSION} — {url}',flush=True)
    if not args.no_browser: threading.Timer(.5,lambda:webbrowser.open(url)).start()
    try: server.serve_forever()
    except KeyboardInterrupt: pass
    finally: STOP.set(); server.server_close()

if __name__=='__main__': main()
