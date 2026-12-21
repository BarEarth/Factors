"""Offline regression tests. Synthetic data never represents actual market conditions."""
import tempfile
import time
import threading
import json
import re
import unittest
from datetime import date, timedelta
from pathlib import Path
from unittest.mock import patch

import numpy as np
import pandas as pd
from openpyxl import load_workbook
import factors_engine as e
import factors_app as app


def synthetic(n=150):
    rng=np.random.default_rng(260707); b=rng.normal(1,0.3,n); m=rng.normal(0.08,0.3,n); y=-0.025*b+0.036*m+rng.normal(0,0.006,n)
    data={k:rng.normal(10,3,n) for k in e.FACTORS}; data.update({'Beta':b,'Perf Month':m,'Change':y,'Ticker':[f'T{i:04}' for i in range(n)],'Company':[f'Synthetic {i}' for i in range(n)],'Sector':np.where(np.arange(n)%2,'Tech','Health'),'Industry':'Synthetic','Country':'USA','No':range(1,n+1),'Dividend Yield':rng.random(n)*.04,'price_ok':True,'fund_ok':True})
    return pd.DataFrame(data)


class Tests(unittest.TestCase):
    def test_source_schema(self):
        self.assertEqual(len(e.COLUMNS),36); self.assertEqual(len(e.FACTORS),29)
        self.assertEqual(e.parse_num('35.89B'),35.89e9); self.assertAlmostEqual(e.parse_num('-1.92%'),-.0192); self.assertIsNone(e.parse_num('N/A'))
    def test_exact_regression(self):
        x=np.arange(30,dtype=float); df=pd.DataFrame({'Change':.05-.01*x,'Beta':x})
        f,_=e.fit(df,['Beta'],0,5); self.assertAlmostEqual(f['r'],-1); self.assertAlmostEqual(f['r2'],1); self.assertAlmostEqual(f['slopes'][0],-.01); self.assertAlmostEqual(f['intercept'],.05)
    def test_ties_and_missing(self):
        x=[0,0,0,1,2,3,4,5,9,9,9,None]; df=pd.DataFrame({'Change':range(len(x)),'Beta':x}); d,n=e.sample(df,['Change','Beta'],.1)
        self.assertEqual(n,11); self.assertTrue(all(d.Beta>0)); self.assertTrue(all(d.Beta<9)); self.assertEqual(len(d),5)
    def test_two_factor_and_scale(self):
        rng=np.random.default_rng(1); a=rng.random(100)*1e9; b=rng.random(100); y=.1+a*1e-12-b*.3; df=pd.DataFrame({'Change':y,'Revenue':a,'Beta':b}); f,_=e.fit(df,['Revenue','Beta'],0)
        self.assertAlmostEqual(f['r2'],1); self.assertAlmostEqual(f['slopes'][0],1e-12,places=16); self.assertAlmostEqual(f['slopes'][1],-.3); self.assertGreaterEqual(f['incremental_r2'],-1e-12)
    def test_session_resolution(self):
        actual=date(2026,12,18); today=date(2026,12,21); log=[]
        self.assertEqual(e.resolve_collection_session(None,actual,today,log.append),actual)
        self.assertEqual(e.resolve_collection_session(today,actual,today,log.append),actual)
        self.assertEqual(e.resolve_collection_session(date(2026,12,20),actual,today,log.append),actual)
        self.assertEqual(e.resolve_collection_session(actual,actual,today,log.append),actual)
        self.assertTrue(any('2026-12-18' in x for x in log))
        with self.assertRaisesRegex(ValueError,'Historical date'):
            e.resolve_collection_session(date(2026,12,17),actual,today,log.append)
        with self.assertRaisesRegex(ValueError,'Future date'):
            e.resolve_collection_session(date(2026,12,22),actual,today,log.append)
    def test_history_no_lookahead(self):
        target=date(2026,7,7); ds=[target-timedelta(days=i) for i in range(400,-2,-1)]; h=pd.DataFrame({'Close':np.arange(len(ds))+100.,'High':np.arange(len(ds))+102.,'Low':np.arange(len(ds))+98.,'Volume':100,'Dividends':.01},index=ds); m=e.close_history(h,target)
        self.assertEqual(m['Price'],500); self.assertAlmostEqual(m['Change'],500/499-1); self.assertAlmostEqual(m['Perf Week'],500/495-1); self.assertAlmostEqual(m['Dividend Yield'],365*.01/500); self.assertEqual(m['52W High'],502)
        with self.assertRaises(RuntimeError): e.close_history(h.loc[h.index<target],target)
    def test_collection_resume_on_rate_limit(self):
        target=date(2026,7,7); ds=[target-timedelta(days=i) for i in range(400,-1,-1)]; h=pd.DataFrame({'Close':np.arange(len(ds))+100.,'High':np.arange(len(ds))+102.,'Low':np.arange(len(ds))+98.,'Volume':100,'Dividends':0.},index=ds)
        universe={'retrieved_at':'test','sources':{},'rows':[{'Ticker':f'T{i}','Yahoo Symbol':f'T{i}','Company':f'Test {i}','Exchange':'NASDAQ'} for i in range(3)]}
        info={'sector':'Tech','quoteType':'EQUITY','currency':'USD','financialCurrency':'USD','sharesOutstanding':100,'trailingEps':4}
        class Provider:
            def __init__(self,s): self.s=s
            def get_info(self):
                if self.s=='T1': raise RuntimeError('429 rate limit')
                return info
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'latest_session',return_value=target),patch.object(e,'refresh_universe',return_value=universe),patch.object(e,'history',return_value=h) as hist,patch.object(e.yf,'Ticker',Provider):
            df,meta=e.collect(delay=.2,log=lambda x:None); self.assertEqual(meta['price_ok'],2); self.assertEqual(meta['fund_ok'],1); self.assertIn('rate limit',meta['paused_reason']); self.assertEqual(hist.call_count,2)
            class Restored:
                def __init__(self,s): pass
                def get_info(self): return info
            with patch.object(e.yf,'Ticker',Restored):
                df,meta=e.collect(delay=.2,log=lambda x:None); self.assertTrue(meta['complete']); self.assertEqual(meta['price_ok'],3); self.assertEqual(meta['fund_ok'],3); self.assertEqual(hist.call_count,3)
    def test_parallel_collection_and_checkpoint(self):
        target=date(2026,7,7); ds=[target-timedelta(days=i) for i in range(400,-1,-1)]; h=pd.DataFrame({'Close':np.arange(len(ds))+100.,'High':np.arange(len(ds))+102.,'Low':np.arange(len(ds))+98.,'Volume':100,'Dividends':0.},index=ds)
        universe={'retrieved_at':'test','sources':{},'rows':[{'Ticker':f'T{i}','Yahoo Symbol':f'T{i}','Company':f'Test {i}','Exchange':'NASDAQ'} for i in range(6)]}
        calls=[]; lock=threading.Lock()
        def history(*args):
            with lock: calls.append(time.monotonic())
            time.sleep(.35); return h
        class Provider:
            def __init__(self,s): self.s=s
            def get_info(self):
                with lock: calls.append(time.monotonic())
                time.sleep(.35); return {'sector':'Tech','quoteType':'EQUITY','currency':'USD','financialCurrency':'USD','sharesOutstanding':100,'trailingEps':4}
        durations=[]
        for workers in (1,3):
            with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'latest_session',return_value=target),patch.object(e,'refresh_universe',return_value=universe),patch.object(e,'history',history),patch.object(e.yf,'Ticker',Provider):
                calls.clear(); df,meta=e.collect(delay=.2,workers=workers,log=lambda x:None); durations.append(meta['elapsed_seconds']); self.assertTrue(meta['complete']); self.assertEqual(meta['provider_calls'],12); self.assertEqual(list(df.Ticker),[f'T{i}' for i in range(6)]); self.assertEqual(set(df['Price source']),{'Yahoo Finance'}); self.assertTrue(all(b-a>=.17 for a,b in zip(calls,calls[1:])))
                df,meta=e.collect(delay=.2,workers=workers,log=lambda x:None); self.assertEqual(meta['provider_calls'],0); self.assertEqual(meta['cache_hits'],6)
        print(f'Mocked 6-stock benchmark: serial={durations[0]:.3f}s; 3 workers={durations[1]:.3f}s; speedup={durations[0]/durations[1]:.2f}x')
    def test_parallel_rate_limit_stops_new_requests(self):
        target=date(2026,7,7); ds=[target-timedelta(days=i) for i in range(400,-1,-1)]; h=pd.DataFrame({'Close':np.arange(len(ds))+100.,'High':np.arange(len(ds))+102.,'Low':np.arange(len(ds))+98.,'Volume':100,'Dividends':0.},index=ds)
        universe={'retrieved_at':'test','sources':{},'rows':[{'Ticker':f'T{i}','Yahoo Symbol':f'T{i}','Company':f'Test {i}','Exchange':'NASDAQ'} for i in range(12)]}
        class Provider:
            def __init__(self,s): pass
            def get_info(self): raise RuntimeError('429 rate limit')
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'latest_session',return_value=target),patch.object(e,'refresh_universe',return_value=universe),patch.object(e,'history',return_value=h),patch.object(e.yf,'Ticker',Provider):
            df,meta=e.collect(delay=.2,workers=3,log=lambda x:None); self.assertFalse(meta['complete']); self.assertIn('rate limit',meta['paused_reason']); self.assertLess(meta['provider_calls'],12); self.assertGreaterEqual(meta['price_ok'],1)
    def test_currency_and_value(self):
        info={'returnOnAssets':.07,'sharesOutstanding':100,'trailingEps':2,'forwardEps':4,'bookValue':5,'currency':'USD','financialCurrency':'USD','totalRevenue':1000}
        r=e.fundamentals(info,20); self.assertEqual(r['ROI'],.07); self.assertEqual(r['Market Cap'],2000); self.assertEqual(r['P/E'],10); self.assertEqual(r['Forward P/E'],5); self.assertEqual(r['P/B'],4)
        info['financialCurrency']='EUR'; r=e.fundamentals(info,20); self.assertIsNone(r['EPS']); self.assertIsNone(r['Revenue']); self.assertIsNone(r['P/E'])
    def test_report_and_reimport(self):
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'RESULTS',Path(tmp)):
            frame=synthetic(); meta={'mode':'synthetic test','session':'2026-07-07','universe_count':len(frame),'selected_count':len(frame),'price_ok':len(frame),'fund_ok':len(frame),'created_at':e.now_iso(),'collection_completed_at':'2026-12-21T08:16:17.648645+00:00','complete':False,'source':'Synthetic test — NOT market data','paused_reason':''}
            result=e.run_reports(frame,meta,.015,30,False,lambda x:None); folder=Path(result['folder']); self.assertEqual(folder.parent,Path(tmp)); self.assertEqual(folder.name,'20260707_171617_648645'); self.assertEqual(result['relative_folder'],folder.name); self.assertEqual(result['single'],29); self.assertEqual(result['pairs'],406)
            legacy=Path(tmp)/'2026-07-07'/'20261221_171617_648645'; e.atomic_json(legacy/'manifest.json',e.read_json(folder/'manifest.json')); self.assertEqual({x['folder'] for x in app.previous_runs()},{folder.name,'2026-07-07/20261221_171617_648645'})
            files=result['files']; book=folder/files[0]; self.assertTrue(book.exists()); wb=load_workbook(book,read_only=True,data_only=True); ws=wb['Screener']; first,second=list(ws.iter_rows(min_row=1,max_row=2,values_only=True)); self.assertEqual(ws.max_row,151); self.assertEqual(first[2],'Ticker'); self.assertEqual(first[10],'Change'); self.assertAlmostEqual(second[10],frame.Change.iloc[0]); self.assertEqual(wb['Clean pairs'].max_row,407); wb.close()
            raw,meta2=e.load_excel(book); self.assertEqual(meta2['session'],'2026-07-07'); self.assertEqual(len(raw),150); self.assertAlmostEqual(raw.Change.iloc[0],frame.Change.iloc[0]);
            explorer=(folder/files[3]).read_text(encoding='utf-8'); payload=json.loads(re.search(r'<script id="payload" type="application/json">(.*?)</script>',explorer).group(1)); self.assertEqual(len(payload['rows']),150); self.assertEqual(len(payload['columns']),35); self.assertEqual(payload['meta']['session'],'2026-07-07'); self.assertNotIn('__FACTORS_DATA__',explorer)
            corr=(folder/files[1]).read_text(encoding='utf-8'); daily=(folder/files[2]).read_text(encoding='utf-8'); self.assertIn('data:image/png;base64,',corr); self.assertIn('406',corr); self.assertIn('Part 3',daily); self.assertIn('Synthetic test',daily); self.assertIn('미확보',daily)

if __name__=='__main__': unittest.main(verbosity=2)
