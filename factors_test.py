"""Offline regression tests. Synthetic data never represents actual market conditions."""
import tempfile
import time
import threading
import json
import re
import unittest
from datetime import date, datetime, timedelta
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
    @staticmethod
    def _quote(symbol,target,close,prev):
        return {'symbol':symbol,'quoteType':'EQUITY','currency':'USD','marketState':'POSTPOST','regularMarketTime':datetime(target.year,target.month,target.day,16,0,tzinfo=e.NY).timestamp(),'regularMarketPrice':close,'regularMarketPreviousClose':prev,'regularMarketChangePercent':(close/prev-1)*100,'regularMarketVolume':100,'fiftyTwoWeekHigh':200.,'fiftyTwoWeekLow':1.,'trailingAnnualDividendRate':0.,'fiftyTwoWeekChangePercent':10.,'corporateActions':[]}
    def test_bulk_quote_pages(self):
        with patch.object(e,'BULK_PAGE_SIZE',2),patch.object(e.yf,'screen',side_effect=[{'quotes':[{'symbol':'AAA'},{'symbol':'OTHER'}],'total':4},{'quotes':[{'symbol':'BBB'},{'symbol':'CCC'}],'total':4}]) as screen:
            quoted,pages=e.bulk_quotes({'AAA','BBB','CCC'},lambda fn:fn(),lambda s:None)
            self.assertEqual(set(quoted),{'AAA','BBB','CCC'}); self.assertEqual(pages,2); self.assertEqual([c.kwargs['offset'] for c in screen.call_args_list],[0,2])
    def test_bulk_validation_chain_and_isolation(self):
        base_date=date(2026,12,17); target=base_date+timedelta(days=1); third=target+timedelta(days=1)
        dates=[base_date-timedelta(days=x) for x in range(410,-1,-1)]; close=np.linspace(70.,100.,len(dates)); h=pd.DataFrame({'Close':close,'High':close+1,'Low':close-1,'Volume':100.,'Dividends':0.,'Stock Splits':0.},index=dates)
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)):
            ts=e.now_iso(); e.fast_write('AAA','prices',dict(e.encode_history(h),full_refresh_at=ts,fetched_at=ts,split_detected=False)); path=e.fast_path('AAA','prices'); original=path.read_bytes(); q=self._quote('AAA',target,101.,100.)
            for bad in [dict(q,marketState='REGULAR'),dict(q,regularMarketTime=0),dict(q,currency='EUR'),dict(q,trailingAnnualDividendRate=None),dict(q,regularMarketPreviousClose=99.),dict(q,corporateActions=[{'header':'Stock Split'}])]:
                self.assertIsNone(e.quote_price_snapshot('AAA',bad,target,[base_date,target],lambda s:None))
            result=e.quote_price_snapshot('AAA',q,target,[base_date,target],lambda s:None); self.assertAlmostEqual(result['Perf Week'],101./close[-5]-1); self.assertEqual(result['Dividend Yield'],0.); self.assertEqual(result['52W High'],200.); self.assertEqual(result['Quote chain sessions'],1); self.assertEqual(path.read_bytes(),original)
            self.assertIsNone(e.quote_price_snapshot('AAA',self._quote('AAA',third,102.,99.),third,[base_date,target,third],lambda s:None))
            result=e.quote_price_snapshot('AAA',self._quote('AAA',third,102.,101.),third,[base_date,target,third],lambda s:None); self.assertEqual(result['Quote chain sessions'],2); self.assertAlmostEqual(result['Change'],102./101.-1); self.assertEqual(path.read_bytes(),original)
    def test_bulk_collect_request_reduction_and_fallback(self):
        first=date(2026,12,17); second=first+timedelta(days=1); symbols=['AAA','BBB','CCC','DDD','EEE']; rows=[{'Ticker':x,'Yahoo Symbol':x,'Company':x,'Exchange':'NASDAQ'} for x in symbols]; listing={'retrieved_at':'test','sources':{},'rows':rows}
        def hist(symbol,start,end):
            ds=[start+timedelta(days=i) for i in range((end-start).days)]; vals=[100+(d-first).days*.1 for d in ds]
            return pd.DataFrame({'Close':vals,'High':np.array(vals)+2,'Low':np.array(vals)-2,'Volume':100.,'Dividends':0.,'Stock Splits':0.},index=ds)
        class Provider:
            def get_info(self): return {'beta':1.2,'trailingEps':2.,'sharesOutstanding':100.,'quoteType':'EQUITY'}
        quotes=[self._quote(x,second,100.1,100.) for x in symbols]
        quotes[-1]['trailingAnnualDividendRate']=None  # must use exact history for missing dividend data
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'latest_session',return_value=first) as session,patch.object(e,'history',side_effect=hist) as hp,patch.object(e.yf,'Ticker',return_value=Provider()) as vendor,patch.object(e.yf,'screen',return_value={'quotes':quotes,'total':5}) as screen:
            e.atomic_json(Path(tmp)/'latest_universe.json',listing)
            _,m=e.collect(delay=.2,refresh=False,workers=3,collection_mode='bulk',log=lambda s:None); self.assertEqual(m['provider_calls'],10); self.assertEqual(screen.call_count,0)
            session.return_value=second; df,m=e.collect(delay=.2,refresh=False,workers=3,collection_mode='bulk',log=lambda s:None)
            self.assertEqual(m['provider_calls'],3); self.assertEqual(m['bulk_quote_pages'],1); self.assertEqual(m['bulk_direct_rows'],4); self.assertEqual(m['bulk_history_fallback_rows'],1); self.assertEqual(m['fund_ok'],5); self.assertEqual(vendor.call_count,5)
            for _,row in df.iterrows(): self.assertAlmostEqual(row['P/E'],100.1/2)
            self.assertTrue((Path(tmp)/'bulk_live_v031'/str(second)/'checkpoint.jsonl').is_file());self.assertFalse((Path(tmp)/str(second)/'checkpoint.jsonl').exists())
            _,m=e.collect(delay=.2,refresh=False,workers=3,collection_mode='bulk',log=lambda s:None);self.assertEqual(m['provider_calls'],0);self.assertEqual(m['cache_hits'],5)
    def test_fast_incremental_financial_cache_and_cross_scope(self):
        first=date(2026,12,17); second=first+timedelta(days=1); third=second+timedelta(days=1)
        rows=[{'Ticker':'AAPL','Yahoo Symbol':'AAPL','Company':'Apple','Exchange':'NASDAQ'}]
        listing={'retrieved_at':'test','sources':{},'rows':rows}
        def hist(symbol,start,end):
            ds=[start+timedelta(days=i) for i in range((end-start).days)]; vals=[100+(d-first).days*.1+50 for d in ds]
            return pd.DataFrame({'Close':vals,'High':np.array(vals)+2,'Low':np.array(vals)-2,'Volume':100.,'Dividends':0.,'Stock Splits':0.},index=ds)
        class Provider:
            def get_info(self): return {'beta':1.2,'trailingEps':2.,'forwardEps':3.,'bookValue':10.,'sharesOutstanding':100.,'quoteType':'EQUITY'}
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'latest_session',return_value=first) as session,patch.object(e,'history',side_effect=hist) as hp,patch.object(e.yf,'Ticker',return_value=Provider()) as vendor:
            e.atomic_json(Path(tmp)/'latest_universe.json',listing)
            a,m=e.collect(delay=.2,refresh=False,collection_mode='fast',log=lambda s:None); self.assertEqual(m['provider_calls'],2); self.assertEqual(vendor.call_count,1)
            session.return_value=second; b,m=e.collect(delay=.2,refresh=False,collection_mode='fast',log=lambda s:None)
            self.assertEqual(m['provider_calls'],1); self.assertEqual(m['incremental_price_rows'],1); self.assertEqual(m['financial_cached_rows'],1); self.assertEqual(vendor.call_count,1); self.assertEqual(b['Fundamental fetched at'].iloc[0],a['Fundamental fetched at'].iloc[0]); self.assertAlmostEqual(b['P/E'].iloc[0],b['Price'].iloc[0]/2); self.assertAlmostEqual(b['Market Cap'].iloc[0],b['Price'].iloc[0]*100); self.assertEqual(hp.call_args.args[1],first-timedelta(days=14))
            expected=e.close_history(hist('AAPL',second-timedelta(days=410),second+timedelta(days=1)),second)
            for k,v in expected.items(): self.assertAlmostEqual(b[k].iloc[0],v)
            root=e.universe_root('nasdaq100'); e.atomic_json(root/'latest_universe.json',dict(listing,universe_scope='nasdaq100'))
            c,m=e.collect(delay=.2,refresh=False,collection_mode='fast',universe_scope='nasdaq100',log=lambda s:None); self.assertEqual(m['provider_calls'],0); self.assertEqual(m['same_session_shared_rows'],1); self.assertTrue(c['Fundamental reused'].iloc[0]); self.assertEqual(c['Fundamental latest session'].iloc[0],str(first))
            # Earlier-day cached inputs cannot become an exact-session historical archive.
            session.return_value=third; d,m=e.collect(second,delay=.2,refresh=False,historical_financials='archived',log=lambda s:None); self.assertEqual(m['fund_ok'],0); self.assertEqual(m['price_ok'],1)
            session.return_value=second; f,m=e.collect(delay=.2,refresh=False,collection_mode='fresh',log=lambda s:None); self.assertEqual(m['provider_calls'],1); self.assertFalse(f['Fundamental reused'].iloc[0]); self.assertEqual(vendor.call_count,2)
    def test_fast_split_rebuild_and_stale_financial(self):
        target=date(2026,12,17); next_day=target+timedelta(days=1)
        def bars(start,end,adjusted=False):
            ds=[start+timedelta(days=i) for i in range((end-start).days)]; v=50. if adjusted else 100.
            return pd.DataFrame({'Close':v,'High':v+2,'Low':v-2,'Volume':100.,'Dividends':0.,'Stock Splits':[2. if adjusted and d==next_day else 0. for d in ds]},index=ds)
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'history',side_effect=lambda symbol,start,end:bars(start,end,end>next_day)) as hp:
            _,m=e.cached_price_history('AAPL',target,lambda fn:fn()); self.assertEqual(m['Price history mode'],'full')
            h,m=e.cached_price_history('AAPL',next_day,lambda fn:fn()); self.assertEqual(hp.call_count,3); self.assertTrue(m['Price history split detected']); self.assertIn('rebuild',m['Price history mode']); self.assertEqual(h.Close.iloc[0],50.)
            e.fast_write('AAPL','financial',{'info':{'beta':1.},'fetched_at':'1999-01-01T00:00:00+00:00','session':'1999-01-01'})
            with patch.object(e.yf,'Ticker') as vendor:
                vendor.return_value.get_info.return_value={'beta':2.}; p,mode=e.financial_snapshot('AAPL',next_day,7,lambda fn:fn()); self.assertEqual(mode,'fresh'); self.assertEqual(p['info']['beta'],2.)
    def test_index_holdings_parser(self):
        raw='Fund Holdings as of,"Dec 21, 2026"\n\nTicker,Name,Asset Class\nAAPL,Apple,Equity\nBRK B,Berkshire,Equity\nBRK.B,Duplicate,Equity\nUSD,Cash,Cash\nESZ6,Futures,Futures\n-,Invalid,Equity\n'
        self.assertEqual(e.parse_index_holdings(raw,2,3),({'AAPL','BRK-B'},'2026-12-21'))
        with self.assertRaises(RuntimeError): e.parse_index_holdings(raw,3,5)
        with self.assertRaises(RuntimeError): e.parse_index_holdings(raw.replace('Dec 21, 2026','unknown'),2,3)
        with self.assertRaises(ValueError): e.validate_universe_scope('../logs')
    def test_scope_selection_cache_and_fallback(self):
        from types import SimpleNamespace
        listing={'retrieved_at':'test','sources':{},'rows':[{'Ticker':'AAPL','Yahoo Symbol':'AAPL','Company':'Apple','Exchange':'NASDAQ'},{'Ticker':'BRK.B','Yahoo Symbol':'BRK-B','Company':'Berkshire','Exchange':'N'},{'Ticker':'OTHER','Yahoo Symbol':'OTHER','Company':'Other','Exchange':'NASDAQ'}]}
        raw='Fund Holdings as of,"Dec 21, 2026"\nTicker,Name,Asset Class\nAAPL,Apple,Equity\nBRK B,Berkshire,Equity\nUSD,Cash,Cash\n'
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'refresh_universe',return_value=listing),patch.dict(e.INDEX_HOLDINGS,{'sp500':('IVV','test',2,3)}),patch.object(e,'http_get',return_value=SimpleNamespace(text=raw)) as get:
            original=Path(tmp)/'latest_universe.json'; e.atomic_json(original,listing); before=original.read_bytes()
            u=e.refresh_scoped_universe('sp500',lambda s:None); self.assertEqual([r['Ticker'] for r in u['rows']],['AAPL','BRK.B']); self.assertEqual(u['membership_as_of'],'2026-12-21'); self.assertEqual(original.read_bytes(),before)
            get.side_effect=RuntimeError('network unavailable'); u=e.refresh_scoped_universe('sp500',lambda s:None); self.assertTrue(u['membership_cached']); self.assertEqual(len(u['rows']),2)
            with self.assertRaisesRegex(RuntimeError,'no validated scope cache'): e.refresh_scoped_universe('nasdaq100',lambda s:None)
    def test_scoped_collection_isolation(self):
        target=date(2026,12,18); h=pd.DataFrame({'Close':[100.,102.]},index=[target-timedelta(days=1),target]); listing={'Ticker':'AAPL','Yahoo Symbol':'AAPL','Company':'Apple','Exchange':'NASDAQ'}
        class Provider:
            def get_info(self): return {'beta':1.2,'trailingEps':2.0,'quoteType':'EQUITY'}
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'latest_session',return_value=target),patch.object(e,'history',return_value=h),patch.object(e.yf,'Ticker',return_value=Provider()):
            base={'retrieved_at':'test','sources':{},'rows':[listing]}; allpath=Path(tmp)/str(target)/'universe.json'; e.atomic_json(allpath,base); before=allpath.read_bytes()
            for scope in ('sp500','nasdaq100','russell2000','nasdaq'):
                root=e.universe_root(scope); e.atomic_json(root/'latest_universe.json',dict(base,universe_scope=scope,membership_source='test',membership_as_of='2026-12-17',membership_note='ETF proxy',membership_raw_count=1,membership_matched_count=1))
                df,meta=e.collect(target,delay=.2,refresh=False,log=lambda s:None,universe_scope=scope)
                self.assertEqual(meta['universe_scope'],scope); self.assertEqual(len(df),1); self.assertEqual(meta['fund_ok'],1); self.assertTrue((root/str(target)/'checkpoint.jsonl').exists()); self.assertIn('다릅니다',meta['membership_note']); self.assertIn(e.esc(e.UNIVERSE_LABELS[scope]),e.report_meta(meta))
                self.assertEqual(e.collect(target,delay=.2,refresh=False,log=lambda s:None,universe_scope=scope)[1]['cache_hits'],1)
            self.assertEqual(allpath.read_bytes(),before); self.assertFalse((allpath.parent/'checkpoint.jsonl').exists())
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
        with patch.object(e,'history',return_value=pd.DataFrame({'Close':[10,11]},index=[date(2026,12,16),date(2026,12,17)])) as hist:
            self.assertEqual(e.resolve_collection_session(date(2026,12,17),actual,today,log.append),date(2026,12,17))
            self.assertEqual(hist.call_args.args[2],date(2026,12,18))
        with patch.object(e,'history',return_value=pd.DataFrame({'Close':[10]},index=[date(2026,12,11)])):
            self.assertEqual(e.resolve_collection_session(date(2026,12,13),actual,today,log.append),date(2026,12,11))
        with self.assertRaisesRegex(ValueError,'Future date'):
            e.resolve_collection_session(date(2026,12,22),actual,today,log.append)
    def test_history_no_lookahead(self):
        target=date(2026,7,7); ds=[target-timedelta(days=i) for i in range(400,-2,-1)]; h=pd.DataFrame({'Close':np.arange(len(ds))+100.,'High':np.arange(len(ds))+102.,'Low':np.arange(len(ds))+98.,'Volume':100,'Dividends':.01},index=ds); m=e.close_history(h,target)
        self.assertEqual(m['Price'],500); self.assertAlmostEqual(m['Change'],500/499-1); self.assertAlmostEqual(m['Perf Week'],500/495-1); self.assertAlmostEqual(m['Dividend Yield'],365*.01/500); self.assertEqual(m['52W High'],502)
        with self.assertRaises(RuntimeError): e.close_history(h.loc[h.index<target],target)
    def test_historical_prices_and_exact_archive(self):
        target=date(2026,12,17); actual=date(2026,12,18)
        ds=[target-timedelta(days=i) for i in range(400,-1,-1)]
        h=pd.DataFrame({'Close':np.arange(len(ds))+100.,'High':np.arange(len(ds))+102.,'Low':np.arange(len(ds))+98.,'Volume':100,'Dividends':0.},index=ds)
        universe={'retrieved_at':'test','sources':{},'rows':[{'Ticker':f'T{i}','Yahoo Symbol':f'T{i}','Company':f'Test {i}','Exchange':'NASDAQ'} for i in range(3)]}
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'latest_session',return_value=actual),patch.object(e,'history',return_value=h) as hist,patch.object(e.yf,'Ticker',side_effect=AssertionError('Current fundamentals must not be queried')) as vendor:
            archive=Path(tmp)/str(target); e.atomic_json(archive/'universe.json',universe)
            db=archive/'checkpoint.jsonl'; archived={**universe['rows'][0],**e.close_history(h,target),'Target Date':str(target),'price_ok':True,'fund_ok':True,'EPS':2.,'Fundamental source':'Yahoo Finance'}
            wrong={**archived,'Ticker':'T2','Yahoo Symbol':'T2','Target Date':str(actual),'EPS':999.}
            db.write_text(json.dumps(archived)+'\n'+json.dumps(wrong)+'\n',encoding='utf-8'); before=db.read_bytes()
            df,meta=e.collect(target,delay=.2,workers=2,log=lambda x:None,historical_financials='archived')
            self.assertTrue(meta['historical']); self.assertEqual(meta['session'],str(target)); self.assertTrue(meta['price_complete']); self.assertFalse(meta['complete']); self.assertEqual(meta['fund_ok'],1); self.assertEqual(meta['price_ok'],3)
            self.assertEqual(df.loc[df.Ticker=='T0','EPS'].iloc[0],2.); self.assertTrue(df.loc[df.Ticker!='T0','EPS'].isna().all()); self.assertEqual(db.read_bytes(),before)
            self.assertTrue((Path(tmp)/'historical_prices'/str(target)/'checkpoint.jsonl').is_file()); self.assertEqual(hist.call_count,3)
            df,meta=e.collect(target,delay=.2,workers=2,log=lambda x:None,historical_financials='archived'); self.assertEqual(hist.call_count,4); self.assertEqual(meta['cache_hits'],3); vendor.assert_not_called()
    def test_historical_current_universe_without_archive(self):
        target=date(2026,12,17); actual=date(2026,12,18); h=pd.DataFrame({'Close':[100.,101.]},index=[target-timedelta(days=1),target])
        universe={'retrieved_at':'test','sources':{},'rows':[{'Ticker':'T0','Yahoo Symbol':'T0','Company':'Test','Exchange':'NASDAQ'}]}
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'latest_session',return_value=actual),patch.object(e,'history',return_value=h),patch.object(e.yf,'Ticker',side_effect=AssertionError('No historical quote snapshot')):
            e.atomic_json(Path(tmp)/'latest_universe.json',universe)
            df,meta=e.collect(target,delay=.2,log=lambda x:None,historical_financials='archived'); self.assertIn('survivorship bias',meta['universe_basis']); self.assertEqual(meta['fund_ok'],0); self.assertEqual(meta['price_ok'],1); self.assertFalse(meta['complete']); self.assertTrue(df['Change'].notna().all())
    def test_historical_yahoo_latest_reuses_price_only(self):
        target=date(2026,12,17); actual=date(2026,12,18); h=pd.DataFrame({'Close':[100.,102.]},index=[target-timedelta(days=1),target])
        listing={'Ticker':'T0','Yahoo Symbol':'T0','Company':'Test','Exchange':'NASDAQ'}; universe={'retrieved_at':'test','sources':{},'rows':[listing],'historical_universe_basis':'current listing proxy'}
        info={'quoteType':'EQUITY','currency':'USD','financialCurrency':'USD','beta':1.35,'trailingEps':4,'returnOnEquity':.21,'returnOnAssets':.12,'sharesOutstanding':100,'totalRevenue':500,'netIncomeToCommon':50,'freeCashflow':20}
        class Provider:
            def __init__(self,s): self.s=s
            def get_info(self): return info
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'CACHE',Path(tmp)),patch.object(e,'latest_session',return_value=actual),patch.object(e,'history',return_value=h) as hist,patch.object(e.yf,'Ticker',Provider):
            price_session=Path(tmp)/'historical_prices'/str(target); e.atomic_json(price_session/'universe.json',universe); prior={**listing,**e.close_history(h,target),'Target Date':str(target),'price_ok':True,'fund_ok':False,'EPS':999.,'Price source':'Yahoo Finance'}
            cp=price_session/'checkpoint.jsonl'; cp.write_text(json.dumps(prior)+'\n',encoding='utf-8'); before=cp.read_bytes()
            df,meta=e.collect(target,delay=.2,log=lambda x:None)
            row=df.iloc[0]; self.assertEqual(row['Beta'],1.35); self.assertAlmostEqual(row['P/E'],25.5); self.assertEqual(row['EPS'],4); self.assertEqual(row['ROE'],.21); self.assertEqual(row['ROI'],.12); self.assertEqual(row['Price'],102.); self.assertTrue(row['Price cache reused']); self.assertIn('latest snapshot',row['Fundamental source']); self.assertTrue(row['Fundamental fetched at'])
            self.assertEqual(meta['historical_financials'],'latest'); self.assertFalse(meta['complete']); self.assertTrue(meta['collection_complete']); self.assertEqual(meta['provider_calls'],1); self.assertEqual(meta['key_financial_coverage']['Beta'],1); self.assertEqual(meta['key_financial_coverage']['P/E'],1); self.assertEqual(cp.read_bytes(),before); self.assertEqual(hist.call_count,1)
            self.assertTrue((Path(tmp)/'historical_latest'/str(target)/str(actual)/'checkpoint.jsonl').exists())
            df,meta=e.collect(target,delay=.2,log=lambda x:None); self.assertEqual(meta['provider_calls'],0); self.assertEqual(meta['cache_hits'],1)
    def test_yahoo_vendor_per_fallback_and_negative_eps(self):
        r=e.fundamentals({'currency':'USD','financialCurrency':'USD','trailingPE':18.,'forwardPE':16.,'marketCap':1000.,'beta':.8,'returnOnEquity':.3,'returnOnAssets':.1},100.)
        self.assertEqual(r['P/E'],18.); self.assertEqual(r['Forward P/E'],16.); self.assertEqual(r['Market Cap'],1000.); self.assertIn('Yahoo snapshot trailingPE',r['Valuation basis']); self.assertEqual(r['Beta'],.8); self.assertEqual(r['ROE'],.3); self.assertEqual(r['ROI'],.1)
        r=e.fundamentals({'currency':'USD','financialCurrency':'USD','trailingEps':-1.,'trailingPE':18.},100.); self.assertIsNone(r['P/E'])
    def test_yahoo_peg_fallback(self):
        r=e.fundamentals({'trailingPegRatio':None,'pegRatio':3.71},100.)
        self.assertEqual(r['PEG'],3.71); self.assertIn('provider methodology',r['Valuation basis'])
        r=e.fundamentals({'trailingPegRatio':2.2,'pegRatio':3.71},100.)
        self.assertEqual(r['PEG'],2.2); self.assertIn('Yahoo snapshot trailingPegRatio',r['Valuation basis'])
        self.assertIsNone(e.fundamentals({},100.)['PEG'])
    def test_historical_price_only_reports(self):
        with tempfile.TemporaryDirectory() as tmp,patch.object(e,'RESULTS',Path(tmp)):
            frame=pd.DataFrame({'Ticker':[f'T{i}' for i in range(8)],'Company':['Test']*8,'Price':np.arange(8)+10.,'Change':np.arange(8)*.001,'price_ok':True,'fund_ok':False})
            meta={'mode':'historical reconstruction','historical':True,'historical_note':'저장 재무 없음','universe_basis':'current listing proxy','session':'2026-12-17','universe_count':8,'selected_count':8,'price_ok':8,'fund_ok':0,'created_at':e.now_iso(),'complete':False,'source':'synthetic test','paused_reason':''}
            result=e.run_reports(frame,meta,0,5,False,lambda x:None); folder=Path(result['folder'])
            wb=load_workbook(folder/result['files'][0],read_only=True,data_only=True); rows=list(wb['Screener'].iter_rows(values_only=True)); header=list(rows[0]); self.assertIsNone(rows[1][header.index('EPS')]); self.assertEqual(rows[1][header.index('Price')],10); wb.close()
            report=(folder/result['files'][1]).read_text(encoding='utf-8'); self.assertIn('저장 재무 없음',report)
            explorer=(folder/result['files'][3]).read_text(encoding='utf-8'); payload=json.loads(re.search(r'<script id="payload" type="application/json">(.*?)</script>',explorer).group(1)); self.assertIsNone(payload['rows'][0]['EPS']); self.assertEqual(payload['meta']['historical_note'],'저장 재무 없음')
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
