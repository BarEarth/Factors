# Factors v0.2.0 verification

Date: 2026-12-21 (KST)

- 11 offline regression tests passed (including full Excel/HTML report, session normalization, checkpoint resume, bounded parallel collection, rate-limit stop, and explorer payload).
- Python source compiled successfully; both embedded JavaScript scripts passed Node syntax checks.
- Synthetic 6-stock benchmark, 350 ms simulated provider latency per call, 0.2 s global minimum interval: serial 4.235 s, 3 workers 2.563 s (1.65x). This is **not** a live-market throughput measurement.
- Live SPY session verification attempted but the execution environment could not resolve Yahoo Finance's host. Real data coverage, provider limits, and full-universe timing still require testing on the user's PC.
- Source providers are unchanged: NASDAQ Trader symbol listings and Yahoo Finance. No SEC data or paid API is substituted into existing factors.
- Previous result folders in `results/YYYY-MM-DD/<run>` remain discoverable alongside the new flat folders. No existing results are migrated or deleted.

## Factors v0.2.1 local historical-session fix

Date: 2026-12-21 (KST)

- 14 offline regression tests passed; Python and both browser JavaScript scripts passed syntax checks.
- Historical dates resolve against observed SPY trading bars. Tests cover holiday normalization, exact-session archive reuse, rejection of a wrong-date archive record, historical price-only cache resume, current-listing fallback, and Excel/HTML report generation with missing financial fields.
- Historical collections do not request current Yahoo fundamentals. Historical cache is separate from the original session checkpoint. Missing historical financial data remains missing; point-in-time SEC fundamentals have not been implemented.
- Live historical data coverage and network throughput have not been measured by this local verification.

## Factors v0.2.2 validation

Date: 2026-12-22 (KST)

- 16 offline regression tests passed (14.145 s); Python and both browser JavaScript syntax checks passed. Tests verify historical latest-Yahoo mode, historical-price-only cache reuse, strict archive isolation, per-field coverage, positive provider PER fallback, and no positive PER for negative EPS.
- Live Yahoo Finance `get_info()` succeeded for AAPL and returned Beta, trailing P/E, trailing EPS, ROE, and ROA.
- Live historical-price/latest-fundamentals test: target session 2026-12-17, latest completed session 2026-12-21, 10 alphabetical listings. Prices 10/10 (existing historical price cache), Yahoo fundamental responses 10/10, 10 provider calls, 16.358 s. Beta 5/10, P/E 3/10, EPS 5/10, ROE 4/10, ROA proxy 5/10. This sample includes non-operating issuers and insufficient/negative earnings.
- Separate live representative sample: AAPL, MSFT, NVDA, AMZN, GOOGL, META, AVGO, AMD, JPM, XOM. 10/10 prices and Yahoo fundamental responses. Beta, P/E, EPS, ROE, ROA proxy, market cap, P/B, revenue, net income and forward P/E all 10/10; FCF 9/10; PEG 0/10. 19 provider calls, 22.284 s including date confirmation and one price-cache hit. This is a small test, not full-universe timing or completeness.
- Both 10-stock runs generated and reopened the Excel workbook with all nine required sheets and generated all three HTML reports (correlation, daily, explorer) using isolated temporary results/cache. The user’s existing 11 protected cache/results/log files were independently compared to pre-update SHA-256 hashes: all matched.
- Latest Yahoo financials are query-time snapshots, not exact 2026-12-17 fundamentals. The historical strict mode still uses exact-session archives only, and no SEC point-in-time reconstruction is claimed. Missing data and unsupported metrics remain missing rather than imputed.
- Final PEG follow-up: direct AAPL Yahoo response supplied `pegRatio=3.71` with `trailingPegRatio=None`. The final version uses the reported `pegRatio` as a field-labeled fallback, not a made-up calculation. **17/17 offline regression tests passed** (13.472 s). The repeated 10-stock representative live run obtained Beta, P/E, EPS, ROE, ROA proxy, market cap, P/B, revenue, net income, forward P/E and PEG all **10/10**, FCF 9/10, both price and financial response 10/10. 19 provider calls, 21.893 s. Excel with 9 sheets reopened successfully; three HTML reports generated; 29/29 untrimmed factors and 406/406 untrimmed pairs fit in this small illustrative sample. Real cross-sectional research requires a larger, unbiased sample.

## v0.2.3 verification (2026-12-23 KST)

- 20/20 offline regression tests passed (20.919 s), including ETF CSV parsing, share-class aliases, scope-specific selection, same-scope refresh fallback, checkpoint isolation, test resume and report metadata. Both frontend scripts passed Node syntax checks.
- Live Nasdaq Trader listing refresh: 5,994 eligible symbols; NASDAQ exchange 3,456. Live iShares holdings published 2026-12-21: IVV 503/504 matched (HOLX unmatched), IQQ 101/101 matched, IWM 1,961/1,973 matched (12 unmatched, logged). ETF holdings are index proxies, not official point-in-time constituents.
- Live Nasdaq 100 10-stock test, completed US session 2026-12-22: 10/10 price and financial responses; Beta, P/E, EPS, ROE, ROI (ROA proxy), P/B, market cap, revenue, net income, forward P/E, PEG all 10/10; FCF 9/10. Generated Excel and three HTML reports in an isolated temporary directory; raw fits 29/29 factors and 406/406 pairs. No full-index financial collection was performed.
- SHA-256 comparison: all 27 original files under results/cache/logs unchanged.

## v0.3.0 verification (2026-12-23 KST)

- 22 offline regression tests include fresh/fast collection, next-session incremental bars, cached raw valuation recalculation, cross-scope zero symbol requests, strict historical safeguards, split-triggered rebuild and stale fundamentals refresh. Frontend scripts passed Node syntax check.
- Live isolated 5-stock sample (AAPL, AMD, AMZN, MSFT, NVDA): first fast collection 10 symbol-level provider calls, 12.502 s; repeated in Nasdaq 100 scope using same-session cross-scope snapshots 0 symbol-level calls, 0.225 s, all 5/5 price and financial responses and core factor coverage. Session confirmation is separate and not included in symbol call count. Excel and three HTML reports generated.
- Live 2026-12-21 to 2026-12-22 incremental bars for AAPL and AMD: all calculated price fields matched fresh 410-day queries within relative tolerance 1e-6. Mocked next-session collection reduced per-symbol calls from 2 to 1, with fresh target price and cached raw fundamentals; split case triggered full rebuild.
- Full-universe speed was not measured; at 0.6 seconds per symbol-level request, one price query per 5,994 symbols takes at least about 60 minutes before additional refreshes and overhead.
- Final regression run: 22/22 passed (19.996 s). SHA-256 comparison found all 27 original results/cache/logs files unchanged.

## v0.3.1 verification (2026-12-24 KST)

- 25/25 offline regression tests passed (24.783 s final run). New tests cover real-shaped multi-page quote payloads, timestamp and currency validation, split signal, missing dividend field fallback, validated preceding closes, quote-chain isolation, fresh history bootstrapping and request reduction. Synthetic 5-symbol next session: 2 shared requests (calendar and quote page) plus 1 individual history fallback; 4 direct quotes, 5/5 fundamentals reused.
- Live Yahoo yfinance 1.9.0, completed US session 2026-12-23: Nasdaq Trader 5,990 eligible symbols, Yahoo screener returned matching quotes for 5,950 (99.33%) and passed direct field validation for 5,678 (94.79%) in 30 requests, 17.65 seconds with 0.6 s spacing. This excludes listing/market session confirmation, required local historical checks, individual fallback and fundamentals.
- Live 5-symbol sample (A, AA, AAPL, AMD, AMZN), 2 quote pages in 0.47 seconds without pacing for this small isolated test. Verified previous daily history for 4 symbols and compared against fresh full target histories: price, changes, 5/21/63/126/252 trading-session returns, YTD and 52W high/low matched within tolerance; all four quoted volume values differed from final daily bars; AAPL trailing dividend yield differed slightly (0.30955% vs 0.31247%). AA lacked a required historical bar; individual fallback remains necessary. No full 35-field universe completion time measured.
- Quote results and close chain are separate from existing historical caches; no fabricated daily dividend events. Both HTML scripts and Python modules checked for syntax.
