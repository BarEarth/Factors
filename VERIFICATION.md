# Factors v0.2.0 verification

Date: 2026-12-21 (KST)

- 11 offline regression tests passed (including full Excel/HTML report, session normalization, checkpoint resume, bounded parallel collection, rate-limit stop, and explorer payload).
- Python source compiled successfully; both embedded JavaScript scripts passed Node syntax checks.
- Synthetic 6-stock benchmark, 350 ms simulated provider latency per call, 0.2 s global minimum interval: serial 4.235 s, 3 workers 2.563 s (1.65x). This is **not** a live-market throughput measurement.
- Live SPY session verification attempted but the execution environment could not resolve Yahoo Finance's host. Real data coverage, provider limits, and full-universe timing still require testing on the user's PC.
- Source providers are unchanged: NASDAQ Trader symbol listings and Yahoo Finance. No SEC data or paid API is substituted into existing factors.
- Previous result folders in `results/YYYY-MM-DD/<run>` remain discoverable alongside the new flat folders. No existing results are migrated or deleted.
