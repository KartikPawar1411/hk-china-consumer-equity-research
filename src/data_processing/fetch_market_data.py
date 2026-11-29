"""Refresh market data from Yahoo Finance (yfinance): daily closes, consensus snapshots, peer statements.

The committed files in data/raw/market/ were retrieved on 29-Nov-2026 (closing prices to 27-Nov-2026).
Re-running overwrites them with whatever Yahoo serves today, which changes the model inputs, so it only
writes when called with --refresh.

Usage:  python src/data_processing/fetch_market_data.py --refresh
"""
from __future__ import annotations

import json
import math
import sys
from pathlib import Path

import yfinance as yf

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / 'data' / 'raw' / 'market'
PRICE_TICKERS = ['1361.HK', '1368.HK', '2020.HK', '2298.HK', '2331.HK', '3998.HK', '6110.HK', 'AS', 'CNYHKD=X',
                 'EURCNY=X', 'PUM.DE', 'USDCNY=X', 'USDHKD=X', '^HSI']
COMPANIES = ['2020.HK', '2331.HK', '1368.HK', '1361.HK', '3998.HK', '6110.HK']
PEERS = COMPANIES[1:]
START, END = '2021-11-01', '2026-11-28'  # END is exclusive in yfinance
INFO_KEYS = ['shortName', 'currency', 'financialCurrency', 'marketCap', 'enterpriseValue', 'sharesOutstanding',
             'trailingEps', 'forwardEps', 'trailingPE', 'forwardPE', 'enterpriseToEbitda', 'ebitda', 'totalRevenue',
             'totalCash', 'totalDebt', 'beta', 'numberOfAnalystOpinions', 'targetMeanPrice', 'lastFiscalYearEnd',
             'mostRecentQuarter']


def clean(x):
    return None if isinstance(x, float) and math.isnan(x) else x


def main() -> None:
    if '--refresh' not in sys.argv:
        print(__doc__)
        return
    OUT.mkdir(parents=True, exist_ok=True)
    px = yf.download(PRICE_TICKERS, start=START, end=END, auto_adjust=False, progress=False)
    px['Close'].to_csv(OUT / 'daily_close_yahoo.csv')
    px['Adj Close'].to_csv(OUT / 'daily_adjclose_yahoo.csv')
    snap = {}
    for t in COMPANIES:
        tk = yf.Ticker(t)
        info = tk.info
        d = {k: clean(info.get(k)) for k in INFO_KEYS}
        d['eps_est'] = json.loads(tk.earnings_estimate.to_json()) if tk.earnings_estimate is not None else None
        d['rev_est'] = json.loads(tk.revenue_estimate.to_json()) if tk.revenue_estimate is not None else None
        snap[t] = d
        if t in PEERS:
            tk.income_stmt.to_csv(OUT / f'yahoo_is_{t}.csv')
            tk.balance_sheet.to_csv(OUT / f'yahoo_bs_{t}.csv')
    (OUT / 'yahoo_info_consensus.json').write_text(json.dumps(snap, indent=1), encoding='utf-8')
    print(f'refreshed {len(PRICE_TICKERS)} price series and {len(COMPANIES)} snapshots into {OUT}')


if __name__ == '__main__':
    main()
