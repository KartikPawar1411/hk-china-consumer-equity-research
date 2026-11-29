"""Export the model's key outputs to CSV (data/processed/outputs/) for review without Excel.

Valuation logic lives in the workbook (Trading Comparables, DCF, Valuation Summary sheets); this script only
reads the recalculated results.  Usage:  python src/valuation/export_outputs.py
"""
from __future__ import annotations

import csv
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'reporting'))
import model_data as m  # noqa: E402

OUT = m.ROOT / 'data' / 'processed' / 'outputs'
YEARS = list(range(2021, 2032))


def write(name, header, rows):
    OUT.mkdir(parents=True, exist_ok=True)
    with (OUT / name).open('w', newline='', encoding='utf-8') as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


def main():
    lines = [('IS', 'revenue'), ('IS', 'rev_anta'), ('IS', 'rev_fila'), ('IS', 'rev_oth'), ('IS', 'rev_g'),
             ('IS', 'gross_profit'), ('IS', 'gm'), ('IS', 'op'), ('IS', 'opm'), ('IS', 'ebitda'), ('IS', 'pbt'),
             ('IS', 'attrib'), ('IS', 'adj_attrib'), ('IS', 'eps_basic'), ('IS', 'eps_dil'), ('IS', 'eps_adj'),
             ('IS', 'dps_hkd'), ('CF', 'ocf'), ('CF', 'capex'), ('CF', 'fcf'), ('CF', 'net_cash')]
    write('forecast_summary.csv', ['sheet', 'line'] + [f"FY{y}{'A' if y <= 2025 else 'E'}" for y in YEARS],
          [[s, k] + [m.series(s, k)[y] for y in YEARS] for s, k in lines])

    keys = ['revenue_2027', 'rev_g_2027', 'gm_2027', 'opm_2027', 'eps_2027', 'eps_2028', 'eps_hkd_2027', 'val_pe',
            'val_ev', 'val_dcf', 'tp', 'upside', 'tsr', 'rating']
    write('scenarios.csv', ['output', 'bear', 'base', 'bull'],
          [[k, m.run('bear', k), m.out(k), m.run('bull', k)] for k in keys])

    fx = [('fx_m5', -0.05), ('fx_m3', -0.03), ('base', 0.0), ('fx_p3', 0.03), ('fx_p5', 0.05)]
    g = lambda r, k: m.out(k) if r == 'base' else m.run(r, k)  # noqa: E731
    write('sensitivity_fx.csv', ['rmb_vs_hkd', 'hkd_per_rmb', 'eps_rmb_2027', 'eps_hkd_2027', 'pe_2027',
                                 'dcf_ps_hkd_now', 'tp'],
          [[s] + [g(r, k) for k in ('fx_eff', 'eps_2027', 'eps_hkd_2027', 'pe_2027', 'dcf_ps_hkd_now', 'tp')]
           for r, s in fx])
    cm = [('comm_m20', -0.2), ('comm_m10', -0.1), ('base', 0.0), ('comm_p10', 0.1), ('comm_p20', 0.2)]
    write('sensitivity_commodity.csv', ['input_price_shock', 'cogs_2027', 'gp_2027', 'gm_2027', 'op_2027',
                                        'attrib_2027', 'eps_2027', 'tp'],
          [[s] + [g(r, k) for k in ('cogs_2027', 'gp_2027', 'gm_2027', 'op_2027', 'attrib_2027', 'eps_2027', 'tp')]
           for r, s in cm])
    tor = ['tor_anta_prod', 'tor_fila_prod', 'tor_oth_g', 'tor_opm', 'tor_gm_anta', 'tor_offshore', 'tor_tg',
           'tor_hold_disc', 'tor_premium']
    write('tornado.csv', ['driver', 'eps_low', 'eps_high', 'tp_low', 'tp_high'],
          [[m.cell('SE', k, c) for c in 'ABCDE'] for k in tor])
    peers = ['2331.HK', '1368.HK', '1361.HK', '3998.HK', '6110.HK']
    write('peer_comps.csv', ['ticker', 'rev_growth', 'gm', 'opm', 'roe', 'eps_growth_fy1', 'pe_cy27e', 'ev_ebitda',
                             'fwd_roe'],
          [[t] + [m.out(f'{k}_{t}') for k in ('revg', 'gm', 'opm', 'roe', 'epsg', 'pe', 'ev', 'fwdroe')]
           for t in peers])
    write('valuation_summary.csv', ['item', 'value'],
          [[k, m.out(k)] for k in ('price', 'val_pe', 'val_ev', 'val_dcf', 'w_pe', 'w_ev', 'w_dcf', 'blended', 'tp',
                                   'upside', 'div_yield', 'tsr', 'rating', 'pw_tp', 'target_pe', 'target_ev',
                                   'premium', 'peer_pe', 'peer_ev', 'ke', 'wacc', 'dcf_tg', 'dcf_tv_share',
                                   'fx_base', 'errors')])
    print(f'wrote 7 CSV files to {OUT.relative_to(m.ROOT)}')


if __name__ == '__main__':
    main()
