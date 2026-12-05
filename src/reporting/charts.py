"""Charts for the research note (PNG, report/charts/). Every value is read from the recalculated model or
the raw data files; nothing is typed in here. Forecast periods are labelled E and drawn lighter/dashed.

Usage:  python src/reporting/charts.py
"""
from __future__ import annotations

import csv
import sys
from pathlib import Path

import matplotlib
import matplotlib.patches

matplotlib.use('Agg')
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent))
import model_data as m  # noqa: E402

ROOT = m.ROOT
OUT = ROOT / 'report' / 'charts'
# reference categorical palette (fixed order), text and surface tokens
S1, S2, S3, S4, S5, S6, S7 = '#1f5aa6', '#0a2540', '#7f9cc2', '#a9c1e0', '#5e6878', '#b42318', '#5e6878'
INK, INK2, GRID, SURF = '#0a2540', '#5e6878', '#e3e8ef', '#ffffff'
plt.rcParams.update({
    'font.family': 'Arial', 'font.size': 8, 'axes.edgecolor': GRID, 'axes.labelcolor': INK2,
    'xtick.color': INK2, 'ytick.color': INK2, 'axes.spines.top': False, 'axes.spines.right': False,
    'axes.grid': True, 'grid.color': GRID, 'grid.linewidth': 0.6, 'axes.axisbelow': True,
    'legend.frameon': False, 'figure.facecolor': SURF, 'axes.facecolor': SURF, 'savefig.dpi': 200,
})
YL = lambda y: f"FY{str(y)[2:]}{'A' if y <= 2025 else 'E'}"  # noqa: E731
pct = matplotlib.ticker.PercentFormatter(1.0, decimals=0)


def frame(title: str, sub: str, source: str, size=(6.9, 3.3)):
    fig, ax = plt.subplots(figsize=size)
    fig.subplots_adjust(top=0.80, bottom=0.2, left=0.08, right=0.98)
    fig.text(0.01, 0.965, title, fontsize=10, fontweight='bold', color=INK, va='top')
    fig.text(0.01, 0.885, sub, fontsize=7.5, color=INK2, va='top')
    fig.text(0.01, 0.015, source, fontsize=6.5, color=INK2, va='bottom')
    return fig, ax


def save(fig, name):
    OUT.mkdir(parents=True, exist_ok=True)
    fig.savefig(OUT / f'{name}.png')
    plt.close(fig)
    return OUT / f'{name}.png'


def fig_revenue():
    yrs = list(range(2021, 2029))
    segs = [('ANTA brand', 'rev_anta', S1), ('FILA', 'rev_fila', S2), ('All other brands', 'rev_oth', S3)]
    fig, ax = frame('Revenue by brand segment, FY21A-FY28E',
                    'RMB bn; FY26E = 1H26 actual + 2H26 estimate. Lighter bars = estimates',
                    'Source: ANTA annual and interim reports FY2021-1H2026 (S02-S07); analyst estimates from '
                    'model/consumer_equity_model.xlsx (Revenue Build)')
    bottom = [0.0] * len(yrs)
    for lab, key, col in segs:
        s = m.series('IS', key)
        vals = [s[y] / 1000 for y in yrs]
        ax.bar(range(len(yrs)), vals, bottom=bottom, color=col, width=0.62, label=lab, edgecolor=SURF,
               linewidth=1.2, alpha=1.0)
        for i, y in enumerate(yrs):
            if y >= 2026:
                ax.bar(i, vals[i], bottom=bottom[i], color=SURF, alpha=0.35, width=0.62, edgecolor=SURF,
                       linewidth=1.2)
        bottom = [b + v for b, v in zip(bottom, vals)]
    tot = m.series('IS', 'revenue')
    for i, y in enumerate(yrs):
        ax.text(i, bottom[i] + 1.2, f'{tot[y] / 1000:.1f}', ha='center', fontsize=7, color=INK)
    ax.set_xticks(range(len(yrs)), [YL(y) for y in yrs])
    ax.set_ylim(0, max(bottom) * 1.12)
    ax.grid(axis='x', visible=False)
    ax.legend(loc='upper left', ncol=3, fontsize=7.5)
    return save(fig, 'fig01_revenue_by_segment')


def fig_margins():
    yrs = list(range(2021, 2029))
    fig, ax = frame('Gross and operating margin, FY21A-FY28E',
                    '% of revenue; dashed = estimates. FY27E includes the modelled input-cost headwind',
                    'Source: ANTA annual reports (S02-S05), IR2026 (S07); analyst estimates (Income Statement sheet)')
    for lab, key, col in [('Gross margin', 'gm', S1), ('Operating margin', 'opm', S2)]:
        s = m.series('IS', key)
        h = [y for y in yrs if y <= 2025]
        e = [y for y in yrs if y >= 2025]
        ax.plot([yrs.index(y) for y in e], [s[y] for y in e], color=col, lw=2, ls='--', marker='o', ms=4,
                mfc=SURF)
        ax.plot([yrs.index(y) for y in h], [s[y] for y in h], color=col, lw=2, marker='o', ms=4, label=lab)
        ax.text(len(yrs) - 0.9, s[yrs[-1]], f'{lab}\n{s[yrs[-1]]:.1%}', fontsize=7, color=INK, va='center')
    ax.set_xticks(range(len(yrs)), [YL(y) for y in yrs])
    ax.yaxis.set_major_formatter(pct)
    ax.set_ylim(0, 0.72)
    ax.set_xlim(-0.4, len(yrs) + 0.4)
    ax.legend(loc='center left', fontsize=7.5)
    return save(fig, 'fig02_margins')


def fig_macro():
    df = pd.read_csv(ROOT / 'data' / 'raw' / 'macro' / 'nbs_retail_monthly.csv')
    df['date'] = pd.to_datetime(df['period']) + pd.offsets.MonthEnd(0)
    fig, ax = frame('China clothing retail sales vs ANTA quarterly retail-sell-through growth',
                    'YoY %; NBS monthly (line) vs company-disclosed quarterly ranges (mid-points, markers). '
                    'Co-movement only - not a causal estimate',
                    'Source: NBS monthly retail sales releases May-24 to Oct-26 (S10); ANTA operational updates '
                    '(S08 primary for Q3-26; S26 press summaries for earlier quarters)')
    ax.plot(df['date'], df['clothing_yoy_pct'] / 100, color=S7, lw=1.6, label='NBS clothing, shoes, hats & textiles')
    qs = ['Q2-2025', 'Q3-2025', 'Q4-2025', 'Q1-2026', 'Q2-2026', 'Q3-2026']
    qd = {'Q1': '-02-15', 'Q2': '-05-15', 'Q3': '-08-15', 'Q4': '-11-15'}
    for lab, col_letter, col, mk in [('ANTA brand', 'C', S1, 'o'), ('FILA', 'E', S2, 's')]:
        xs, ys = [], []
        for q in qs:
            v = m.cell('MB', f'q_{q}', col_letter)
            if isinstance(v, (int, float)):
                xs.append(pd.Timestamp(q[3:] + qd[q[:2]]))
                ys.append(v)
        ax.plot(xs, ys, color=col, marker=mk, ms=6, lw=0, label=f'{lab} retail sales (quarter, mid-point)')
    ax.axhline(0, color=INK2, lw=0.8)
    ax.yaxis.set_major_formatter(pct)
    ax.set_ylim(-0.10, 0.15)
    ax.legend(loc='lower left', fontsize=6.8, ncol=3)
    return save(fig, 'fig03_macro_bridge')


def fig_inputs():
    df = pd.read_csv(ROOT / 'data' / 'raw' / 'macro' / 'nbs_means_of_production_prices.csv')
    df['date'] = pd.to_datetime(df['period_end'])
    df = df.sort_values('date')
    cols = [('cotton_grade3_rmb_t', 'Cotton (grade III)', S1), ('polyester_poy_rmb_t', 'Polyester POY', S2),
            ('natural_rubber_rmb_t', 'Natural rubber', S3), ('butadiene_rubber_rmb_t', 'Butadiene rubber', S4),
            ('lldpe_rmb_t', 'LLDPE', S7)]
    fig, ax = frame('Footwear and apparel input prices (China, dekadal)',
                    'Index, first observation (late May-2024) = 100',
                    'Source: NBS "Market Prices of Important Means of Production in Circulation", 10-day releases '
                    'to 11-20 Nov 2026 (S13)')
    for c, lab, col in cols:
        s = df[c] / df[c].dropna().iloc[0] * 100
        ax.plot(df['date'], s, color=col, lw=1.6, label=lab)
        ax.text(df['date'].iloc[-1] + pd.Timedelta(days=8), s.iloc[-1], f'{s.iloc[-1]:.0f}', fontsize=7,
                color=INK, va='center')
    ax.axhline(100, color=INK2, lw=0.8)
    ax.set_xlim(df['date'].iloc[0] - pd.Timedelta(days=15), df['date'].iloc[-1] + pd.Timedelta(days=45))
    ax.legend(loc='upper left', ncol=3, fontsize=7)
    return save(fig, 'fig04_input_prices')


def fig_football():
    price, tp = m.out('price'), m.out('tp')
    px = pd.read_csv(ROOT / 'data' / 'raw' / 'market' / 'daily_close_yahoo.csv', parse_dates=['Date'])
    last = px.dropna(subset=['2020.HK']).iloc[-252:]['2020.HK']
    grid = [[m.wb()['Sensitivities'][f'{c}{r}'].value for c in 'BCDEF'] for r in range(18, 21)]
    flat = [v for row in grid for v in row[1:4]]
    bars = [
        ('52-week trading range', last.min(), last.max(), INK2),
        ('P/E method (bear-bull)', m.run('bear', 'val_pe'), m.run('bull', 'val_pe'), S1),
        ('EV/EBITDA method (bear-bull)', m.run('bear', 'val_ev'), m.run('bull', 'val_ev'), S1),
        ('DCF (WACC 7.5-8.5%, g 1.5-2.5%)', min(flat), max(flat), S3),
        ('DCF (bear-bull)', m.run('bear', 'val_dcf'), m.run('bull', 'val_dcf'), S3),
        ('Blended target price (bear-bull)', m.run('bear', 'tp'), m.run('bull', 'tp'), S2),
    ]
    fig, ax = frame('Valuation summary - 12-month value per share',
                    'HK$ per share; bars = ranges, ticks = base case. DCF grid uses Sensitivities section B',
                    'Source: model/consumer_equity_model.xlsx (Valuation Summary, Bull Base Bear, Sensitivities); '
                    'closing prices to 27-Nov-2026 (S15)', size=(6.9, 3.4))
    base = [None, m.out('val_pe'), m.out('val_ev'), m.out('val_dcf'), m.out('val_dcf'), tp]
    for i, ((lab, lo, hi, col), b) in enumerate(zip(bars, base)):
        y = len(bars) - 1 - i
        ax.barh(y, hi - lo, left=lo, height=0.5, color=col, alpha=0.85)
        ax.text(lo - 1.5, y, f'{lo:.0f}', ha='right', va='center', fontsize=7, color=INK)
        ax.text(hi + 1.5, y, f'{hi:.0f}', ha='left', va='center', fontsize=7, color=INK)
        if b is not None:
            ax.plot([b, b], [y - 0.3, y + 0.3], color=INK, lw=2)
    ax.axvline(price, color=INK, lw=1, ls='--')
    ax.text(price - 1, len(bars) - 0.35, f'Price HK${price:.2f} ', fontsize=7, color=INK, ha='right')
    ax.axvline(tp, color=S2, lw=1, ls='-')
    ax.text(tp, -0.75, f' TP HK${tp:.1f}', fontsize=7, color=INK)
    ax.set_yticks(range(len(bars)), [b[0] for b in bars][::-1])
    ax.set_xlim(20, 190)
    ax.set_ylim(-0.9, len(bars) - 0.2)
    ax.grid(axis='y', visible=False)
    fig.subplots_adjust(left=0.3)
    return save(fig, 'fig05_valuation_football_field')


def fig_peers():
    tick = [('2331.HK', 'Li Ning'), ('1368.HK', 'Xtep'), ('1361.HK', '361 Degrees'), ('3998.HK', 'Bosideng'),
            ('6110.HK', 'Topsports*')]
    fig, ax = frame('Forward P/E vs forward ROE - ANTA and HK-listed China peers',
                    'P/E on CY27E EPS (x) vs CY27E net income / last reported equity. ANTA shown excluding '
                    'listed stakes at market value',
                    'Source: company results (S21-S25); Yahoo consensus EPS (S16); closes 27-Nov-2026 (S15); '
                    'ANTA = analyst estimates. *Topsports = retailer, reference only')
    for t, n in tick:
        x, y = m.out(f'fwdroe_{t}'), m.out(f'pe_{t}')
        ax.scatter(x, y, s=60, color=S1 if '*' not in n else INK2, edgecolor=SURF, linewidth=1.5, zorder=3)
        ax.annotate(n, (x, y), xytext=(6, 4), textcoords='offset points', fontsize=7.5, color=INK)
    x, y = m.cell('TC', 'anta_ex', 'R'), m.out('anta_pe_exstake')
    ax.scatter(x, y, s=80, color=S2, edgecolor=SURF, linewidth=1.5, zorder=3, marker='D')
    ax.annotate(f'ANTA ex-stakes ({y:.1f}x)', (x, y), xytext=(-10, 6), textcoords='offset points',
                fontsize=7.5, color=INK, ha='right')
    ax.scatter(x, m.out('target_pe'), s=50, color=SURF, edgecolor=S2, linewidth=1.5, zorder=3, marker='D')
    ax.annotate(f'Target P/E {m.out("target_pe"):.1f}x', (x, m.out('target_pe')), xytext=(-10, -10),
                textcoords='offset points', fontsize=7.5, color=INK, ha='right')
    ax.axhline(m.out('peer_pe'), color=INK2, lw=0.8, ls='--')
    ax.text(0.315, m.out('peer_pe') - 0.45, f'Core-peer median {m.out("peer_pe"):.1f}x', fontsize=7, color=INK2,
            ha='right')
    ax.xaxis.set_major_formatter(pct)
    ax.set_xlabel('Forward ROE')
    ax.set_ylabel('P/E CY27E (x)')
    ax.set_xlim(0.05, 0.32)
    ax.set_ylim(3, 14)
    return save(fig, 'fig06_peers_pe_roe')


def _grouped(ax, labels, series, ylab=None):
    n = len(series)
    w = 0.8 / n
    for i, (lab, vals, col) in enumerate(series):
        xs = [j + (i - (n - 1) / 2) * w for j in range(len(labels))]
        ax.bar(xs, vals, width=w * 0.92, color=col, label=lab)
        for x, v in zip(xs, vals):
            ax.text(x, v + (0.002 if v >= 0 else -0.002), f'{v:+.1%}', ha='center',
                    va='bottom' if v >= 0 else 'top', fontsize=6.5, color=INK)
    ax.set_xticks(range(len(labels)), labels)
    ax.axhline(0, color=INK2, lw=0.8)
    ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0))
    ax.grid(axis='x', visible=False)
    ax.legend(loc='upper left', fontsize=7.5)


def fig_fx():
    runs = [('fx_m5', 'RMB -5%'), ('fx_m3', 'RMB -3%'), ('fx_p3', 'RMB +3%'), ('fx_p5', 'RMB +5%')]
    eb, tb = m.out('eps_hkd_2027'), m.out('tp')
    fig, ax = frame('FX sensitivity - RMB vs HKD (full-model recalculation)',
                    'Change vs base; base HKD per RMB 1.1685 (CFETS HKD/CNY 0.85580, 27-Nov-2026). '
                    'USD/EUR stakes and the CB held in HKD',
                    'Source: model/consumer_equity_model.xlsx (FX Analysis section E); CFETS central parity (S14)')
    _grouped(ax, [l for _, l in runs],
             [('FY27E EPS in HK$', [m.run(r, 'eps_hkd_2027') / eb - 1 for r, _ in runs], S1),
              ('Target price (HK$)', [m.run(r, 'tp') / tb - 1 for r, _ in runs], S2)])
    return save(fig, 'fig07_fx_sensitivity')


def fig_commodity():
    runs = [('comm_m20', '-20%'), ('comm_m10', '-10%'), ('comm_p10', '+10%'), ('comm_p20', '+20%')]
    e, t = m.out('eps_2027'), m.out('tp')
    fig, ax = frame('Input-price sensitivity - shock to all five input prices from FY27E',
                    'Change vs base in FY27E EPS and target price (full-model recalculation, after supplier '
                    'absorption and consumer pass-through)',
                    'Source: model/consumer_equity_model.xlsx (Commodity Analysis section D); NBS input prices (S13)')
    _grouped(ax, [f'Input prices {l}' for _, l in runs],
             [('FY27E EPS (RMB)', [m.run(r, 'eps_2027') / e - 1 for r, _ in runs], S1),
              ('Target price (HK$)', [m.run(r, 'tp') / t - 1 for r, _ in runs], S2)])
    return save(fig, 'fig08_commodity_sensitivity')


def fig_tornado():
    keys = ['tor_anta_prod', 'tor_fila_prod', 'tor_oth_g', 'tor_opm', 'tor_gm_anta', 'tor_offshore', 'tor_tg',
            'tor_hold_disc', 'tor_premium']
    rows = [(m.cell('SE', k, 'A'), m.cell('SE', k, 'D'), m.cell('SE', k, 'E')) for k in keys]
    rows.sort(key=lambda r: abs(r[2] - r[1]))
    tp = m.out('tp')
    fig, ax = frame('Target price sensitivity to key drivers (tornado)',
                    'HK$ per share; each driver flexed low/high with all else at base (full-model recalculation)',
                    'Source: model/consumer_equity_model.xlsx (Sensitivities section A)', size=(6.9, 3.6))
    for i, (lab, lo, hi) in enumerate(rows):
        ax.barh(i, lo - tp, left=tp, color=S1, height=0.55)
        ax.barh(i, hi - tp, left=tp, color=S2, height=0.55)
        ax.text(min(lo, hi) - 0.3, i, f'{min(lo, hi):.1f}', ha='right', va='center', fontsize=6.8, color=INK)
        ax.text(max(lo, hi) + 0.3, i, f'{max(lo, hi):.1f}', ha='left', va='center', fontsize=6.8, color=INK)
    ax.axvline(tp, color=INK, lw=1)
    ax.set_yticks(range(len(rows)), [r[0][:58] for r in rows], fontsize=6.8)
    ax.set_xlim(tp - 9, tp + 9)
    ax.grid(axis='y', visible=False)
    ax.legend(handles=[matplotlib.patches.Patch(color=S1, label='Low case of driver'),
                       matplotlib.patches.Patch(color=S2, label='High case of driver')], loc='lower right', fontsize=7)
    fig.subplots_adjust(left=0.44)
    return save(fig, 'fig09_tornado')


def fig_price():
    px = pd.read_csv(ROOT / 'data' / 'raw' / 'market' / 'daily_close_yahoo.csv', parse_dates=['Date'])
    px = px[px['Date'] >= '2023-11-27'].set_index('Date')
    fig, ax = frame('Share price performance, three years to 27-Nov-2026',
                    'Rebased to 100 at 27-Nov-2023; closing prices in HK$ (price return, excl. dividends)',
                    'Source: Yahoo Finance daily closes via yfinance, retrieved 29-Nov-2026 (S15)')
    for t, lab, col, lw in [('2020.HK', 'ANTA Sports', S2, 2.0), ('2331.HK', 'Li Ning', S1, 1.3),
                            ('^HSI', 'Hang Seng Index', INK2, 1.3)]:
        s = px[t].dropna()
        s = s / s.iloc[0] * 100
        ax.plot(s.index, s, color=col, lw=lw, label=lab)
        ax.text(s.index[-1] + pd.Timedelta(days=10), s.iloc[-1], f'{s.iloc[-1]:.0f}', fontsize=7, color=INK,
                va='center')
    ax.axhline(100, color=INK2, lw=0.8)
    ax.legend(loc='upper left', fontsize=7.5, ncol=3)
    return save(fig, 'fig10_share_price')


ALL = [fig_revenue, fig_margins, fig_macro, fig_inputs, fig_football, fig_peers, fig_fx, fig_commodity,
       fig_tornado, fig_price]


def main():
    paths = [f() for f in ALL]
    print(f'wrote {len(paths)} charts to {OUT.relative_to(ROOT)}')
    return paths


if __name__ == '__main__':
    main()
