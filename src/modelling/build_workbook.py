"""Build model/consumer_equity_model.xlsx - ANTA Sports (2020.HK) initiation model.

Every calculation is an Excel formula. Hard-coded numbers are inputs (blue) with a source ID;
cross-sheet links are green; calculations are black. Scenario/sensitivity tables that need a
full-model recalculation are filled afterwards by src/modelling/recalc.py (see run_spec.json).

Usage:  python src/modelling/build_workbook.py
"""
from __future__ import annotations

import csv
import datetime as dt
import json
import sys
from pathlib import Path

from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
from workbook_lib import (BLUE, CHK, DATE, FCST, FILL_EST, FILL_HEAD, FILL_KEY, FILL_RUN, FX4, GREY,  # noqa: E402
                          HIST, MULT, NUM, NUM1, NUM2, NUM3, PCT, PCT2, WHITE, YEARS, Book, ycol)

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / 'model' / 'consumer_equity_model.xlsx'
SPEC = ROOT / 'model' / 'run_spec.json'

SHEETS = {
    'CV': 'Cover', 'IN': 'Instructions', 'SR': 'Sources', 'HF': 'Historical Financials',
    'OD': 'Operating Drivers', 'RB': 'Revenue Build', 'AS': 'Assumptions', 'BR': 'FY26 Bridge',
    'IS': 'Income Statement', 'CF': 'Cash Flow', 'WC': 'Working Capital', 'FX': 'FX Analysis',
    'CM': 'Commodity Analysis', 'MB': 'Macro Bridge', 'TC': 'Trading Comparables', 'DCF': 'DCF',
    'VS': 'Valuation Summary', 'BBB': 'Bull Base Bear', 'SE': 'Sensitivities', 'CK': 'Checks',
}
b = Book(SHEETS)
OUTPUTS: dict[str, str] = {}      # output key -> absolute reference (read back by recalc.py)
TABLES: list[dict] = []           # cells filled from full-model recalculation runs
RUNS: dict[str, dict] = {'base': {}}


def out(key: str, sheet: str, addr: str):
    col = ''.join(ch for ch in addr if ch.isalpha())
    row = ''.join(ch for ch in addr if ch.isdigit())
    OUTPUTS[key] = f"'{SHEETS[sheet]}'!${col}${row}"


def out_row(key: str, sheet: str, row_key: str, year: int):
    out(key, sheet, b.addr(sheet, row_key, year))


def read_csv(rel):
    with open(ROOT / rel, encoding='utf-8') as f:
        return list(csv.DictReader(f))


def fnum(s):
    s = (s or '').strip()
    return None if s == '' else float(s)


# =============================================================================================
# Sources
# =============================================================================================
def build_sources():
    a = 'SR'
    b.title(a, 'Source register', 'Source IDs (S02...) are cited next to every hard-coded input. '
            'Canonical copy: data/source_register.csv')
    reg = read_csv('data/source_register.csv')
    cols = list(reg[0].keys())
    r = b.take_row(a)
    widths = [7, 34, 26, 14, 22, 50, 40, 46, 30, 26]
    for i, c in enumerate(cols):
        L = chr(65 + i)
        b.text(a, f'{L}{r}', c.replace('_', ' ').title(), bold=True, color=WHITE, fill=FILL_HEAD)
        b.ws[a].column_dimensions[L].width = widths[i]
    for row in reg:
        r = b.take_row(a)
        for i, c in enumerate(cols):
            b.text(a, f'{chr(65 + i)}{r}', row[c], wrap=True)
    b.ws[a].freeze_panes = 'B5'


# =============================================================================================
# Historical Financials (inputs)
# =============================================================================================
HF_COLS = ['FY2021', 'FY2022', 'FY2023', 'FY2024', 'FY2025', '1H2025', '1H2026']
HF_LET = dict(zip(HF_COLS, 'DEFGHIJ'))
HF_SECTIONS = {
    'revenue': 'Consolidated statement of profit or loss (RMB m)',
    'rev_anta': 'Brand segments - revenue, gross profit and segment results (segment note)',
    'anta_dtc_old': 'ANTA brand revenue by business model (MD&A; definitions changed in FY2024 and 1H2026)',
    'group_ecom_share': 'Channel',
    'rev_footwear': 'Revenue and gross profit by product (note 1(a) and MD&A)',
    'jw_revenue': 'JACK WOLFSKIN (acquired 31-May-2025, note 31)',
    'cash': 'Balance sheet (period end)',
    'ocf': 'Cash flow statement',
    'stores_anta': 'Store network (period end)',
    'selfprod_fw_anta': 'Sourcing (share of quantities self-produced)',
    'shares_weighted_basic': 'Share data',
}


def build_hf():
    a = 'HF'
    b.title(a, 'Historical financials - ANTA Sports Products Ltd (2020.HK)',
            'Reported figures as published (company definitions). Blue = hard-coded from filings; source IDs in '
            'column C refer to the Sources sheet. Costs shown as positive numbers as in the filings.')
    r = b.take_row(a)
    heads = ['Line item', 'Unit', 'Source IDs', 'FY2021A', 'FY2022A', 'FY2023A', 'FY2024A', 'FY2025A',
             '1H2025A', '1H2026A', 'Note']
    for i, h in enumerate(heads):
        b.text(a, f'{chr(65 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    ws = b.ws[a]
    for L, w in zip('ABCDEFGHIJK', [52, 9, 18, 11, 11, 11, 11, 11, 11, 11, 60]):
        ws.column_dimensions[L].width = w
    ws.freeze_panes = 'D5'
    for row in read_csv('data/processed/anta_historical.csv'):
        k = row['key']
        if k in HF_SECTIONS:
            b.section(a, HF_SECTIONS[k], last_col=11)
        r = b.take_row(a, k)
        unit = row['unit']
        fmt = {'%': PCT, 'RMB': NUM2, 'm': NUM3}.get(unit, NUM)
        b.text(a, f'A{r}', row['label'])
        b.text(a, f'B{r}', unit, italic=True, color=GREY)
        b.text(a, f'C{r}', row['source_ids'], italic=True, color=GREY)
        b.text(a, f'K{r}', row['note'], italic=True, color=GREY)
        for c in HF_COLS:
            v = fnum(row[c])
            if v is None:
                continue
            if unit == '%':
                v = v / 100
            b.put(a, f'{HF_LET[c]}{r}', v, fmt=fmt)


# =============================================================================================
# Assumptions (scenario-driven)
# =============================================================================================
A_COLS = {'O': 'Rationale', 'P': 'Source / analytical basis', 'Q': 'Sensitivity tested'}
F26, F27 = 2026, 2027


def g(key):  # helper: growth template of a HF row (FY2022+)
    return {y: f'={{HF:{key}}}/{{HF:{key}[-1]}}-1' for y in HIST if y >= 2022}


DRIVERS = [
    # --- revenue: ANTA brand ---
    dict(sec='Revenue drivers - ANTA brand (incl. ANTA KIDS)'),
    dict(key='anta_dr_g_2h', label='ANTA direct-retail revenue growth (FY26E col = 2H26E YoY)', fmt=PCT,
         hist={2025: '={HF:anta_direct_retail}/{HF:anta_direct_retail[-1]}-1'},
         bear=[-0.08], base=[-0.04], bull=[0.00],
         why='1H26 direct retail +3.8% YoY (S07) but Q3-26 ANTA brand retail sales fell mid-single digit (S08); '
             'base assumes Q4 similar to Q3.', src='S07; S08', sens='Scenario columns'),
    dict(key='anta_fw_g_2h', label='ANTA franchise + wholesale revenue growth (FY26E col = 2H26E YoY)', fmt=PCT,
         hist={2025: '={HF:anta_fw}/{HF:anta_fw[-1]}-1'}, bear=[-0.15], base=[-0.10], bull=[-0.05],
         why='1H26 franchise/wholesale -5.2% YoY (S07). Wholesale orders lag weak retail sell-through, so 2H decline '
             'exceeds the retail decline.', src='S07; S08', sens='Scenario columns'),
    dict(key='anta_ec_g', label='ANTA e-commerce revenue growth (FY26E col = 2H26E YoY)', fmt=PCT,
         hist=g('anta_ecom'),
         bear=[0.02, 0.02, 0.01, 0.01, 0.01, 0.01], base=[0.08, 0.06, 0.05, 0.04, 0.04, 0.03],
         bull=[0.12, 0.10, 0.08, 0.07, 0.06, 0.05],
         why='1H26 e-commerce +13.3% YoY (S07) vs NBS online goods sales +2.9% YTD Oct-26 (S10). Base fades growth '
             'toward online-market growth.', src='S07; S10', sens='Scenario columns'),
    dict(key='anta_stores', label='ANTA + ANTA KIDS stores, year end', fmt=NUM, unit='stores',
         hist={y: '={RB:anta_stores}' for y in HIST},
         bear=[9550, 9300, 9100, 9000, 9000, 9000], base=[9620, 9550, 9500, 9500, 9500, 9500],
         bull=[9680, 9700, 9750, 9800, 9850, 9900],
         why='Stores fell from 9,855 (Dec-25) to 9,682 (Jun-26) (S05; S07) as loss-making doors close; base assumes '
             'closures slow from FY27.', src='S05; S07', sens='Scenario columns'),
    dict(key='anta_prod_g', label='ANTA offline revenue per average store, growth', fmt=PCT,
         hist={y: '={RB:anta_rps_g}' for y in HIST if y >= 2023},
         bear=[None, -0.04, -0.01, 0.00, 0.00, 0.00], base=[None, 0.01, 0.02, 0.02, 0.02, 0.02],
         bull=[None, 0.04, 0.04, 0.03, 0.03, 0.03],
         why='Productivity proxy for same-store sales. Base: stabilisation after FY26 decline, roughly in line with '
             'clothing CPI (+1.1% YoY Oct-26, S12) plus modest mix.', src='Derived from S02-S07; S12',
         sens='Tornado: +/-2pp p.a. FY27-31'),
    dict(key='anta_dr_share', label='Direct retail share of ANTA offline revenue', fmt=PCT, invariant=True,
         hist={y: '={RB:anta_dr_share}' for y in (2024, 2025)},
         vals=[None, 0.57, 0.58, 0.59, 0.60, 0.60],
         why='Mix only (splits offline revenue between channels; no effect on total). Trend +2pp in FY25 (S05).',
         src='S05; S07', sens='None (mix only)'),
    dict(sec='Revenue drivers - FILA and all other brands'),
    dict(key='fila_stores', label='FILA stores (incl. FILA KIDS / FUSION), year end', fmt=NUM, unit='stores',
         hist={y: '={RB:fila_stores}' for y in HIST},
         bear=[1920, 1850, 1800, 1780, 1780, 1780], base=[1950, 1930, 1930, 1930, 1930, 1930],
         bull=[1970, 1980, 2000, 2020, 2040, 2060],
         why='2,040 stores (Dec-25) to 1,954 (Jun-26) (S05; S07): FILA is optimising the network rather than '
             'expanding.', src='S05; S07', sens='Scenario columns'),
    dict(key='fila_g_2h', label='FILA revenue growth (FY26E col = 2H26E YoY)', fmt=PCT,
         hist={2025: '={HF:rev_fila}/{HF:rev_fila[-1]}-1'}, bear=[-0.06], base=[-0.02], bull=[0.02],
         why='1H26 FILA revenue +6.1% (S07) but Q3-26 retail sales -LSD (S08).', src='S07; S08',
         sens='Scenario columns'),
    dict(key='fila_prod_g', label='FILA revenue per average store, growth', fmt=PCT,
         hist={y: '={RB:fila_rps_g}' for y in HIST if y >= 2023},
         bear=[None, -0.02, 0.00, 0.01, 0.01, 0.01], base=[None, 0.04, 0.04, 0.03, 0.03, 0.03],
         bull=[None, 0.07, 0.06, 0.05, 0.04, 0.04],
         why='FY23-FY25 productivity growth averaged c.7% p.a. (derived); base assumes slower premium demand.',
         src='Derived from S02-S07', sens='Tornado: +/-2pp p.a. FY27-31'),
    dict(key='oth_g_2h', label='All other brands revenue growth (FY26E col = 2H26E YoY)', fmt=PCT,
         hist={2025: '={HF:rev_other}/{HF:rev_other[-1]}-1'}, bear=[0.12], base=[0.20], bull=[0.26],
         why='Q3-26 other brands retail +25-30% ex brands acquired after 1-Jan-2025 (S08); 1H26 revenue +44% incl. '
             'JACK WOLFSKIN (S07). Base allows for Q4 deceleration.', src='S07; S08', sens='Scenario columns'),
    dict(key='oth_org_g', label='Other brands ex-JACK WOLFSKIN revenue growth', fmt=PCT,
         hist={2025: '={RB:oth_exjw}/{RB:oth_exjw[-1]}-1'},
         bear=[None, 0.08, 0.06, 0.05, 0.04, 0.03], base=[None, 0.18, 0.14, 0.11, 0.09, 0.07],
         bull=[None, 0.25, 0.20, 0.16, 0.12, 0.10],
         why='DESCENTE / KOLON SPORT retail growth decelerating from 50-55% (Q2-25) to 25-30% (Q3-26) (S26; S08); '
             'base fades growth as the store base matures.', src='S08; S26', sens='Tornado: +/-5pp p.a. FY27-31'),
    dict(key='jw_g', label='JACK WOLFSKIN revenue growth (FY26E vs FY25 pro forma)', fmt=PCT,
         bear=[0.00, 0.00, 0.02, 0.02, 0.02, 0.02], base=[0.05, 0.05, 0.05, 0.04, 0.04, 0.04],
         bull=[0.08, 0.10, 0.08, 0.06, 0.05, 0.05],
         why='FY25 pro forma JW revenue c.RMB1.9bn derived from note 31 (S05); turnaround brand, loss-making in FY25.',
         src='S05 note 31', sens='Scenario columns'),
    dict(key='nonanta_ecom_share', label='E-commerce share of FILA + other brands revenue (estimate)', fmt=PCT,
         invariant=True, hist={y: '={RB:nonanta_ecom_share}' for y in HIST},
         vals=[0.35, 0.35, 0.355, 0.36, 0.36, 0.36],
         why='Not disclosed by brand; derived from group e-commerce share less ANTA brand e-commerce. Channel view '
             'only - does not change revenue.', src='Derived from S02-S07', sens='None (channel view only)'),
    dict(key='mix_fw', label='Footwear share of group revenue', fmt=PCT, invariant=True,
         hist={y: '={RB:prod_fw}/{RB:revenue}' for y in HIST}, vals=[0.393] * 6,
         why='Held at FY25 mix (S05). Product view only.', src='S05', sens='None (product view only)'),
    dict(key='mix_ap', label='Apparel share of group revenue', fmt=PCT, invariant=True,
         hist={y: '={RB:prod_ap}/{RB:revenue}' for y in HIST}, vals=[0.571] * 6,
         why='Held at FY25 mix (S05). Accessories = residual.', src='S05', sens='None (product view only)'),
    # --- margins ---
    dict(sec='Margin drivers (gross margin and segment result margin are BEFORE the commodity input-cost effect)'),
    dict(key='gm_anta', label='ANTA brand gross margin (FY26E col = 2H26E)', fmt=PCT,
         hist={y: '={IS:gm_anta}' for y in HIST},
         bear=[0.505, 0.515, 0.515, 0.515, 0.515, 0.515], base=[0.520, 0.535, 0.535, 0.537, 0.538, 0.540],
         bull=[0.530, 0.545, 0.550, 0.550, 0.550, 0.550],
         why='2H25 GM 52.3%, 1H26 55.1% (derived S05; S07). Promotions and franchise support keep 2H26 below 2H25.',
         src='S05; S07', sens='Scenario columns'),
    dict(key='gm_fila', label='FILA gross margin (FY26E col = 2H26E)', fmt=PCT,
         hist={y: '={IS:gm_fila}' for y in HIST},
         bear=[0.630, 0.645, 0.645, 0.645, 0.645, 0.645], base=[0.646, 0.660, 0.660, 0.660, 0.660, 0.660],
         bull=[0.655, 0.670, 0.670, 0.670, 0.670, 0.670],
         why='FILA GM declined from 69.0% (FY23) to 66.4% (FY25) on discounting and outlet mix (S03-S05).',
         src='S03; S05; S07', sens='Scenario columns'),
    dict(key='gm_oth', label='All other brands gross margin (FY26E col = 2H26E)', fmt=PCT,
         hist={y: '={IS:gm_oth}' for y in HIST},
         bear=[0.685, 0.695, 0.695, 0.695, 0.695, 0.695], base=[0.700, 0.710, 0.712, 0.715, 0.715, 0.715],
         bull=[0.710, 0.720, 0.725, 0.725, 0.725, 0.725],
         why='FY25 71.8% (S05); lower-margin JACK WOLFSKIN dilutes the DESCENTE/KOLON mix.', src='S05; S07',
         sens='Scenario columns'),
    dict(key='opm_anta', label='ANTA brand segment result margin (FY26E col = 2H26E)', fmt=PCT,
         hist={y: '={IS:opm_anta}' for y in HIST},
         bear=[0.140, 0.165, 0.165, 0.165, 0.165, 0.165], base=[0.165, 0.195, 0.198, 0.200, 0.200, 0.200],
         bull=[0.180, 0.210, 0.215, 0.215, 0.215, 0.215],
         why='2H25 18.3% (derived); negative operating leverage on falling 2H26 sales. FY27 base 19.5% = FY26E level.',
         src='S05; S07', sens='Tornado: all segments +/-1pp'),
    dict(key='opm_fila', label='FILA segment result margin (FY26E col = 2H26E)', fmt=PCT,
         hist={y: '={IS:opm_fila}' for y in HIST},
         bear=[0.210, 0.230, 0.230, 0.230, 0.230, 0.230], base=[0.235, 0.260, 0.260, 0.260, 0.260, 0.260],
         bull=[0.250, 0.270, 0.275, 0.275, 0.275, 0.275],
         why='FY25 26.1% (S05); 2H25 24.4% (derived).', src='S05; S07', sens='Tornado: all segments +/-1pp'),
    dict(key='opm_oth', label='Other brands segment result margin (FY26E col = 2H26E)', fmt=PCT,
         hist={y: '={IS:opm_oth}' for y in HIST},
         bear=[0.220, 0.240, 0.240, 0.240, 0.240, 0.240], base=[0.250, 0.280, 0.285, 0.290, 0.290, 0.290],
         bull=[0.270, 0.295, 0.300, 0.300, 0.300, 0.300],
         why='FY25 27.9% incl. JW loss of RMB302m (S05 note 31); JW loss narrowing supports mild expansion.',
         src='S05; S07', sens='Tornado: all segments +/-1pp'),
    dict(key='hq_cost', label='Headquarters and unallocated result (FY26E col = 2H26E)', fmt=NUM, unit='RMB m',
         hist={y: '={IS:res_hq}' for y in HIST},
         bear=[-80, -350, -350, -350, -350, -350], base=[-80, -300, -300, -300, -300, -300],
         bull=[-80, -250, -250, -250, -250, -250],
         why='FY24 -228, FY25 -274 (S04; S05).', src='S04; S05', sens='Scenario columns'),
    dict(key='other_inc_pct', label='Other net income / revenue (FY26E col = 2H26E)', fmt=PCT,
         hist={y: '={IS:other_inc}/{IS:revenue}' for y in HIST},
         bear=[0.033, 0.030, 0.030, 0.030, 0.030, 0.030], base=[0.038, 0.035, 0.035, 0.035, 0.035, 0.035],
         bull=[0.040, 0.037, 0.037, 0.037, 0.037, 0.037],
         why='Mainly government grants (S05); 2H25 4.0%. Splits operating costs only - segment margins drive OP.',
         src='S05', sens='None (OP set by segment margins)'),
    dict(key='admin_pct', label='Administrative expenses / revenue (FY26E col = 2H26E)', fmt=PCT,
         hist={y: '=-{IS:admin}/{IS:revenue}' for y in HIST},
         bear=[0.070, 0.068, 0.068, 0.068, 0.068, 0.068], base=[0.068, 0.064, 0.064, 0.064, 0.064, 0.064],
         bull=[0.066, 0.062, 0.062, 0.062, 0.062, 0.062],
         why='FY25 6.5%; selling & distribution is the balancing item so OP = sum of segment results.',
         src='S05', sens='None (OP set by segment margins)'),
    # --- below OP ---
    dict(sec='Below operating profit'),
    dict(key='nfi_2h', label='Net finance income, 2H26E', fmt=NUM, unit='RMB m',
         hist={2025: '={HF:net_finance_income}-{HF:net_finance_income@I}'}, bear=[350], base=[400], bull=[450],
         why='1H26 507 (S07); lower cash after the c.RMB11.4bn PUMA payment (Oct-26) and lower deposit rates.',
         src='S07', sens='Scenario columns'),
    dict(key='dep_yield', label='Yield on cash and deposits (on opening balance)', fmt=PCT, invariant=True,
         hist={2025: '=({HF:net_finance_income}+{HF:interest_expense})/AVERAGE({CF:gross_cash[-1]},{CF:gross_cash})'},
         vals=[None, 0.026, 0.024, 0.023, 0.023, 0.023],
         why='FY25 implied gross yield c.3.7% incl. FX gains; deposit rates have fallen (CGB 10Y 1.59%, S17).',
         src='S05; S17', sens='Not material to TP (cash valued at book)'),
    dict(key='borrow_cost', label='Cost of borrowings (on opening balance)', fmt=PCT, invariant=True,
         hist={2025: '=({HF:interest_expense}-2*{HF:lease_interest_1h@I})/AVERAGE({HF:borrowings[-1]},{HF:borrowings})'},
         vals=[None, 0.023, 0.023, 0.023, 0.023, 0.023],
         why='FY25 implied 2.3% (lease interest estimated as 2x 1H25). Mix of RMB bank loans and EUR zero-coupon CB.',
         src='S05; S07', sens='Not material'),
    dict(key='lease_rate', label='Interest rate on lease liabilities (on opening balance)', fmt=PCT, invariant=True,
         hist={2025: '=2*{HF:lease_interest_1h@I}/AVERAGE({HF:lease_liabilities[-1]},{HF:lease_liabilities})'},
         vals=[None, 0.040, 0.040, 0.040, 0.040, 0.040], why='FY25 implied c.4%.', src='S05; S07',
         sens='Not material'),
    dict(key='assoc_amer_g', label='Share of associates excl. PUMA (mainly Amer Sports), growth (FY26E col = 2H YoY)',
         fmt=PCT, hist=g('assoc_jv'),
         bear=[0.30, 0.10, 0.08, 0.07, 0.06, 0.05], base=[0.50, 0.20, 0.15, 0.12, 0.10, 0.08],
         bull=[0.65, 0.25, 0.20, 0.15, 0.12, 0.10],
         why='1H26 share +63% YoY (S07). Amer Q3-26 revenue +24%; FY26 guidance raised; 2027 outlook low double-digit '
             'to mid-teens revenue growth with margin expansion (S19). Affects EPS, not the TP (stake at market value).',
         src='S07; S19', sens='Excluded from TP'),
    dict(key='assoc_puma', label='Share of PUMA SE results (equity-accounted from Oct-26)', fmt=NUM, unit='RMB m',
         bear=[-120, -50, 50, 100, 130, 150], base=[-85, 107, 200, 250, 280, 300],
         bull=[-50, 200, 300, 380, 420, 450],
         why='Analyst estimate: PUMA guided FY26 EBIT of EUR -80m to -130m (S20, secondary). 29.06% share at EUR/CNY '
             '7.33. Affects EPS, not the TP (stake valued at market).', src='S20 (secondary); S07',
         sens='Excluded from TP'),
    dict(key='tax_rate', label='Tax rate on PBT excl. associates and one-offs (FY26E col = 2H26E)', fmt=PCT,
         hist={y: '={IS:tax_rate_eff}' for y in HIST},
         bear=[0.29, 0.30, 0.30, 0.30, 0.30, 0.30], base=[0.29] * 6, bull=[0.29, 0.28, 0.28, 0.28, 0.28, 0.28],
         why='FY24 27.2%, FY25 28.6%, 1H26 29.4% (derived from S05; S07): PRC 25% plus withholding tax on dividends.',
         src='S05; S07', sens='Scenario columns'),
    dict(key='nci_fila', label='Minority share of FILA segment profit', fmt=PCT, invariant=True,
         vals=[0.15] * 6, why='ANTA owns 85% of the FILA China JV; backtests to FY25 NCI within 0.3%.', src='S05',
         sens='None'),
    dict(key='nci_oth', label='Minority share of other brands segment profit (blended)', fmt=PCT, invariant=True,
         vals=[0.38] * 6, why='DESCENTE and KOLON SPORT JVs c.45% minority; JW and MAIA wholly owned. Calibrated '
                              'so (FILA x15% + others x38%) x (1-tax) reproduces FY25 NCI of RMB2,074m.',
         src='S05 (calibration)', sens='None'),
    # --- per share & dividends ---
    dict(sec='Shares and dividends'),
    dict(key='shares_basic', label='Weighted average basic shares', fmt=NUM1, unit='m', invariant=True,
         hist={y: '={IS:shares_basic}' for y in HIST}, vals=[2770.6, 2770.5, 2770.5, 2770.5, 2770.5, 2770.5],
         why='2,796.653m issued less 26.154m share-award-scheme shares (S07). No buybacks assumed.', src='S07',
         sens='None'),
    dict(key='payout', label='Dividend payout ratio (on adjusted EPS)', fmt=PCT, invariant=True, vals=[0.50] * 6,
         why='FY25 DPS HK$2.45 vs adjusted EPS RMB4.89 = c.46%; FY24 c.52% (S04; S05).', src='S04; S05',
         sens='Affects TSR only'),
    dict(key='interim_share', label='Interim dividend as share of full-year DPS', fmt=PCT, invariant=True,
         vals=[None, 0.55, 0.55, 0.55, 0.55, 0.55], why='FY25 interim 137 of 245 HK cents = 56% (S05).',
         src='S05', sens='Cash timing only'),
    dict(key='nci_div_payout', label='Dividends paid to minorities / NCI profit', fmt=PCT, invariant=True,
         hist={y: '={HF:nci_dividends_paid}/{HF:nci_profit}' for y in (2024, 2025)}, vals=[0.50] * 6,
         why='FY24 69%, FY25 52% (S05).', src='S05', sens='Cash only'),
    # --- working capital, capex, D&A ---
    dict(sec='Working capital, capex, leases and D&A'),
    dict(key='inv_days', label='Inventory days (year end, on COGS)', fmt=NUM1, unit='days',
         hist={y: '={WC:inv_days}' for y in HIST},
         bear=[150, 150, 150, 150, 150, 150], base=[142, 140, 140, 140, 140, 140],
         bull=[138, 135, 135, 135, 135, 135],
         why='FY24 147, FY25 146 days (derived). Weak sell-through raises stock in the bear case.',
         src='S04; S05', sens='Scenario columns'),
    dict(key='rec_days', label='Trade receivable days (on revenue)', fmt=NUM1, unit='days', invariant=True,
         hist={y: '={WC:rec_days}' for y in HIST}, vals=[21] * 6, why='FY25 21.0 days.', src='S05', sens='None'),
    dict(key='pay_days', label='Trade payable days (on COGS)', fmt=NUM1, unit='days', invariant=True,
         hist={y: '={WC:pay_days}' for y in HIST}, vals=[50] * 6, why='FY25 49.8 days.', src='S05', sens='None'),
    dict(key='oca_pct', label='Other current assets / revenue', fmt=PCT, invariant=True,
         hist={y: '={WC:oca_pct}' for y in HIST}, vals=[0.047] * 6, why='FY25 4.7%.', src='S05', sens='None'),
    dict(key='ocl_pct', label='Other current liabilities / revenue', fmt=PCT, invariant=True,
         hist={y: '={WC:ocl_pct}' for y in HIST}, vals=[0.127] * 6, why='FY25 12.7%.', src='S05', sens='None'),
    dict(key='capex_pct', label='Capex / revenue', fmt=PCT, invariant=True,
         hist={y: '={CF:capex_pct}' for y in HIST}, vals=[0.035, 0.035, 0.030, 0.030, 0.030, 0.030],
         why='FY24 4.9% (logistics/HQ build), FY25 3.4% (S04; S05).', src='S04; S05', sens='DCF'),
    dict(key='lease_pay_pct', label='Lease payments / revenue', fmt=PCT, invariant=True,
         hist={y: '={CF:lease_pay_pct}' for y in HIST}, vals=[0.059] * 6, why='FY25 5.9%.', src='S05',
         sens='DCF (lease-adjusted FCFF)'),
    dict(key='lease_liab_pct', label='Lease liabilities / revenue', fmt=PCT, invariant=True,
         hist={y: '={CF:lease_liab}/{IS:revenue}' for y in HIST}, vals=[0.105] * 6, why='FY25 10.5%.',
         src='S05', sens='EV/EBITDA bridge'),
    dict(key='dep_ppe_pct', label='PP&E depreciation / revenue', fmt=PCT2, invariant=True,
         hist={y: '={CF:dep_ppe}/{IS:revenue}' for y in HIST}, vals=[0.018] * 6, why='FY25 1.7%; 1H26 1.8%.',
         src='S05; S07', sens='None'),
    dict(key='dep_rou_pct', label='Right-of-use depreciation / revenue', fmt=PCT2, invariant=True,
         hist={y: '={CF:dep_rou}/{IS:revenue}' for y in HIST}, vals=[0.059] * 6, why='FY25 6.0%.',
         src='S05', sens='None'),
    dict(key='amort_pct', label='Amortisation / revenue', fmt=PCT2, invariant=True,
         hist={y: '={CF:amort}/{IS:revenue}' for y in HIST}, vals=[0.0022] * 6, why='FY25 0.22%.', src='S05',
         sens='None'),
    # --- scenario-level macro drivers ---
    dict(sec='Scenario-level commodity, pricing-power and currency drivers'),
    dict(key='comm_scn', label='Input-price level vs base (applied from FY27E)', fmt=PCT,
         bear=[None, 0.10, 0.10, 0.10, 0.10, 0.10], base=[None, 0, 0, 0, 0, 0],
         bull=[None, -0.10, -0.10, -0.10, -0.10, -0.10],
         why='Bear: polyester/rubber keep rising; bull: 2026 spike reverses.', src='Analyst assumption; S13',
         sens='Commodity table'),
    dict(key='cons_pass', label='Consumer price pass-through of input-cost increase', fmt=PCT,
         bear=[None, 0.15, 0.40, 0.60, 0.60, 0.60], base=[None, 0.30, 0.60, 0.80, 0.80, 0.80],
         bull=[None, 0.40, 0.70, 0.90, 0.90, 0.90],
         why='Analyst assumption: brand owners reprice at season changes (6-12 months); weak demand limits FY27 '
             'pricing.', src='Analyst assumption', sens='Scenario columns'),
    dict(key='fx_scn', label='RMB vs HKD shift applied to valuation-date rate (+ = RMB appreciation)', fmt=PCT,
         bear=[-0.03], base=[0.0], bull=[0.02],
         why='Scenario-consistent currency: weaker China demand tends to coincide with a weaker RMB.',
         src='Analyst assumption; S14', sens='FX table'),
]


def build_assumptions():
    a = 'AS'
    b.ts_header(a, 'Assumptions - forecast drivers by scenario',
                'Live rows (bold) = CHOOSE(scenario selector, Bear, Base, Bull). Edit the blue Bear/Base/Bull rows. '
                'FY2026E column = 2H26E assumption where stated (FY26E = 1H26A + 2H26E, see FY26 Bridge).',
                extra=A_COLS)
    ws = b.ws[a]
    for L, w in (('O', 70), ('P', 22), ('Q', 26)):
        ws.column_dimensions[L].width = w
    # scenario selector sits above the table (row 2/3)
    b.text(a, 'F2', 'Scenario selector (1 = Bear, 2 = Base, 3 = Bull):', bold=True)
    b.put(a, 'K2', 2, fmt='0', bold=True, fill=FILL_KEY)
    b.cells['scenario'] = (a, 'K', 2)
    b.put(a, 'L2', '=CHOOSE({$scenario},"Bear case","Base case","Bull case")', bold=True)
    dv = DataValidation(type='whole', operator='between', formula1='1', formula2='3', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add('K2')
    for d in DRIVERS:
        if 'sec' in d:
            b.section(a, d['sec'], last_col=17)
            continue
        key, fmt, unit = d['key'], d['fmt'], d.get('unit', '%' if d['fmt'] in (PCT, PCT2) else '')
        if d.get('invariant'):
            spec = dict(d.get('hist', {}))
            for y, v in zip(FCST, d['vals']):
                if v is not None:
                    spec[y] = v
            r = b.ts_row(a, key, d['label'] + '  [all scenarios]', unit, spec, src='', fmt=fmt, bold=True)
        else:
            spec = dict(d.get('hist', {}))
            for i, y in enumerate(FCST):
                if any(i < len(d[c]) and d[c][i] is not None for c in ('bear', 'base', 'bull')):
                    spec[y] = (f'=CHOOSE({{$scenario}},{{{key}__bear}},{{{key}__base}},{{{key}__bull}})')
            r = b.ts_row(a, key, d['label'], unit, spec, fmt=fmt, bold=True)
            for case in ('bear', 'base', 'bull'):
                vals = {y: v for y, v in zip(FCST, d[case]) if v is not None}
                b.ts_row(a, f'{key}__{case}', f'    {case.title()}', unit, vals, fmt=fmt, years=FCST)
        b.text(a, f'O{r}', d['why'], wrap=True)
        b.text(a, f'P{r}', d['src'], italic=True, color=GREY, wrap=True)
        b.text(a, f'Q{r}', d['sens'], italic=True, color=GREY, wrap=True)


# =============================================================================================
# FY26 Bridge: FY26E = 1H26A + 2H26E
# =============================================================================================
def build_bridge():
    a = 'BR'
    b.title(a, 'FY2026E bridge - 1H26 reported + 2H26 estimate',
            '2H25A = FY25A - 1H25A. 2H26E = 2H25A x (1 + 2H growth) or 2H26E revenue x 2H margin (Assumptions, '
            'FY2026E column). FY26E feeds the Income Statement and Revenue Build.')
    r = b.take_row(a)
    heads = ['RMB m', 'Unit', 'FY2025A', '1H2025A', '2H2025A', '1H2026A', '2H2026E', 'FY2026E', '2H YoY',
             'FY YoY', 'Basis for 2H26E']
    for i, h in enumerate(heads):
        b.text(a, f'{chr(65 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    ws = b.ws[a]
    for L, w in zip('ABCDEFGHIJK', [46, 8, 11, 11, 11, 11, 11, 11, 9, 9, 60]):
        ws.column_dimensions[L].width = w
    ws.freeze_panes = 'C5'

    def row(key, label, cols, fmt=NUM, bold=False, basis=''):
        rr = b.take_row(a, key)
        b.text(a, f'A{rr}', label, bold=bold)
        for col, v in cols.items():
            b.put(a, f'{col}{rr}', v, fmt=fmt, bold=bold, fill=FILL_EST if col == 'G' else None)
        if basis:
            b.text(a, f'K{rr}', basis, italic=True, color=GREY)
        return rr

    def yoy(key):
        return {'I': f'={{{key}@G}}/{{{key}@E}}-1', 'J': f'={{{key}@H}}/{{{key}@C}}-1'}

    def hist_cols(key, hf):
        return {'C': f'={{HF:{hf}@H}}', 'D': f'={{HF:{hf}@I}}', 'E': f'={{{key}@C}}-{{{key}@D}}',
                'F': f'={{HF:{hf}@J}}', 'H': f'={{{key}@F}}+{{{key}@G}}'}

    def grow(key, hf, gkey, label, basis):
        cols = hist_cols(key, hf)
        cols['G'] = f'={{{key}@E}}*(1+{{AS:{gkey}@2026}})'
        cols.update(yoy(key))
        row(key, label, cols, basis=basis)

    b.section(a, 'Revenue', last_col=11)
    grow('anta_dr', 'anta_direct_retail', 'anta_dr_g_2h', 'ANTA brand - DTC direct retail', '2H25A x (1 + growth)')
    grow('anta_fw', 'anta_fw', 'anta_fw_g_2h', 'ANTA brand - franchise + wholesale and others',
         '2H25A x (1 + growth); FY figures = DTC franchise + traditional wholesale')
    grow('anta_ec', 'anta_ecom', 'anta_ec_g', 'ANTA brand - e-commerce', '2H25A x (1 + growth)')
    cols = {c: f'={{anta_dr@{c}}}+{{anta_fw@{c}}}' for c in 'CDEFGH'}
    cols.update(yoy('anta_off'))
    row('anta_off', 'ANTA brand - offline (direct retail + franchise/wholesale)', cols)
    cols = {c: f'={{anta_off@{c}}}+{{anta_ec@{c}}}' for c in 'CDEFGH'}
    cols.update(yoy('anta'))
    row('anta', 'ANTA brand revenue', cols, bold=True)
    grow('fila', 'rev_fila', 'fila_g_2h', 'FILA brand revenue', '2H25A x (1 + growth)')
    grow('oth', 'rev_other', 'oth_g_2h', 'All other brands revenue', '2H25A x (1 + growth); incl. JACK WOLFSKIN')
    cols = {c: f'={{anta@{c}}}+{{fila@{c}}}+{{oth@{c}}}' for c in 'CDEFGH'}
    cols.update(yoy('revenue'))
    row('revenue', 'Group revenue', cols, bold=True)
    row('rev_chk', 'Check: segments vs reported revenue (should be 0)',
        {c: f'={{revenue@{c}}}-{{HF:revenue@{h}}}' for c, h in (('C', 'H'), ('D', 'I'), ('F', 'J'))}, fmt=CHK)
    b.section(a, 'Gross profit and segment results', last_col=11)
    for k, hf, seg, gm, lab in (('gp_anta', 'gp_anta', 'anta', 'gm_anta', 'ANTA'),
                                ('gp_fila', 'gp_fila', 'fila', 'gm_fila', 'FILA'),
                                ('gp_oth', 'gp_other', 'oth', 'gm_oth', 'All other brands')):
        cols = hist_cols(k, hf)
        cols['G'] = f'={{{seg}@G}}*{{AS:{gm}@2026}}'
        cols.update(yoy(k))
        row(k, f'{lab} gross profit', cols, basis='2H26E revenue x 2H gross margin')
    cols = {c: f'={{gp_anta@{c}}}+{{gp_fila@{c}}}+{{gp_oth@{c}}}' for c in 'CDEFGH'}
    cols.update(yoy('gp'))
    row('gp', 'Group gross profit', cols, bold=True)
    for k, hf, seg, m, lab in (('res_anta', 'res_anta', 'anta', 'opm_anta', 'ANTA'),
                               ('res_fila', 'res_fila', 'fila', 'opm_fila', 'FILA'),
                               ('res_oth', 'res_other', 'oth', 'opm_oth', 'All other brands')):
        cols = hist_cols(k, hf)
        cols['G'] = f'={{{seg}@G}}*{{AS:{m}@2026}}'
        cols.update(yoy(k))
        row(k, f'{lab} segment result', cols, basis='2H26E revenue x 2H segment margin')
    cols = hist_cols('res_hq', 'res_hq')
    cols['G'] = '={AS:hq_cost@2026}'
    row('res_hq', 'Headquarters and unallocated', cols, basis='Assumption')
    cols = {c: f'={{res_anta@{c}}}+{{res_fila@{c}}}+{{res_oth@{c}}}+{{res_hq@{c}}}' for c in 'CDEFGH'}
    cols.update(yoy('op'))
    row('op', 'Operating profit', cols, bold=True)
    row('op_chk', 'Check: vs reported operating profit (should be 0)',
        {c: f'={{op@{c}}}-{{HF:operating_profit@{h}}}' for c, h in (('C', 'H'), ('D', 'I'), ('F', 'J'))}, fmt=CHK)
    cols = hist_cols('other_inc', 'other_net_income')
    cols['G'] = '={revenue@G}*{AS:other_inc_pct@2026}'
    row('other_inc', 'Other net income', cols, basis='2H revenue x ratio')
    cols = hist_cols('admin', 'admin')
    cols['G'] = '={revenue@G}*{AS:admin_pct@2026}'
    row('admin', 'Administrative expenses (positive = cost)', cols, basis='2H revenue x ratio')
    b.section(a, 'Below operating profit', last_col=11)
    cols = hist_cols('nfi', 'net_finance_income')
    cols['G'] = '={AS:nfi_2h@2026}'
    row('nfi', 'Net finance income', cols, basis='Assumption')
    cols = hist_cols('assoc', 'assoc_jv')
    cols['G'] = '={assoc@E}*(1+{AS:assoc_amer_g@2026})'
    cols.update(yoy('assoc'))
    row('assoc', 'Share of associates excl. PUMA (mainly Amer Sports)', cols, basis='2H25A x (1 + growth)')
    row('puma', 'Share of PUMA SE results (from completion, Oct-26)',
        {'C': 0, 'D': 0, 'E': '={puma@C}-{puma@D}', 'F': 0, 'G': '={AS:assoc_puma@2026}',
         'H': '={puma@F}+{puma@G}'}, basis='Analyst estimate (Q4-26 only)')
    cols = hist_cols('one_off', 'one_off_gains')
    cols['G'] = 0
    row('one_off', 'Amer Sports dilution / CB repurchase gains', cols, basis='None assumed')
    cols = {c: f'={{op@{c}}}+{{nfi@{c}}}+{{assoc@{c}}}+{{puma@{c}}}+{{one_off@{c}}}' for c in 'CDEFGH'}
    row('pbt', 'Profit before tax', cols, bold=True)
    row('pbt_chk', 'Check: vs reported PBT (should be 0)',
        {c: f'={{pbt@{c}}}-{{HF:pbt@{h}}}' for c, h in (('C', 'H'), ('D', 'I'), ('F', 'J'))}, fmt=CHK)
    cols = hist_cols('tax', 'tax')
    cols['G'] = '=({pbt@G}-{assoc@G}-{puma@G}-{one_off@G})*{AS:tax_rate@2026}'
    row('tax', 'Taxation (positive = charge)', cols, basis='(PBT - associates - one-offs) x tax rate')
    cols = hist_cols('nci', 'nci_profit')
    cols['G'] = ('=({res_fila@G}*{AS:nci_fila@2026}+{res_oth@G}*{AS:nci_oth@2026})'
                 '*(1-{AS:tax_rate@2026})')
    row('nci', 'Non-controlling interests (positive = deduction)', cols,
        basis='(FILA result x 15% + other brands result x 38%) x (1 - tax)')
    cols = {c: f'={{pbt@{c}}}-{{tax@{c}}}-{{nci@{c}}}' for c in 'CDEFGH'}
    cols.update(yoy('attrib'))
    row('attrib', 'Profit attributable to shareholders', cols, bold=True)
    row('attrib_chk', 'Check: vs reported attributable profit (should be 0)',
        {c: f'={{attrib@{c}}}-{{HF:attrib_profit@{h}}}' for c, h in (('C', 'H'), ('D', 'I'), ('F', 'J'))},
        fmt=CHK)


# =============================================================================================
# Revenue Build
# =============================================================================================
def build_revenue():
    a = 'RB'
    b.ts_header(a, 'Revenue build - brand segments, channels, geography and product',
                'Segments are the primary build (stores x productivity + e-commerce). Channel, geography and product '
                'are alternative VIEWS of the same revenue: each reconciles to group revenue and must not be added '
                'together.')
    b.section(a, 'A. ANTA brand (incl. ANTA KIDS) - offline = average stores x revenue per store; plus e-commerce')
    b.ts_row(a, 'anta_stores', 'ANTA + ANTA KIDS stores, year end', 'stores',
             {'hist': '={HF:stores_anta}+{HF:stores_anta_kids}', 'fcst': '={AS:anta_stores}'}, src='S02-S07')
    b.ts_row(a, 'anta_avg_stores', 'Average stores', 'stores',
             {y: '=AVERAGE({anta_stores[-1]},{anta_stores})' for y in YEARS if y >= 2022}, fmt=NUM)
    b.ts_row(a, 'anta_offline', 'ANTA brand offline revenue (DTC + franchise + wholesale)', 'RMB m',
             {'hist': '={HF:rev_anta}-{HF:anta_ecom}', 2026: '={BR:anta_off@H}',
              'f27': '={anta_rps}*{anta_avg_stores}'})
    b.ts_row(a, 'anta_rps', 'Offline revenue per average store', 'RMB m',
             {**{y: '={anta_offline}/{anta_avg_stores}' for y in range(2022, 2027)},
              'f27': '={anta_rps[-1]}*(1+{AS:anta_prod_g})'}, fmt=NUM3)
    b.ts_row(a, 'anta_rps_g', '  growth', '%', {y: '={anta_rps}/{anta_rps[-1]}-1' for y in YEARS if y >= 2023},
             fmt=PCT, italic=True)
    b.ts_row(a, 'anta_dr_share', 'Direct retail share of offline', '%',
             {2024: '={HF:anta_direct_retail}/{anta_offline}', 2025: '={HF:anta_direct_retail}/{anta_offline}',
              2026: '={BR:anta_dr@H}/{anta_offline}', 'f27': '={AS:anta_dr_share}'}, fmt=PCT)
    b.ts_row(a, 'anta_dr', '  DTC direct retail', 'RMB m',
             {2024: '={HF:anta_direct_retail}', 2025: '={HF:anta_direct_retail}', 2026: '={BR:anta_dr@H}',
              'f27': '={anta_offline}*{anta_dr_share}'})
    b.ts_row(a, 'anta_fw', '  Franchise + wholesale and others', 'RMB m',
             {2024: '={HF:anta_fw}', 2025: '={HF:anta_fw}', 2026: '={BR:anta_fw@H}',
              'f27': '={anta_offline}-{anta_dr}'})
    b.ts_row(a, 'anta_dtc_old', '  Memo: DTC incl. franchise (pre-FY24 definition)', 'RMB m',
             {y: '={HF:anta_dtc_old}' for y in (2021, 2022, 2023, 2024)}, italic=True)
    b.ts_row(a, 'anta_wh_old', '  Memo: traditional wholesale (pre-FY24 definition)', 'RMB m',
             {y: '={HF:anta_wholesale_old}' for y in HIST}, italic=True)
    b.ts_row(a, 'anta_ecom', 'ANTA brand e-commerce', 'RMB m',
             {'hist': '={HF:anta_ecom}', 2026: '={BR:anta_ec@H}', 'f27': '={anta_ecom[-1]}*(1+{AS:anta_ec_g})'})
    b.ts_row(a, 'anta_rev', 'ANTA brand revenue', 'RMB m', '={anta_offline}+{anta_ecom}', bold=True, top=True)
    b.ts_row(a, 'anta_g', '  growth', '%', {y: '={anta_rev}/{anta_rev[-1]}-1' for y in YEARS if y >= 2022},
             fmt=PCT, italic=True)
    b.ts_row(a, 'anta_ecom_share', '  e-commerce share of ANTA brand', '%', '={anta_ecom}/{anta_rev}', fmt=PCT,
             italic=True)
    b.section(a, 'B. FILA (incl. FILA KIDS, FILA FUSION) - average stores x revenue per store (all channels)')
    b.ts_row(a, 'fila_stores', 'FILA stores, year end', 'stores', {'hist': '={HF:stores_fila}',
                                                                    'fcst': '={AS:fila_stores}'}, src='S02-S07')
    b.ts_row(a, 'fila_avg_stores', 'Average stores', 'stores',
             {y: '=AVERAGE({fila_stores[-1]},{fila_stores})' for y in YEARS if y >= 2022})
    b.ts_row(a, 'fila_rev', 'FILA revenue', 'RMB m',
             {'hist': '={HF:rev_fila}', 2026: '={BR:fila@H}', 'f27': '={fila_rps}*{fila_avg_stores}'},
             bold=True)
    b.ts_row(a, 'fila_rps', 'Revenue per average store', 'RMB m',
             {**{y: '={fila_rev}/{fila_avg_stores}' for y in range(2022, 2027)},
              'f27': '={fila_rps[-1]}*(1+{AS:fila_prod_g})'}, fmt=NUM3)
    b.ts_row(a, 'fila_rps_g', '  growth', '%', {y: '={fila_rps}/{fila_rps[-1]}-1' for y in YEARS if y >= 2023},
             fmt=PCT, italic=True)
    b.ts_row(a, 'fila_g', '  FILA revenue growth', '%', {y: '={fila_rev}/{fila_rev[-1]}-1' for y in YEARS
                                                         if y >= 2022}, fmt=PCT, italic=True)
    b.section(a, 'C. All other brands (DESCENTE, KOLON SPORT, MAIA ACTIVE, JACK WOLFSKIN)')
    b.ts_row(a, 'jw_rev_pf', 'Memo: JACK WOLFSKIN FY25 full-year pro forma revenue', 'RMB m',
             {2025: '={HF:proforma_revenue}-{HF:revenue}+{HF:jw_revenue}'}, italic=True,
             src='Derived, S05 note 31')
    b.ts_row(a, 'jw_rev', 'JACK WOLFSKIN revenue', 'RMB m',
             {2025: '={HF:jw_revenue}', 2026: '={jw_rev_pf[-1]}*(1+{AS:jw_g})',
              'f27': '={jw_rev[-1]}*(1+{AS:jw_g})'}, src='FY25 = 7 months')
    b.ts_row(a, 'oth_exjw', 'Other brands excl. JACK WOLFSKIN', 'RMB m',
             {**{y: '={HF:rev_other}' for y in range(2021, 2025)}, 2025: '={HF:rev_other}-{jw_rev}',
              2026: '={BR:oth@H}-{jw_rev}', 'f27': '={oth_exjw[-1]}*(1+{AS:oth_org_g})'})
    b.ts_row(a, 'oth_rev', 'All other brands revenue', 'RMB m',
             {'hist': '={HF:rev_other}', 2026: '={BR:oth@H}', 'f27': '={oth_exjw}+{jw_rev}'}, bold=True)
    b.ts_row(a, 'oth_g', '  growth', '%', {y: '={oth_rev}/{oth_rev[-1]}-1' for y in YEARS if y >= 2022},
             fmt=PCT, italic=True)
    b.section(a, 'D. Group revenue (sum of brand segments)')
    b.ts_row(a, 'revenue', 'Group revenue', 'RMB m', '={anta_rev}+{fila_rev}+{oth_rev}', bold=True, top=True)
    b.ts_row(a, 'revenue_reported', '  Reported consolidated revenue', 'RMB m', {'hist': '={HF:revenue}'},
             italic=True, src='S02-S05')
    b.ts_row(a, 'rev_diff', '  Difference (should be 0)', 'RMB m', {'hist': '={revenue}-{revenue_reported}'},
             fmt=CHK, italic=True)
    b.ts_row(a, 'revenue_g', '  growth', '%', {y: '={revenue}/{revenue[-1]}-1' for y in YEARS if y >= 2022},
             fmt=PCT, italic=True)
    b.section(a, 'E. Channel view (alternative cut of the same revenue - do not add to segments)')
    b.ts_row(a, 'ch_anta_dr', 'ANTA direct retail (FY24+ definition)', 'RMB m',
             {y: '={anta_dr}' for y in YEARS if y >= 2024})
    b.ts_row(a, 'ch_anta_fw', 'ANTA franchise + wholesale (FY24+ definition)', 'RMB m',
             {y: '={anta_fw}' for y in YEARS if y >= 2024})
    b.ts_row(a, 'ch_anta_dtc_old', 'ANTA DTC incl. franchise (FY21-23 definition)', 'RMB m',
             {y: '={anta_dtc_old}' for y in (2021, 2022, 2023)})
    b.ts_row(a, 'ch_anta_wh_old', 'ANTA traditional wholesale (FY21-23 definition)', 'RMB m',
             {y: '={anta_wh_old}' for y in (2021, 2022, 2023)})
    b.ts_row(a, 'ch_anta_ec', 'ANTA e-commerce', 'RMB m', '={anta_ecom}')
    b.ts_row(a, 'ch_other_ec', 'FILA + other brands e-commerce (derived estimate)', 'RMB m',
             {'hist': '={HF:group_ecom_share}*{revenue}-{anta_ecom}',
              'fcst': '=({fila_rev}+{oth_rev})*{AS:nonanta_ecom_share}'})
    b.ts_row(a, 'ch_other_off', 'FILA + other brands offline, predominantly DTC (residual)', 'RMB m',
             '={fila_rev}+{oth_rev}-{ch_other_ec}')
    b.ts_row(a, 'ch_total', 'Channel view total', 'RMB m',
             '={ch_anta_dr}+{ch_anta_fw}+{ch_anta_dtc_old}+{ch_anta_wh_old}+{ch_anta_ec}+{ch_other_ec}'
             '+{ch_other_off}', bold=True, top=True)
    b.ts_row(a, 'ch_diff', '  Difference vs group revenue (should be 0)', 'RMB m', '={ch_total}-{revenue}',
             fmt=CHK, italic=True)
    b.ts_row(a, 'group_ecom', 'Group e-commerce revenue', 'RMB m', '={ch_anta_ec}+{ch_other_ec}')
    b.ts_row(a, 'group_ecom_share', '  share of group revenue', '%', '={group_ecom}/{revenue}', fmt=PCT,
             italic=True, src='Hist = disclosed share')
    b.ts_row(a, 'nonanta_ecom_share', '  FILA + other brands e-commerce share (derived)', '%',
             '={ch_other_ec}/({fila_rev}+{oth_rev})', fmt=PCT, italic=True)
    b.section(a, 'F. Geographic view - company reports a single region (China); international = JACK WOLFSKIN '
                 '(estimate)')
    b.ts_row(a, 'geo_intl', 'International - JACK WOLFSKIN (predominantly Europe; company-reported contribution)',
             'RMB m', {y: '={jw_rev}' for y in YEARS if y >= 2025})
    b.ts_row(a, 'geo_china', 'Mainland China, HK/Macau and other (residual)', 'RMB m',
             {y: '={revenue}-{geo_intl}' for y in YEARS})
    b.ts_row(a, 'geo_total', 'Geographic view total', 'RMB m', '={geo_intl}+{geo_china}', bold=True, top=True)
    b.ts_row(a, 'geo_diff', '  Difference vs group revenue (should be 0)', 'RMB m', '={geo_total}-{revenue}',
             fmt=CHK, italic=True)
    b.ts_row(a, 'geo_intl_share', '  International share', '%', '={geo_intl}/{revenue}', fmt=PCT, italic=True)
    b.section(a, 'G. Product view (alternative cut - footwear / apparel / accessories)')
    b.ts_row(a, 'prod_fw', 'Footwear', 'RMB m', {'hist': '={HF:rev_footwear}', 'fcst': '={revenue}*{AS:mix_fw}'})
    b.ts_row(a, 'prod_ap', 'Apparel', 'RMB m', {'hist': '={HF:rev_apparel}', 'fcst': '={revenue}*{AS:mix_ap}'})
    b.ts_row(a, 'prod_acc', 'Accessories', 'RMB m',
             {'hist': '={HF:rev_accessories}', 'fcst': '={revenue}-{prod_fw}-{prod_ap}'})
    b.ts_row(a, 'prod_total', 'Product view total', 'RMB m', '={prod_fw}+{prod_ap}+{prod_acc}', bold=True,
             top=True)
    b.ts_row(a, 'prod_diff', '  Difference vs group revenue (should be 0)', 'RMB m', '={prod_total}-{revenue}',
             fmt=CHK, italic=True)


# =============================================================================================
# Income Statement
# =============================================================================================
def build_is():
    a = 'IS'
    b.ts_header(a, 'Income statement - ANTA Sports (RMB m, company definitions)',
                'Costs negative. FY26E = 1H26A + 2H26E (FY26 Bridge). FY27E+ driven by Revenue Build, Assumptions and '
                'the Commodity Analysis input-cost effect.')
    seg = (('anta', 'rev_anta', 'gp_anta', 'res_anta', 'anta_rev', 'anta', 'ANTA brand'),
           ('fila', 'rev_fila', 'gp_fila', 'res_fila', 'fila_rev', 'fila', 'FILA'),
           ('oth', 'rev_other', 'gp_other', 'res_other', 'oth_rev', 'oth', 'All other brands'))
    b.section(a, 'Revenue')
    for s, hrev, _, _, rbk, brk, lab in seg:
        b.ts_row(a, f'rev_{s}', f'{lab} revenue', 'RMB m',
                 {'hist': f'={{HF:{hrev}}}', 2026: f'={{BR:{brk}@H}}', 'f27': f'={{RB:{rbk}}}'})
    b.ts_row(a, 'revenue', 'Revenue', 'RMB m', '={rev_anta}+{rev_fila}+{rev_oth}', bold=True, top=True)
    b.ts_row(a, 'rev_g', '  growth', '%', {y: '={revenue}/{revenue[-1]}-1' for y in YEARS if y >= 2022}, fmt=PCT,
             italic=True)
    b.section(a, 'Gross profit (pre-commodity effect, commodity input-cost effect, reported)')
    for s, _, hgp, _, _, brk, lab in seg:
        b.ts_row(a, f'gp_pre_{s}', f'{lab} gross profit before input-cost effect', 'RMB m',
                 {'hist': f'={{HF:{hgp}}}', 2026: f'={{BR:gp_{brk}@H}}', 'f27': f'={{rev_{s}}}*{{AS:gm_{s}}}'})
    for s, *_, lab in seg:
        b.ts_row(a, f'comm_{s}', f'{lab} input-cost effect (increase = cost)', 'RMB m',
                 {'fcst': f'={{CM:imp_{s}}}'}, italic=True)
    for s, *_, lab in seg:
        b.ts_row(a, f'gp_{s}', f'{lab} gross profit', 'RMB m', f'={{gp_pre_{s}}}-{{comm_{s}}}')
    b.ts_row(a, 'gross_profit', 'Gross profit', 'RMB m', '={gp_anta}+{gp_fila}+{gp_oth}', bold=True, top=True)
    b.ts_row(a, 'cogs', 'Cost of sales', 'RMB m', '=-({revenue}-{gross_profit})')
    b.ts_row(a, 'gm', 'Gross margin', '%', '={gross_profit}/{revenue}', fmt=PCT, bold=True)
    for s, *_, lab in seg:
        b.ts_row(a, f'gm_{s}', f'  {lab} gross margin', '%', f'={{gp_{s}}}/{{rev_{s}}}', fmt=PCT, italic=True)
    b.section(a, 'Operating expenses (selling & distribution = balancing item so that OP = sum of segment results)')
    b.ts_row(a, 'other_inc', 'Other net income', 'RMB m',
             {'hist': '={HF:other_net_income}', 2026: '={BR:other_inc@H}', 'f27': '={revenue}*{AS:other_inc_pct}'})
    b.ts_row(a, 'selling', 'Selling and distribution expenses', 'RMB m',
             {'hist': '=-{HF:selling_dist}', 'fcst': '={op}-{gross_profit}-{other_inc}-{admin}'})
    b.ts_row(a, 'admin', 'Administrative expenses (incl. R&D)', 'RMB m',
             {'hist': '=-{HF:admin}', 2026: '=-{BR:admin@H}', 'f27': '=-{revenue}*{AS:admin_pct}'})
    b.ts_row(a, 'sd_pct', '  S&D / revenue', '%', '=-{selling}/{revenue}', fmt=PCT, italic=True)
    b.ts_row(a, 'admin_pct', '  Admin / revenue', '%', '=-{admin}/{revenue}', fmt=PCT, italic=True)
    b.ts_row(a, 'rd_pct', '  Memo: R&D / revenue (reported)', '%', {'hist': '={HF:rd_ratio}'}, fmt=PCT,
             italic=True, src='S05')
    b.section(a, 'Segment results')
    for s, *_, lab in seg:
        b.ts_row(a, f'res_pre_{s}', f'{lab} result before input-cost effect', 'RMB m',
                 {'f27': f'={{rev_{s}}}*{{AS:opm_{s}}}'}, italic=True)
    for s, _, _, hres, _, brk, lab in seg:
        b.ts_row(a, f'res_{s}', f'{lab} segment result', 'RMB m',
                 {'hist': f'={{HF:{hres}}}', 2026: f'={{BR:res_{brk}@H}}',
                  'f27': f'={{res_pre_{s}}}-{{comm_{s}}}'})
    b.ts_row(a, 'res_hq', 'Headquarters and unallocated', 'RMB m',
             {'hist': '={HF:res_hq}', 2026: '={BR:res_hq@H}', 'f27': '={AS:hq_cost}'})
    b.ts_row(a, 'op', 'Operating profit', 'RMB m', '={res_anta}+{res_fila}+{res_oth}+{res_hq}', bold=True,
             top=True)
    b.ts_row(a, 'op_reported', '  Reported operating profit', 'RMB m', {'hist': '={HF:operating_profit}'},
             italic=True, src='S02-S05')
    b.ts_row(a, 'op_chk', '  Check: GP + other income + S&D + admin - OP (should be 0)', 'RMB m',
             '={gross_profit}+{other_inc}+{selling}+{admin}-{op}', fmt=CHK, italic=True)
    b.ts_row(a, 'opm', 'Operating margin', '%', '={op}/{revenue}', fmt=PCT, bold=True)
    for s, *_, lab in seg:
        b.ts_row(a, f'opm_{s}', f'  {lab} segment margin', '%', f'={{res_{s}}}/{{rev_{s}}}', fmt=PCT,
                 italic=True)
    b.ts_row(a, 'da', 'Depreciation and amortisation (incl. right-of-use)', 'RMB m', '={CF:da_total}')
    b.ts_row(a, 'ebitda', 'EBITDA (IFRS 16)', 'RMB m', '={op}+{da}', bold=True)
    b.ts_row(a, 'ebitda_m', '  EBITDA margin', '%', '={ebitda}/{revenue}', fmt=PCT, italic=True)
    b.section(a, 'Below operating profit')
    b.ts_row(a, 'int_income', 'Interest income on cash and deposits', 'RMB m',
             {'f27': '={CF:gross_cash[-1]}*{AS:dep_yield}'}, italic=True)
    b.ts_row(a, 'int_borrow', 'Interest on borrowings', 'RMB m',
             {'f27': '=-{CF:borrowings[-1]}*{AS:borrow_cost}'}, italic=True)
    b.ts_row(a, 'int_lease', 'Interest on lease liabilities', 'RMB m',
             {'f27': '=-{CF:lease_liab[-1]}*{AS:lease_rate}'}, italic=True)
    b.ts_row(a, 'nfi', 'Net finance income', 'RMB m',
             {'hist': '={HF:net_finance_income}', 2026: '={BR:nfi@H}',
              'f27': '={int_income}+{int_borrow}+{int_lease}'})
    b.ts_row(a, 'assoc_base', '  Associates excl. PUMA in RMB at base FX (memo)', 'RMB m',
             {'hist': '={HF:assoc_jv}', 2026: '={BR:assoc@H}',
              'f27': '={assoc_base[-1]}*(1+{AS:assoc_amer_g})'}, italic=True)
    b.ts_row(a, 'assoc_amer', 'Share of associates excl. PUMA (mainly Amer Sports)', 'RMB m',
             {'hist': '={assoc_base}', 2026: '={assoc_base}', 'f27': '={assoc_base}*{$usd_factor}'})
    b.ts_row(a, 'assoc_puma', 'Share of PUMA SE results', 'RMB m',
             {2026: '={BR:puma@H}', 'f27': '={AS:assoc_puma}*{$eur_factor}'})
    b.ts_row(a, 'one_off', 'Amer Sports dilution gains / CB repurchase gains', 'RMB m',
             {'hist': '={HF:one_off_gains}', 2026: '={BR:one_off@H}', 'f27': 0})
    b.ts_row(a, 'pbt', 'Profit before tax', 'RMB m', '={op}+{nfi}+{assoc_amer}+{assoc_puma}+{one_off}', bold=True,
             top=True)
    b.ts_row(a, 'pbt_reported', '  Reported PBT', 'RMB m', {'hist': '={HF:pbt}'}, italic=True)
    b.ts_row(a, 'tax', 'Taxation', 'RMB m',
             {'hist': '=-{HF:tax}', 2026: '=-{BR:tax@H}',
              'f27': '=-({pbt}-{assoc_amer}-{assoc_puma}-{one_off})*{AS:tax_rate}'})
    b.ts_row(a, 'tax_rate_eff', '  Tax rate on PBT excl. associates and one-offs', '%',
             '=-{tax}/({pbt}-{assoc_amer}-{assoc_puma}-{one_off})', fmt=PCT, italic=True)
    b.ts_row(a, 'profit', 'Profit for the year', 'RMB m', '={pbt}+{tax}')
    b.ts_row(a, 'nci', 'Non-controlling interests', 'RMB m',
             {'hist': '=-{HF:nci_profit}', 2026: '=-{BR:nci@H}',
              'f27': '=-({res_fila}*{AS:nci_fila}+{res_oth}*{AS:nci_oth})*(1-{AS:tax_rate})'})
    b.ts_row(a, 'attrib', 'Profit attributable to shareholders', 'RMB m', '={profit}+{nci}', bold=True, top=True)
    b.ts_row(a, 'attrib_reported', '  Reported attributable profit', 'RMB m', {'hist': '={HF:attrib_profit}'},
             italic=True)
    b.ts_row(a, 'adj_attrib', 'Adjusted attributable profit (excl. one-off gains)', 'RMB m',
             '={attrib}-{one_off}', bold=True)
    b.ts_row(a, 'adj_g', '  growth', '%', {y: '={adj_attrib}/{adj_attrib[-1]}-1' for y in YEARS if y >= 2022},
             fmt=PCT, italic=True)
    b.ts_row(a, 'ni_ex_assoc', 'Adjusted profit excl. associates (basis for P/E valuation)', 'RMB m',
             '={adj_attrib}-{assoc_amer}-{assoc_puma}')
    b.ts_row(a, 'core_npat', 'Core operating NPAT (OP after tax and NCI; excl. finance income)', 'RMB m',
             '={op}*(1-{tax_rate_eff})+{nci}')
    b.ts_row(a, 'nm', '  Adjusted net margin', '%', '={adj_attrib}/{revenue}', fmt=PCT, italic=True)
    b.section(a, 'Per share (RMB unless stated)')
    b.ts_row(a, 'shares_basic', 'Weighted average basic shares', 'm',
             {**{y: '={attrib_reported}/{HF:eps_basic}' for y in (2021, 2022, 2023)},
              2024: '={HF:shares_weighted_basic}', 2025: '={HF:shares_weighted_basic}', 'fcst': '={AS:shares_basic}'},
             fmt=NUM1, src='FY21-23 implied from EPS')
    b.ts_row(a, 'cb_shares', '2029 CB conversion shares (if dilutive)', 'm', {'fcst': '={HF:cb_conversion_shares@J}'},
             fmt=NUM1, src='S07 (HK$99.80)')
    b.ts_row(a, 'other_dil', 'Share-award dilution', 'm', {'fcst': 1.0}, fmt=NUM1, src='S05 note 8 (approx.)')
    b.ts_row(a, 'shares_dil', 'Weighted average diluted shares', 'm',
             {2025: '={HF:shares_diluted}', 'fcst': '={shares_basic}+{cb_shares}+{other_dil}'}, fmt=NUM1)
    b.ts_row(a, 'cb_int', 'CB interest add-back for diluted EPS', 'RMB m',
             {2025: '={HF:cb_interest_addback}', 'fcst': '={cb_int[-1]}'}, src='S05 note 8')
    b.ts_row(a, 'eps_basic', 'Basic EPS (reported / forecast)', 'RMB', {'hist': '={HF:eps_basic}',
                                                                        'fcst': '={attrib}/{shares_basic}'},
             fmt=NUM2, bold=True)
    b.ts_row(a, 'eps_basic_calc', '  Check: attributable profit / weighted shares', 'RMB',
             {2024: '={attrib}/{shares_basic}', 2025: '={attrib}/{shares_basic}'}, fmt=NUM2, italic=True)
    b.ts_row(a, 'eps_dil', 'Diluted EPS', 'RMB',
             {'hist': '={HF:eps_diluted}',
              'fcst': '=MIN({eps_basic},({attrib}+{cb_int})/{shares_dil})'}, fmt=NUM2)
    b.ts_row(a, 'eps_adj', 'Adjusted EPS (excl. one-off gains)', 'RMB', '={adj_attrib}/{shares_basic}', fmt=NUM2,
             bold=True)
    b.ts_row(a, 'eps_adj_g', '  growth', '%', {y: '={eps_adj}/{eps_adj[-1]}-1' for y in YEARS if y >= 2022},
             fmt=PCT, italic=True)
    b.ts_row(a, 'eps_ex_assoc', 'Adjusted EPS excl. associates', 'RMB', '={ni_ex_assoc}/{shares_basic}', fmt=NUM2)
    b.ts_row(a, 'eps_core', 'Core operating EPS', 'RMB', '={core_npat}/{shares_basic}', fmt=NUM2)
    b.section(a, 'Dividends')
    b.ts_row(a, 'dps_rmb', 'DPS (RMB)', 'RMB', {'fcst': '={AS:payout}*{eps_adj}'}, fmt=NUM2)
    b.ts_row(a, 'dps_interim_rmb', '  Interim DPS (RMB)', 'RMB',
             {2026: '={HF:dps_total@J}/100/{$fx_base}', 'f27': '={dps_rmb}*{AS:interim_share}'}, fmt=NUM2,
             italic=True, src='FY26 interim HK$1.51 declared (S07)')
    b.ts_row(a, 'dps_final_rmb', '  Final DPS (RMB)', 'RMB', {'fcst': '={dps_rmb}-{dps_interim_rmb}'}, fmt=NUM2,
             italic=True)
    b.ts_row(a, 'dps_hkd', 'DPS (HK$)', 'HK$', {'hist': '={HF:dps_total}/100', 'fcst': '={dps_rmb}*{$fx_eff}'},
             fmt=NUM2, bold=True, src='Hist = declared (S05)')
    b.ts_row(a, 'payout_calc', '  Payout on adjusted EPS', '%', {'fcst': '={dps_rmb}/{eps_adj}'}, fmt=PCT,
             italic=True)


# =============================================================================================
# Working capital
# =============================================================================================
def build_wc():
    a = 'WC'
    b.ts_header(a, 'Working capital schedule', 'Year-end balances. Forecast inventories and payables on COGS days, '
                                               'receivables on revenue days, other items as % of revenue.')
    b.ts_row(a, 'revenue', 'Revenue', 'RMB m', '={IS:revenue}')
    b.ts_row(a, 'cogs', 'Cost of sales (positive)', 'RMB m', '=-{IS:cogs}')
    b.section(a, 'Balances')
    b.ts_row(a, 'inv', 'Inventories', 'RMB m', {'hist': '={HF:inventories}', 'fcst': '={cogs}*{AS:inv_days}/365'})
    b.ts_row(a, 'rec', 'Trade receivables', 'RMB m',
             {'hist': '={HF:trade_receivables}', 'fcst': '={revenue}*{AS:rec_days}/365'})
    b.ts_row(a, 'oca', 'Other current assets', 'RMB m',
             {'hist': '={HF:other_current_assets}', 'fcst': '={revenue}*{AS:oca_pct}'})
    b.ts_row(a, 'pay', 'Trade payables', 'RMB m',
             {'hist': '={HF:trade_payables}', 'fcst': '={cogs}*{AS:pay_days}/365'})
    b.ts_row(a, 'ocl', 'Other current liabilities', 'RMB m',
             {'hist': '={HF:other_current_liabilities}', 'fcst': '={revenue}*{AS:ocl_pct}'})
    b.ts_row(a, 'nwc', 'Net working capital', 'RMB m', '={inv}+{rec}+{oca}-{pay}-{ocl}', bold=True, top=True)
    b.ts_row(a, 'd_nwc', 'Increase / (decrease) in NWC', 'RMB m',
             {y: '={nwc}-{nwc[-1]}' for y in YEARS if y >= 2022})
    b.section(a, 'Ratios')
    b.ts_row(a, 'inv_days', 'Inventory days', 'days', '={inv}/{cogs}*365', fmt=NUM1)
    b.ts_row(a, 'rec_days', 'Receivable days', 'days', '={rec}/{revenue}*365', fmt=NUM1)
    b.ts_row(a, 'pay_days', 'Payable days', 'days', '={pay}/{cogs}*365', fmt=NUM1)
    b.ts_row(a, 'ccc', 'Cash conversion cycle (inventory + receivable - payable days)', 'days',
             '={inv_days}+{rec_days}-{pay_days}', fmt=NUM1)
    b.ts_row(a, 'oca_pct', 'Other current assets / revenue', '%', '={oca}/{revenue}', fmt=PCT)
    b.ts_row(a, 'ocl_pct', 'Other current liabilities / revenue', '%', '={ocl}/{revenue}', fmt=PCT)
    b.ts_row(a, 'nwc_pct', 'NWC / revenue', '%', '={nwc}/{revenue}', fmt=PCT)


# =============================================================================================
# Cash flow and net cash
# =============================================================================================
def build_cf():
    a = 'CF'
    b.ts_header(a, 'Cash flow, net cash bridge, D&A, capex and leases',
                'Historical: reported operating cash flow with a balancing line to the reported change in net cash. '
                'Forecast: indirect method from EBITDA. Net cash = cash + deposits - borrowings (excl. leases).')
    b.section(a, 'D&A')
    for k, hk, ak, lab in (('dep_ppe', 'dep_ppe', 'dep_ppe_pct', 'Depreciation of PP&E'),
                           ('dep_rou', 'dep_rou', 'dep_rou_pct', 'Depreciation of right-of-use assets'),
                           ('amort', 'amortisation', 'amort_pct', 'Amortisation of intangibles')):
        b.ts_row(a, k, lab, 'RMB m', {'hist': f'={{HF:{hk}}}', 'fcst': f'={{IS:revenue}}*{{AS:{ak}}}'})
    b.ts_row(a, 'da_total', 'Total D&A', 'RMB m', '={dep_ppe}+{dep_rou}+{amort}', bold=True, top=True)
    b.section(a, 'Cash flow')
    b.ts_row(a, 'op', 'Operating profit', 'RMB m', '={IS:op}')
    b.ts_row(a, 'ebitda', 'EBITDA', 'RMB m', '={op}+{da_total}')
    b.ts_row(a, 'tax_paid', 'Tax paid (= P&L charge)', 'RMB m', '={IS:tax}')
    b.ts_row(a, 'd_nwc', '(Increase) / decrease in NWC', 'RMB m', {y: '=-{WC:d_nwc}' for y in YEARS if y >= 2022})
    b.ts_row(a, 'ocf_model', 'Operating cash flow - model definition', 'RMB m',
             {y: '={ebitda}+{tax_paid}+{d_nwc}' for y in YEARS if y >= 2022})
    b.ts_row(a, 'ocf', 'Operating cash flow (reported / forecast)', 'RMB m',
             {'hist': '={HF:ocf}', 'fcst': '={ocf_model}'}, bold=True, src='Hist S02-S05')
    b.ts_row(a, 'ocf_diff', '  Memo: reported less model (interest, non-cash items, acquired WC)', 'RMB m',
             {y: '={ocf}-{ocf_model}' for y in HIST if y >= 2022}, italic=True)
    b.ts_row(a, 'capex', 'Capital expenditure', 'RMB m',
             {'hist': '=-{HF:capex}', 'fcst': '=-{IS:revenue}*{AS:capex_pct}'})
    b.ts_row(a, 'lease_pay', 'Lease payments (principal + interest)', 'RMB m',
             {'hist': '=-{HF:lease_payments}', 'fcst': '=-{IS:revenue}*{AS:lease_pay_pct}'})
    b.ts_row(a, 'fcf', 'Free cash flow after leases (pre-interest)', 'RMB m', '={ocf}+{capex}+{lease_pay}',
             bold=True, top=True)
    b.ts_row(a, 'net_int', 'Net interest received (excl. lease interest)', 'RMB m',
             {2026: '={IS:nfi}+2*{HF:lease_interest_1h@J}', 'f27': '={IS:int_income}+{IS:int_borrow}'},
             src='FY26: lease interest = 2 x 1H26')
    b.ts_row(a, 'div_paid', 'Dividends paid to shareholders', 'RMB m',
             {'hist': '=-{HF:dividends_paid}',
              2026: '=-({HF:dividends_paid@J}+{IS:dps_interim_rmb}*{IS:shares_basic})',
              'f27': '=-({IS:dps_final_rmb[-1]}*{IS:shares_basic[-1]}+{IS:dps_interim_rmb}*{IS:shares_basic})'},
             src='FY26 = FY25 final paid (S07) + FY26 interim')
    b.ts_row(a, 'nci_div', 'Dividends paid to non-controlling interests', 'RMB m',
             {2024: '=-{HF:nci_dividends_paid}', 2025: '=-{HF:nci_dividends_paid}',
              'fcst': '={IS:nci}*{AS:nci_div_payout}'})
    b.ts_row(a, 'acq', 'Acquisitions / investments (FY26: PUMA SE 29.06%)', 'RMB m',
             {2026: '=-{$puma_cost_rmb}', 'f27': 0}, src='S07; S27')
    b.ts_row(a, 'buyback', 'Share buybacks', 'RMB m', {'fcst': 0}, src='None assumed')
    b.ts_row(a, 'other_hist', 'Other / balancing (hist.: investments, FX, bank financing timing)', 'RMB m',
             {y: '={chg_net_cash}-({fcf}+{div_paid}+{nci_div})' for y in HIST if y >= 2022}, italic=True)
    b.ts_row(a, 'chg_net_cash', 'Change in net cash', 'RMB m',
             {**{y: '={net_cash}-{net_cash[-1]}' for y in HIST if y >= 2022},
              'fcst': '={fcf}+{net_int}+{div_paid}+{nci_div}+{acq}+{buyback}'}, bold=True, top=True)
    b.section(a, 'Net cash bridge and balance-sheet items used in valuation')
    b.ts_row(a, 'net_cash_open', 'Opening net cash', 'RMB m', {y: '={net_cash[-1]}' for y in YEARS if y >= 2022})
    b.ts_row(a, 'net_cash', 'Closing net cash (excl. leases)', 'RMB m',
             {'hist': '={HF:cash}+{HF:fixed_deposits}+{HF:pledged_deposits}-{HF:borrowings}',
              'fcst': '={net_cash_open}+{chg_net_cash}'}, bold=True)
    b.ts_row(a, 'borrowings', 'Borrowings incl. 2029 EUR convertible bonds', 'RMB m',
             {'hist': '={HF:borrowings}', 'fcst': '={borrowings[-1]}'}, src='Held flat (refinanced)')
    b.ts_row(a, 'gross_cash', 'Cash, deposits and pledged deposits', 'RMB m',
             {'hist': '={HF:cash}+{HF:fixed_deposits}+{HF:pledged_deposits}', 'fcst': '={net_cash}+{borrowings}'})
    b.ts_row(a, 'lease_liab', 'Lease liabilities', 'RMB m',
             {'hist': '={HF:lease_liabilities}', 'fcst': '={IS:revenue}*{AS:lease_liab_pct}'})
    b.ts_row(a, 'net_cash_leases', 'Net cash after lease liabilities', 'RMB m', '={net_cash}-{lease_liab}')
    b.ts_row(a, 'other_inv', 'Other investments (financial assets)', 'RMB m',
             {'hist': '={HF:other_investments}', 2026: '={HF:other_investments@J}', 'f27': '={other_inv[-1]}'},
             src='FY26E = 30-Jun-26 (S07)')
    b.section(a, 'Ratios')
    b.ts_row(a, 'capex_pct', 'Capex / revenue', '%', '=-{capex}/{IS:revenue}', fmt=PCT)
    b.ts_row(a, 'lease_pay_pct', 'Lease payments / revenue', '%', '=-{lease_pay}/{IS:revenue}', fmt=PCT)
    b.ts_row(a, 'fcf_conv', 'FCF after leases / adjusted attributable profit', '%', '={fcf}/{IS:adj_attrib}',
             fmt=PCT)


# =============================================================================================
# FX Analysis
# =============================================================================================
def build_fx():
    a = 'FX'
    b.title(a, 'FX analysis - RMB / HKD translation and currency sensitivity',
            'Convention used throughout the workbook: HKD per 1 RMB. HKD value = RMB value x HKD-per-RMB rate.')
    ws = b.ws[a]
    for L, w in zip('ABCDEFGHI', [54, 12, 13, 13, 13, 13, 13, 13, 40]):
        ws.column_dimensions[L].width = w
    b.section(a, 'A. Exchange-rate inputs (valuation date 27-Nov-2026)', last_col=9)
    r = b.take_row(a)
    for i, h in enumerate(['Item', 'Unit', 'Value', 'Observation', 'Published', 'Source', '', '', 'URL']):
        b.text(a, f'{chr(65 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)

    def fxin(name, label, unit, v, obs, pub, src, url='', fmt=FX4):
        rr = b.scalar(a, name, label, v, fmt=fmt, unit=unit, src=None, col='C')
        b.text(a, f'D{rr}', obs)
        b.text(a, f'E{rr}', pub)
        b.text(a, f'F{rr}', src, italic=True, color=GREY)
        b.text(a, f'I{rr}', url, italic=True, color=GREY)
        return rr

    cf = 'https://www.chinamoney.com.cn/english/bmkcpr/'
    fxin('cfets_hkdcny', 'CFETS central parity HKD/CNY (CNY per 1 HKD)', 'CNY', 0.85580, '27-Nov-2026',
         '27-Nov-2026 09:15', 'S14', cf)
    fxin('cfets_usdcny', 'CFETS central parity USD/CNY (CNY per 1 USD)', 'CNY', 6.7075, '27-Nov-2026',
         '27-Nov-2026 09:15', 'S14', cf)
    fxin('cfets_eurcny', 'CFETS central parity EUR/CNY (CNY per 1 EUR)', 'CNY', 7.3319, '27-Nov-2026',
         '27-Nov-2026 09:15', 'S14', cf)
    fxin('yahoo_cnyhkd', 'Market cross-check: CNY/HKD close (HKD per 1 CNY)', 'HKD', 1.17584, '27-Nov-2026',
         'retrieved 29-Nov-2026', 'S28 (secondary)', 'https://finance.yahoo.com/quote/CNYHKD=X')
    b.section(a, 'B. Rates used in the model', last_col=9)
    b.scalar(a, 'fx_base', 'Base rate: HKD per 1 RMB (= 1 / CFETS HKD/CNY)', '=1/{$cfets_hkdcny}', fmt=FX4,
             unit='HKD', bold=True)
    b.scalar(a, 'fx_vs_mkt', '  Difference vs market cross-check', '={$fx_base}/{$yahoo_cnyhkd}-1', fmt=PCT2,
             unit='%')
    b.scalar(a, 'fx_scn_link', 'Scenario shift (Assumptions, + = RMB appreciation)', '={AS:fx_scn@2026}', fmt=PCT,
             unit='%')
    b.scalar(a, 'fx_shock', 'Sensitivity shock input (+ = RMB appreciation vs HKD)', 0.0, fmt=PCT, unit='%',
             fill=FILL_KEY, src='Set by recalc.py for the sensitivity table; keep 0', src_col='D')
    b.scalar(a, 'fx_eff', 'Effective rate used: HKD per 1 RMB', '={$fx_base}*(1+{$fx_scn_link})*(1+{$fx_shock})',
             fmt=FX4, unit='HKD', bold=True, fill=FILL_KEY)
    b.scalar(a, 'usdhkd', 'USD/HKD (HKD per USD; held fixed - HKD peg)', '={$cfets_usdcny}/{$cfets_hkdcny}', fmt=FX4,
             unit='HKD')
    b.scalar(a, 'eurhkd', 'EUR/HKD (HKD per EUR; held fixed under RMB shock)', '={$cfets_eurcny}/{$cfets_hkdcny}',
             fmt=FX4, unit='HKD')
    b.scalar(a, 'usdcny_eff', 'Implied USD/CNY after RMB shift', '={$usdhkd}/{$fx_eff}', fmt=FX4, unit='CNY')
    b.scalar(a, 'eurcny_eff', 'Implied EUR/CNY after RMB shift', '={$eurhkd}/{$fx_eff}', fmt=FX4, unit='CNY')
    b.scalar(a, 'usd_factor', 'Translation factor for USD earnings into RMB (Amer Sports)',
             '={$usdcny_eff}/{$cfets_usdcny}', fmt=FX4)
    b.scalar(a, 'eur_factor', 'Translation factor for EUR earnings into RMB (PUMA)', '={$eurcny_eff}/{$cfets_eurcny}',
             fmt=FX4)
    b.section(a, 'C. EPS translation and forward P/E (live model)', last_col=9)
    r = b.take_row(a)
    for i, h in enumerate(['', 'Unit', 'FY2026E', 'FY2027E (FY+1)', 'FY2028E (FY+2)']):
        b.text(a, f'{chr(65 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    yrs = {'C': 2026, 'D': 2027, 'E': 2028}

    def trow(name, label, unit, tpl, fmt):
        rr = b.take_row(a, name)
        b.text(a, f'A{rr}', label)
        b.text(a, f'B{rr}', unit, italic=True, color=GREY)
        for col, y in yrs.items():
            b.put(a, f'{col}{rr}', tpl.replace('#Y', str(y)).replace('#C', col), fmt=fmt)
        return rr

    trow('eps_rmb', 'Basic EPS', 'RMB', '={IS:eps_basic@#Y}', NUM2)
    trow('eps_adj_rmb', 'Adjusted EPS (excl. one-offs)', 'RMB', '={IS:eps_adj@#Y}', NUM2)
    trow('fx_used', 'HKD per RMB', 'HKD', '={$fx_eff}', FX4)
    trow('eps_hkd', 'Basic EPS in HKD', 'HK$', '={eps_rmb@#C}*{fx_used@#C}', NUM2)
    trow('eps_adj_hkd', 'Adjusted EPS in HKD', 'HK$', '={eps_adj_rmb@#C}*{fx_used@#C}', NUM2)
    trow('price_used', 'Share price (27-Nov-2026 close)', 'HK$', '={$price}', NUM2)
    trow('pe', 'P/E on basic EPS', 'x', '={price_used@#C}/{eps_hkd@#C}', MULT)
    trow('pe_adj', 'P/E on adjusted EPS', 'x', '={price_used@#C}/{eps_adj_hkd@#C}', MULT)
    out('eps_hkd_2027', a, f"D{b.rows[(a, 'eps_hkd')]}")
    out('eps_hkd_2028', a, f"E{b.rows[(a, 'eps_hkd')]}")
    out('pe_2027', a, f"D{b.rows[(a, 'pe')]}")
    out('pe_2028', a, f"E{b.rows[(a, 'pe')]}")
    out('fx_eff', a, f"C{b.cells['fx_eff'][2]}")

    b.section(a, 'D. Mechanical translation only (formula; RMB EPS held constant)', last_col=9)
    r = b.take_row(a)
    for i, h in enumerate(['RMB vs HKD', 'Shock', 'HKD per RMB', 'FY27E EPS HK$', 'P/E FY27E', 'EPS chg',
                           'FY28E EPS HK$', 'P/E FY28E']):
        b.text(a, f'{chr(65 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    shocks = [(0.05, 'RMB +5% (appreciation)'), (0.03, 'RMB +3%'), (0.0, 'Base'), (-0.03, 'RMB -3%'),
              (-0.05, 'RMB -5% (depreciation)')]
    for s, lab in shocks:
        rr = b.take_row(a, f'mech_{int(round(s * 100)):+d}')
        b.text(a, f'A{rr}', lab)
        b.put(a, f'B{rr}', s, fmt=PCT)
        b.put(a, f'C{rr}', f'={{$fx_eff}}*(1+B{rr})', fmt=FX4)
        b.put(a, f'D{rr}', f'={{eps_rmb@D}}*C{rr}', fmt=NUM2)
        b.put(a, f'E{rr}', f'={{$price}}/D{rr}', fmt=MULT)
        b.put(a, f'F{rr}', f'=D{rr}/{{eps_hkd@D}}-1', fmt=PCT)
        b.put(a, f'G{rr}', f'={{eps_rmb@E}}*C{rr}', fmt=NUM2)
        b.put(a, f'H{rr}', f'={{$price}}/G{rr}', fmt=MULT)
    b.section(a, 'E. Full-model FX sensitivity (values from full recalculation by recalc.py: associates translated '
                 'at the shocked USD/CNY and EUR/CNY; USD- and EUR-denominated stakes and the EUR CB fixed in HKD)',
              last_col=9)
    r = b.take_row(a)
    cols = [('fx_eff', 'HKD per RMB', FX4), ('eps_2027', 'FY27E EPS RMB', NUM2),
            ('eps_hkd_2027', 'FY27E EPS HK$', NUM2), ('pe_2027', 'P/E FY27E', MULT),
            ('dcf_ps_hkd_now', 'DCF value/sh HK$ (now)', NUM2), ('tp', 'Target price HK$', NUM2),
            ('tp_chg', 'TP vs base', PCT)]
    b.text(a, f'A{r}', 'RMB vs HKD', bold=True, color=WHITE, fill=FILL_HEAD)
    b.text(a, f'B{r}', 'Shock', bold=True, color=WHITE, fill=FILL_HEAD)
    for i, (_, h, _) in enumerate(cols):
        b.text(a, f'{chr(67 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    run_ids = {0.05: 'fx_p5', 0.03: 'fx_p3', 0.0: 'base', -0.03: 'fx_m3', -0.05: 'fx_m5'}
    for s, lab in shocks:
        rid = run_ids[s]
        if rid != 'base':
            RUNS[rid] = {'fx_shock': s}
        rr = b.take_row(a, f'full_{rid}')
        b.text(a, f'A{rr}', lab)
        b.put(a, f'B{rr}', s, fmt=PCT)
        for i, (k, _, fmt) in enumerate(cols):
            L = chr(67 + i)
            if k == 'tp_chg':
                continue  # written below once the base row is known
            b.put(a, f'{L}{rr}', None, fmt=fmt, fill=FILL_RUN)
            TABLES.append({'sheet': SHEETS[a], 'cell': f'{L}{rr}', 'run': rid, 'out': k})
    # fix TP change formulas now that base row is known
    base_r = b.rows[(a, 'full_base')]
    for s, _ in shocks:
        rr = b.rows[(a, f'full_{run_ids[s]}')]
        b.put(a, f'I{rr}', f'=H{rr}/H{base_r}-1', fmt=PCT)
    b.section(a, 'F. Genuine operating currency exposure (vs mechanical translation)', last_col=9)
    notes = [
        ('Revenue currency', 'Revenue, costs and assets "predominantly attributable to a single geographical region, '
                             'which is China" (AR2025 note 1(a), S05). Sales and most sourcing are in RMB: RMB/HKD '
                             'movements are mainly a translation effect for HKD-based investors.'),
        ('JACK WOLFSKIN', 'EUR-based business; share of FY26E group revenue shown below. Not FX-flexed in the model '
                          '(immaterial; loss-making, so a weaker EUR slightly reduces losses in RMB).'),
        ('Associates', 'Amer Sports (USD) and PUMA (EUR) results are translated into RMB: an RMB appreciation '
                       'lowers their RMB contribution. Modelled via the translation factors above.'),
        ('Listed stakes', 'Amer Sports (NYSE, USD) and PUMA (XETRA, EUR) are valued at market in HKD: unchanged by an '
                          'RMB/HKD move; their value per share in RMB moves inversely.'),
        ('2029 convertible bonds', 'EUR1,500m zero-coupon CB (S07): a weaker RMB raises the RMB debt amount; fixed '
                                   'in HKD under the HKD-peg assumption.'),
        ('Monetary FX exposure', 'Net recognised exposure at 31-Dec-25 (AR2025 note 28(d), S05): HKD RMB1,397m, '
                                 'USD RMB(713)m, EUR RMB1,173m, RMB (non-RMB entities) RMB285m - small relative to '
                                 'equity of RMB65.8bn.'),
        ('Dividends', 'Declared and paid in HKD from RMB earnings: an RMB depreciation lowers HKD dividends at a '
                      'constant RMB payout ratio.'),
    ]
    for k, t in notes:
        rr = b.take_row(a)
        b.text(a, f'A{rr}', k, bold=True)
        b.text(a, f'B{rr}', t, wrap=True)
        b.ws[a].merge_cells(f'B{rr}:I{rr}')
        b.ws[a].row_dimensions[rr].height = 30
    b.scalar(a, 'jw_share_26', 'JACK WOLFSKIN share of FY26E revenue', '={RB:jw_rev@2026}/{IS:revenue@2026}',
             fmt=PCT, unit='%')
    b.scalar(a, 'assoc_share_27', 'Associates share of FY27E PBT', '=({IS:assoc_amer@2027}+{IS:assoc_puma@2027})'
                                                                    '/{IS:pbt@2027}', fmt=PCT, unit='%')


# =============================================================================================
# Commodity analysis
# =============================================================================================
def build_cm():
    a = 'CM'
    b.ts_header(a, 'Commodity and input-cost analysis - textile fibres, rubber and footwear polymers',
                'Input prices: NBS "market prices of important means of production" (dekadal, RMB/tonne, S13). '
                'Chain: input price -> material cost -> COGS (after supplier absorption, hedging and consumer '
                'pass-through) -> GM -> segment result -> EPS. FY26E effect = 0 (FY26 COGS reflect FY26 procurement).')
    ws = b.ws[a]
    raw = read_csv('data/raw/macro/nbs_means_of_production_prices.csv')
    inputs = [('cotton_grade3_rmb_t', 'Cotton (white cotton grade III)'),
              ('polyester_poy_rmb_t', 'Polyester filament POY 150D/48F'),
              ('natural_rubber_rmb_t', 'Natural rubber (SCRWF)'),
              ('butadiene_rubber_rmb_t', 'Butadiene rubber BR9000'),
              ('lldpe_rmb_t', 'LLDPE (proxy for EVA/PU foam feedstock)')]
    # --- raw data block placed at the bottom (rows from 120)
    top = 120
    b.text(a, f'A{top - 2}', 'Raw data: NBS dekadal prices (RMB/tonne). Period end date; URL relative to '
                             'https://www.stats.gov.cn/english/PressRelease/', bold=True)
    for i, h in enumerate(['Period end', 'Period'] + [x[1] for x in inputs] + ['Source URL']):
        b.text(a, f'{chr(65 + i)}{top - 1}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    for j, row in enumerate(raw):
        rr = top + j
        d = dt.datetime.strptime(row['period_end'], '%Y-%m-%d')
        b.put(a, f'A{rr}', d, fmt=DATE, color=BLUE)
        b.text(a, f'B{rr}', row['period_label'])
        for i, (k, _) in enumerate(inputs):
            b.put(a, f'{chr(67 + i)}{rr}', float(row[k]), fmt=NUM1)
        b.text(a, f'H{rr}', row['source_url'], italic=True, color=GREY)
    last = top + len(raw) - 1
    rng = lambda L: f'${L}${top}:${L}${last}'  # noqa: E731

    # --- scalar block rows 6.. in columns A-I (custom layout above the year block)
    b.next_row[a] = 6
    b.section(a, 'A. Input price evidence (procurement windows)')
    b.scalar(a, 'w26_start', 'FY26 COGS procurement window - start', dt.datetime(2025, 4, 1), fmt=DATE,
             src='Analyst: inventory c.145 days + OEM lead time (S05)', src_col='E')
    b.scalar(a, 'w26_end', 'FY26 COGS procurement window - end', dt.datetime(2026, 3, 31), fmt=DATE)
    b.scalar(a, 'w27_start', 'FY27 COGS procurement window - start', dt.datetime(2026, 4, 1), fmt=DATE)
    b.scalar(a, 'w27_end', 'FY27 window - latest available observation (proxy for full window)',
             dt.datetime(2026, 11, 20), fmt=DATE, src='Prices assumed flat at the Apr-Nov 2026 average', src_col='E')
    r = b.take_row(a)
    for i, h in enumerate(['Input', 'Unit', 'FY26 window avg', 'FY27 window avg', 'Change', 'Latest',
                           'Year-ago', 'YoY latest']):
        b.text(a, f'{chr(65 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    keys = ['cotton', 'poly', 'nr', 'br', 'lldpe']
    for i, ((_, lab), k) in enumerate(zip(inputs, keys)):
        L = chr(67 + i)
        rr = b.take_row(a, f'px_{k}')
        b.text(a, f'A{rr}', lab)
        b.text(a, f'B{rr}', 'RMB/t', italic=True, color=GREY)
        b.put(a, f'C{rr}', f'=AVERAGEIFS({rng(L)},{rng("A")},">="&{{$w26_start}},{rng("A")},"<="&{{$w26_end}})',
              fmt=NUM)
        b.put(a, f'D{rr}', f'=AVERAGEIFS({rng(L)},{rng("A")},">="&{{$w27_start}},{rng("A")},"<="&{{$w27_end}})',
              fmt=NUM)
        b.put(a, f'E{rr}', f'=D{rr}/C{rr}-1', fmt=PCT)
        b.put(a, f'F{rr}', f'={L}{top}', fmt=NUM)
        b.put(a, f'G{rr}', f'=INDEX({rng(L)},MATCH(EDATE($A${top},-12),{rng("A")},0))', fmt=NUM)
        b.put(a, f'H{rr}', f'=F{rr}/G{rr}-1', fmt=PCT)
        b.cells[f'chg_{k}'] = (a, 'E', rr)
    b.section(a, 'B. Cost structure, basket weights and contractual offsets (analyst assumptions unless sourced)')
    r = b.take_row(a)
    for i, h in enumerate(['Item', '', 'Footwear', 'Apparel', 'Accessories', 'Basis']):
        b.text(a, f'{chr(65 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)

    def prow(name, label, fw, ap, acc, fmt, basis):
        rr = b.take_row(a, name)
        b.text(a, f'A{rr}', label)
        for L, v in zip('CDE', (fw, ap, acc)):
            b.put(a, f'{L}{rr}', v, fmt=fmt)
        b.text(a, f'F{rr}', basis, italic=True, color=GREY)
        return rr

    prow('w_cotton', 'Basket weight - cotton', 0.00, 0.35, 0.30, PCT, 'Analyst: cotton blends in apparel/accessories')
    prow('w_poly', 'Basket weight - polyester', 0.30, 0.55, 0.50, PCT, 'Polyester dominates sportswear fabrics/uppers')
    prow('w_nr', 'Basket weight - natural rubber', 0.15, 0.00, 0.00, PCT, 'Outsoles')
    prow('w_br', 'Basket weight - butadiene rubber', 0.15, 0.00, 0.00, PCT, 'Outsoles')
    prow('w_lldpe', 'Basket weight - EVA/PU foam (LLDPE proxy)', 0.40, 0.00, 0.00, PCT,
         'Midsoles; LLDPE used as a polyolefin proxy (EVA price not in NBS series)')
    prow('w_other', 'Basket weight - other (trims, packaging; no price change)', 0.00, 0.10, 0.20, PCT, 'Residual')
    prow('w_sum', 'Weights total (must be 100%)', '=SUM({w_cotton@C}:{w_other@C})', '=SUM({w_cotton@D}:{w_other@D})',
         '=SUM({w_cotton@E}:{w_other@E})', PCT, 'Check')
    prow('basket_chg', 'Basket price change FY27 vs FY26 window',
         *[f'={{w_cotton@{L}}}*{{$chg_cotton}}+{{w_poly@{L}}}*{{$chg_poly}}+{{w_nr@{L}}}*{{$chg_nr}}'
           f'+{{w_br@{L}}}*{{$chg_br}}+{{w_lldpe@{L}}}*{{$chg_lldpe}}' for L in 'CDE'], PCT, 'Weighted')
    prow('cogs_share', 'Share of FY25 COGS (from product gross profit, S05)',
         '=({HF:rev_footwear@H}-{HF:gp_footwear@H})/{HF:cogs@H}',
         '=({HF:rev_apparel@H}-{HF:gp_apparel@H})/{HF:cogs@H}',
         '=({HF:rev_accessories@H}-{HF:gp_accessories@H})/{HF:cogs@H}', PCT, 'S05 MD&A product GP')
    prow('mat_share', 'Raw-material share of product COGS', 0.40, 0.35, 0.30, PCT,
         'Not disclosed; industry cost-structure proxy for outsourced sportswear')
    prow('transmit', 'Pass-through of fibre/polymer price into material cost', 0.5, 0.5, 0.5, PCT,
         'Fabric/component prices include processing margin; fibre c.half of fabric cost')
    prow('self_share', 'Self-produced share of volume (supplier absorption not available)',
         '=AVERAGE({HF:selfprod_fw_anta@H},{HF:selfprod_fw_fila@H})',
         '=AVERAGE({HF:selfprod_ap_anta@H},{HF:selfprod_ap_fila@H})', 0.0, PCT, 'S05 supply chain section')
    prow('oem_absorb', 'Supplier (OEM) absorption on outsourced volume', 0.30, 0.30, 0.30, PCT,
         'Analyst: annual price negotiation shares part of the increase with suppliers')
    prow('eff_absorb', 'Effective supplier absorption', '={oem_absorb@C}*(1-{self_share@C})',
         '={oem_absorb@D}*(1-{self_share@D})', '={oem_absorb@E}*(1-{self_share@E})', PCT, 'Formula')
    prow('hedge', 'Commodity hedge ratio', 0.0, 0.0, 0.0, PCT,
         'No commodity hedging disclosed in AR2025 (S05); raw materials inventory only RMB298m')
    b.scalar(a, 'comm_shock', 'Sensitivity shock to input-price level (applied from FY27E)', 0.0, fmt=PCT,
             fill=FILL_KEY, src='Set by recalc.py for the sensitivity table; keep 0', src_col='E')

    # --- year block
    b.skip(a)
    r = b.take_row(a)
    b.text(a, f'A{r}', 'C. Flow-through by year (RMB m)', bold=True, color=WHITE, fill=FILL_HEAD)
    for y in YEARS:
        b.text(a, f'{ycol(y)}{r}', f"FY{y}{'A' if y <= 2025 else 'E'}", bold=True, color=WHITE, fill=FILL_HEAD,
               align='right')
    prods = (('fw', 'C', 'Footwear'), ('ap', 'D', 'Apparel'), ('acc', 'E', 'Accessories'))
    for p, L, lab in prods:
        b.ts_row(a, f'lvl_{p}', f'{lab}: input-price level vs FY26 window', '%',
                 {2026: 0, 'f27': f'=(1+{{basket_chg@{L}}})*(1+{{AS:comm_scn}})*(1+{{$comm_shock}})-1'},
                 fmt=PCT, years=FCST)
    b.ts_row(a, 'cogs_pre', 'Group COGS before input-cost effect', 'RMB m',
             {'fcst': '={IS:revenue}-{IS:gp_pre_anta}-{IS:gp_pre_fila}-{IS:gp_pre_oth}'}, years=FCST)
    for p, L, lab in prods:
        b.ts_row(a, f'mat_{p}', f'{lab}: raw-material cost (COGS x product share x material share)', 'RMB m',
                 {'fcst': f'={{cogs_pre}}*{{cogs_share@{L}}}*{{mat_share@{L}}}'}, years=FCST)
    for p, L, lab in prods:
        b.ts_row(a, f'gross_{p}', f'{lab}: cost increase after transmission, supplier absorption, hedging',
                 'RMB m', {'fcst': f'={{mat_{p}}}*{{lvl_{p}}}*{{transmit@{L}}}*(1-{{eff_absorb@{L}}})'
                                   f'*(1-{{hedge@{L}}})'}, years=FCST)
    b.ts_row(a, 'gross_total', 'Gross input-cost increase', 'RMB m', {'fcst': '={gross_fw}+{gross_ap}+{gross_acc}'},
             years=FCST, bold=True)
    b.ts_row(a, 'pass', 'Consumer price pass-through', '%', {2026: 0, 'f27': '={AS:cons_pass}'}, fmt=PCT,
             years=FCST)
    b.ts_row(a, 'net_total', 'Net COGS effect after pass-through (increase = cost)', 'RMB m',
             {'fcst': '={gross_total}*(1-{pass})'}, years=FCST, bold=True)
    for s, lab in (('anta', 'ANTA brand'), ('fila', 'FILA'), ('oth', 'All other brands')):
        b.ts_row(a, f'imp_{s}', f'  allocated to {lab} (by pre-effect COGS)', 'RMB m',
                 {'fcst': f'={{net_total}}*({{IS:rev_{s}}}-{{IS:gp_pre_{s}}})/{{cogs_pre}}'}, years=FCST)
    b.ts_row(a, 'imp_chk', '  Check: allocation total - net effect (should be 0)', 'RMB m',
             {'fcst': '={imp_anta}+{imp_fila}+{imp_oth}-{net_total}'}, years=FCST, fmt=CHK, italic=True)
    b.ts_row(a, 'gm_bp', 'Gross-margin effect', 'bp', {'fcst': '=-{net_total}/{IS:revenue}*10000'}, years=FCST,
             fmt=NUM)
    b.ts_row(a, 'eps_effect', 'EPS effect (after tax and minorities, approx.)', 'RMB',
             {'fcst': '=-({imp_anta}+{imp_fila}*(1-{AS:nci_fila})+{imp_oth}*(1-{AS:nci_oth}))'
                      '*(1-{AS:tax_rate})/{IS:shares_basic}'}, years=FCST, fmt=NUM2)
    out_row('comm_impact_2027', a, 'net_total', 2027)
    out_row('comm_bp_2027', a, 'gm_bp', 2027)
    # --- sensitivity table (full-model)
    b.skip(a)
    r = b.take_row(a)
    b.text(a, f'A{r}', 'D. Commodity sensitivity - FY27E (values from full-model recalculation by recalc.py; '
                       'shock applied to all five input prices from FY27E)', bold=True, color=WHITE, fill=FILL_HEAD)
    for L in 'BCDEFGHIJKL':
        b.ws[a][f'{L}{r}'].fill = FILL_HEAD
    r = b.take_row(a)
    cols = [('cogs_2027', 'COGS', NUM), ('gp_2027', 'Gross profit', NUM), ('gm_2027', 'GM', PCT),
            ('op_2027', 'Operating profit', NUM), ('attrib_2027', 'Attrib. NI', NUM),
            ('eps_2027', 'EPS RMB', NUM2), ('tp', 'TP HK$', NUM2), ('eps_chg', 'EPS vs base', PCT),
            ('tp_chg', 'TP vs base', PCT)]
    b.text(a, f'A{r}', 'Input-price shock', bold=True)
    b.text(a, f'B{r}', '', bold=True)
    for i, (_, h, _) in enumerate(cols):
        b.text(a, f'{chr(67 + i)}{r}', h, bold=True, align='right')
    order = [(-0.20, 'comm_m20'), (-0.10, 'comm_m10'), (0.0, 'base'), (0.10, 'comm_p10'), (0.20, 'comm_p20')]
    for s, rid in order:
        if rid != 'base':
            RUNS[rid] = {'comm_shock': s}
        rr = b.take_row(a, f'cs_{rid}')
        b.text(a, f'A{rr}', f'Input prices {s:+.0%}' if s else 'Base case')
        b.put(a, f'B{rr}', s, fmt=PCT)
        for i, (k, _, fmt) in enumerate(cols[:7]):
            L = chr(67 + i)
            b.put(a, f'{L}{rr}', None, fmt=fmt, fill=FILL_RUN)
            # COGS is negative on the Income Statement; the table shows it as a positive cost
            TABLES.append({'sheet': SHEETS[a], 'cell': f'{L}{rr}', 'run': rid, 'out': k,
                           'sign': -1 if k == 'cogs_2027' else 1})
    base_r = b.rows[(a, 'cs_base')]
    for s, rid in order:
        rr = b.rows[(a, f'cs_{rid}')]
        b.put(a, f'J{rr}', f'=H{rr}/H{base_r}-1', fmt=PCT)
        b.put(a, f'K{rr}', f'=I{rr}/I{base_r}-1', fmt=PCT)
    rr = b.take_row(a, 'cs_live')
    b.text(a, f'A{rr}', 'Live model (current inputs) - must equal Base row when shocks = 0', italic=True)
    for i, (y_key, fmt) in enumerate([('cogs', NUM), ('gross_profit', NUM), ('gm', PCT), ('op', NUM),
                                      ('attrib', NUM), ('eps_basic', NUM2)]):
        sign = '-' if y_key == 'cogs' else ''
        b.put(a, f'{chr(67 + i)}{rr}', f'={sign}{{IS:{y_key}@2027}}', fmt=fmt)
    b.put(a, f'I{rr}', '={$tp}', fmt=NUM2)


# =============================================================================================
# Macro bridge
# =============================================================================================
def build_mb():
    a = 'MB'
    b.title(a, 'China consumer macro data and macro-to-earnings bridge',
            'NBS data are observations for the stated month (published on the release date). Category data cover '
            'enterprises above designated size. Co-movement is shown for context; no causality is implied.')
    ws = b.ws[a]
    for L, w in zip('ABCDEFGHIJKLM', [30, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 50]):
        ws.column_dimensions[L].width = w
    b.section(a, 'A. Macro-to-earnings bridge (FY27E sensitivities computed from the model)', last_col=13)
    r = b.take_row(a)
    heads = ['Macro variable', 'Latest reading', 'Period', 'Consumer channel', '', 'Company metric / model line',
             '', 'Shock', 'FY27E EPS effect RMB', 'EPS %', 'Evidence / caveat']
    for i, h in enumerate(heads):
        b.text(a, f'{chr(65 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    b.scalar(a, 'drop_through', 'Incremental operating margin on revenue changes (drop-through)', 0.35, fmt=PCT,
             src='Analyst: segment GM c.53-72% less variable selling costs (rent turnover, commissions, platform fees)',
             src_col='D', row=None)
    tax = '(1-{AS:tax_rate@2027})'
    sh = '{IS:shares_basic@2027}'
    eps27 = '{IS:eps_basic@2027}'
    bridge = [
        ('Retail sales: clothing, shoes, hats & textiles', '={clothing_yoy_last}', 'Oct-26 YoY',
         'Store traffic and full-price sell-through', 'ANTA offline productivity (RB)', 0.01,
         f'={{RB:anta_offline@2027}}*{{shock}}*{{$drop_through}}*{tax}/{sh}',
         'Monthly category growth swung from +x% to -2.0% (Oct-26); ANTA Q3-26 retail -MSD (S08).'),
        ('Online retail sales of goods (YTD)', '={online_yoy_last}', 'Jan-Oct 26 YoY',
         'Channel shift to platforms; price transparency', 'ANTA e-commerce growth (RB)', 0.01,
         f'={{RB:anta_ecom@2027}}*{{shock}}*{{$drop_through}}*{tax}/{sh}',
         'Online growth slowed to low single digits (S10); ANTA e-com +13% in 1H26 (S07).'),
        ('Per-capita disposable income', '={$inc_g}', '9M26 nominal YoY',
         'Premium / outdoor spending by higher-income urban consumers', 'Other brands organic growth (RB)', 0.01,
         f'={{RB:oth_exjw@2027}}*{{shock}}*{{$drop_through}}*(1-{{AS:nci_oth@2027}})*{tax}/{sh}',
         'Income +5.3% vs consumption +3.6% (9M26, S11): rising saving propensity.'),
        ('Consumer confidence (proxy: consumption / income)', '={$cons_ratio}', '9M26',
         'Promotions and discount depth', 'ANTA brand gross margin (IS)', 0.001,
         f'={{IS:rev_anta@2027}}*{{shock}}*{tax}/{sh}',
         'Official NBS confidence index not available in English releases for 2026 - not used (see note).'),
        ('CPI: clothing', '={$cpi_clothing}', 'Oct-26 YoY', 'Pricing power / ASP', 'FILA productivity (RB)', 0.01,
         f'={{RB:fila_rev@2027}}*{{shock}}*{{$drop_through}}*(1-{{AS:nci_fila@2027}})*{tax}/{sh}',
         'Clothing CPI +1.1% vs headline +0.7% (S12): modest pricing, no broad deflation in apparel.'),
        ('Polyester POY price', '={CM:px_poly@H}', 'YoY latest dekad', 'Input cost (not consumer)',
         'Commodity Analysis +10% input-price shock', 0.10, '=({CM:eps_2027@F}-{CM:eps_2027@base})',
         'See Commodity Analysis: full-model flow-through.'),
    ]
    for macro, latest, period, chan, metric, shock, eff, ev in bridge:
        rr = b.take_row(a)
        b.text(a, f'A{rr}', macro, wrap=True)
        b.put(a, f'B{rr}', latest, fmt=PCT)
        b.text(a, f'C{rr}', period)
        b.text(a, f'D{rr}', chan, wrap=True)
        ws.merge_cells(f'D{rr}:E{rr}')
        b.text(a, f'F{rr}', metric, wrap=True)
        ws.merge_cells(f'F{rr}:G{rr}')
        b.put(a, f'H{rr}', shock, fmt=PCT if shock >= 0.01 else '0.0%')
        if 'CM:eps_2027' in eff:
            cr, br_ = b.rows[('CM', 'cs_comm_p10')], b.rows[('CM', 'cs_base')]
            b.put(a, f'I{rr}', f"='{SHEETS['CM']}'!H{cr}-'{SHEETS['CM']}'!H{br_}", fmt=NUM2)
        else:
            b.put(a, f'I{rr}', eff.replace('{shock}', f'H{rr}'), fmt=NUM2)
        b.put(a, f'J{rr}', f'=I{rr}/{eps27}', fmt=PCT)
        b.text(a, f'K{rr}', ev, wrap=True)
        ws.merge_cells(f'K{rr}:M{rr}')
        ws.row_dimensions[rr].height = 36
    rr = b.take_row(a)
    b.text(a, f'A{rr}', 'Note on consumer confidence: the NBS consumer confidence index is not published in the NBS '
                        'English release series used here and no primary 2026 observation could be verified, so it '
                        'is not used. The consumption-to-income ratio (S11) is used as a complementary indicator.',
           italic=True, wrap=True)
    ws.merge_cells(f'A{rr}:M{rr}')
    ws.row_dimensions[rr].height = 28
    b.section(a, 'B. Household income and consumption (NBS, S11) - first three quarters', last_col=13)
    b.scalar(a, 'inc_9m', 'Per-capita disposable income, 9M26', 34230, fmt=NUM, unit='RMB', src='S11', src_col='D')
    b.scalar(a, 'inc_g', '  nominal growth YoY', 0.053, fmt=PCT, unit='%', src='S11 (real +4.4%)', src_col='D')
    b.scalar(a, 'cons_9m', 'Per-capita consumption expenditure, 9M26', 22354, fmt=NUM, unit='RMB', src='S11',
             src_col='D')
    b.scalar(a, 'cons_g', '  nominal growth YoY', 0.036, fmt=PCT, unit='%', src='S11 (real +2.7%)', src_col='D')
    b.scalar(a, 'cons_ratio', 'Consumption / income ratio, 9M26', '={$cons_9m}/{$inc_9m}', fmt=PCT, unit='%')
    b.scalar(a, 'cons_ratio_py', 'Consumption / income ratio, 9M25 (implied from growth rates)',
             '=({$cons_9m}/(1+{$cons_g}))/({$inc_9m}/(1+{$inc_g}))', fmt=PCT, unit='%')
    b.scalar(a, 'clothing_spend_g', 'Per-capita clothing spending growth, 9M26', 0.041, fmt=PCT, unit='%',
             src='S11', src_col='D')
    b.scalar(a, 'cpi_headline', 'CPI YoY, Oct-26', 0.007, fmt=PCT, unit='%', src='S12', src_col='D')
    b.scalar(a, 'cpi_clothing', 'Clothing CPI YoY, Oct-26', 0.011, fmt=PCT, unit='%', src='S12', src_col='D')
    b.scalar(a, 'retail_urban', 'Retail sales Jan-Oct 26 YoY: urban', 0.009, fmt=PCT, unit='%', src='S10',
             src_col='D')
    b.scalar(a, 'retail_rural', 'Retail sales Jan-Oct 26 YoY: rural', 0.022, fmt=PCT, unit='%', src='S10',
             src_col='D')
    b.scalar(a, 'brand_store', 'Retail sales Jan-Oct 26 YoY: brand-exclusive stores (above designated size)',
             -0.110, fmt=PCT, unit='%', src='S10', src_col='D')
    b.section(a, 'C. ANTA quarterly retail-sales growth (operational updates) vs NBS clothing retail sales',
              last_col=13)
    r = b.take_row(a)
    for i, h in enumerate(['Quarter', 'ANTA brand', 'ANTA mid', 'FILA', 'FILA mid', 'Other brands', 'Other mid',
                           'NBS clothing YoY (qtr avg)', 'Source']):
        b.text(a, f'{chr(65 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    q = [('Q2-2025', 'LSD +', 0.025, 'MSD +', 0.055, '50-55%', 0.525, ('2025-04', '2025-06'), 'S26'),
         ('Q3-2025', 'LSD +', 0.025, 'LSD +', 0.025, '45-50%', 0.475, ('2025-07', '2025-09'), 'S26'),
         ('Q4-2025', 'LSD -', -0.025, 'MSD +', 0.055, '35-40%', 0.375, ('2025-10', '2025-12'), 'S26'),
         ('Q1-2026', 'HSD +', 0.085, 'n/a (conflicting reports)', None, '40-45%', 0.425, ('2026-01', '2026-03'),
          'S26'),
         ('Q2-2026', 'LSD +', 0.025, 'LSD +', 0.025, '25-30%', 0.275, ('2026-04', '2026-06'), 'S26'),
         ('Q3-2026', 'MSD -', -0.055, 'LSD -', -0.025, '25-30% (ex new brands)', 0.275, ('2026-07', '2026-09'),
          'S08 (primary)')]
    macro = read_csv('data/raw/macro/nbs_retail_monthly.csv')
    mstart = b.next_row[a] + len(q) + 3
    for qq in q:
        rr = b.take_row(a, f"q_{qq[0]}")
        b.text(a, f'A{rr}', qq[0])
        b.text(a, f'B{rr}', qq[1])
        b.put(a, f'C{rr}', qq[2], fmt=PCT)
        b.text(a, f'D{rr}', qq[3])
        if qq[4] is not None:
            b.put(a, f'E{rr}', qq[4], fmt=PCT)
        b.text(a, f'F{rr}', qq[5])
        b.put(a, f'G{rr}', qq[6], fmt=PCT)
        lo, hi = qq[7]
        b.put(a, f'H{rr}', f'=AVERAGEIFS($E${mstart}:$E${mstart + len(macro) - 1},$A${mstart}:$A$'
                           f'{mstart + len(macro) - 1},">={lo}",$A${mstart}:$A${mstart + len(macro) - 1},"<={hi}")/100',
              fmt=PCT)
        b.text(a, f'I{rr}', qq[8], italic=True, color=GREY)
    rr = b.take_row(a)
    b.text(a, f'A{rr}', 'Range mid-points: LSD = +/-2.5%, MSD = +/-5.5%, HSD = +/-8.5% (analyst convention for the '
                        'company\'s descriptive ranges; quarterly figures are retail sell-through, not revenue).',
           italic=True)
    b.skip(a, 1)
    r = b.take_row(a)
    hdr = ['Month', 'Release date', 'Total RMB100m', 'Total YoY %', 'Clothing YoY %', 'Sports YoY %',
           'Online goods YTD YoY %', 'Gold/jewellery YoY %', 'Release URL']
    for i, h in enumerate(hdr):
        b.text(a, f'{chr(65 + i)}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    assert r + 1 == mstart, (r, mstart)
    for j, m in enumerate(macro):
        rr = b.take_row(a)
        b.text(a, f'A{rr}', m['period'])
        b.text(a, f'B{rr}', m['release_date'])
        for L, k in zip('CDEFGH', ['total_rmb100m', 'total_yoy_pct', 'clothing_yoy_pct', 'sports_yoy_pct',
                                   'online_goods_ytd_yoy_pct', 'gold_jewellery_yoy_pct']):
            v = fnum(m[k])
            if v is not None:
                b.put(a, f'{L}{rr}', v, fmt=NUM1)
        b.text(a, f'I{rr}', m['release_url'], italic=True, color=GREY)
    last = mstart + len(macro) - 1
    b.cells['clothing_yoy_last_cell'] = (a, 'E', last)
    b.cells['online_yoy_last_cell'] = (a, 'G', last)
    # fix the two "latest" references in the bridge table
    for row in b.ws[a].iter_rows(min_row=1, max_row=20):
        for c in row:
            if c.value == '={clothing_yoy_last}':
                c.value = f'=E{last}/100'
            elif c.value == '={online_yoy_last}':
                c.value = f'=G{last}/100'
    b.pending = [(s, ad, ('=E%d/100' % last if t == '={clothing_yoy_last}' else
                          '=G%d/100' % last if t == '={online_yoy_last}' else t), yr, col)
                 for s, ad, t, yr, col in b.pending]


# =============================================================================================
# Trading comparables
# =============================================================================================
def build_tc():
    a = 'TC'
    b.title(a, 'Trading comparables - HK-listed China sportswear and apparel (prices 27-Nov-2026)',
            'Reported data: latest full fiscal year (primary results announcements for revenue and NI; other lines '
            'Yahoo Finance, secondary). Forward EPS: Yahoo consensus (secondary), calendarised to CY2027. EV includes '
            'lease liabilities so that EV/EBITDA uses IFRS 16 EBITDA consistently.')
    ws = b.ws[a]
    peers = read_csv('data/raw/peers/peers_financials.csv')
    b.section(a, 'A. Inputs (RMB m unless stated; price HK$)', last_col=26)
    r = b.take_row(a)
    in_cols = [('ticker', 'Ticker', None), ('name', 'Company', None), ('role', 'Role', None),
               ('fy_label', 'Latest FY', None), ('months_fy0_in_cy27', 'FY0 months in CY27', '0'),
               ('price_hkd_27nov26', 'Price HK$', NUM2), ('shares_m', 'Shares m', NUM1), ('revenue', 'Revenue', NUM),
               ('revenue_prior', 'Revenue prior FY', NUM), ('gross_profit', 'Gross profit', NUM),
               ('operating_profit', 'Operating profit', NUM), ('da', 'D&A', NUM), ('ni_attrib', 'Attrib. NI', NUM),
               ('equity', 'Equity', NUM), ('equity_prior', 'Equity prior FY', NUM), ('cash_st_inv', 'Cash & ST inv.', NUM),
               ('total_debt_incl_leases', 'Debt incl. leases', NUM), ('nci', 'NCI', NUM),
               ('eps_fy0_cons', 'EPS FY0 cons. (cons. ccy)', NUM3), ('eps_fy1_cons', 'EPS FY1 cons. (cons. ccy)', NUM3),
               ('cons_currency', 'Consensus currency', None),
               ('n_analysts_fy1', 'Analysts FY1', '0'), ('primary_source_id', 'Primary src', None),
               ('secondary_source_id', 'Secondary src', None), ('business_model', 'Business model', None)]
    col_of = {}
    for i, (k, h, _) in enumerate(in_cols):
        L = ws.cell(1, i + 1).column_letter
        col_of[k] = L
        b.text(a, f'{L}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD, wrap=True)
        ws.column_dimensions[L].width = 12 if i > 2 else (10, 14, 18)[i]
    ws.column_dimensions[col_of['business_model']].width = 50
    ws.row_dimensions[r].height = 30
    prow = {}
    for p in peers:
        rr = b.take_row(a, f"in_{p['ticker']}")
        prow[p['ticker']] = rr
        for k, _, fmt in in_cols:
            v = p[k]
            if fmt is None:
                b.text(a, f'{col_of[k]}{rr}', v)
            else:
                b.put(a, f'{col_of[k]}{rr}', float(v), fmt=fmt)
    C = col_of
    b.skip(a)
    b.section(a, 'B. Valuation metrics (RMB converted at the model HKD-per-RMB rate)', last_col=26)
    r = b.take_row(a)
    mcols = [('mcap_hkd', 'Mkt cap HK$m', NUM), ('mcap_rmb', 'Mkt cap RMB m', NUM), ('net_cash', 'Net cash RMB m', NUM),
             ('ev', 'EV RMB m', NUM), ('rev_g', 'Rev growth', PCT), ('gm', 'GM', PCT), ('opm', 'OPM', PCT),
             ('ebitda', 'EBITDA', NUM), ('ebitda_m', 'EBITDA margin', PCT), ('roe', 'ROE (avg equity)', PCT),
             ('eps_cy27', 'EPS CY27E RMB', NUM3), ('eps_g', 'EPS growth FY1/FY0', PCT),
             ('pe_cy27', 'P/E CY27E', MULT), ('ev_ebitda', 'EV/EBITDA last FY', MULT),
             ('fwd_roe', 'Fwd ROE (CY27E NI / last equity)', PCT), ('anta_prem', 'ANTA ex-stakes P/E vs peer', PCT)]
    b.text(a, f'A{r}', 'Ticker', bold=True, color=WHITE, fill=FILL_HEAD)
    b.text(a, f'B{r}', 'Company', bold=True, color=WHITE, fill=FILL_HEAD)
    b.text(a, f'C{r}', 'Role', bold=True, color=WHITE, fill=FILL_HEAD)
    mcol = {}
    for i, (k, h, _) in enumerate(mcols):
        L = ws.cell(1, i + 4).column_letter
        mcol[k] = L
        b.text(a, f'{L}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD, wrap=True)
    ws.row_dimensions[r].height = 30
    M = mcol
    mrows = {}
    for p in peers:
        t = p['ticker']
        i0 = prow[t]
        rr = b.take_row(a, f'm_{t}')
        mrows[t] = rr
        b.put(a, f'A{rr}', f'={C["ticker"]}{i0}')
        b.put(a, f'B{rr}', f'={C["name"]}{i0}')
        b.put(a, f'C{rr}', f'={C["role"]}{i0}')
        f = {
            'mcap_hkd': f'={C["price_hkd_27nov26"]}{i0}*{C["shares_m"]}{i0}',
            'mcap_rmb': f'={M["mcap_hkd"]}{rr}/{{$fx_eff}}',
            'net_cash': f'={C["cash_st_inv"]}{i0}-{C["total_debt_incl_leases"]}{i0}',
            'ev': f'={M["mcap_rmb"]}{rr}-{M["net_cash"]}{rr}+{C["nci"]}{i0}',
            'rev_g': f'={C["revenue"]}{i0}/{C["revenue_prior"]}{i0}-1',
            'gm': f'={C["gross_profit"]}{i0}/{C["revenue"]}{i0}',
            'opm': f'={C["operating_profit"]}{i0}/{C["revenue"]}{i0}',
            'ebitda': f'={C["operating_profit"]}{i0}+{C["da"]}{i0}',
            'ebitda_m': f'={M["ebitda"]}{rr}/{C["revenue"]}{i0}',
            'roe': f'={C["ni_attrib"]}{i0}/AVERAGE({C["equity"]}{i0},{C["equity_prior"]}{i0})',
            # Yahoo publishes some HK-listed consensus in HKD (Bosideng): convert to RMB at the model rate
            'eps_cy27': f'=({C["months_fy0_in_cy27"]}{i0}/12*{C["eps_fy0_cons"]}{i0}'
                        f'+(1-{C["months_fy0_in_cy27"]}{i0}/12)*{C["eps_fy1_cons"]}{i0})'
                        f'/IF({C["cons_currency"]}{i0}="HKD",{{$fx_eff}},1)',
            'eps_g': f'={C["eps_fy1_cons"]}{i0}/{C["eps_fy0_cons"]}{i0}-1',
            'pe_cy27': f'={C["price_hkd_27nov26"]}{i0}/({M["eps_cy27"]}{rr}*{{$fx_eff}})',
            'ev_ebitda': f'={M["ev"]}{rr}/{M["ebitda"]}{rr}',
            'fwd_roe': f'={M["eps_cy27"]}{rr}*{C["shares_m"]}{i0}/{C["equity"]}{i0}',
            'anta_prem': f'={{$anta_pe_exstake}}/{M["pe_cy27"]}{rr}-1',
        }
        for k, _, fmt in mcols:
            b.put(a, f'{M[k]}{rr}', f[k], fmt=fmt)
    core = [mrows[p['ticker']] for p in peers if p['role'] == 'Core peer']
    allr = [mrows[p['ticker']] for p in peers]
    b.skip(a)
    for lab, rows_, fn, key in (('Median - core peers (Li Ning, Xtep, 361 Degrees, Bosideng)', core, 'MEDIAN', 'med'),
                                ('Mean - core peers', core, 'AVERAGE', 'avg'),
                                ('Median - all five incl. Topsports (memo)', allr, 'MEDIAN', 'med_all')):
        rr = b.take_row(a, f'stat_{key}')
        b.text(a, f'B{rr}', lab, bold=key == 'med')
        for k, _, fmt in mcols:
            if k in ('mcap_hkd', 'mcap_rmb', 'net_cash', 'ev', 'ebitda', 'eps_cy27', 'anta_prem'):
                continue
            L = M[k]
            b.put(a, f'{L}{rr}', f'={fn}(' + ','.join(f'{L}{x}' for x in rows_) + ')', fmt=fmt, bold=key == 'med')
        if key == 'med':
            b.cells['peer_pe'] = (a, M['pe_cy27'], rr)
            b.cells['peer_ev'] = (a, M['ev_ebitda'], rr)
            b.cells['peer_fwd_roe'] = (a, M['fwd_roe'], rr)
            b.cells['peer_roe'] = (a, M['roe'], rr)
    # ANTA rows
    b.skip(a)
    b.section(a, 'C. ANTA Sports on the same basis (model; FY25A reported, FY27E = model adjusted)', last_col=26)
    for key, lab in (('anta_head', 'ANTA - headline (incl. Amer / PUMA stakes)'),
                     ('anta_ex', 'ANTA - excl. listed stakes at market value')):
        rr = b.take_row(a, key)
        b.text(a, f'A{rr}', '2020.HK')
        b.text(a, f'B{rr}', lab, bold=True)
        ex = key == 'anta_ex'
        stake = '-{$stakes_mkt_rmb}' if ex else ''
        f = {
            'mcap_hkd': '={$mcap_hkd}',
            'mcap_rmb': f'={M["mcap_hkd"]}{rr}/{{$fx_eff}}',
            'net_cash': '={CF:net_cash@2026}+{CF:other_inv@2026}-{CF:lease_liab@2026}',
            'ev': f'={M["mcap_rmb"]}{rr}-{M["net_cash"]}{rr}+{{HF:nci_equity@J}}{stake}',
            'rev_g': '={IS:rev_g@2025}', 'gm': '={IS:gm@2025}', 'opm': '={IS:opm@2025}',
            'ebitda': '={IS:ebitda@2025}', 'ebitda_m': '={IS:ebitda_m@2025}',
            'roe': '={IS:adj_attrib@2025}/AVERAGE({HF:equity_attrib@2024},{HF:equity_attrib@2025})',
            'eps_cy27': '={IS:eps_ex_assoc@2027}' if ex else '={IS:eps_adj@2027}',
            'eps_g': '={IS:eps_adj@2027}/{IS:eps_adj@2026}-1',
            'pe_cy27': (f'=({M["mcap_rmb"]}{rr}{stake})/{{IS:ni_ex_assoc@2027}}' if ex else
                        f'={{$price}}/({M["eps_cy27"]}{rr}*{{$fx_eff}})'),
            'ev_ebitda': f'={M["ev"]}{rr}/{M["ebitda"]}{rr}',
            'fwd_roe': '={IS:adj_attrib@2027}/{HF:equity_attrib@2025}',
        }
        for k, _, fmt in mcols:
            if k in f:
                b.put(a, f'{M[k]}{rr}', f[k], fmt=fmt, bold=True)
        if ex:
            b.cells['anta_pe_exstake'] = (a, M['pe_cy27'], rr)
            b.cells['anta_ev_exstake'] = (a, M['ev_ebitda'], rr)
        else:
            b.cells['anta_pe_head'] = (a, M['pe_cy27'], rr)
    rr = b.take_row(a, 'anta_vs_med')
    b.text(a, f'B{rr}', 'ANTA ex-stakes premium / (discount) vs core median', italic=True)
    for k in ('pe_cy27', 'ev_ebitda'):
        b.put(a, f'{M[k]}{rr}', f'={M[k]}{b.rows[(a, "anta_ex")]}/{M[k]}{b.rows[(a, "stat_med")]}-1', fmt=PCT)
    rr = b.take_row(a, 'anta_cons')
    b.text(a, f'B{rr}', 'Memo: Yahoo consensus ANTA EPS FY26E / FY27E (RMB, normalised; S16)', italic=True)
    b.put(a, f'{M["eps_cy27"]}{rr}', 5.5933, fmt=NUM3)
    b.put(a, f'{M["eps_g"]}{rr}', 5.1226, fmt=NUM3)
    b.text(a, f'{M["pe_cy27"]}{rr}', '<- FY27E / FY26E', italic=True, color=GREY)
    b.cells['cons_eps27'] = (a, M['eps_cy27'], rr)
    b.cells['cons_eps26'] = (a, M['eps_g'], rr)
    # target multiple
    b.skip(a)
    b.section(a, 'D. Target multiples (pre-committed method: core-peer median x ROE-justified premium)', last_col=26)
    b.scalar(a, 'g_mid', 'Medium-term growth used in justified P/E = (1 - g/ROE) / (Ke - g)', 0.04, fmt=PCT,
             src='Analyst; same g for ANTA and peers, so Ke cancels in the ratio', src_col='D')
    b.scalar(a, 'anta_fwd_roe', 'ANTA forward ROE (FY27E adj. NI / FY25A equity)', f'={M["fwd_roe"]}'
             f'{b.rows[(a, "anta_head")]}', fmt=PCT)
    b.scalar(a, 'peer_fwd_roe_link', 'Core-peer median forward ROE', '={$peer_fwd_roe}', fmt=PCT)
    b.scalar(a, 'premium', 'ROE-justified premium / (discount)',
             '=(1-{$g_mid}/{$anta_fwd_roe})/(1-{$g_mid}/{$peer_fwd_roe_link})-1', fmt=PCT, bold=True)
    b.scalar(a, 'target_pe', 'Target P/E (CY27E)', '={$peer_pe}*(1+{$premium})', fmt=MULT, bold=True, fill=FILL_KEY)
    b.scalar(a, 'target_ev', 'Target EV/EBITDA (last FY, IFRS 16)', '={$peer_ev}*(1+{$premium})', fmt=MULT, bold=True,
             fill=FILL_KEY)
    out('target_pe', a, f"C{b.cells['target_pe'][2]}")
    out('target_ev', a, f"C{b.cells['target_ev'][2]}")
    out('premium', a, f"C{b.cells['premium'][2]}")
    out('peer_pe', a, f"{b.cells['peer_pe'][1]}{b.cells['peer_pe'][2]}")
    out('peer_ev', a, f"{b.cells['peer_ev'][1]}{b.cells['peer_ev'][2]}")
    out('anta_pe_exstake', a, f"{b.cells['anta_pe_exstake'][1]}{b.cells['anta_pe_exstake'][2]}")
    out('anta_pe_head', a, f"{b.cells['anta_pe_head'][1]}{b.cells['anta_pe_head'][2]}")
    out('anta_ev_exstake', a, f"{b.cells['anta_ev_exstake'][1]}{b.cells['anta_ev_exstake'][2]}")
    for t, rr in mrows.items():
        out(f'pe_{t}', a, f'{M["pe_cy27"]}{rr}')
        out(f'ev_{t}', a, f'{M["ev_ebitda"]}{rr}')
        out(f'roe_{t}', a, f'{M["roe"]}{rr}')
        out(f'gm_{t}', a, f'{M["gm"]}{rr}')
        out(f'opm_{t}', a, f'{M["opm"]}{rr}')
        out(f'revg_{t}', a, f'{M["rev_g"]}{rr}')
        out(f'epsg_{t}', a, f'{M["eps_g"]}{rr}')
        out(f'fwdroe_{t}', a, f'{M["fwd_roe"]}{rr}')
    rr = b.take_row(a)
    b.text(a, f'A{rr}', 'Notes: (1) Topsports is a multi-brand retailer of Nike/adidas product with a February year '
                        'end - shown as a secondary reference and excluded from the median. (2) Bosideng (March year '
                        'end) consensus calendarised: CY27E = 3/12 FY Mar-27 + 9/12 FY Mar-28. (3) Peer operating '
                        'profit and D&A are Yahoo Finance standardised figures (secondary). (4) Global brands (Nike, '
                        'adidas, Amer Sports, PUMA) are not used: different growth, currency and market.',
           italic=True, wrap=True)
    ws.merge_cells(f'A{rr}:T{rr}')
    ws.row_dimensions[rr].height = 40


# =============================================================================================
# DCF
# =============================================================================================
def build_dcf():
    a = 'DCF'
    b.ts_header(a, 'DCF - unlevered free cash flow in RMB (lease-adjusted), translated to HKD',
                'Valuation base date 31-Dec-2026 (one month after the 27-Nov-2026 price date). Explicit forecast '
                'FY2027E-FY2031E, mid-year discounting, Gordon terminal value at end-FY2031. RMB cash flows are '
                'discounted at an RMB WACC (China government bond risk-free rate).')
    yrs = [y for y in YEARS if y >= 2022]
    b.ts_row(a, 'revenue', 'Revenue', 'RMB m', {y: '={IS:revenue}' for y in yrs})
    b.ts_row(a, 'rev_g', '  growth', '%', {y: '={IS:rev_g}' for y in yrs}, fmt=PCT, italic=True)
    b.ts_row(a, 'ebit', 'EBIT (company operating profit)', 'RMB m', {y: '={IS:op}' for y in yrs})
    b.ts_row(a, 'dep_rou', '+ Right-of-use depreciation', 'RMB m', {y: '={CF:dep_rou}' for y in yrs})
    b.ts_row(a, 'lease_pay', '- Lease payments', 'RMB m', {y: '={CF:lease_pay}' for y in yrs})
    b.ts_row(a, 'ebit_la', 'Lease-adjusted EBIT (rent treated as an operating cost)', 'RMB m',
             {y: '={ebit}+{dep_rou}+{lease_pay}' for y in yrs}, bold=True)
    b.ts_row(a, 'ebit_m', '  margin', '%', {y: '={ebit_la}/{revenue}' for y in yrs}, fmt=PCT, italic=True)
    b.ts_row(a, 'tax_rate', 'Tax rate', '%', {y: '={IS:tax_rate_eff}' for y in yrs if y <= 2026} |
             {y: '={AS:tax_rate}' for y in yrs if y >= 2027}, fmt=PCT)
    b.ts_row(a, 'tax', '- Tax on lease-adjusted EBIT', 'RMB m', {y: '=-{ebit_la}*{tax_rate}' for y in yrs})
    b.ts_row(a, 'nopat', 'NOPAT', 'RMB m', {y: '={ebit_la}+{tax}' for y in yrs}, bold=True)
    b.ts_row(a, 'da', '+ D&A excl. right-of-use', 'RMB m', {y: '={CF:dep_ppe}+{CF:amort}' for y in yrs})
    b.ts_row(a, 'capex', '- Capex', 'RMB m', {y: '={CF:capex}' for y in yrs})
    b.ts_row(a, 'd_nwc', '- Increase in NWC', 'RMB m', {y: '={CF:d_nwc}' for y in yrs})
    b.ts_row(a, 'fcff', 'Unlevered free cash flow (FCFF)', 'RMB m', {y: '={nopat}+{da}+{capex}+{d_nwc}' for y in yrs},
             bold=True, top=True)
    b.ts_row(a, 'period', 'Discount period (mid-year)', 'years', {y: y - 2026 - 0.5 for y in range(2027, 2032)},
             fmt=NUM1, years=range(2027, 2032))
    b.ts_row(a, 'df', 'Discount factor', 'x', {y: '=1/(1+{$wacc})^{period}' for y in range(2027, 2032)}, fmt=FX4,
             years=range(2027, 2032))
    b.ts_row(a, 'pv', 'PV of FCFF', 'RMB m', {y: '={fcff}*{df}' for y in range(2027, 2032)}, years=range(2027, 2032))
    b.skip(a)
    b.section(a, 'Discount rate (RMB)')
    b.scalar(a, 'rf', 'Risk-free rate: China 10Y government bond yield', 0.01591, fmt=PCT2,
             src='S17: ADB AsianBondsOnline, close 26-Nov-2026', src_col='D')
    b.scalar(a, 'beta', 'Equity beta (5Y weekly vs Hang Seng Index, Blume-adjusted)', 1.105, fmt=NUM2,
             src='S15: computed from Yahoo prices (raw 1.156, R2 0.48)', src_col='D')
    b.scalar(a, 'erp', 'Equity risk premium - China (mature 4.23% + CRP 0.91%)', 0.0514, fmt=PCT2,
             src='S18: Damodaran, Jan-2026', src_col='D')
    b.scalar(a, 'offshore', 'Offshore listing / policy premium (judgement)', 0.015, fmt=PCT2,
             src='Analyst: HK-listed China consumer de-rating, policy and liquidity risk', src_col='D')
    b.scalar(a, 'ke', 'Cost of equity', '={$rf}+{$beta}*{$erp}+{$offshore}', fmt=PCT2, bold=True)
    b.scalar(a, 'kd', 'Pre-tax cost of debt', '={AS:borrow_cost@2027}', fmt=PCT2)
    b.scalar(a, 'tax_shield', 'Tax rate for interest shield (PRC statutory)', 0.25, fmt=PCT, src='S18; PRC CIT',
             src_col='D')
    b.scalar(a, 'debt_mkt', 'Gross borrowings, FY26E', '={CF:borrowings@2026}', fmt=NUM)
    b.scalar(a, 'dv', 'Debt / (debt + market equity)', '={$debt_mkt}/({$debt_mkt}+{$mcap_rmb})', fmt=PCT)
    b.scalar(a, 'wacc', 'WACC', '=(1-{$dv})*{$ke}+{$dv}*{$kd}*(1-{$tax_shield})', fmt=PCT2, bold=True,
             fill=FILL_KEY)
    b.scalar(a, 'tg', 'Terminal growth (nominal RMB)', 0.02, fmt=PCT2,
             src='Below China nominal GDP trend; CGB 10Y 1.6%; CPI 0.7-0.9%', src_col='D')
    b.section(a, 'Enterprise value to equity value')
    b.scalar(a, 'sum_pv', 'Sum of PV of FCFF FY27E-FY31E', '=SUM({pv@2027~2031})', fmt=NUM)
    b.scalar(a, 'tv', 'Terminal value at end-FY31E', '={fcff@2031}*(1+{$tg})/({$wacc}-{$tg})', fmt=NUM)
    b.scalar(a, 'pv_tv', 'PV of terminal value (discounted 5.0 years)', '={$tv}/(1+{$wacc})^5', fmt=NUM)
    b.scalar(a, 'ev', 'Enterprise value (lease-adjusted, 100% basis)', '={$sum_pv}+{$pv_tv}', fmt=NUM, bold=True)
    b.scalar(a, 'tv_share', '  Terminal value share of EV', '={$pv_tv}/{$ev}', fmt=PCT)
    b.scalar(a, 'exit_mult', '  Implied exit EV / lease-adjusted EBITDA FY31E',
             '={$tv}/({IS:ebitda@2031}+{CF:lease_pay@2031})', fmt=MULT)
    b.scalar(a, 'nci_val', '- Minorities (NCI share of EV)', '=-{$ev}*{$nci_pct}', fmt=NUM)
    b.scalar(a, 'nc', '+ Net cash FY26E (excl. leases; after PUMA payment)', '={$net_cash_26}', fmt=NUM)
    b.scalar(a, 'oi', '+ Other investments FY26E', '={$other_inv_26}', fmt=NUM)
    b.scalar(a, 'stk', '+ Listed stakes (Amer Sports, PUMA) at market less holding discount', '={$stakes_net_rmb}',
             fmt=NUM)
    b.scalar(a, 'eq', 'Equity value attributable to shareholders', '={$ev}+{$nci_val}+{$nc}+{$oi}+{$stk}', fmt=NUM,
             bold=True)
    b.scalar(a, 'ps_rmb', 'Value per share (RMB)', '={$eq}/{$shares_out}', fmt=NUM2)
    b.scalar(a, 'fx_dcf', 'x HKD per RMB', '={$fx_eff}', fmt=FX4)
    b.scalar(a, 'ps_hkd', 'Value per share (HK$), 31-Dec-2026', '={$ps_rmb}*{$fx_dcf}', fmt=NUM2, bold=True)
    b.scalar(a, 'ps_hkd_12m', '12-month value: x (1 + Ke) - dividends receivable', '={$ps_hkd}*(1+{$ke})-{$div12}',
             fmt=NUM2, bold=True, fill=FILL_KEY)
    for k in ('ke', 'wacc', 'ev', 'tv_share', 'exit_mult'):
        out(f'dcf_{k}' if k not in ('ke', 'wacc') else k, a, f"C{b.cells[k][2]}")
    out('dcf_ps_hkd_now', a, f"C{b.cells['ps_hkd'][2]}")
    out('dcf_ps_hkd_12m', a, f"C{b.cells['ps_hkd_12m'][2]}")


# =============================================================================================
# Valuation summary
# =============================================================================================
def build_vs():
    a = 'VS'
    b.title(a, 'Valuation summary, target price and rating',
            'Three methods, each valued today and rolled forward 12 months at the cost of equity less dividends. '
            'Listed stakes valued at market less a holding discount (equity-accounted earnings understate them).')
    ws = b.ws[a]
    for L, w in zip('ABCDEF', [62, 10, 14, 44, 14, 14]):
        ws.column_dimensions[L].width = w
    b.section(a, 'A. Market inputs', last_col=6)
    b.scalar(a, 'price', 'ANTA share price, close 27-Nov-2026', 82.40, fmt=NUM2, unit='HK$', src='S15', bold=True)
    b.scalar(a, 'issued', 'Issued shares, 30-Jun-2026', 2796.653, fmt=NUM3, unit='m', src='S07')
    b.scalar(a, 'award', 'Less: shares held under share award scheme', 26.154, fmt=NUM3, unit='m', src='S07')
    b.scalar(a, 'shares_out', 'Shares outstanding for valuation', '={$issued}-{$award}', fmt=NUM3, unit='m')
    b.scalar(a, 'mcap_hkd', 'Market capitalisation', '={$price}*{$shares_out}', fmt=NUM, unit='HK$ m')
    b.scalar(a, 'mcap_rmb', 'Market capitalisation', '={$mcap_hkd}/{$fx_eff}', fmt=NUM, unit='RMB m')
    b.section(a, 'B. Listed stakes and equity bridge items', last_col=6)
    b.scalar(a, 'amer_sh', 'Amer Sports shares held (37.63%)', 219.577535, fmt=NUM3, unit='m', src='S07')
    b.scalar(a, 'amer_px', 'Amer Sports (NYSE: AS) close 27-Nov-2026', 31.26, fmt=NUM2, unit='US$', src='S15')
    b.scalar(a, 'amer_hkd', 'Amer stake at market', '={$amer_sh}*{$amer_px}*{$usdhkd}', fmt=NUM, unit='HK$ m')
    b.scalar(a, 'puma_sh', 'PUMA SE shares held (29.06%)', 43.01476, fmt=NUM3, unit='m', src='S07')
    b.scalar(a, 'puma_px', 'PUMA (XETRA: PUM) close 27-Nov-2026', 23.29, fmt=NUM2, unit='EUR', src='S15')
    b.scalar(a, 'puma_hkd', 'PUMA stake at market', '={$puma_sh}*{$puma_px}*{$eurhkd}', fmt=NUM, unit='HK$ m')
    b.scalar(a, 'stakes_mkt_rmb', 'Listed stakes at market', '=({$amer_hkd}+{$puma_hkd})/{$fx_eff}', fmt=NUM,
             unit='RMB m')
    b.scalar(a, 'hold_disc', 'Holding-company discount applied to stakes', 0.20, fmt=PCT,
             src='Analyst: minority stakes, no control of cash flows; typical 15-30% range', bold=True)
    b.scalar(a, 'stakes_net_rmb', 'Listed stakes after discount', '={$stakes_mkt_rmb}*(1-{$hold_disc})', fmt=NUM,
             unit='RMB m')
    b.scalar(a, 'puma_cons_eur', 'PUMA consideration (EUR35 x 43.01m shares)', 1505.5166, fmt=NUM1, unit='EUR m',
             src='S07')
    b.scalar(a, 'puma_fx', 'EUR/CNY at completion (early Oct-2026, approx.)', 7.55, fmt=FX4, unit='CNY',
             src='S15 (Yahoo EURCNY 1-9 Oct 2026: 7.51-7.59); completion date not verified - S27')
    b.scalar(a, 'puma_cost_rmb', 'PUMA cash consideration in RMB (used in FY26E cash flow)',
             '={$puma_cons_eur}*{$puma_fx}', fmt=NUM, unit='RMB m')
    b.scalar(a, 'net_cash_26', 'Net cash FY26E (excl. leases)', '={CF:net_cash@2026}', fmt=NUM, unit='RMB m')
    b.scalar(a, 'other_inv_26', 'Other investments FY26E', '={CF:other_inv@2026}', fmt=NUM, unit='RMB m')
    b.scalar(a, 'lease_26', 'Lease liabilities FY26E', '={CF:lease_liab@2026}', fmt=NUM, unit='RMB m')
    b.scalar(a, 'nci_pct', 'Minority share of after-tax operating profit, FY27E',
             '=-{IS:nci@2027}/({IS:core_npat@2027}-{IS:nci@2027})', fmt=PCT, unit='%',
             src='Used to deduct NCI at the same multiple as the core business')
    b.scalar(a, 'ke_link', 'Cost of equity (DCF sheet)', '={$ke}', fmt=PCT2)
    b.scalar(a, 'div12', 'Dividends receivable in next 12 months (FY26 final + FY27 interim)',
             '=({IS:dps_final_rmb@2026}+{IS:dps_interim_rmb@2027})*{$fx_eff}', fmt=NUM2, unit='HK$')
    b.scalar(a, 'cb_conv', '2029 CB conversion price', 99.80, fmt=NUM2, unit='HK$', src='S07')
    b.scalar(a, 'cb_shares_v', '2029 CB conversion shares', '={HF:cb_conversion_shares@J}', fmt=NUM3, unit='m')
    b.scalar(a, 'cb_eur', '2029 CB principal', 1500, fmt=NUM, unit='EUR m', src='S07')
    b.scalar(a, 'cb_hkd', '2029 CB principal in HKD', '={$cb_eur}*{$eurhkd}', fmt=NUM, unit='HK$ m')

    def method(prefix, title, rows):
        b.section(a, title, last_col=6)
        for name, label, tpl, fmt, unit in rows:
            b.scalar(a, f'{prefix}_{name}', label, tpl, fmt=fmt, unit=unit,
                     bold=name in ('now', 'v12'), fill=FILL_KEY if name == 'v12' else None)

    method('pe', 'C. Method 1 - P/E (core-peer CY27E P/E x ROE premium) on EPS excl. associates, plus stakes', [
        ('mult', 'Target P/E', '={$target_pe}', MULT, 'x'),
        ('eps', 'FY27E adjusted EPS excl. associates (RMB)', '={IS:eps_ex_assoc@2027}', NUM2, 'RMB'),
        ('eps_hkd', 'in HK$', '={$pe_eps}*{$fx_eff}', NUM2, 'HK$'),
        ('core', 'Value of operations incl. net cash income (per share)', '={$pe_mult}*{$pe_eps_hkd}', NUM2, 'HK$'),
        ('stk', '+ Listed stakes after discount (per share)', '={$stakes_net_rmb}*{$fx_eff}/{$shares_out}', NUM2, 'HK$'),
        ('now', 'Fair value per share today', '={$pe_core}+{$pe_stk}', NUM2, 'HK$'),
        ('v12', '12-month value (undiluted)', '={$pe_now}*(1+{$ke})-{$div12}', NUM2, 'HK$'),
    ])
    method('ev', 'D. Method 2 - EV/EBITDA (core-peer last-FY EV/EBITDA x ROE premium) on FY25A EBITDA', [
        ('mult', 'Target EV/EBITDA', '={$target_ev}', MULT, 'x'),
        ('ebitda', 'ANTA FY25A EBITDA (IFRS 16)', '={IS:ebitda@2025}', NUM, 'RMB m'),
        ('cev', 'Core enterprise value (incl. leases)', '={$ev_mult}*{$ev_ebitda}', NUM, 'RMB m'),
        ('lease', '- Lease liabilities FY26E', '=-{$lease_26}', NUM, 'RMB m'),
        ('nci', '- Minorities (NCI share)', '=-({$ev_cev}+{$ev_lease})*{$nci_pct}', NUM, 'RMB m'),
        ('nc', '+ Net cash and other investments FY26E', '={$net_cash_26}+{$other_inv_26}', NUM, 'RMB m'),
        ('stk', '+ Listed stakes after discount', '={$stakes_net_rmb}', NUM, 'RMB m'),
        ('eq', 'Equity value', '={$ev_cev}+{$ev_lease}+{$ev_nci}+{$ev_nc}+{$ev_stk}', NUM, 'RMB m'),
        ('now', 'Fair value per share today', '={$ev_eq}/{$shares_out}*{$fx_eff}', NUM2, 'HK$'),
        ('v12', '12-month value (undiluted)', '={$ev_now}*(1+{$ke})-{$div12}', NUM2, 'HK$'),
    ])
    method('dcf', 'E. Method 3 - DCF (RMB FCFF, WACC, Gordon terminal value)', [
        ('now', 'Fair value per share, 31-Dec-2026', '={$ps_hkd}', NUM2, 'HK$'),
        ('v12', '12-month value (undiluted)', '={$ps_hkd_12m}', NUM2, 'HK$'),
    ])
    b.section(a, 'F. Valuation triangulation', last_col=6)
    r = b.take_row(a)
    for L, h in zip('ABCDEF', ['Method', 'Weight', 'Value/sh HK$ (12m, after CB test)', 'Rationale for weight',
                               'Contribution', 'Undiluted']):
        b.text(a, f'{L}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    wts = [('pe', 'Forward P/E', 0.40, 'Primary market metric for HK/China consumer; uses FY27E earnings'),
           ('ev', 'EV/EBITDA', 0.20, 'Capital-structure neutral but peers\' large cash and lease differences add noise'),
           ('dcf', 'DCF', 0.40, 'Captures multi-brand growth and cash conversion; sensitive to WACC/g')]
    for k, lab, w, why in wts:
        rr = b.take_row(a, f'tri_{k}')
        b.text(a, f'A{rr}', lab)
        b.put(a, f'B{rr}', w, fmt=PCT)
        b.cells[f'w_{k}'] = (a, 'B', rr)
        b.put(a, f'F{rr}', f'={{${k}_v12}}', fmt=NUM2)
        b.put(a, f'C{rr}', f'=IF(F{rr}>{{$cb_conv}},(F{rr}*{{$shares_out}}+{{$cb_hkd}})/({{$shares_out}}+'
                           f'{{$cb_shares_v}}),F{rr})', fmt=NUM2)
        b.text(a, f'D{rr}', why, wrap=True)
        b.put(a, f'E{rr}', f'=B{rr}*C{rr}', fmt=NUM2)
        b.cells[f'val_{k}'] = (a, 'C', rr)
        out(f'val_{k}', a, f'C{rr}')
    rr = b.take_row(a, 'tri_total')
    p, e, d = (b.rows[(a, f'tri_{k}')] for k in ('pe', 'ev', 'dcf'))
    b.text(a, f'A{rr}', 'Blended value', bold=True)
    b.put(a, f'B{rr}', f'=SUM(B{p}:B{d})', fmt=PCT, bold=True)
    b.put(a, f'E{rr}', f'=SUM(E{p}:E{d})', fmt=NUM2, bold=True)
    b.cells['w_total'] = (a, 'B', rr)
    b.cells['blended'] = (a, 'E', rr)
    out('blended', a, f'E{rr}')
    b.section(a, 'G. Target price, return and rating', last_col=6)
    b.scalar(a, 'tp', '12-month target price (blended, rounded to HK$0.1)', '=ROUND({$blended},1)', fmt=NUM2,
             unit='HK$', bold=True, fill=FILL_KEY)
    b.scalar(a, 'upside', 'Implied capital upside / (downside)', '={$tp}/{$price}-1', fmt=PCT, bold=True)
    b.scalar(a, 'div_yield', 'Expected dividend yield (next 12 months)', '={$div12}/{$price}', fmt=PCT)
    b.scalar(a, 'tsr', 'Implied 12-month total shareholder return', '={$upside}+{$div_yield}', fmt=PCT, bold=True)
    b.scalar(a, 'buy_th', 'Rating threshold: BUY if TSR above', 0.15, fmt=PCT,
             src='c.6pp above the cost of equity')
    b.scalar(a, 'sell_th', 'Rating threshold: SELL if TSR below', -0.05, fmt=PCT,
             src='NEUTRAL between the two thresholds')
    b.scalar(a, 'rating', 'Rating', '=IF({$tsr}>{$buy_th},"BUY",IF({$tsr}<{$sell_th},"SELL","NEUTRAL"))', fmt=None,
             bold=True, fill=FILL_KEY)
    b.section(a, 'H. Market-implied valuation of the core business', last_col=6)
    b.scalar(a, 'impl_core', 'Market cap - stakes at market - net cash - other investments',
             '={$mcap_rmb}-{$stakes_mkt_rmb}-{$net_cash_26}-{$other_inv_26}', fmt=NUM, unit='RMB m')
    b.scalar(a, 'impl_core_pe', 'Implied P/E on FY27E core operating NPAT', '={$impl_core}/{IS:core_npat@2027}',
             fmt=MULT, unit='x', bold=True)
    b.scalar(a, 'stakes_ps', 'Listed stakes at market, per share', '={$stakes_mkt_rmb}*{$fx_eff}/{$shares_out}',
             fmt=NUM2, unit='HK$')
    b.scalar(a, 'cash_ps', 'Net cash + other investments, per share', '=({$net_cash_26}+{$other_inv_26})*{$fx_eff}'
                                                                      '/{$shares_out}', fmt=NUM2, unit='HK$')
    for k in ('tp', 'upside', 'div_yield', 'tsr', 'rating', 'price', 'impl_core_pe', 'stakes_ps', 'cash_ps',
              'nci_pct', 'div12', 'stakes_mkt_rmb', 'stakes_net_rmb', 'net_cash_26', 'puma_cost_rmb', 'mcap_hkd',
              'shares_out', 'pe_now', 'ev_now', 'pe_v12', 'ev_v12', 'dcf_v12', 'pe_core', 'pe_stk', 'ev_cev',
              'w_pe', 'w_ev', 'w_dcf'):
        s, c, rr = b.cells[k]
        out(k, s, f'{c}{rr}')


# =============================================================================================
# Bull / Base / Bear
# =============================================================================================
BBB_OUT = [
    ('revenue_2026', 'Revenue FY26E', NUM), ('revenue_2027', 'Revenue FY27E (FY+1)', NUM),
    ('revenue_2028', 'Revenue FY28E (FY+2)', NUM), ('rev_g_2027', 'Revenue growth FY27E', PCT),
    ('rev_g_2028', 'Revenue growth FY28E', PCT), ('gm_2027', 'Gross margin FY27E', PCT),
    ('opm_2027', 'Operating margin FY27E', PCT), ('adj_attrib_2027', 'Adjusted net income FY27E', NUM),
    ('eps_2027', 'Basic EPS FY27E (RMB)', NUM2), ('eps_2028', 'Basic EPS FY28E (RMB)', NUM2),
    ('eps_hkd_2027', 'Basic EPS FY27E (HK$)', NUM2), ('target_pe', 'Target P/E (CY27E)', MULT),
    ('pe_2027', 'P/E FY27E at current price', MULT), ('val_pe', 'P/E method value (HK$, 12m)', NUM2),
    ('val_ev', 'EV/EBITDA method value (HK$, 12m)', NUM2), ('val_dcf', 'DCF value (HK$, 12m)', NUM2),
    ('tp', 'Target price (HK$)', NUM2), ('upside', 'Upside / (downside)', PCT), ('tsr', 'Total shareholder return', PCT),
    ('rating', 'Rating', None),
]


def build_bbb():
    a = 'BBB'
    b.title(a, 'Bull, base and bear scenarios',
            'Key assumptions are live links to the scenario rows on Assumptions. Outputs are full-model recalculations '
            '(scenario selector = 1/2/3) written by recalc.py; re-run it after changing inputs.')
    ws = b.ws[a]
    for L, w in zip('ABCDEFG', [52, 10, 13, 13, 13, 13, 60]):
        ws.column_dimensions[L].width = w
    r = b.take_row(a)
    for L, h in zip('ABCDEFG', ['', 'Unit', 'Bear', 'Base', 'Bull', 'Prob-weighted', 'Comment']):
        b.text(a, f'{L}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    b.section(a, 'A. Key assumptions (FY27E unless stated)', last_col=7)
    keys = [('anta_dr_g_2h', 2026, 'ANTA direct-retail growth 2H26E'), ('anta_prod_g', 2027, 'ANTA store productivity'),
            ('anta_stores', 2027, 'ANTA + KIDS stores (FY27E end)'), ('anta_ec_g', 2027, 'ANTA e-commerce growth'),
            ('fila_prod_g', 2027, 'FILA store productivity'), ('oth_org_g', 2027, 'Other brands organic growth'),
            ('gm_anta', 2027, 'ANTA GM (pre input costs)'), ('opm_anta', 2027, 'ANTA segment margin (pre input costs)'),
            ('opm_fila', 2027, 'FILA segment margin'), ('opm_oth', 2027, 'Other brands segment margin'),
            ('inv_days', 2027, 'Inventory days'), ('comm_scn', 2027, 'Input-price level vs base'),
            ('cons_pass', 2027, 'Consumer pass-through FY27E'), ('fx_scn', 2026, 'RMB vs HKD shift')]
    for k, y, lab in keys:
        d = next(x for x in DRIVERS if x.get('key') == k)
        rr = b.take_row(a)
        b.text(a, f'A{rr}', lab)
        fmt = d['fmt']
        for L, case in zip('CDE', ('bear', 'base', 'bull')):
            b.put(a, f'{L}{rr}', f'={{AS:{k}__{case}@{y}}}', fmt=fmt)
    b.section(a, 'B. Outputs (full-model recalculation)', last_col=7)
    RUNS['bear'] = {'scenario': 1}
    RUNS['bull'] = {'scenario': 3}
    for k, lab, fmt in BBB_OUT:
        rr = b.take_row(a, f'o_{k}')
        b.text(a, f'A{rr}', lab, bold=k in ('tp', 'eps_2027'))
        for L, rid in zip('CDE', ('bear', 'base', 'bull')):
            b.put(a, f'{L}{rr}', None, fmt=fmt, fill=FILL_RUN)
            TABLES.append({'sheet': SHEETS[a], 'cell': f'{L}{rr}', 'run': rid, 'out': k})
    b.section(a, 'C. Probability weighting', last_col=7)
    rr = b.take_row(a, 'prob')
    b.text(a, f'A{rr}', 'Scenario probability')
    for L, v in zip('CDE', (0.25, 0.50, 0.25)):
        b.put(a, f'{L}{rr}', v, fmt=PCT)
    b.put(a, f'F{rr}', f'=SUM(C{rr}:E{rr})', fmt=PCT)
    b.text(a, f'G{rr}', 'Symmetric: bear and bull judged equally likely (balanced macro risks: weak consumption vs '
                        'policy support and multi-brand momentum)', wrap=True)
    for k in ('tp', 'eps_2027', 'tsr'):
        src = b.rows[(a, f'o_{k}')]
        b.put(a, f'F{src}', f'=SUMPRODUCT(C{src}:E{src},C{rr}:E{rr})', fmt=PCT if k == 'tsr' else NUM2, bold=True)
    tp_r = b.rows[(a, 'o_tp')]
    b.cells['pw_tp'] = (a, 'F', tp_r)
    rr = b.take_row(a, 'pw_up')
    b.text(a, f'A{rr}', 'Probability-weighted TP vs current price')
    b.put(a, f'F{rr}', f'=F{tp_r}/{{$price}}-1', fmt=PCT, bold=True)
    out('pw_tp', a, f'F{tp_r}')
    out('pw_up', a, f'F{rr}')


# =============================================================================================
# Sensitivities
# =============================================================================================
FLEX = [
    ('anta_prod', 'ANTA store productivity growth +/-2pp p.a. (FY27-31E)', [('anta_prod_g', range(2027, 2032), 0.02)]),
    ('fila_prod', 'FILA store productivity growth +/-2pp p.a. (FY27-31E)', [('fila_prod_g', range(2027, 2032), 0.02)]),
    ('oth_g', 'Other brands organic growth +/-5pp p.a. (FY27-31E)', [('oth_org_g', range(2027, 2032), 0.05)]),
    ('opm', 'All segment margins +/-1pp (FY27-31E)', [('opm_anta', range(2027, 2032), 0.01),
                                                      ('opm_fila', range(2027, 2032), 0.01),
                                                      ('opm_oth', range(2027, 2032), 0.01)]),
    ('gm_anta', 'ANTA gross margin +/-1pp, opex unchanged (FY27-31E)', [('gm_anta', range(2027, 2032), 0.01),
                                                                         ('opm_anta', range(2027, 2032), 0.01)]),
]
FLEX_SCALAR = [
    ('offshore', 'Cost of equity +/-1pp (offshore premium)', 'offshore', 0.01),
    ('tg', 'Terminal growth +/-0.5pp', 'tg', 0.005),
    ('hold_disc', 'Holding discount on stakes 10% / 30%', 'hold_disc', 0.10),
    ('premium', 'Target P/E and EV/EBITDA +/-1.0x', None, None),
]


def build_se():
    a = 'SE'
    b.title(a, 'Sensitivities',
            'A: driver tornado (full-model recalculation, values written by recalc.py). B-C: live formula grids.')
    ws = b.ws[a]
    for L, w in zip('ABCDEFGHIJ', [56, 12, 12, 12, 12, 12, 12, 12, 12, 12]):
        ws.column_dimensions[L].width = w
    b.section(a, 'A. Driver tornado - FY27E EPS (RMB) and target price (HK$)', last_col=10)
    r = b.take_row(a)
    for L, h in zip('ABCDEFG', ['Driver (low / high)', 'EPS low', 'EPS high', 'TP low', 'TP high', 'TP range',
                                'TP range %']):
        b.text(a, f'{L}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    base_vals = {d['key']: d for d in DRIVERS if 'key' in d}
    for fid, lab, items in FLEX:
        for sign, tag in ((-1, 'lo'), (1, 'hi')):
            ov = {}
            for key, yrs, delta in items:
                d = base_vals[key]
                for y in yrs:
                    v = d['base'][y - 2026]
                    ov[f"'{SHEETS['AS']}'!{b.addr('AS', f'{key}__base', y)}"] = round(v + sign * delta, 6)
            RUNS[f'flex_{fid}_{tag}'] = {'cells': ov}
        add_tornado_row(a, fid, lab)
    for fid, lab, cell, delta in FLEX_SCALAR:
        for sign, tag in ((-1, 'lo'), (1, 'hi')):
            if fid == 'premium':
                RUNS[f'flex_{fid}_{tag}'] = {'mult_shift': sign * 1.0}
            else:
                RUNS[f'flex_{fid}_{tag}'] = {'scalar': {cell: sign * delta}}
        add_tornado_row(a, fid, lab)
    b.section(a, 'B. DCF value per share (HK$, 12-month) - WACC vs terminal growth (live formulas)', last_col=10)
    r = b.take_row(a)
    b.text(a, f'A{r}', 'WACC \\ terminal growth', bold=True, color=WHITE, fill=FILL_HEAD)
    gs = [-0.01, -0.005, 0, 0.005, 0.01]
    ws_ = [-0.01, -0.005, 0, 0.005, 0.01]
    for j, dg in enumerate(gs):
        L = chr(66 + j)
        b.put(a, f'{L}{r}', f'={{$tg}}+({dg})', fmt=PCT, bold=True)
    hdr = r
    fc = '{DCF:fcff@2027~2031}'
    per = '{DCF:period@2027~2031}'
    for i, dw in enumerate(ws_):
        rr = b.take_row(a)
        b.put(a, f'A{rr}', f'={{$wacc}}+({dw})', fmt=PCT2, bold=True)
        for j in range(len(gs)):
            L = chr(66 + j)
            w, gg = f'$A{rr}', f'{L}${hdr}'
            ev = (f'(SUMPRODUCT({fc}/(1+{w})^{per})+{{DCF:fcff@2031}}*(1+{gg})/({w}-{gg})/(1+{w})^5)')
            eq = f'({ev}*(1-{{$nci_pct}})+{{$net_cash_26}}+{{$other_inv_26}}+{{$stakes_net_rmb}})'
            b.put(a, f'{L}{rr}', f'={eq}/{{$shares_out}}*{{$fx_eff}}*(1+{{$ke}})-{{$div12}}', fmt=NUM2)
        if dw == 0:
            b.cells['grid_center'] = (a, 'D', rr)
    b.cells['grid_tl'] = (a, 'B', hdr + 1)
    b.cells['grid_br'] = (a, 'F', hdr + 5)
    b.section(a, 'C. P/E method value per share (HK$, 12-month) - target P/E vs FY27E EPS (live formulas)',
              last_col=10)
    r = b.take_row(a)
    b.text(a, f'A{r}', 'Target P/E \\ FY27E EPS excl. associates change', bold=True, color=WHITE, fill=FILL_HEAD)
    eps_ch = [-0.10, -0.05, 0, 0.05, 0.10]
    for j, de in enumerate(eps_ch):
        b.put(a, f'{chr(66 + j)}{r}', de, fmt=PCT, bold=True)
    hdr2 = r
    for dm in (-2, -1, 0, 1, 2):
        rr = b.take_row(a)
        b.put(a, f'A{rr}', f'={{$target_pe}}+({dm})', fmt=MULT, bold=True)
        for j in range(len(eps_ch)):
            L = chr(66 + j)
            b.put(a, f'{L}{rr}', f'=($A{rr}*{{$pe_eps_hkd}}*(1+{L}${hdr2})+{{$pe_stk}})*(1+{{$ke}})-{{$div12}}',
                  fmt=NUM2)
        if dm == 0:
            b.cells['pegrid_center'] = (a, 'D', rr)


def add_tornado_row(a, fid, lab):
    rr = b.take_row(a, f'tor_{fid}')
    b.text(a, f'A{rr}', lab)
    for L, rid, k in (('B', f'flex_{fid}_lo', 'eps_2027'), ('C', f'flex_{fid}_hi', 'eps_2027'),
                      ('D', f'flex_{fid}_lo', 'tp'), ('E', f'flex_{fid}_hi', 'tp')):
        b.put(a, f'{L}{rr}', None, fmt=NUM2, fill=FILL_RUN)
        TABLES.append({'sheet': SHEETS[a], 'cell': f'{L}{rr}', 'run': rid, 'out': k})
    b.put(a, f'F{rr}', f'=ABS(E{rr}-D{rr})', fmt=NUM2)
    b.put(a, f'G{rr}', f'=F{rr}/{{$tp}}', fmt=PCT)


# =============================================================================================
# Operating drivers (presentation of KPIs)
# =============================================================================================
def build_od():
    a = 'OD'
    b.ts_header(a, 'Operating drivers and KPIs', 'Store network, productivity, channel mix, margins and working '
                                                 'capital - historical (A) and forecast (E). All cells are links or '
                                                 'formulas.')
    b.section(a, 'Store network (year end)')
    for k, lab in (('stores_anta', 'ANTA'), ('stores_anta_kids', 'ANTA KIDS'), ('stores_fila', 'FILA (all formats)'),
                   ('stores_descente', 'DESCENTE'), ('stores_kolon', 'KOLON SPORT'), ('stores_maia', 'MAIA ACTIVE')):
        b.ts_row(a, k, lab, 'stores', {'hist': f'={{HF:{k}}}'})
    b.ts_row(a, 'anta_total', 'ANTA + ANTA KIDS (model driver)', 'stores', '={RB:anta_stores}', bold=True)
    b.ts_row(a, 'anta_net', '  net additions', 'stores', {y: '={anta_total}-{anta_total[-1]}' for y in YEARS
                                                          if y >= 2022})
    b.ts_row(a, 'fila_total', 'FILA (model driver)', 'stores', '={RB:fila_stores}', bold=True)
    b.ts_row(a, 'fila_net', '  net additions', 'stores', {y: '={fila_total}-{fila_total[-1]}' for y in YEARS
                                                          if y >= 2022})
    b.section(a, 'Productivity and channel')
    b.ts_row(a, 'anta_rps', 'ANTA offline revenue per average store', 'RMB m', {y: '={RB:anta_rps}' for y in YEARS
                                                                                 if y >= 2022}, fmt=NUM3)
    b.ts_row(a, 'fila_rps', 'FILA revenue per average store', 'RMB m', {y: '={RB:fila_rps}' for y in YEARS
                                                                        if y >= 2022}, fmt=NUM3)
    b.ts_row(a, 'anta_ec_share', 'ANTA brand e-commerce share', '%', '={RB:anta_ecom_share}', fmt=PCT)
    b.ts_row(a, 'grp_ec_share', 'Group e-commerce share', '%', '={RB:group_ecom_share}', fmt=PCT)
    b.ts_row(a, 'dr_share', 'ANTA direct-retail share of offline', '%',
             {y: '={RB:anta_dr_share}' for y in YEARS if y >= 2024}, fmt=PCT)
    b.ts_row(a, 'intl_share', 'International (JACK WOLFSKIN) share of revenue', '%', '={RB:geo_intl_share}', fmt=PCT)
    b.section(a, 'Growth and margins')
    for k, lab in (('anta_g', 'ANTA brand revenue growth'), ('fila_g', 'FILA revenue growth'),
                   ('oth_g', 'Other brands revenue growth'), ('revenue_g', 'Group revenue growth')):
        b.ts_row(a, k, lab, '%', {y: f'={{RB:{k}}}' for y in YEARS if y >= 2022}, fmt=PCT)
    for k, lab in (('gm', 'Group gross margin'), ('gm_anta', '  ANTA'), ('gm_fila', '  FILA'), ('gm_oth', '  Others'),
                   ('opm', 'Group operating margin'), ('opm_anta', '  ANTA'), ('opm_fila', '  FILA'),
                   ('opm_oth', '  Others'), ('ebitda_m', 'EBITDA margin'), ('nm', 'Adjusted net margin')):
        b.ts_row(a, k, lab, '%', f'={{IS:{k}}}', fmt=PCT)
    b.ts_row(a, 'eps_g', 'Adjusted EPS growth', '%', {y: '={IS:eps_adj_g}' for y in YEARS if y >= 2022}, fmt=PCT)
    b.section(a, 'Working capital and sourcing')
    for k, lab in (('inv_days', 'Inventory days'), ('rec_days', 'Receivable days'), ('pay_days', 'Payable days')):
        b.ts_row(a, k, lab, 'days', f'={{WC:{k}}}', fmt=NUM1)
    for k, lab in (('selfprod_fw_anta', 'Self-produced share: ANTA footwear'),
                   ('selfprod_ap_anta', 'Self-produced share: ANTA apparel'),
                   ('selfprod_fw_fila', 'Self-produced share: FILA footwear'),
                   ('selfprod_ap_fila', 'Self-produced share: FILA apparel')):
        b.ts_row(a, k, lab, '%', {y: f'={{HF:{k}}}' for y in (2024, 2025)}, fmt=PCT)


# =============================================================================================
# Checks
# =============================================================================================
def build_ck():
    a = 'CK'
    b.title(a, 'Integrity checks', 'Each check returns OK or ERROR; the count of errors is shown on the Cover. '
                                   'Tolerances in column D. Scenario-table checks only apply when the selector is Base '
                                   'and shocks are zero.')
    ws = b.ws[a]
    for L, w in zip('ABCDEF', [6, 70, 16, 10, 10, 60]):
        ws.column_dimensions[L].width = w
    r = b.take_row(a)
    for L, h in zip('ABCDEF', ['#', 'Check', 'Value / difference', 'Tolerance', 'Status', 'Detail']):
        b.text(a, f'{L}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
    first = r + 1
    H, F = '2021~2025', '2026~2031'
    live_ok = 'AND({$scenario}=2,{$fx_shock}=0,{$comm_shock}=0)'
    checks = [
        ('1', 'Historical revenue: sum of brand segments = reported revenue (FY21-25, 1H25, 1H26)',
         f'=SUMPRODUCT(ABS({{RB:revenue@{H}}}-{{HF:revenue@{H}}}))+ABS({{BR:rev_chk@D}})+ABS({{BR:rev_chk@F}})', 0.5,
         'RB section D; FY26 Bridge'),
        ('2a', 'Forecast revenue: Income Statement = Revenue Build (FY26-31E)',
         f'=SUMPRODUCT(ABS({{IS:revenue@{F}}}-{{RB:revenue@{F}}}))', 0.5, ''),
        ('2b', 'Forecast ANTA brand = direct retail + franchise/wholesale + e-commerce (FY24-31)',
         '=SUMPRODUCT(ABS({RB:anta_rev@2024~2031}-{RB:anta_dr@2024~2031}-{RB:anta_fw@2024~2031}'
         '-{RB:anta_ecom@2024~2031}))', 0.5, ''),
        ('2c', 'Other brands = ex-JW + JACK WOLFSKIN (FY25-31)',
         '=SUMPRODUCT(ABS({RB:oth_rev@2025~2031}-{RB:oth_exjw@2025~2031}-{RB:jw_rev@2025~2031}))', 0.5, ''),
        ('3a', 'Channel view total = group revenue (all years)', '=SUMPRODUCT(ABS({RB:ch_diff@2021~2031}))', 0.5, ''),
        ('3b', 'Geographic view total = group revenue (all years)', '=SUMPRODUCT(ABS({RB:geo_diff@2021~2031}))', 0.5,
         ''),
        ('3c', 'Product view total = group revenue (all years)', '=SUMPRODUCT(ABS({RB:prod_diff@2021~2031}))', 0.5,
         'Views are alternative cuts; none is added to segment revenue'),
        ('4a', 'Gross profit = revenue + cost of sales (all years)',
         '=SUMPRODUCT(ABS({IS:gross_profit@2021~2031}-{IS:revenue@2021~2031}-{IS:cogs@2021~2031}))', 0.5, ''),
        ('4b', 'Historical gross profit = reported', f'=SUMPRODUCT(ABS({{IS:gross_profit@{H}}}-{{HF:gross_profit@{H}}}))',
         0.5, ''),
        ('5a', 'OP = GP + other income + S&D + admin (all years)', '=SUMPRODUCT(ABS({IS:op_chk@2021~2031}))', 0.5, ''),
        ('5b', 'Historical OP (sum of segments + HQ) = reported OP',
         f'=SUMPRODUCT(ABS({{IS:op@{H}}}-{{IS:op_reported@{H}}}))+ABS({{BR:op_chk@D}})+ABS({{BR:op_chk@F}})', 0.5, ''),
        ('6a', 'Historical PBT and attributable profit = reported',
         f'=SUMPRODUCT(ABS({{IS:pbt@{H}}}-{{IS:pbt_reported@{H}}}))+SUMPRODUCT(ABS({{IS:attrib@{H}}}'
         f'-{{IS:attrib_reported@{H}}}))+ABS({{BR:attrib_chk@D}})+ABS({{BR:attrib_chk@F}})', 0.5, ''),
        ('6b', 'Forecast EPS = attributable profit / weighted shares (FY26-31E)',
         f'=SUMPRODUCT(ABS({{IS:eps_basic@{F}}}*{{IS:shares_basic@{F}}}-{{IS:attrib@{F}}}))', 0.5, ''),
        ('6c', 'Reported EPS reproduced from attributable profit / shares (FY24-25)',
         '=ABS({IS:eps_basic_calc@2024}-{IS:eps_basic@2024})+ABS({IS:eps_basic_calc@2025}-{IS:eps_basic@2025})', 0.011,
         'Rounding to RMB0.01 in filings'),
        ('6d', 'Diluted EPS <= basic EPS (FY26-31E)',
         f'=SUMPRODUCT(--({{IS:eps_dil@{F}}}>{{IS:eps_basic@{F}}}+0.000001))', 0, ''),
        ('7a', 'Valuation share count = issued less award-scheme shares, and = FY27E basic shares (+/-0.5m)',
         '=ABS({$shares_out}-{IS:shares_basic@2027})', 0.5, ''),
        ('7b', 'Diluted shares >= basic shares (FY26-31E)',
         f'=SUMPRODUCT(--({{IS:shares_dil@{F}}}<{{IS:shares_basic@{F}}}))', 0, ''),
        ('8a', 'Cash flow NWC change = -(Working Capital NWC change) (FY22-31)',
         '=SUMPRODUCT(ABS({CF:d_nwc@2022~2031}+{WC:d_nwc@2022~2031}))', 0.5, ''),
        ('8b', 'Closing net cash = opening + change (FY22-31)',
         '=SUMPRODUCT(ABS({CF:net_cash@2022~2031}-{CF:net_cash_open@2022~2031}-{CF:chg_net_cash@2022~2031}))', 0.5,
         ''),
        ('8c', 'Historical net cash = MD&A reported net cash (FY25, 30-Jun-26)',
         '=ABS({CF:net_cash@2025}-{HF:net_cash_reported@H})+ABS({HF:cash@J}+{HF:fixed_deposits@J}+'
         '{HF:pledged_deposits@J}-{HF:borrowings@J}-{HF:net_cash_reported@J})', 1, 'IR2026 p.37: 39,113'),
        ('8d', 'Gross cash stays positive in all forecast years', f'=SUMPRODUCT(--({{CF:gross_cash@{F}}}<0))', 0, ''),
        ('9', 'DCF: equity = EV - NCI + net cash + other investments + stakes (recomputed)',
         '=ABS({$eq}-({$ev}*(1-{$nci_pct})+{$net_cash_26}+{$other_inv_26}+{$stakes_net_rmb}))', 0.5, ''),
        ('9b', 'EV/EBITDA method: equity bridge recomputed',
         '=ABS({$ev_eq}-(({$ev_cev}-{$lease_26})*(1-{$nci_pct})+{$net_cash_26}+{$other_inv_26}+{$stakes_net_rmb}))',
         0.5, ''),
        ('10', 'DCF per-share HK$ = RMB per share x HKD-per-RMB rate', '=ABS({$ps_hkd}-{$ps_rmb}*{$fx_eff})', 0.0001,
         ''),
        ('11a', 'FX convention: HKD-per-RMB x CFETS HKD/CNY = 1', '=ABS({$fx_base}*{$cfets_hkdcny}-1)', 1e-9, ''),
        ('11b', 'FX: implied USD/HKD inside the 7.75-7.85 Linked Exchange Rate band',
         '=IF(AND({$usdhkd}>=7.75,{$usdhkd}<=7.85),0,1)', 0, ''),
        ('11c', 'FX: base rate within 2% of market cross-check', '=ABS({$fx_vs_mkt})', 0.02, ''),
        ('12a', 'Commodity: IS input-cost deductions = Commodity Analysis net effect (FY26-31E)',
         f'=SUMPRODUCT(ABS({{IS:comm_anta@{F}}}+{{IS:comm_fila@{F}}}+{{IS:comm_oth@{F}}}-{{CM:net_total@{F}}}))',
         0.5, ''),
        ('12b', 'Commodity table: COGS rises and EPS falls monotonically with input prices',
         '=IF(AND({CM:cs_comm_m20@C}<{CM:cs_comm_m10@C},{CM:cs_comm_m10@C}<{CM:cs_base@C},{CM:cs_base@C}<'
         '{CM:cs_comm_p10@C},{CM:cs_comm_p10@C}<{CM:cs_comm_p20@C},{CM:cs_comm_m20@H}>{CM:cs_base@H},'
         '{CM:cs_base@H}>{CM:cs_comm_p20@H}),0,1)', 0, 'COGS shown positive'),
        ('12c', 'Commodity table base row = live model (stale-table test)',
         f'=IF({live_ok},ABS({{CM:cs_base@H}}-{{CM:cs_live@H}})+ABS({{CM:cs_base@I}}-{{CM:cs_live@I}}),0)', 0.01,
         'Re-run recalc.py if this fails'),
        ('12d', 'Basket weights sum to 100%', '=ABS({CM:w_sum@C}-1)+ABS({CM:w_sum@D}-1)+ABS({CM:w_sum@E}-1)', 1e-9, ''),
        ('13', 'Valuation weights total 100%', '=ABS({$w_total}-1)', 1e-9, ''),
        ('14a', 'Target price = rounded blended value of the three methods', '=ABS({$tp}-{$blended})', 0.05, ''),
        ('14b', 'Blended value = sum of weight x method value',
         '=ABS({$blended}-({$w_pe}*{$val_pe}+{$w_ev}*{$val_ev}+{$w_dcf}*{$val_dcf}))', 0.0001, ''),
        ('15a', 'FX table: HKD EPS rises with RMB appreciation (mechanical and full model)',
         '=IF(AND({FX:mech_+5@D}>{FX:mech_+0@D},{FX:mech_+0@D}>{FX:mech_-5@D},{FX:full_fx_p5@E}>{FX:full_base@E},'
         '{FX:full_base@E}>{FX:full_fx_m5@E}),0,1)', 0, ''),
        ('15b', 'FX table base row = live model (stale-table test)',
         f'=IF({live_ok},ABS({{FX:full_base@H}}-{{$tp}}),0)', 0.01, ''),
        ('15c', 'DCF grid: value falls as WACC rises and rises with terminal growth',
         '=IF(AND({SE:grid_r1@B}>{SE:grid_r5@B},{SE:grid_r1@F}>{SE:grid_r1@B}),0,1)', 0, ''),
        ('15d', 'Scenarios ordered: bull TP > base TP > bear TP; base column = live model',
         f'=IF(AND({{BBB:o_tp@E}}>{{BBB:o_tp@D}},{{BBB:o_tp@D}}>{{BBB:o_tp@C}}),0,1)+IF({live_ok},'
         f'ABS({{BBB:o_tp@D}}-{{$tp}}),0)', 0.01, ''),
        ('15e', 'Tornado: each driver moves the TP in the expected direction',
         '=SUMPRODUCT(--({SE:tor_anta_prod@E}<{SE:tor_anta_prod@D}))+SUMPRODUCT(--({SE:tor_oth_g@E}<'
         '{SE:tor_oth_g@D}))+SUMPRODUCT(--({SE:tor_opm@E}<{SE:tor_opm@D}))+SUMPRODUCT(--({SE:tor_offshore@E}>'
         '{SE:tor_offshore@D}))+SUMPRODUCT(--({SE:tor_tg@E}<{SE:tor_tg@D}))+SUMPRODUCT(--({SE:tor_hold_disc@E}>'
         '{SE:tor_hold_disc@D}))', 0, 'High cost of equity / discount should lower TP'),
        ('X1', 'Terminal growth below WACC', '=IF({$tg}<{$wacc},0,1)', 0, ''),
        ('X2', 'S&D (balancing item) within 30-40% of revenue in all forecast years',
         f'=SUMPRODUCT(--({{IS:sd_pct@{F}}}<0.3))+SUMPRODUCT(--({{IS:sd_pct@{F}}}>0.4))', 0,
         'Guards against implausible implied opex'),
        ('X3', 'Allocation of input-cost effect to segments sums to the total',
         f'=SUMPRODUCT(ABS({{CM:imp_chk@{F}}}))', 0.5, ''),
    ]
    for num, lab, f, tol, det in checks:
        rr = b.take_row(a, f'ck_{num}')
        b.text(a, f'A{rr}', num)
        b.text(a, f'B{rr}', lab, wrap=True)
        b.put(a, f'C{rr}', f, fmt=CHK)
        b.put(a, f'D{rr}', tol, fmt='0.0000')
        b.put(a, f'E{rr}', f'=IF(ABS(C{rr})<=D{rr},"OK","ERROR")', bold=True)
        b.text(a, f'F{rr}', det, italic=True, color=GREY)
    last = b.next_row[a] - 1
    b.skip(a)
    b.scalar(a, 'errors', 'Number of failing checks', f'=COUNTIF(E{first}:E{last},"ERROR")', fmt='0', label_col='B',
             unit_col=None, col='C', bold=True, fill=FILL_KEY, src_col=None)
    out('errors', a, f"C{b.cells['errors'][2]}")


# =============================================================================================
# Cover and instructions
# =============================================================================================
def build_cover():
    a = 'CV'
    ws = b.ws[a]
    for L, w in zip('ABCDEFGH', [44, 14, 14, 14, 14, 14, 14, 14]):
        ws.column_dimensions[L].width = w
    b.text(a, 'A1', 'ANTA Sports Products Ltd (2020.HK) - initiation model', bold=True, size=14, color='FF0A2540')
    b.text(a, 'A2', 'Independent equity research project. Research cut-off 29-Nov-2026; prices as of 27-Nov-2026 close. '
                    'Not investment advice.', italic=True, color=GREY)
    b.next_row[a] = 4
    b.section(a, 'Recommendation (live)', last_col=8)
    for name, lab, tpl, fmt in (('cv_rating', 'Rating', '={$rating}', None), ('cv_tp', '12-month target price (HK$)',
                                                                             '={$tp}', NUM2),
                                ('cv_px', 'Share price, 27-Nov-2026 (HK$)', '={$price}', NUM2),
                                ('cv_up', 'Upside / (downside)', '={$upside}', PCT),
                                ('cv_tsr', 'Total shareholder return (incl. dividends)', '={$tsr}', PCT),
                                ('cv_scn', 'Live scenario', '={AS:anta_stores@A}', None),
                                ('cv_chk', 'Integrity checks',
                                 '=IF({$errors}=0,"ALL CHECKS PASS",{$errors}&" CHECK(S) FAILING - see Checks")', None)):
        b.scalar(a, name, lab, tpl, fmt=fmt, col='B', unit_col=None, src_col=None, bold=True)
    ws[f"B{b.cells['cv_scn'][2]}"].value = None
    b.pending = [p for p in b.pending if not (p[0] == a and p[1] == f"B{b.cells['cv_scn'][2]}")]
    b.put(a, f"B{b.cells['cv_scn'][2]}", "='Assumptions'!L2", bold=True)
    b.section(a, 'Key financials (RMB m unless stated; A = actual, E = estimate)', last_col=8)
    r = b.take_row(a)
    yrs = [2023, 2024, 2025, 2026, 2027, 2028]
    b.text(a, f'A{r}', '', fill=FILL_HEAD)
    for i, y in enumerate(yrs):
        b.text(a, f'{chr(66 + i)}{r}', f"FY{y}{'A' if y <= 2025 else 'E'}", bold=True, color=WHITE, fill=FILL_HEAD,
               align='right')
    for lab, k, fmt in (('Revenue', 'revenue', NUM), ('  growth', 'rev_g', PCT), ('Gross margin', 'gm', PCT),
                        ('Operating profit', 'op', NUM), ('Operating margin', 'opm', PCT), ('EBITDA', 'ebitda', NUM),
                        ('Attributable profit', 'attrib', NUM), ('Adjusted attributable profit', 'adj_attrib', NUM),
                        ('Basic EPS (RMB)', 'eps_basic', NUM2), ('Adjusted EPS (RMB)', 'eps_adj', NUM2),
                        ('DPS (HK$)', 'dps_hkd', NUM2)):
        rr = b.take_row(a)
        b.text(a, f'A{rr}', lab)
        for i, y in enumerate(yrs):
            b.put(a, f'{chr(66 + i)}{rr}', f'={{IS:{k}@{y}}}', fmt=fmt)
    rr = b.take_row(a)
    b.text(a, f'A{rr}', 'P/E on basic EPS at current price (x)')
    for i, y in enumerate(yrs):
        b.put(a, f'{chr(66 + i)}{rr}', f'={{$price}}/({{IS:eps_basic@{y}}}*{{$fx_eff}})', fmt=MULT)
    rr = b.take_row(a)
    b.text(a, f'A{rr}', 'Net cash excl. leases (RMB m)')
    for i, y in enumerate(yrs):
        b.put(a, f'{chr(66 + i)}{rr}', f'={{CF:net_cash@{y}}}', fmt=NUM)
    b.section(a, 'Colour convention', last_col=8)
    for t, c in (('Blue: hard-coded input (historical data with source ID, or assumption)', BLUE),
                 ('Black: formula / calculation', 'FF000000'), ('Green: link to another worksheet', 'FF008000'),
                 ('Grey shaded cells: values written by full-model recalculation runs (recalc.py)', GREY)):
        rr = b.take_row(a)
        b.text(a, f'A{rr}', t, color=c)
    b.section(a, 'Disclaimer', last_col=8)
    rr = b.take_row(a)
    b.text(a, f'A{rr}', 'Prepared as an independent, educational equity-research exercise using public information. '
                        'Not produced for or published by any bank or client and not investment advice. Estimates are '
                        'the author\'s own and may be wrong; consensus and market data from secondary sources are '
                        'labelled as such.', wrap=True)
    ws.merge_cells(f'A{rr}:H{rr}')
    ws.row_dimensions[rr].height = 42


def build_instructions():
    a = 'IN'
    ws = b.ws[a]
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 130
    b.text(a, 'A1', 'Instructions and model map', bold=True, size=12, color='FF0A2540')
    lines = [
        ('Purpose', 'Driver-based earnings model and valuation for ANTA Sports (2020.HK): FY2021A-FY2025A reported, '
                    'FY2026E (1H26A + 2H26E) and FY2027E-FY2031E forecasts in RMB; valuation in HK$.'),
        ('Flow', 'Historical Financials -> FY26 Bridge -> Revenue Build (stores x productivity, e-commerce, brands) -> '
                 'Income Statement (segment margins, Commodity Analysis effect) -> Working Capital -> Cash Flow (net cash) '
                 '-> DCF / Trading Comparables -> Valuation Summary -> Cover. FX Analysis supplies every RMB/HKD rate.'),
        ('Scenario switch', "Assumptions!K2: 1 = Bear, 2 = Base, 3 = Bull. Live rows use CHOOSE(). Restore 2 before "
                            "saving the published version."),
        ('Shock inputs', "FX Analysis 'Sensitivity shock input' and Commodity Analysis 'Sensitivity shock' are used by "
                         "recalc.py to build the sensitivity tables; keep both at 0%."),
        ('Recalculation tables', 'Bull Base Bear outputs, the FX and commodity full-model tables and the tornado are '
                                 'values from full recalculations (like an Excel data table). Regenerate with: python '
                                 'src/modelling/recalc.py. Checks 12c / 15b / 15d flag stale tables.'),
        ('Updating', 'New results: add a column of reported data to data/processed/anta_historical.csv, rebuild with '
                     'python src/run_all.py, then roll the FY26 Bridge to the next half-year.'),
        ('Units', 'RMB m unless stated; per-share data in RMB or HK$ as labelled; FX quoted as HKD per 1 RMB.'),
        ('Sign convention', 'Income Statement and Cash Flow: costs and cash outflows negative (shown in parentheses). '
                            'Historical Financials: costs positive, as presented in the filings.'),
        ('Actual vs estimate', 'Column headers end in A (reported) or E (estimate). FY26 Bridge shows 2H26E shaded.'),
        ('Sources', 'Source IDs (S02-S28) next to inputs refer to the Sources sheet / data/source_register.csv. '
                    'Secondary sources (Yahoo Finance, press) are labelled as secondary.'),
    ]
    rr = 3
    for k, t in lines:
        b.text(a, f'A{rr}', '-')
        b.text(a, f'B{rr}', f'{k}: {t}', wrap=True)
        ws.row_dimensions[rr].height = 30
        rr += 1


# =============================================================================================
def main():
    build_sources()
    build_hf()
    build_assumptions()
    build_bridge()
    build_revenue()
    build_is()
    build_wc()
    build_cf()
    build_fx()
    build_cm()
    build_tc()
    build_dcf()
    build_vs()
    build_bbb()
    build_se()
    build_mb()
    build_od()
    build_ck()
    build_cover()
    build_instructions()
    # grid rows for check 15c
    gr = b.cells['grid_tl'][2]
    b.rows[('SE', 'grid_r1')] = gr
    b.rows[('SE', 'grid_r5')] = gr + 4
    # outputs from the Income Statement used by recalc / report / tests
    for y in (2024, 2025, 2026, 2027, 2028, 2029, 2030, 2031):
        for k in ('revenue', 'rev_g', 'gm', 'opm', 'op', 'attrib', 'adj_attrib', 'eps_basic', 'eps_adj', 'cogs',
                  'gross_profit', 'ebitda', 'dps_hkd', 'eps_ex_assoc', 'core_npat', 'nfi', 'assoc_amer', 'assoc_puma',
                  'nci', 'tax', 'pbt', 'eps_dil'):
            key = {'eps_basic': 'eps', 'gross_profit': 'gp'}.get(k, k)
            out_row(f'{key}_{y}', 'IS', k, y)
        for k in ('rev_anta', 'rev_fila', 'rev_oth', 'gm_anta', 'gm_fila', 'gm_oth', 'opm_anta', 'opm_fila',
                  'opm_oth'):
            out_row(f'{k}_{y}', 'IS', k, y)
        for k in ('net_cash', 'fcf', 'capex', 'ocf'):
            out_row(f'{k}_{y}', 'CF', k, y)
        for k in ('anta_stores', 'fila_stores', 'anta_rps', 'fila_rps', 'anta_ecom', 'anta_dr', 'anta_fw', 'jw_rev',
                  'oth_exjw', 'group_ecom_share', 'geo_intl_share'):
            out_row(f'rb_{k}_{y}', 'RB', k, y)
        out_row(f'fcff_{y}', 'DCF', 'fcff', y) if y >= 2022 else None
        out_row(f'inv_days_{y}', 'WC', 'inv_days', y)
    for k in ('sum_pv', 'pv_tv', 'eq', 'ps_rmb', 'rf', 'beta', 'erp', 'offshore', 'tg', 'dv', 'kd', 'nci_val'):
        s, c, rr = b.cells[k]
        out(f'dcf_{k}', s, f'{c}{rr}')
    for k in ('fx_base', 'usdhkd', 'eurhkd', 'cfets_hkdcny', 'yahoo_cnyhkd', 'jw_share_26', 'assoc_share_27'):
        s, c, rr = b.cells[k]
        out(k, s, f'{c}{rr}')
    for k in ('cons_ratio', 'cons_ratio_py', 'drop_through'):
        s, c, rr = b.cells[k]
        out(k, s, f'{c}{rr}')
    for k in ('cotton', 'poly', 'nr', 'br', 'lldpe'):
        s, c, rr = b.cells[f'chg_{k}']
        out(f'chg_{k}', s, f'{c}{rr}')
        out(f'yoy_{k}', s, f'H{rr}')
        out(f'px26_{k}', s, f'C{rr}')
        out(f'px27_{k}', s, f'D{rr}')
    for p in ('C', 'D', 'E'):
        out(f'basket_{p}', 'CM', b.addr('CM', 'basket_chg', col=p))
    for y in (2027, 2028):
        out_row(f'comm_eps_{y}', 'CM', 'eps_effect', y)
        out_row(f'comm_net_{y}', 'CM', 'net_total', y)
    out('grid_center', 'SE', 'D%d' % b.cells['grid_center'][2])
    b.save(OUT)
    spec = {
        'workbook': str(OUT.relative_to(ROOT)).replace('\\', '/'),
        'inputs': {k: b.abs_ref(k) for k in ('scenario', 'fx_shock', 'comm_shock', 'offshore', 'tg', 'hold_disc',
                                              'target_pe', 'target_ev')},
        'outputs': OUTPUTS, 'tables': TABLES, 'runs': RUNS,
        # row map so reporting code can read any time-series row by key (columns D..N = FY2021..FY2031)
        'rows': {f'{s}:{k}': [SHEETS[s], r] for (s, k), r in b.rows.items()},
    }
    SPEC.write_text(json.dumps(spec, indent=1), encoding='utf-8')
    print(f'wrote {OUT.relative_to(ROOT)} ({len(OUTPUTS)} outputs, {len(TABLES)} table cells, {len(RUNS)} runs)')


if __name__ == '__main__':
    main()
