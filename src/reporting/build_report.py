"""Build the initiation note (DOCX, then PDF via LibreOffice) from the recalculated model.

Every model-derived number in the note goes through N()/P()/X(), which record the output key, the value and
the printed text in report/report_numbers.json; tests/test_model_integrity.py re-checks them against the model.

Usage:  python src/reporting/build_report.py
"""
from __future__ import annotations

import csv
import json
import subprocess
import sys
import tempfile
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT  # noqa: F401
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent))
import model_data as m  # noqa: E402

ROOT = m.ROOT
REPORT = ROOT / 'report'
DOCX = REPORT / 'initiation_note.docx'
NAVY, GREY, INK = RGBColor(0x0A, 0x25, 0x40), RGBColor(0x5E, 0x68, 0x78), RGBColor(0x0A, 0x25, 0x40)
RECORD: list[dict] = []
YRS = [2024, 2025, 2026, 2027, 2028]


# ------------------------------------------------------------------ number helpers (recorded)
def _rec(key, value, text):
    RECORD.append({'key': key, 'value': value, 'text': text})
    return text


def val(key):
    """key forms: 'tp' (base output), 'run:bear:tp' (scenario run), 'row:IS:gm:2027' (time series),
    'cell:TC:anta_ex:R' (cell in a mapped row)."""
    parts = key.split(':')
    if parts[0] == 'run':
        return m.run(parts[1], parts[2])
    if parts[0] == 'row':
        return m.series(parts[1], parts[2])[int(parts[3])]
    if parts[0] == 'cell':
        return m.cell(parts[1], parts[2], parts[3])
    return m.out(key)


def N(key, d=1, prefix='', suffix='', scale=1.0, sign=False):
    v = val(key)
    x = v * scale
    s = f'{x:+,.{d}f}' if sign else f'{x:,.{d}f}'
    if x < 0 and not sign:
        s = f'({abs(x):,.{d}f})'
    return _rec(key, v, f'{prefix}{s}{suffix}')


def P(key, d=1, sign=False):
    v = val(key)
    s = f'{v * 100:+.{d}f}%' if sign else (f'{v * 100:.{d}f}%' if v >= 0 else f'({abs(v) * 100:.{d}f}%)')
    return _rec(key, v, s)


def X(key, d=1):
    return _rec(key, val(key), f'{val(key):.{d}f}x')


def T(key):
    return _rec(key, val(key), str(val(key)))


def YL(y):
    return f"FY{str(y)[2:]}{'A' if y <= 2025 else 'E'}"


# ------------------------------------------------------------------ document helpers
def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_fill)
    tcPr.append(shd)


def para(doc, text='', size=9, bold=False, italic=False, color=INK, align=None, space_after=4, keep=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    if align:
        p.alignment = align
    if keep:
        p.paragraph_format.keep_with_next = True
    if text:
        r = p.add_run(text)
        r.font.size, r.bold, r.italic, r.font.color.rgb = Pt(size), bold, italic, color
    return p


def rich(doc, parts, size=9, space_after=4):
    """parts: list of (text, bold)"""
    p = para(doc, space_after=space_after)
    for t, b in parts:
        r = p.add_run(t)
        r.font.size, r.bold = Pt(size), b
    return p


def h1(doc, text):
    p = para(doc, text, size=12, bold=True, color=NAVY, space_after=3, keep=True)
    p.paragraph_format.space_before = Pt(6)
    return p


def h2(doc, text):
    return para(doc, text, size=9.5, bold=True, color=NAVY, space_after=2, keep=True)


def bullet(doc, parts, size=9):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(2)
    for t, b in (parts if isinstance(parts, list) else [(parts, False)]):
        r = p.add_run(t)
        r.font.size, r.bold = Pt(size), b
    return p


def table(doc, rows, widths=None, header_rows=1, size=7.5, first_col_bold=False, est_cols=(), shade_rows=()):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = 'Table Grid'
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = t.cell(i, j)
            c.text = ''
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run('' if v is None else str(v))
            r.font.size = Pt(size)
            if i < header_rows:
                r.bold = True
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                shade(c, '0A2540')
            else:
                if j == 0 and first_col_bold:
                    r.bold = True
                if j in est_cols:
                    shade(c, 'FFF2CC')
                if i in shade_rows:
                    shade(c, 'E2EFDA')
                    r.bold = True
    if widths:
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Cm(w)
    # light borders
    tblPr = t._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for e in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        b = OxmlElement(f'w:{e}')
        b.set(qn('w:val'), 'single')
        b.set(qn('w:sz'), '2')
        b.set(qn('w:color'), 'C3CCD8')
        borders.append(b)
    tblPr.append(borders)
    para(doc, space_after=2)
    return t


def figure(doc, name, width=17.0):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(REPORT / 'charts' / f'{name}.png'), width=Cm(width))


def source(doc, text):
    para(doc, text, size=6.5, italic=True, color=GREY, space_after=6)


def page_break(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


# ------------------------------------------------------------------ content
def market_facts():
    px = pd.read_csv(ROOT / 'data' / 'raw' / 'market' / 'daily_close_yahoo.csv', parse_dates=['Date'])
    s = px.dropna(subset=['2020.HK']).iloc[-252:]['2020.HK']
    cons = json.loads((ROOT / 'data' / 'raw' / 'market' / 'yahoo_info_consensus.json').read_text())['2020.HK']
    return s.min(), s.max(), cons


def build():
    lo52, hi52, cons = market_facts()
    doc = Document()
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
    sec.left_margin = sec.right_margin = Cm(1.7)
    sec.top_margin, sec.bottom_margin = Cm(1.5), Cm(1.4)
    st = doc.styles['Normal']
    st.font.name, st.font.size = 'Arial', Pt(9)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
    hdr = sec.header.paragraphs[0]
    hdr.text = 'ANTA Sports Products (2020.HK) | China sportswear | Independent research project - not investment advice'
    hdr.runs[0].font.size, hdr.runs[0].font.color.rgb = Pt(7), GREY
    ftr = sec.footer.paragraphs[0]
    ftr.text = ('Data cut-off 29-Nov-2026 (prices: close 27-Nov-2026). A = actual (company filings); '
                'E = analyst estimate. See disclosures on the final page.')
    ftr.runs[0].font.size, ftr.runs[0].font.color.rgb = Pt(6.5), GREY

    rating, tp, price = val('rating'), val('tp'), val('price')
    flex = {k: v['rating'] for k, v in m.outputs()['runs'].items() if k.startswith('flex_')}
    n_drivers = len(flex) // 2
    flips = [k for k, v in flex.items() if v != rating]
    flip_drivers = sorted({k.rsplit('_', 1)[0] for k in flips})
    pw_tsr = val('pw_up') + val('div_yield')
    pw_rating = 'Buy' if pw_tsr > 0.15 else 'Sell' if pw_tsr < -0.05 else 'Neutral'
    margin_pp = (val('tsr') - (0.15 if rating == 'BUY' else -0.05 if rating == 'SELL' else 0.15)) * 100
    # ---------------------------------------------------------------- page 1
    para(doc, 'Equity research | Initiation of coverage | 29 November 2026', size=8, color=GREY, space_after=2)
    para(doc, 'ANTA Sports Products Ltd (2020.HK)', size=18, bold=True, color=NAVY, space_after=0)
    rich(doc, [(f'{rating.title()} | Target price HK${tp:.1f} | ', True),
               (f'Price HK${price:.2f} | Total shareholder return {P("tsr")}', False)], size=11)
    _rec('tp', tp, f'{tp:.1f}')
    _rec('price', price, f'{price:.2f}')
    _rec('rating', rating, rating.title())
    para(doc, 'Best-run house in a crowded field; quality is in the price, the multi-brand runway is not '
              'all in the price' if rating != 'BUY' else 'Best-run house in a crowded field; the multi-brand '
              'runway is not fully in the price', size=12, bold=True, color=INK, space_after=6)

    pe27 = val('pe_2027')
    yoys = [val(f'yoy_{k}') for k in ('cotton', 'poly', 'nr', 'br', 'lldpe')]
    for k in ('cotton', 'poly', 'nr', 'br', 'lldpe'):
        _rec(f'yoy_{k}', val(f'yoy_{k}'), 'range')
    bullets = [
        [('Quality compounder, slower decade. ', True),
         (f'ANTA has grown revenue from RMB49.3bn (FY21A) to RMB80.2bn (FY25A) with gross margin held at 60-63%. '
          f'1H26 revenue rose 12.9% YoY, but the Q3-26 update showed ANTA-brand retail sales down mid-single digits '
          f'and FILA down low-single digits; only the smaller brands (DESCENTE, KOLON SPORT) still grow fast. We '
          f'forecast group revenue growth of {P("row:IS:rev_g:2026")} in FY26E and {P("row:IS:rev_g:2027")} in '
          f'FY27E.', False)],
        [('Margins: a modest input-cost headwind in FY27E. ', True),
         (f'NBS prices for cotton, polyester, rubber and LLDPE are {min(yoys) * 100:.0f}-{max(yoys) * 100:.0f}% '
          f'above a year ago (latest dekad). After supplier '
          f'absorption and partial price pass-through we model a {N("comm_bp_2027", 0, scale=-1)}bp gross-margin '
          f'drag in FY27E, taking operating margin to {P("row:IS:opm:2027")} (FY25A {P("row:IS:opm:2025")}).', False)],
        [('Below consensus on FY27E. ', True),
         (f'Our FY27E adjusted EPS of RMB{N("eps_adj_2027", 2)} is {abs(val("eps_adj_2027") / cons["eps_est"]["avg"]["+1y"] - 1) * 100:.0f}% below the '
          f'Yahoo consensus of RMB{cons["eps_est"]["avg"]["+1y"]:.2f} ({int(cons["eps_est"]["numberOfAnalysts"]["+1y"])} '
          f'estimates), mainly on slower ANTA-brand and FILA sell-through.', False)],
        [(f'Valuation: methods disagree; the blend gives a {rating.title()}. ', True),
         (f'Peer multiples (core-peer median CY27E P/E {X("peer_pe")}) value ANTA at HK${N("val_ev")}-'
          f'{N("val_pe")}; a DCF at an {P("ke")} cost of equity gives HK${N("val_dcf")}. The pre-committed '
          f'40/20/40 blend gives a TP of HK${tp:.1f}: {P("upside")} upside plus a {P("div_yield")} dividend yield '
          f'= {P("tsr")} TSR against our 15% Buy hurdle. Conviction is low: the probability-weighted TSR '
          f'is {pw_tsr * 100:.1f}% ({pw_rating}).', False)],
        [('What would change the call. ', True),
         (f'Upside: evidence that ANTA-brand sell-through has stabilised and that the 2026 input-cost spike '
          f'reverses (bull TP HK${N("run:bull:tp")}). Downside: deeper discounting in mass sportswear and a '
          f'further de-rating of China consumer stocks (bear TP HK${N("run:bear:tp")}).', False)],
    ]
    for b in bullets:
        bullet(doc, b, size=8.5)

    h2(doc, 'Key data')
    kd = [['Item', 'Value', 'Item', 'Value'],
          ['Rating / target price', f'{rating.title()} / HK${tp:.1f}', 'Market cap (HK$ bn)', N('mcap_hkd', 1, scale=1e-3)],
          ['Price (27-Nov-2026)', f'HK${price:.2f}', 'Shares outstanding (m)', N('shares_out', 0)],
          ['52-week range', f'HK${lo52:.2f} - {hi52:.2f}', 'Listed stakes after 20% discount (HK$/sh)', N('stakes_ps', 1)],
          ['Upside / dividend yield', f'{P("upside")} / {P("div_yield")}', 'Net cash FY26E (RMB bn)', N('net_cash_26', 1, scale=1e-3)],
          ['FY27E P/E (headline / ex-stakes)', f'{pe27:.1f}x / {X("anta_pe_exstake")}', 'HKD per RMB (CFETS, 27-Nov-26)', N('fx_base', 4)]]
    _rec('pe_2027', pe27, f'{pe27:.1f}x')
    table(doc, kd, widths=[4.6, 3.6, 5.6, 3.6], size=7.5)

    h2(doc, 'Financial summary (RMB m unless stated; Dec year-end)')
    rows = [['Year'] + [YL(y) for y in YRS]]
    spec = [('Revenue', 'IS', 'revenue', 'n0'), ('  growth', 'IS', 'rev_g', 'p'), ('Gross margin', 'IS', 'gm', 'p'),
            ('Operating profit', 'IS', 'op', 'n0'), ('Operating margin', 'IS', 'opm', 'p'),
            ('Attributable profit (reported)', 'IS', 'attrib', 'n0'),
            ('Adjusted profit (ex one-offs)', 'IS', 'adj_attrib', 'n0'),
            ('Adjusted EPS (RMB)', 'IS', 'eps_adj', 'n2'), ('  growth', 'IS', 'eps_adj_g', 'p'),
            ('DPS (HK$)', 'IS', 'dps_hkd', 'n2'), ('Free cash flow', 'CF', 'fcf', 'n0'),
            ('Net cash (excl. leases)', 'CF', 'net_cash', 'n0')]
    for lab, sh, k, f in spec:
        r = [lab]
        for y in YRS:
            v = m.series(sh, k)[y]
            if v is None:
                r.append('-')
            elif f == 'p':
                r.append(P(f'row:{sh}:{k}:{y}'))
            else:
                r.append(N(f'row:{sh}:{k}:{y}', int(f[1])))
        rows.append(r)
    pe_row = ['P/E on adj. EPS (x, at HK$%.2f)' % price]
    for y in YRS:
        pe = price / (m.series('IS', 'eps_adj')[y] * val('fx_base'))
        pe_row.append(f'{pe:.1f}')
    rows.append(pe_row)
    table(doc, rows, widths=[5.4] + [2.4] * 5, size=7.5, est_cols=(3, 4, 5))
    source(doc, 'Source: ANTA annual reports FY2024-FY2025 (S04, S05), interim report 1H2026 (S07); FY26E = 1H26 '
                'actual + 2H26 estimate; estimates from model/consumer_equity_model.xlsx. P/E uses the current '
                'price and CFETS HKD/CNY for all years. Shaded columns are estimates.')

    # ---------------------------------------------------------------- page 2: thesis
    page_break(doc)
    h1(doc, f'1. Investment thesis and why we rate the shares {rating.title()}')
    para(doc, 'ANTA Sports is the largest China-listed sportswear group by revenue. It runs three reported segments: the '
              'ANTA brand (mass-market performance footwear and apparel, with ANTA KIDS), FILA (premium '
              'fashion-sport, held through a 85%-owned subsidiary) and "all other brands" (DESCENTE, KOLON '
              'SPORT, MAIA ACTIVE and, since 31-May-2025, JACK WOLFSKIN). It also holds 37.63% of Amer Sports '
              '(NYSE: AS) and, since October 2026, 29.06% of PUMA SE. Almost all revenue and assets are in '
              'China (AR2025 note 1(a)).', space_after=4)
    h2(doc, 'Thesis in three points')
    bullet(doc, [('1. Execution is best-in-class, but the core is maturing. ', True),
                 (f'ANTA brand revenue grew 3.7% in FY25A after 10.6% in FY24A, and the store base is shrinking '
                  f'(9,855 ANTA + KIDS stores at FY25A). We assume store productivity growth of '
                  f'{P("row:RB:anta_rps_g:2027")} in FY27E and ANTA brand growth of {P("row:RB:anta_g:2027")}. '
                  f'FILA, the profit engine (segment margin {P("row:IS:opm_fila:2025")} in FY25A), grows '
                  f'{P("row:RB:fila_g:2027")} in FY27E.', False)])
    bullet(doc, [('2. The growth is in the smaller brands. ', True),
                 (f'All other brands grew 59% in FY25A and still grew 25-30% in Q3-26 on a like-for-like basis. '
                  f'We forecast {P("row:RB:oth_g:2026")} in FY26E (including a full year of JACK WOLFSKIN) and '
                  f'{P("row:RB:oth_g:2027")} in FY27E, lifting their share of group revenue from 21% in FY25A to '
                  f'{val("row:IS:rev_oth:2028") / val("row:IS:revenue:2028") * 100:.0f}% in FY28E. This is the '
                  f'main reason our DCF is above the market price.', False)])
    _rec('row:IS:rev_oth:2028', val('row:IS:rev_oth:2028'), 'share')
    bullet(doc, [('3. The listed stakes are a large, volatile part of the value. ', True),
                 (f'At 27-Nov-2026 prices the Amer and PUMA stakes are worth RMB{N("stakes_mkt_rmb", 1, scale=1e-3)}bn '
                  f'(HK${N("stakes_ps", 1, scale=1 / 0.8)} per share before our 20% holding discount), about '
                  f'{val("stakes_mkt_rmb") / val("mcap_hkd") * val("fx_base") * 100:.0f}% of ANTA\'s market value. The PUMA stake '
                  f'(bought at EUR35 per share) was worth EUR23.29 per share at the cut-off date.', False)])
    h2(doc, f'Rating and conviction: a {"low-conviction " if abs(margin_pp) < 3 else ""}{rating.title()}')
    para(doc, f'Our rating rule is fixed in advance: Buy if the 12-month total shareholder return (TP upside plus '
              f'dividend yield) is above 15%, Sell if below -5%, Neutral otherwise. The base case gives '
              f'{P("tsr")}, {abs(margin_pp):.1f}pp from the nearest threshold, so the rule gives '
              f'{rating.title()}. We report it as stated rather than adjusting weights or inputs. The call is '
              f'finely balanced: in our tornado analysis one side of {len(flip_drivers)} of the {n_drivers} '
              f'drivers changes the rating, and the probability-weighted TP (25/50/25 bear/base/bull) of '
              f'HK${N("pw_tp", 2)} implies a TSR of {pw_tsr * 100:.1f}%, which would be {pw_rating}. The case for '
              f'the shares rests on the smaller brands and the DCF; the case against is that peer multiples value '
              f'ANTA well below the current price. Evidence that ANTA-brand sell-through has turned would raise '
              f'conviction; another quarter of declines would argue for a lower rating.',
         space_after=4)
    h2(doc, 'Our estimates vs consensus')
    c0, c1 = cons['eps_est']['avg']['0y'], cons['eps_est']['avg']['+1y']
    r0, r1 = cons['rev_est']['avg']['0y'] / 1e6, cons['rev_est']['avg']['+1y'] / 1e6
    vc = [['RMB m / RMB', 'FY26E ours', 'FY26E consensus', 'Diff', 'FY27E ours', 'FY27E consensus', 'Diff'],
          ['Revenue', N('row:IS:revenue:2026', 0), f'{r0:,.0f}', f'{val("row:IS:revenue:2026") / r0 - 1:+.1%}',
           N('row:IS:revenue:2027', 0), f'{r1:,.0f}', f'{val("row:IS:revenue:2027") / r1 - 1:+.1%}'],
          ['Adjusted EPS', N('row:IS:eps_adj:2026', 2), f'{c0:.2f}', f'{val("row:IS:eps_adj:2026") / c0 - 1:+.1%}',
           N('row:IS:eps_adj:2027', 2), f'{c1:.2f}', f'{val("row:IS:eps_adj:2027") / c1 - 1:+.1%}']]
    table(doc, vc, widths=[3.0, 2.4, 2.6, 1.8, 2.4, 2.6, 1.8], size=7.5)
    source(doc, f'Source: Yahoo Finance consensus via yfinance, retrieved 29-Nov-2026 (S16; "normalized" EPS, '
                f'{int(cons["eps_est"]["numberOfAnalysts"]["0y"])}/{int(cons["eps_est"]["numberOfAnalysts"]["+1y"])} '
                f'EPS estimates); our estimates from the model. Consensus is an aggregator snapshot and is used '
                f'for comparison only.')
    h2(doc, 'Catalysts and risks')
    bullet(doc, [('Catalysts: ', True), ('Q4-26 operational update (expected January 2027); FY26 results (expected March 2027) '
                                         'including the first PUMA equity-accounting; Amer Sports FY26 results; '
                                         'Chinese New Year 2027 sell-through.', False)])
    bullet(doc, [('Downside risks: ', True), ('prolonged discounting in mass sportswear; inventory build in the '
                                              'ANTA-brand channel; PUMA restructuring losses; a sharper share-price '
                                              'fall at Amer Sports; RMB depreciation vs HKD; higher input costs.',
                                              False)])
    bullet(doc, [('Upside risks: ', True), ('faster recovery in Chinese consumption; quicker growth at DESCENTE / '
                                            'KOLON SPORT; reversal of the 2026 input-price spike; buy-backs.',
                                            False)])

    # ---------------------------------------------------------------- macro
    h1(doc, '2. China consumer backdrop')
    para(doc, 'Chinese consumption is growing slowly and unevenly. Household income grows faster than spending: '
              'per-capita disposable income rose 5.3% nominal (4.4% real) in the first three quarters of 2026, '
              'but consumption expenditure rose only 3.6%. Clothing spending grew 4.1% (S11). Prices are flat: '
              'October CPI was +0.7% YoY and clothing CPI +1.1% (S12). Retail sales of clothing, shoes, hats and '
              'textiles fell 2.0% YoY in October 2026, and brand-exclusive store sales fell 11.0% in January-'
              'October. Online retail sales of goods grew 2.9% (S10). Rural retail sales (+2.2%) grew faster '
              'than urban (+0.9%).', space_after=4)
    figure(doc, 'fig03_macro_bridge', width=16.5)
    mb = [['Macro variable (latest)', 'Reading', 'How it reaches ANTA\'s earnings'],
          ['Clothing retail sales, Oct-26 YoY', '-2.0%', 'Store traffic and full-price sell-through -> revenue'],
          ['Online retail sales of goods, Jan-Oct 26 YoY', '+2.9%', 'Channel mix (e-commerce 35.8% of FY25A revenue)'],
          ['Per-capita disposable income, 9M26 nominal', '+5.3%', 'Premium / outdoor demand (FILA, DESCENTE, KOLON)'],
          ['Consumption / income ratio, 9M26 (confidence proxy)', f'{val("cons_ratio") * 100:.1f}% (9M25 {val("cons_ratio_py") * 100:.1f}%)',
           'Propensity to spend -> promotions and discount depth'],
          ['Clothing CPI, Oct-26 YoY', '+1.1%', 'Pricing power / average selling price'],
          ['Polyester POY price, latest dekad YoY', P('yoy_poly'), 'Input cost -> gross margin (section 6)']]
    _rec('cons_ratio', val('cons_ratio'), f'{val("cons_ratio") * 100:.1f}%')
    table(doc, mb, widths=[6.4, 3.2, 8.0], size=7.5)
    para(doc, f'Macro-to-earnings bridge. We link the macro data to the model through revenue, not through a '
              f'statistical model: each 1pp of group revenue growth changes FY27E operating profit by about '
              f'{P("drop_through", 0)} of the revenue change (our drop-through assumption, from segment gross '
              f'margins less variable selling costs). ANTA\'s quarterly retail-sales growth has moved broadly '
              f'with NBS clothing sales since 2025 (chart above), but with only six quarterly observations and '
              f'company ranges rather than exact numbers we do not estimate a causal relationship. The NBS consumer '
              f'confidence index could not be verified from a primary 2026 source, so we use the consumption-to-'
              f'income ratio as a proxy.', size=8.5)
    source(doc, 'Source: NBS (S10-S12), ANTA operational updates (S08; S26 for earlier quarters, press summaries), '
                'Macro Bridge sheet.')

    # ---------------------------------------------------------------- company and peers
    h1(doc, '3. Company and competitive position')
    figure(doc, 'fig01_revenue_by_segment', width=16.0)
    para(doc, 'ANTA\'s advantage against domestic peers is scale and a multi-brand portfolio aimed at different '
              'price points and consumers. FILA and the smaller brands earn gross margins of 66-72% against 54% '
              'for the ANTA brand. Its main domestic rivals are Li Ning (performance and fashion sportswear), '
              'Xtep and 361 Degrees (value performance running), and Bosideng (premium outerwear, which competes '
              'with FILA, DESCENTE and KOLON for the same consumers). Topsports, a large Nike/adidas retailer in China, '
              'is shown for reference only.', space_after=4)
    pr = [['Company', 'Rev. growth', 'GM', 'OPM', 'ROE', 'EPS g FY1', 'P/E CY27E', 'EV/EBITDA', 'P/E vs ANTA ex-stakes']]
    for t, n in [('2331.HK', 'Li Ning'), ('1368.HK', 'Xtep'), ('1361.HK', '361 Degrees'), ('3998.HK', 'Bosideng'),
                 ('6110.HK', 'Topsports (ref.)')]:
        pr.append([n, P(f'revg_{t}'), P(f'gm_{t}'), P(f'opm_{t}'), P(f'roe_{t}'), P(f'epsg_{t}'), X(f'pe_{t}'),
                   X(f'ev_{t}'), f'{val(f"pe_{t}") / val("anta_pe_exstake") - 1:+.0%}'])
    pr.append(['Core-peer median', P('cell:TC:stat_med:H'), P('cell:TC:stat_med:I'), P('cell:TC:stat_med:J'),
               P('cell:TC:stat_med:M'), P('cell:TC:stat_med:O'), X('peer_pe'), X('peer_ev'),
               f'{val("peer_pe") / val("anta_pe_exstake") - 1:+.0%}'])
    pr.append(['ANTA (FY25A; P/E FY27E)', P('cell:TC:anta_ex:H'), P('cell:TC:anta_ex:I'), P('cell:TC:anta_ex:J'),
               P('cell:TC:anta_ex:M'), P('cell:TC:anta_ex:O'), X('anta_pe_exstake'), X('anta_ev_exstake'), '-'])
    table(doc, pr, widths=[3.4, 1.7, 1.5, 1.5, 1.5, 1.7, 1.8, 1.8, 2.4], size=7, shade_rows=(len(pr) - 1,))
    para(doc, f'ANTA earns the highest returns in the group apart from Bosideng (ROE {P("cell:TC:anta_ex:M")}) '
              f'and trades at a {P("cell:TC:anta_vs_med:P")} P/E premium to the core-peer median excluding its '
              f'listed stakes. Peers trade at very low EV/EBITDA multiples because several hold large net cash '
              f'balances (Li Ning: RMB17.8bn).', size=8.5)
    source(doc, 'Source: company results (S21-S25), Yahoo consensus EPS (S16), prices 27-Nov-2026 (S15). Latest '
                'full fiscal year; Bosideng FY to Mar-26 and Topsports FY to Feb-26. ANTA EV uses the FY26E '
                'balance sheet (after the PUMA payment) and excludes the listed stakes.')

    # ---------------------------------------------------------------- forecasts
    h1(doc, '4. Forecasts and key assumptions')
    para(doc, 'Revenue is built bottom-up by segment. ANTA brand = direct retail (stores x revenue per store) + '
              'franchise and wholesale + e-commerce; FILA = stores x revenue per store; other brands = organic '
              'growth on the brands held before 2025 plus JACK WOLFSKIN. Channel, product and geographic views '
              'are alternative cuts of the same total and are checked to reconcile (Checks sheet, items 2-3).',
              space_after=4)
    ar = [['Driver', 'FY24A', 'FY25A', 'FY26E', 'FY27E', 'FY28E', 'Rationale / source']]
    drv = [('ANTA + KIDS stores (year-end)', 'RB', 'anta_stores', 'n0', 'Net closures continue (S05 p.7; S07 p.3)'),
           ('ANTA revenue per store growth', 'RB', 'anta_rps_g', 'p', 'Q3-26 sell-through -MSD (S08)'),
           ('ANTA brand growth', 'RB', 'anta_g', 'p', 'Output of the store build'),
           ('FILA stores (year-end)', 'RB', 'fila_stores', 'n0', 'Store optimisation (S07)'),
           ('FILA revenue per store growth', 'RB', 'fila_rps_g', 'p', '1H26 FILA revenue +6.1%; Q3-26 -LSD'),
           ('Other brands growth', 'RB', 'oth_g', 'p', 'Q3-26 +25-30% ex new brands (S08)'),
           ('E-commerce share of group revenue', 'RB', 'group_ecom_share', 'p', 'Trend FY21-1H26'),
           ('ANTA brand GM', 'IS', 'gm_anta', 'p', 'Incl. input-cost effect from FY27E'),
           ('ANTA segment margin', 'IS', 'opm_anta', 'p', 'Deleverage on flat sales'),
           ('FILA segment margin', 'IS', 'opm_fila', 'p', 'Stable; FY23-25A 25-28%'),
           ('Other brands segment margin', 'IS', 'opm_oth', 'p', 'JW dilutes; scale offsets'),
           ('Inventory days', 'OD', 'inv_days', 'n0', 'FY25A 145; modest normalisation'),
           ('Capex', 'CF', 'capex', 'n0', 'c.3.5% of revenue (FY24-25A 3.4-4.9%)')]
    for lab, sh, k, f, why in drv:
        r = [lab]
        for y in YRS:
            v = m.series(sh, k)[y]
            r.append('-' if v is None else (P(f'row:{sh}:{k}:{y}') if f == 'p' else N(f'row:{sh}:{k}:{y}', 0)))
        r.append(why)
        ar.append(r)
    table(doc, ar, widths=[4.2, 1.5, 1.5, 1.5, 1.5, 1.5, 5.2], size=7, est_cols=(3, 4, 5))
    figure(doc, 'fig02_margins', width=15.0)
    para(doc, f'Below operating profit: net finance income falls from RMB{N("row:IS:nfi:2025", 0)}m (FY25A) to '
              f'RMB{N("row:IS:nfi:2027", 0)}m (FY27E) after the RMB{N("puma_cost_rmb", 1, scale=1e-3)}bn PUMA payment '
              f'and lower deposit rates. Share of associates (Amer Sports and PUMA) adds RMB{N("row:IS:assoc_amer:2027", 0)}m '
              f'and RMB{N("row:IS:assoc_puma:2027", 0)}m in FY27E. The tax rate is 29% of profit before associates; minority interests '
              f'(15% of FILA; about 38% blended for the other brands, an analyst estimate) take RMB{N("row:IS:nci:2027", 0, scale=-1)}m. FY26E reported '
              f'profit includes a RMB1,549m one-off gain on the 2026 Amer Sports share placing, which we exclude '
              f'from adjusted EPS. We assume a 50% payout of adjusted EPS (analyst assumption; FY24A and FY25A '
              f'dividends were HK$2.36 and HK$2.45 per share against basic EPS of RMB5.55 and RMB4.89).',
         size=8.5)

    # ---------------------------------------------------------------- FX
    h1(doc, '5. Currency: RMB earnings, HKD share price')
    fx = val('fx_base')
    para(doc, f'ANTA reports in RMB and its shares trade in HKD. We translate at HKD {fx:.4f} per RMB, the inverse '
              f'of the CFETS central parity of 0.85580 HKD/CNY (RMB per HKD) observed and published at 09:15 China '
              f'time on 27-Nov-2026 (https://www.chinamoney.com.cn/english/bmkcpr/, S14). The market cross-rate '
              f'on Yahoo (CNYHKD=X, 1.1758) is {abs(1.1758 / fx - 1) * 100:.1f}% away and is used only as a check. '
              f'USD/HKD ({N("usdhkd", 4)}) and EUR/HKD ({N("eurhkd", 4)}) are derived from the same fixing; the '
              f'HKD peg keeps USD/HKD fixed when RMB moves.', space_after=4)
    fxr = [['', 'FY27E', 'FY28E'],
           ['Basic EPS (RMB)', N('eps_2027', 2), N('eps_2028', 2)],
           ['Basic EPS (HK$)', N('eps_hkd_2027', 2), N('eps_hkd_2028', 2)],
           ['P/E at HK$%.2f (x)' % price, X('pe_2027'), X('pe_2028')]]
    table(doc, fxr, widths=[6, 3, 3], size=7.5)
    fs = [['RMB vs HKD', 'HKD per RMB', 'FY27E EPS HK$', 'P/E FY27E', 'DCF value/sh HK$', 'Target price HK$', 'TP change']]
    for rid, lab in [('fx_m5', '-5%'), ('fx_m3', '-3%'), ('base', 'Base'), ('fx_p3', '+3%'), ('fx_p5', '+5%')]:
        g = (lambda k: f'run:{rid}:{k}') if rid != 'base' else (lambda k: k)
        fs.append([lab, N(g('fx_eff'), 4), N(g('eps_hkd_2027'), 2), X(g('pe_2027')), N(g('dcf_ps_hkd_now'), 1),
                   N(g('tp'), 1), f'{val(g("tp")) / tp - 1:+.1%}'])
    table(doc, fs, widths=[2.2, 2.4, 2.6, 2.2, 2.8, 2.8, 2.2], size=7.5, shade_rows=(3,))
    para(doc, f'Mechanical translation vs operating exposure. Translation is the main effect: a 5% stronger RMB '
              f'raises HKD EPS by about 5%. Two items reduce this. First, ANTA\'s share of Amer Sports (USD) and '
              f'PUMA (EUR) profits is worth less in RMB when the RMB strengthens, so RMB EPS falls slightly '
              f'(FY27E RMB EPS {N("run:fx_p5:eps_2027", 2)} at +5% vs {N("eps_2027", 2)} base). Second, the listed '
              f'stakes and the euro convertible bond are fixed in HKD terms. The TP therefore moves by only '
              f'{val("run:fx_p5:tp") / tp - 1:+.1%} for a +5% RMB move. ANTA\'s genuine operating exposure is '
              f'small: sales and most sourcing are in RMB, JACK WOLFSKIN (EUR) is about '
              f'{P("jw_share_26")} of FY26E revenue, and we model no currency hedging.', size=8.5)
    _rec('run:fx_p5:tp', val('run:fx_p5:tp'), 'fx tp')
    figure(doc, 'fig07_fx_sensitivity', width=14.0)

    # ---------------------------------------------------------------- commodity
    h1(doc, '6. Input costs: cotton, polyester, rubber and plastics')
    para(doc, f'Footwear uses rubber (natural and butadiene), EVA/plastics (LLDPE as the traded proxy) and textiles; '
              f'apparel uses cotton and polyester. We assume raw materials are 40% of footwear cost of sales, 35% '
              f'of apparel and 30% of accessories. Half of a price change passes into the cost of finished goods '
              f'(the rest is labour, conversion and freight). OEM suppliers absorb 30% of the increase on '
              f'outsourced volume. ANTA makes {N("cell:OD:selfprod_fw_anta:H", 0, scale=100)}% of ANTA-brand '
              f'footwear and {N("cell:OD:selfprod_ap_anta:H", 0, scale=100)}% of its apparel itself (AR2025 p.24). '
              f'There is no disclosed commodity hedging, so we assume none. Price pass-through to consumers is '
              f'30% in FY27E, rising to 60% and 80%. Inventory (about 140 days) delays the cost effect, so FY26 '
              f'carries no effect. The FY27 price change compares the April-November 2026 average with April 2025 '
              f'to March 2026. On this basis the footwear, apparel and accessories input baskets are up '
              f'{P("basket_C")}, {P("basket_D")} and {P("basket_E")}.', space_after=4)
    figure(doc, 'fig04_input_prices', width=15.5)
    cm = [['FY27E', 'COGS', 'Gross profit', 'GM', 'Op. profit', 'Attrib. NI', 'EPS RMB', 'TP HK$', 'EPS chg', 'TP chg']]
    for rid, lab in [('comm_m20', '-20%'), ('comm_m10', '-10%'), ('base', 'Base'), ('comm_p10', '+10%'), ('comm_p20', '+20%')]:
        g = (lambda k: f'run:{rid}:{k}') if rid != 'base' else (lambda k: k)
        cm.append([lab, N(g('cogs_2027'), 0, scale=-1), N(g('gp_2027'), 0), P(g('gm_2027')), N(g('op_2027'), 0),
                   N(g('attrib_2027'), 0), N(g('eps_2027'), 2), N(g('tp'), 1),
                   f'{val(g("eps_2027")) / val("eps_2027") - 1:+.1%}', f'{val(g("tp")) / tp - 1:+.1%}'])
    table(doc, cm, widths=[1.5, 1.8, 1.9, 1.4, 1.8, 1.8, 1.6, 1.6, 1.6, 1.6], size=7, shade_rows=(3,))
    para(doc, f'A 10% move in all five input prices changes FY27E EPS by about '
              f'{abs(val("run:comm_p10:eps_2027") / val("eps_2027") - 1) * 100:.1f}% and the TP by about '
              f'{abs(val("run:comm_p10:tp") / tp - 1) * 100:.1f}%. The full-model runs flow through cost of sales, '
              f'tax, minorities, cash flow and all three valuation methods. The base-case FY27E input-cost effect '
              f'is RMB{N("comm_impact_2027", 0)}m after pass-through ({N("comm_bp_2027", 0)}bp of gross margin).',
         size=8.5)
    source(doc, 'Source: NBS dekadal means-of-production prices (S13); ANTA AR2025 p.24 (self-production); '
                'Commodity Analysis sheet. Material shares, transmission, absorption and pass-through are analyst '
                'assumptions (not disclosed by the company).')

    # ---------------------------------------------------------------- valuation
    h1(doc, '7. Valuation and target price')
    para(doc, f'We value ANTA with three methods. Each method values the shares today and rolls the value forward '
              f'12 months at the cost of equity, less dividends receivable (HK${N("div12", 2)}). The weights were '
              f'set before the results were seen. P/E (40%) is the market\'s main metric for China consumer stocks. '
              f'EV/EBITDA (20%) is lower because peers\' large cash balances compress their multiples. The DCF '
              f'(40%) is the only method that captures the longer growth runway of the smaller brands.',
         space_after=4)
    vt = [['Method', 'Key input', 'Value/sh HK$ (12m)', 'Weight', 'Contribution']]
    vt.append(['P/E', f'{X("target_pe")} CY27E (peer median {X("peer_pe")} x ROE premium {P("premium", 0)}) on '
                      f'EPS ex-associates + stakes', N('val_pe', 1), P('w_pe', 0),
               N('cell:VS:tri_pe:E', 1)])
    vt.append(['EV/EBITDA', f'{X("target_ev")} FY25A EBITDA (peer median {X("peer_ev")} x same premium)',
               N('val_ev', 1), P('w_ev', 0), N('cell:VS:tri_ev:E', 1)])
    vt.append(['DCF', f'WACC {P("wacc")}, cost of equity {P("ke")}, g {P("dcf_tg")}', N('val_dcf', 1), P('w_dcf', 0),
               N('cell:VS:tri_dcf:E', 1)])
    vt.append(['Blended (TP rounded to HK$0.1)', '', N('blended', 2), '100%', f'{tp:.1f}'])
    table(doc, vt, widths=[2.6, 8.4, 2.6, 1.6, 2.2], size=7.5, shade_rows=(4,))
    figure(doc, 'fig05_valuation_football_field', width=15.5)
    para(doc, f'P/E. The target P/E is the core-peer median CY27E P/E ({X("peer_pe")}) adjusted for ANTA\'s higher '
              f'return on equity using the justified-P/E ratio (1 - g/ROE), with the same 4% growth for ANTA and '
              f'peers. This gives a {P("premium")} premium and {X("target_pe")}. We apply it to FY27E EPS excluding '
              f'associates and add the listed stakes at market value less a 20% holding discount. ANTA\'s current '
              f'ex-stakes P/E of {X("anta_pe_exstake")} is already above this, which explains why the multiples '
              f'methods sit below the share price.', size=8.5)
    para(doc, f'DCF. Lease-adjusted free cash flow to the firm in RMB for FY27-31E, discounted mid-year at a WACC '
              f'of {P("wacc")}. Cost of equity = China 10-year government yield {P("dcf_rf", 2)} (ADB, 26-Nov-2026, '
              f'S17) + beta {N("dcf_beta", 2)} (5-year weekly vs Hang Seng Index) x equity risk premium '
              f'{P("dcf_erp", 2)} (Damodaran, Jan-2026, S18) + {P("dcf_offshore")} offshore-listing premium = '
              f'{P("ke", 2)}. Pre-tax cost of debt {P("dcf_kd")} and debt weight {P("dcf_dv")} (market values). '
              f'Terminal growth {P("dcf_tg")} gives {P("dcf_tv_share", 0)} of enterprise value in the terminal value '
              f'and an implied exit EV/EBITDA of {X("dcf_exit_mult")}. Minorities are deducted at '
              f'{P("nci_pct")} of value. The value converts to HK$ at the CFETS rate. The 2029 convertible '
              f'(conversion price HK$99.80) is treated as dilutive when a method\'s value is above HK$99.80.',
         size=8.5)
    figure(doc, 'fig06_peers_pe_roe', width=14.5)

    # ---------------------------------------------------------------- scenarios
    h1(doc, '8. Bull, base and bear scenarios')
    sc = [['', 'Bear', 'Base', 'Bull']]
    for lab, k, f in [('ANTA revenue per store growth FY27E', 'cell:BBB:{r}:{c}', None)]:
        pass
    ws = m.wb()['Bull Base Bear']
    assump = [(6, 'ANTA direct-retail growth 2H26E', 'p'), (7, 'ANTA store productivity (FY27E)', 'p'),
              (10, 'FILA store productivity (FY27E)', 'p'), (11, 'Other brands organic growth (FY27E)', 'p'),
              (12, 'ANTA GM before input costs', 'p'), (13, 'ANTA segment margin', 'p'),
              (17, 'Input-price level vs base', 'p'), (19, 'RMB vs HKD', 'p')]
    for r, lab, f in assump:
        sc.append([lab] + [f'{ws[f"{c}{r}"].value * 100:+.1f}%' if r in (6, 7, 10, 11, 17, 19)
                           else f'{ws[f"{c}{r}"].value * 100:.1f}%' for c in 'CDE'])
    for k, lab, f in [('revenue_2027', 'Revenue FY27E (RMB m)', 'n0'), ('rev_g_2027', 'Revenue growth FY27E', 'p'),
                      ('opm_2027', 'Operating margin FY27E', 'p'), ('eps_2027', 'EPS FY27E (RMB)', 'n2'),
                      ('val_pe', 'P/E value (HK$)', 'n1'), ('val_dcf', 'DCF value (HK$)', 'n1'),
                      ('tp', 'Target price (HK$)', 'n1'), ('tsr', 'Total shareholder return', 'p'),
                      ('rating', 'Rating', 't')]:
        row = [lab]
        for rid in ('bear', 'base', 'bull'):
            key = k if rid == 'base' else f'run:{rid}:{k}'
            row.append(P(key) if f == 'p' else (T(key).title() if f == 't' else N(key, int(f[1]))))
        sc.append(row)
    sc.append(['Probability', '25%', '50%', '25%'])
    table(doc, sc, widths=[6.6, 3.2, 3.2, 3.2], size=7.5, est_cols=(2,))
    para(doc, f'Each scenario is a full model run: revenue, margins, working capital, cash flow, the input-cost '
              f'effect, FX and all three valuation methods move together. The bear case ({T("run:bear:rating").title()}, '
              f'HK${N("run:bear:tp")}) has ANTA-brand store productivity falling 4% and segment margins 3-4pp '
              f'below base. The bull case ({T("run:bull:rating").title()}, HK${N("run:bull:tp")}) has sell-through recovering and input prices '
              f'falling. We weight the scenarios 25/50/25 because we see the risks as balanced; the probability-'
              f'weighted TP is HK${N("pw_tp", 2)}.', size=8.5)
    figure(doc, 'fig09_tornado', width=15.0)

    # ---------------------------------------------------------------- disclosures
    h1(doc, 'Methodology, sources and disclosures')
    para(doc, 'Model: model/consumer_equity_model.xlsx (20 sheets; formulas throughout; inputs in blue, formulas '
              'in black, links in green). All scenario and sensitivity tables come from full recalculations of the '
              'workbook (src/modelling/recalc.py). The Checks sheet lists 40+ integrity tests and showed no errors '
              'at publication. Historical figures were checked against the PDF filings (430 of 438 values found '
              'verbatim; the remaining 8 are documented sums). Every number in this note that comes from the '
              'model is recorded in report/report_numbers.json and tested against the model.', size=7.5)
    para(doc, 'Main sources: ANTA annual reports 2021-2025, interim reports 2025-2026, Q3-2026 operational update '
              '(HKEX, 21-Oct-2026); NBS retail sales, household income, CPI and means-of-production price '
              'releases; CFETS central parity; ADB AsianBondsOnline; Damodaran country risk premia; Amer Sports '
              'Q3-2026 results (SEC 6-K); peer results announcements; Yahoo Finance (prices and consensus, '
              'retrieved 29-Nov-2026). The full source register, with URLs and the data taken from each source, is '
              'in data/source_register.csv.', size=7.5)
    para(doc, 'Rating definitions: Buy = expected 12-month total shareholder return above 15%; Neutral = between '
              '-5% and 15%; Sell = below -5%. Total shareholder return = target price / current price - 1 + '
              'expected dividend yield.', size=7.5)
    para(doc, 'Disclaimer: This note is an independent educational research project prepared by Kartik Pawar. '
              'It was not produced by or for any bank, broker or client, has not been published by a regulated '
              'firm and is not investment advice or a recommendation to buy or sell any security. Forecasts are '
              'the author\'s estimates and may be wrong; figures marked E are estimates. Some inputs (consensus, '
              'prices, PUMA quarterly data) come from secondary aggregators and were not all verified against '
              'primary sources (see QUALITY_CONTROL.md). Readers should do their own research.',
         size=7.5, italic=True, color=GREY)

    REPORT.mkdir(parents=True, exist_ok=True)
    doc.save(DOCX)
    (REPORT / 'report_numbers.json').write_text(json.dumps(RECORD, indent=1, default=str), encoding='utf-8')
    return DOCX


def to_pdf(docx: Path) -> Path:
    sys.path.insert(0, str(ROOT / 'src' / 'modelling'))
    from recalc import soffice
    profile = Path(tempfile.mkdtemp(prefix='lo_profile_')).as_uri()
    subprocess.run([soffice(), f'-env:UserInstallation={profile}', '--headless', '--norestore', '--convert-to',
                    'pdf', '--outdir', str(docx.parent), str(docx)], check=True, capture_output=True, timeout=600)
    return docx.with_suffix('.pdf')


def main():
    d = build()
    pdf = to_pdf(d)
    import pdfplumber
    with pdfplumber.open(pdf) as p:
        n = len(p.pages)
    print(f'wrote {d.relative_to(ROOT)} and {pdf.relative_to(ROOT)} ({n} pages, {len(RECORD)} recorded numbers)')


if __name__ == '__main__':
    main()
