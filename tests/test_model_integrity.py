"""Integrity tests: the model's own checks, reconciliations, and report-vs-model consistency.

Run after `python src/run_all.py` (or recalc.py + build_report.py):  python -m pytest -q
"""
from __future__ import annotations

import csv
import json
import re
import sys
from pathlib import Path

import pytest
from docx import Document
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'src' / 'reporting'))
import model_data as m  # noqa: E402

REQUIRED_SHEETS = ['Cover', 'Instructions', 'Sources', 'Historical Financials', 'Operating Drivers',
                   'Revenue Build', 'Assumptions', 'Income Statement', 'Cash Flow', 'Working Capital',
                   'FX Analysis', 'Commodity Analysis', 'Trading Comparables', 'DCF', 'Valuation Summary',
                   'Bull Base Bear', 'Sensitivities', 'Checks']
EXCEL_ERRORS = ('#DIV/0!', '#N/A', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#NULL!', 'Err:')


@pytest.fixture(scope='module')
def wb_values():
    return m.wb()


def test_required_sheets_present(wb_values):
    assert set(REQUIRED_SHEETS) <= set(wb_values.sheetnames)


def test_model_checks_pass(wb_values):
    assert m.out('errors') == 0
    ws = wb_values['Checks']
    failing = [r[:2] for r in ws.iter_rows(values_only=True) if len(r) > 4 and r[4] == 'ERROR']
    assert not failing, failing


def test_no_excel_error_values(wb_values):
    bad = [(ws.title, c.coordinate, c.value) for ws in wb_values for row in ws.iter_rows() for c in row
           if isinstance(c.value, str) and c.value.startswith(EXCEL_ERRORS)]
    assert not bad, bad[:10]


def test_forecasts_are_formulas():
    wb = load_workbook(ROOT / m.spec()['workbook'])  # formulas, not values
    for key in ('IS:revenue', 'IS:op', 'IS:attrib', 'IS:eps_basic', 'CF:fcf', 'CF:net_cash', 'DCF:fcff'):
        sheet, r = m.spec()['rows'][key]
        for col in 'IJKLMN':  # FY2026-FY2031
            v = wb[sheet][f'{col}{r}'].value
            assert isinstance(v, str) and v.startswith('='), (key, col, v)


def test_segments_reconcile_to_revenue():
    for y in range(2021, 2032):
        seg = sum(m.series('IS', k)[y] for k in ('rev_anta', 'rev_fila', 'rev_oth'))
        assert seg == pytest.approx(m.series('IS', 'revenue')[y], abs=0.5), y


def test_historical_revenue_matches_filings():
    rows = {r['key']: r for r in csv.DictReader((ROOT / 'data' / 'processed' / 'anta_historical.csv').open())}
    for y in range(2021, 2026):
        assert m.series('IS', 'revenue')[y] == pytest.approx(float(rows['revenue'][f'FY{y}']), abs=0.5)
        assert m.series('IS', 'attrib')[y] == pytest.approx(float(rows['attrib_profit'][f'FY{y}']), abs=0.5)


def test_scenarios_ordered_and_rating_rule():
    assert m.run('bear', 'tp') < m.out('tp') < m.run('bull', 'tp')
    tsr = m.out('tsr')
    expected = 'BUY' if tsr > 0.15 else 'SELL' if tsr < -0.05 else 'NEUTRAL'
    assert m.out('rating') == expected
    assert m.out('tp') == pytest.approx(round(m.out('blended'), 1), abs=1e-9)
    assert m.out('w_pe') + m.out('w_ev') + m.out('w_dcf') == pytest.approx(1.0)


def test_sensitivity_directions():
    assert m.run('comm_p20', 'eps_2027') < m.out('eps_2027') < m.run('comm_m20', 'eps_2027')
    assert m.run('fx_m5', 'eps_hkd_2027') < m.out('eps_hkd_2027') < m.run('fx_p5', 'eps_hkd_2027')


def test_report_numbers_match_model():
    """Every model number printed in the note equals the current model value."""
    rec = json.loads((ROOT / 'report' / 'report_numbers.json').read_text(encoding='utf-8'))
    sys.path.insert(0, str(ROOT / 'src' / 'reporting'))
    from build_report import val
    assert len(rec) > 200
    for r in rec:
        cur = val(r['key'])
        if isinstance(cur, (int, float)):
            assert cur == pytest.approx(r['value'], rel=1e-9, abs=1e-9), r
        else:
            assert str(cur) == str(r['value']), r


def test_report_text_contains_recorded_numbers():
    doc = Document(ROOT / 'report' / 'initiation_note.docx')
    text = '\n'.join(p.text for p in doc.paragraphs)
    text += '\n'.join(c.text for t in doc.tables for row in t.rows for c in row.cells)
    rec = json.loads((ROOT / 'report' / 'report_numbers.json').read_text(encoding='utf-8'))
    printed = [r for r in rec if re.search(r'\d', r['text'])]
    missing = [r for r in printed if r['text'] not in text]
    assert not missing, missing[:5]


def test_source_ids_resolve():
    reg = {r['source_id'] for r in csv.DictReader((ROOT / 'data' / 'source_register.csv').open(encoding='utf-8'))}
    hist = csv.DictReader((ROOT / 'data' / 'processed' / 'anta_historical.csv').open(encoding='utf-8'))
    used = {s for r in hist for s in r['source_ids'].split(';') if s}
    assert used <= reg, used - reg


def test_filing_verification_rate():
    p = ROOT / 'data' / 'processed' / 'filing_verification.csv'
    if not p.exists():
        pytest.skip('run src/data_processing/verify_filings.py (needs the filing PDFs)')
    rows = list(csv.DictReader(p.open(encoding='utf-8')))
    found = sum(1 for r in rows if r['found_in'])
    assert found / len(rows) >= 0.95, f'{found}/{len(rows)}'


def test_readme_headline_matches_model():
    readme = (ROOT / 'README.md').read_text(encoding='utf-8')
    assert f"**Target price** | **HK${m.out('tp'):.1f}**" in readme
    assert f"**{m.out('rating').title()}** (12-month TSR {m.out('tsr') * 100:.1f}%" in readme
    assert f"RMB{m.out('eps_2027'):.2f} / RMB{m.out('eps_2028'):.2f}" in readme
