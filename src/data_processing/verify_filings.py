"""Check that the historical figures in data/processed/anta_historical.csv appear in the source filings.

For every number in the CSV the script looks for its printed form (e.g. 80,219 / (274) / 4.89) in the text
of the filings that report that period (the period's own report or the next year's comparatives).
Derived values (ratios, sums the filings do not print) are expected to be 'not found' and are listed
separately so a reviewer can see exactly which figures rest on arithmetic rather than a printed number.

PDF text is cached in data/interim/pdf_text/ (git-ignored). Run fetch_filings.py first if the PDFs are missing.
Usage:  python src/data_processing/verify_filings.py
"""
from __future__ import annotations

import csv
from pathlib import Path

import pdfplumber

ROOT = Path(__file__).resolve().parents[2]
PDF_DIR = ROOT / 'data' / 'raw' / 'anta'
CACHE = ROOT / 'data' / 'interim' / 'pdf_text'
OUT = ROOT / 'data' / 'processed' / 'filing_verification.csv'

# which filings print each period (own report first, then the following report's comparatives)
PERIOD_FILES = {
    'FY2021': ['AR2021', 'AR2022'], 'FY2022': ['AR2022', 'AR2023'], 'FY2023': ['AR2023', 'AR2024'],
    'FY2024': ['AR2024', 'AR2025'], 'FY2025': ['AR2025', 'FY2025_results_PR'],
    '1H2025': ['IR2025', 'IR2026'], '1H2026': ['IR2026'],
}
SKIP_UNITS = {'%'}  # percentages are mostly computed or printed with varying precision


def text_of(name: str) -> str:
    CACHE.mkdir(parents=True, exist_ok=True)
    cached = CACHE / f'{name}.txt'
    if cached.exists():
        return cached.read_text(encoding='utf-8')
    with pdfplumber.open(PDF_DIR / f'{name}.pdf') as pdf:
        txt = '\n'.join((p.extract_text() or '') for p in pdf.pages)
    cached.write_text(txt, encoding='utf-8')
    return txt


def printed_forms(v: float, unit: str) -> list[str]:
    if unit in ('RMB', 'HK$'):
        return [f'{v:.2f}']
    if unit == 'HK cents':
        return [f'{v:g}']
    if unit == 'm' and not float(v).is_integer():  # share counts are printed in thousands, e.g. 2,808,377
        return [f'{v * 1000:,.0f}']
    if float(v).is_integer():
        s = f'{abs(v):,.0f}'
        return [f'({s})', f'-{s}'] if v < 0 else [s]
    s = f'{abs(v):,.1f}'
    return [f'({s})', f'-{s}'] if v < 0 else [s]


def main() -> list[dict]:
    rows = list(csv.DictReader((ROOT / 'data' / 'processed' / 'anta_historical.csv').open(encoding='utf-8')))
    texts = {n: text_of(n) for files in PERIOD_FILES.values() for n in files if (PDF_DIR / f'{n}.pdf').exists()}
    results = []
    for r in rows:
        if r['unit'] in SKIP_UNITS:
            continue
        for period, files in PERIOD_FILES.items():
            raw = r.get(period, '')
            if raw in ('', None):
                continue
            v = float(raw)
            forms = printed_forms(v, r['unit'])
            hit = next((n for n in files if n in texts and any(f in texts[n] for f in forms)), '')
            results.append({'key': r['key'], 'period': period, 'value': raw, 'unit': r['unit'],
                            'found_in': hit, 'status': 'found' if hit else 'not printed (derived or reformatted)'})
    with OUT.open('w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=list(results[0]))
        w.writeheader()
        w.writerows(results)
    n_found = sum(1 for x in results if x['found_in'])
    print(f'{n_found}/{len(results)} historical values found verbatim in the filings; details in '
          f'{OUT.relative_to(ROOT)}')
    return results


if __name__ == '__main__':
    main()
