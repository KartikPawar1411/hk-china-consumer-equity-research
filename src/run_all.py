"""Rebuild everything from the committed data: workbook -> full recalculation -> CSV outputs -> charts -> note
-> tests. Network steps (fetch_filings.py, fetch_market_data.py --refresh) are not run here.

Usage:  python src/run_all.py
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
STEPS = [
    ['src/modelling/build_workbook.py'],
    ['src/modelling/recalc.py'],
    ['src/valuation/export_outputs.py'],
    ['src/reporting/charts.py'],
    ['src/reporting/build_report.py'],
]


def main() -> int:
    for step in STEPS:
        print(f'>> {step[0]}', flush=True)
        subprocess.run([sys.executable, *step], cwd=ROOT, check=True)
    if (ROOT / 'data' / 'raw' / 'anta' / 'AR2025.pdf').exists():
        print('>> src/data_processing/verify_filings.py', flush=True)
        subprocess.run([sys.executable, 'src/data_processing/verify_filings.py'], cwd=ROOT, check=True)
    print('>> pytest', flush=True)
    return subprocess.run([sys.executable, '-m', 'pytest', '-q', 'tests'], cwd=ROOT).returncode


if __name__ == '__main__':
    sys.exit(main())
