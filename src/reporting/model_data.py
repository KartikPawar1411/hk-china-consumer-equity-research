"""Read values from the recalculated workbook using the row map in model/run_spec.json."""
from __future__ import annotations

import json
from functools import lru_cache
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[2]
YEARS = list(range(2021, 2032))


@lru_cache(maxsize=1)
def spec() -> dict:
    return json.loads((ROOT / 'model' / 'run_spec.json').read_text(encoding='utf-8'))


@lru_cache(maxsize=1)
def wb():
    return load_workbook(ROOT / spec()['workbook'], data_only=True)


@lru_cache(maxsize=1)
def outputs() -> dict:
    return json.loads((ROOT / 'data' / 'processed' / 'model_outputs.json').read_text(encoding='utf-8'))


def out(name: str):
    return outputs()['base'][name]


def run(run_id: str, name: str):
    return outputs()['runs'][run_id][name]


def cell(sheet_key: str, row_key: str, col: str):
    sheet, r = spec()['rows'][f'{sheet_key}:{row_key}']
    return wb()[sheet][f'{col}{r}'].value


def series(sheet_key: str, row_key: str, years=YEARS) -> dict[int, float]:
    """Time-series row (columns D..N = FY2021..FY2031)."""
    sheet, r = spec()['rows'][f'{sheet_key}:{row_key}']
    ws = wb()[sheet]
    return {y: ws[f'{get_column_letter(4 + y - 2021)}{r}'].value for y in years}
