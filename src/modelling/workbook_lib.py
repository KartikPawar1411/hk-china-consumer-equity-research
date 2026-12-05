"""Small helper layer over openpyxl for a formula-driven research model.

Formulas are written as templates with {tokens} that resolve to cell references once every
row is registered, so sheets can reference each other regardless of build order.

Token forms (inside a formula template):
  {key}               same sheet, row `key`, same year column as the cell being written
  {key[-1]}           same row, previous year column
  {IS:key}            row `key` on sheet abbreviation IS, same year column
  {IS:key@2027}       explicit year column
  {BR:key@H}          explicit column letter (non-time-series sheets)
  {DCF:fcff@2027~2031} a row range
  {$name}             a registered scalar cell (absolute reference)
"""
from __future__ import annotations

import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FIRST_YEAR, LAST_YEAR, FIRST_COL = 2021, 2031, 4
YEARS = list(range(FIRST_YEAR, LAST_YEAR + 1))
HIST = [y for y in YEARS if y <= 2025]
FCST = [y for y in YEARS if y >= 2026]


def ycol(y: int) -> str:
    if not FIRST_YEAR <= y <= LAST_YEAR:
        raise ValueError(f"year {y} outside model range")
    return get_column_letter(FIRST_COL + y - FIRST_YEAR)


NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
NUM2 = '#,##0.00;(#,##0.00);"-"'
NUM3 = '#,##0.000;(#,##0.000);"-"'
FX4 = '0.0000'
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
MULT = '0.0"x";(0.0"x");"-"'
DATE = 'dd-mmm-yyyy'
CHK = '#,##0.000;(#,##0.000);0'

BLUE, BLACK, GREEN, GREY, WHITE = 'FF0000FF', 'FF000000', 'FF008000', 'FF595959', 'FFFFFFFF'
FILL_HEAD = PatternFill('solid', fgColor='0A2540')
FILL_SECT = PatternFill('solid', fgColor='E4ECF6')
FILL_EST = PatternFill('solid', fgColor='FFF2CC')
FILL_KEY = PatternFill('solid', fgColor='E2EFDA')
FILL_RUN = PatternFill('solid', fgColor='F2F2F2')
THIN = Side(style='thin', color='808080')
FONT = 'Arial'

LINK_RE = re.compile(r"^='[^']+'!\$?[A-Z]{1,3}\$?\d+$")
TOKEN = re.compile(r'\{([^{}]+)\}')


def pick(spec, y):
    """Choose the cell content for year y from a row spec."""
    if not isinstance(spec, dict):
        return spec
    if y in spec:
        return spec[y]
    if y >= 2027 and 'f27' in spec:
        return spec['f27']
    if y >= 2026 and 'fcst' in spec:
        return spec['fcst']
    if y <= 2025 and 'hist' in spec:
        return spec['hist']
    return spec.get('all')


class Book:
    def __init__(self, sheets: dict[str, str]):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.names = sheets
        self.ws = {a: self.wb.create_sheet(n) for a, n in sheets.items()}
        self.rows: dict[tuple[str, str], int] = {}
        self.cells: dict[str, tuple[str, str, int]] = {}
        self.pending: list[tuple[str, str, str, int | None, str | None]] = []
        self.next_row = {a: 1 for a in sheets}

    # ---------- references ----------
    def ref(self, sheet: str, addr: str, ctx: str) -> str:
        return addr if sheet == ctx else f"'{self.names[sheet]}'!{addr}"

    def abs_ref(self, name: str) -> str:
        s, c, r = self.cells[name]
        return f"'{self.names[s]}'!${c}${r}"

    def addr(self, sheet: str, key: str, year: int | None = None, col: str | None = None) -> str:
        r = self.rows[(sheet, key)]
        return f"{col or ycol(year)}{r}"

    def _col(self, spec: str, off: int = 0) -> str:
        return ycol(int(spec) + off) if spec.isdigit() else spec

    def resolve(self, tpl: str, ctx: str, year: int | None) -> str:
        def rep(m):
            t = m.group(1).strip()
            if t.startswith('$'):
                s, c, r = self.cells[t[1:]]
                return self.ref(s, f'${c}${r}', ctx)
            sheet = ctx
            if ':' in t:
                sheet, t = t.split(':', 1)
            off = 0
            mo = re.match(r'^(.*)\[([+-]?\d+)\]$', t)
            if mo:
                t, off = mo.group(1), int(mo.group(2))
            spec = None
            if '@' in t:
                t, spec = t.split('@', 1)
            if (sheet, t) not in self.rows:
                raise KeyError(f'unknown row {(sheet, t)} in template {tpl!r} on {ctx}')
            r = self.rows[(sheet, t)]
            if spec is None:
                if year is None:
                    raise ValueError(f'template {tpl!r} on {ctx} needs a year')
                return self.ref(sheet, f'{ycol(year + off)}{r}', ctx)
            if '~' in spec:
                a, b = spec.split('~')
                return self.ref(sheet, f'{self._col(a)}{r}:{self._col(b)}{r}', ctx)
            return self.ref(sheet, f'{self._col(spec, off)}{r}', ctx)

        return TOKEN.sub(rep, tpl)

    # ---------- writing ----------
    def put(self, a, addr, v, fmt=None, year=None, bold=False, italic=False, color=None,
            fill=None, align=None, wrap=False, size=9):
        c = self.ws[a][addr]
        is_formula = isinstance(v, str) and v.startswith('=')
        c.value = v
        if is_formula:
            self.pending.append((a, addr, v, year, color))
        if fmt:
            c.number_format = fmt
        if color is None:
            if is_formula:
                color = BLACK  # refined to GREEN for pure cross-sheet links in finalize()
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                color = BLUE
            else:
                color = BLACK
        c.font = Font(name=FONT, size=size, bold=bold, italic=italic, color=color)
        if fill:
            c.fill = fill
        if align or wrap:
            c.alignment = Alignment(horizontal=align, vertical='top' if wrap else None, wrap_text=wrap)
        return c

    def text(self, a, addr, v, bold=False, italic=False, color=BLACK, fill=None, size=9, wrap=False, align=None):
        return self.put(a, addr, v, bold=bold, italic=italic, color=color, fill=fill, size=size,
                        wrap=wrap, align=align)

    def finalize(self):
        for a, addr, tpl, year, color in self.pending:
            f = self.resolve(tpl, a, year)
            c = self.ws[a][addr]
            c.value = f
            if color is None:
                old = c.font
                c.font = Font(name=old.name, size=old.size, bold=old.bold, italic=old.italic,
                              color=GREEN if LINK_RE.match(f) else BLACK)
        self.pending.clear()

    # ---------- layout helpers ----------
    def take_row(self, a: str, key: str | None = None) -> int:
        r = self.next_row[a]
        self.next_row[a] += 1
        if key:
            if (a, key) in self.rows:
                raise KeyError(f'duplicate row key {key} on {a}')
            self.rows[(a, key)] = r
        return r

    def skip(self, a: str, n: int = 1):
        self.next_row[a] += n

    def title(self, a: str, title: str, subtitle: str = ''):
        self.text(a, 'A1', title, bold=True, size=12, color='FF0A2540')
        if subtitle:
            self.text(a, 'A2', subtitle, italic=True, color=GREY)
        self.next_row[a] = 4

    def section(self, a: str, text: str, last_col: int = 14):
        r = self.take_row(a)
        for c in range(1, last_col + 1):
            self.ws[a].cell(r, c).fill = FILL_SECT
        self.text(a, f'A{r}', text, bold=True)
        return r

    def ts_header(self, a: str, title: str, subtitle: str, extra: dict[str, str] | None = None):
        self.title(a, title, subtitle)
        r = self.take_row(a)
        ws = self.ws[a]
        heads = {'A': 'RMB m unless stated', 'B': 'Unit', 'C': 'Source / basis'}
        for col, h in heads.items():
            self.text(a, f'{col}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
        for y in YEARS:
            lab = f"FY{y}{'A' if y <= 2025 else 'E'}"
            self.text(a, f'{ycol(y)}{r}', lab, bold=True, color=WHITE, fill=FILL_HEAD, align='right')
        for col, h in (extra or {}).items():
            self.text(a, f'{col}{r}', h, bold=True, color=WHITE, fill=FILL_HEAD)
        ws.freeze_panes = f'D{r + 1}'
        ws.column_dimensions['A'].width = 50
        ws.column_dimensions['B'].width = 9
        ws.column_dimensions['C'].width = 22
        for y in YEARS:
            ws.column_dimensions[ycol(y)].width = 10.5
        self.year_header_row = r
        return r

    def ts_row(self, a, key, label, unit='', spec=None, src='', fmt=NUM, bold=False, italic=False,
               years=YEARS, color=None, top=False, fill=None):
        r = self.take_row(a, key)
        self.text(a, f'A{r}', label, bold=bold, italic=italic)
        self.text(a, f'B{r}', unit, italic=True, color=GREY)
        self.text(a, f'C{r}', src, italic=True, color=GREY)
        for y in years:
            v = pick(spec, y)
            if callable(v):
                v = v(y)
            if v is None or v == '':
                continue
            c = self.put(a, f'{ycol(y)}{r}', v, fmt=fmt, year=y, bold=bold, italic=italic, color=color,
                         fill=fill)
            if top:
                c.border = Border(top=THIN)
        return r

    def scalar(self, a, name, label, value, fmt=NUM, unit='', src='', col='C', label_col='A',
               unit_col='B', src_col='D', bold=False, color=None, fill=None, row=None):
        r = row or self.take_row(a)
        self.text(a, f'{label_col}{r}', label, bold=bold)
        if unit_col:
            self.text(a, f'{unit_col}{r}', unit, italic=True, color=GREY)
        self.put(a, f'{col}{r}', value, fmt=fmt, bold=bold, color=color, fill=fill)
        if src and src_col:
            self.text(a, f'{src_col}{r}', src, italic=True, color=GREY)
        if name:
            if name in self.cells:
                raise KeyError(f'duplicate scalar {name}')
            self.cells[name] = (a, col, r)
        return r

    def save(self, path):
        self.finalize()
        self.wb.save(path)
