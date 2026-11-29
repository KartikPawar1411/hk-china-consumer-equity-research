"""Recalculate the workbook and fill the full-model scenario / sensitivity tables.

The workbook written by build_workbook.py contains formulas only. This script:
  1. writes one copy of the workbook per run in run_spec.json with that run's inputs changed
     (scenario switch, FX shock, commodity shock, driver overrides, valuation scalars);
  2. recalculates every copy with LibreOffice in headless mode (one batch call);
  3. reads each run's outputs and writes them as values into the table cells of the model
     (the same idea as an Excel data table, but for whole-model runs);
  4. recalculates the final model so every formula has a cached value, and saves
     data/processed/model_outputs.json.

Usage:  python src/modelling/recalc.py [--base-only]
"""
from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[2]
SPEC = ROOT / 'model' / 'run_spec.json'
OUT_JSON = ROOT / 'data' / 'processed' / 'model_outputs.json'
SOFFICE_CANDIDATES = [r'C:\Program Files\LibreOffice\program\soffice.exe', '/usr/bin/soffice',
                      '/Applications/LibreOffice.app/Contents/MacOS/soffice', 'soffice']
REF = re.compile(r"^'(?P<sheet>[^']+)'!\$?(?P<col>[A-Z]+)\$?(?P<row>\d+)$")


def soffice() -> str:
    for c in SOFFICE_CANDIDATES:
        if Path(c).exists() or shutil.which(c):
            return c
    raise FileNotFoundError('LibreOffice (soffice) not found; install it to recalculate the model')


def split(ref: str) -> tuple[str, str]:
    m = REF.match(ref)
    if not m:
        raise ValueError(f'bad reference {ref}')
    return m['sheet'], f"{m['col']}{m['row']}"


def recalc(files: list[Path], outdir: Path) -> None:
    """Recalculate files with LibreOffice; results land in outdir under the same names."""
    outdir.mkdir(parents=True, exist_ok=True)
    profile = Path(tempfile.mkdtemp(prefix='lo_profile_')).as_uri()
    cmd = [soffice(), f'-env:UserInstallation={profile}', '--headless', '--norestore', '--calc',
           '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', str(outdir)] + [str(f) for f in files]
    subprocess.run(cmd, check=True, capture_output=True, timeout=1800)
    missing = [f.name for f in files if not (outdir / f.name).exists()]
    if missing:
        raise RuntimeError(f'LibreOffice did not produce {missing}')


def read_outputs(path: Path, outputs: dict[str, str]) -> dict:
    wb = load_workbook(path, data_only=True, read_only=False)
    res = {}
    for k, ref in outputs.items():
        s, a = split(ref)
        res[k] = wb[s][a].value
    return res


def apply_run(wb, spec: dict, inputs: dict[str, str]) -> None:
    for name in ('scenario', 'fx_shock', 'comm_shock'):
        if name in spec:
            s, a = split(inputs[name])
            wb[s][a].value = spec[name]
    for ref, v in spec.get('cells', {}).items():
        s, a = ref.split('!')
        wb[s.strip("'")][a].value = v
    for name, delta in spec.get('scalar', {}).items():
        s, a = split(inputs[name])
        cur = wb[s][a].value
        if not isinstance(cur, (int, float)):
            raise TypeError(f'{name} at {inputs[name]} is not a numeric input ({cur!r})')
        wb[s][a].value = cur + delta
    if 'mult_shift' in spec:
        for name in ('target_pe', 'target_ev'):
            s, a = split(inputs[name])
            f = wb[s][a].value
            if not (isinstance(f, str) and f.startswith('=')):
                raise TypeError(f'{name} should be a formula, got {f!r}')
            wb[s][a].value = f'=({f[1:]})+({spec["mult_shift"]})'


def main(base_only: bool = False) -> dict:
    spec = json.loads(SPEC.read_text())
    model = ROOT / spec['workbook']
    tmp = Path(tempfile.mkdtemp(prefix='anta_runs_'))
    src_dir, out_dir = tmp / 'in', tmp / 'out'
    src_dir.mkdir()

    runs = {'base': {}} if base_only else spec['runs']
    files = []
    for rid, rs in runs.items():
        wb = load_workbook(model)
        apply_run(wb, rs, spec['inputs'])
        f = src_dir / f'run_{rid}.xlsx'
        wb.save(f)
        files.append(f)
    print(f'recalculating {len(files)} run(s) with LibreOffice ...', flush=True)
    recalc(files, out_dir)
    results = {rid: read_outputs(out_dir / f'run_{rid}.xlsx', spec['outputs']) for rid in runs}

    if not base_only:
        wb = load_workbook(model)
        for t in spec['tables']:
            v = results[t['run']].get(t['out'])
            if isinstance(v, (int, float)) and t.get('sign', 1) != 1:
                v = v * t['sign']
            wb[t['sheet']][t['cell']].value = v
        wb.save(model)

    # final recalculation of the delivered model (cached values for every formula)
    final_dir = tmp / 'final'
    recalc([model], final_dir)
    shutil.copyfile(final_dir / model.name, model)
    final = read_outputs(model, spec['outputs'])

    payload = {'base': final, 'runs': {k: v for k, v in results.items() if k != 'base'}}
    OUT_JSON.parent.mkdir(parents=True, exist_ok=True)
    OUT_JSON.write_text(json.dumps(payload, indent=1, default=str))
    shutil.rmtree(tmp, ignore_errors=True)
    if not base_only:
        drift = {k: (final.get(k), results['base'].get(k)) for k in ('tp', 'eps_2027', 'blended')
                 if final.get(k) != results['base'].get(k)}
        if drift:
            print('WARNING: final model differs from base run:', drift)
    print(f"TP HK${final.get('tp')}  price HK${final.get('price')}  TSR {final.get('tsr')}  "
          f"rating {final.get('rating')}  check errors {final.get('errors')}")
    return payload


if __name__ == '__main__':
    main(base_only='--base-only' in sys.argv)
