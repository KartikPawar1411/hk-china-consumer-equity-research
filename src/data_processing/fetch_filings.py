"""Download the ANTA filings listed in the source register into data/raw/anta/ (PDFs are not committed).

Usage:  python src/data_processing/fetch_filings.py
"""
from __future__ import annotations

import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
DEST = ROOT / 'data' / 'raw' / 'anta'
FILES = {  # file name -> URL (source ids S02-S09 in data/source_register.csv; AR2021 used for FY2021 checks)
    'AR2021': 'https://manager.wisdomir.com/files/394/2022/0330/20220330173001_08153110_en.pdf',
    'AR2022': 'https://manager.wisdomir.com/files/394/2023/0330/20230330183001_75595162_en.pdf',
    'AR2023': 'https://manager.wisdomir.com/files/394/2024/0410/20240410171501_77051474_en.pdf',
    'AR2024': 'https://manager.wisdomir.com/files/394/2025/0331/20250331170001_46158880_en.pdf',
    'AR2025': 'https://manager.wisdomir.com/files/394/2026/0409/20260409170152_39658497_en.pdf',
    'IR2025': 'https://manager.wisdomir.com/files/394/2025/0908/20250908164501_14642356_en.pdf',
    'IR2026': 'https://manager.wisdomir.com/files/394/2026/0907/20260907164501_94945558_en.pdf',
    'FY2025_results_PR': 'https://manager.wisdomir.com/files/394/2026/0325/20260325125300_80654209_en.pdf',
    'Q3_2026_operational_update': 'https://www1.hkexnews.hk/listedco/listconews/sehk/2026/1021/2026102100340.pdf',
}
UA = {'User-Agent': 'Mozilla/5.0 (research script)'}


def main() -> None:
    DEST.mkdir(parents=True, exist_ok=True)
    for name, url in FILES.items():
        path = DEST / f'{name}.pdf'
        if path.exists():
            print(f'skip {path.name} (exists)')
            continue
        with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=120) as r:
            data = r.read()
        if not data.startswith(b'%PDF'):
            raise RuntimeError(f'{url} did not return a PDF')
        path.write_bytes(data)
        print(f'saved {path.name} ({len(data) / 1e6:.1f} MB)')


if __name__ == '__main__':
    main()
