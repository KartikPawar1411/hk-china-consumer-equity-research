# Research methodology

## 1. Sources and evidence standard

- **Primary sources first.** These include ANTA's annual reports for 2021–2025, its 2025 and 2026 interim
  reports, the FY2025 results release and the Q3-2026 HKEX operational update. Official statistics come from NBS
  and the CFETS central parity. Amer Sports' Q3-2026 results come from its SEC 6-K, and peer results from
  company releases or HKEX filings.
- **Secondary sources are labelled as such** in `data/source_register.csv`, with the reason they were used:
  - Yahoo Finance for prices and consensus.
  - Press summaries for the quarterly updates before Q3-26 (used only in the macro chart).
  - PUMA's Q3-26 summary. This is immaterial to the TP and could not be verified against the primary source.
- **Each register row records** the institution, the publication date, the period covered, the URL, the
  page or table, the data extracted and where the data is used.
- **Historical figures are checked against the PDF text** by `src/data_processing/verify_filings.py`.
  430 of 438 values are found verbatim. The other 8 are documented sums, such as FILA stores across three
  formats or ANTA franchise plus wholesale under the new basis.
- **Observation and publication dates are kept separate.**
  - The NBS monthly file records both.
  - The CFETS fixing is observed and published at 09:15 China time on 27-Nov-2026.
  - Prices are closes on 27-Nov-2026, retrieved on 29-Nov-2026.
- **Missing data is disclosed, not filled.** Examples:
  - No geographic split; international revenue is set to JACK WOLFSKIN only.
  - No consumer confidence index; a consumption/income proxy is used instead.
  - No disclosed raw-material share of COGS; this is an analyst estimate shown with its sensitivity.

## 2. Model architecture (`model/consumer_equity_model.xlsx`)

**Build and recalculation**
- The workbook has 20 sheets: the 18 required ones plus FY26 Bridge and Macro Bridge.
- `src/modelling/build_workbook.py` writes it with live formulas. Inputs are in blue, formulas in black and
  cross-sheet links in green. Negatives are shown in brackets.
- `src/modelling/recalc.py` recalculates it with LibreOffice. A run in Microsoft Excel gave identical values
  for all 531 tracked outputs (`src/modelling/excel_crosscheck.ps1`).

**Time axis**
- FY2021–FY2025 are actuals. FY2026E is 1H26 actual plus a 2H26 estimate (FY26 Bridge sheet).
- FY2027–FY2031 are estimates. FY+1 = FY27E and FY+2 = FY28E.

**Scenarios and sensitivity tables**
- `Assumptions!K2` switches between bear (1), base (2) and bull (3). Every scenario driver shows bear, base and
  bull values, the live value, the rationale and the source.
- Scenario, FX, commodity and tornado tables come from full-model recalculations. These work like an Excel data
  table but cover the whole workbook. The results are written into the tables as values.
- Stale-table checks compare each table's base row with the live model, so any edit that makes a table out of
  date shows as an error on the Checks sheet.

**Revenue build**
- ANTA brand = direct retail (average stores × revenue per store) + franchise and wholesale + e-commerce.
- FILA = average stores × revenue per store.
- Other brands = organic growth on pre-2025 brands + JACK WOLFSKIN.
- Channel, product and geographic views are alternative cuts of the same total and are never added to it.
  Checks 2–3 confirm they reconcile.

**Margins and earnings**
- Gross margin and segment results are modelled by segment. Selling and distribution cost is the balancing item.
  Check X2 confirms it stays within 30–40% of revenue.
- Net finance income is calculated on opening balances, so there is no circular reference.
- Associates are Amer Sports (share of results grown from the FY25A base) and PUMA (equity-accounted from Q4-26, an analyst estimate). Both are excluded from the P/E method, which values the stakes at market instead.
- Tax is 29% of profit before tax excluding associates and one-offs.
- Minority interests are the FILA result × 15% plus other brands × 38%, after tax. The 38% is calibrated to the
  FY25A minority charge.
- Adjusted EPS excludes the Amer placing gains. Diluted EPS adds the 2029 convertible bond.

**Cash flow and balance sheet**
- Working capital uses days on revenue and COGS. Capex and leases are percentages of revenue.
- Net cash excludes leases. The PUMA payment (EUR1,505.5m at EUR/CNY 7.55) falls in FY26E.

## 3. FX

- **Base rate:** HKD per RMB = 1 / CFETS HKD/CNY 0.85580 (27-Nov-2026) = 1.1685. The Yahoo market cross-rate
  (1.1758) is a check only and must be within 2% (check 11c).
- **Shock design:** an RMB shock of ±3% or ±5% moves HKD per RMB. USD/HKD and EUR/HKD stay fixed (HKD peg).
  USD/CNY and EUR/CNY therefore move, and so does the RMB translation of the Amer Sports (USD) and PUMA (EUR)
  associate income.
- **Items held in HKD:** listed stakes are valued in HKD at market and are unaffected. The euro convertible
  bond is fixed in HKD.
- **Two effects reported separately:**
  - mechanical translation of RMB EPS into HKD;
  - the operating effect through associates.

## 4. Commodity / input costs

1. **Prices:** NBS dekadal prices for five inputs. Windows are averaged with AVERAGEIFS: FY27 uses Apr-26 to
   Nov-26 against Apr-25 to Mar-26. The lag reflects about 140 inventory days.
2. **Baskets:** product baskets for footwear, apparel and accessories, weighted on analyst judgement.
3. **Cost pass-through to COGS:** material share of COGS 40/35/30% × transmission 50% × (1 − supplier
   absorption 30% × outsourced share) × (1 − hedge 0%).
4. **Consumer pass-through:** 30%, 60% and 80% from FY27E in the base case.
5. **Allocation:** effects are allocated to segments by pre-effect COGS and flow through the whole model.
6. **Shocks of ±10% and ±20%** are applied to all five price series from FY27E.

## 5. Valuation (methods and weights fixed before results were seen)

**P/E**
- Target multiple: core-peer median CY27E P/E (Li Ning, Xtep, 361 Degrees, Bosideng) × (1 + ROE premium).
- Premium = (1 − g/ROE_ANTA) / (1 − g/ROE_peer) − 1, with g = 4% for ANTA and peers.
- Applied to FY27E EPS excluding associates, plus listed stakes at market less a 20% holding discount.

**EV/EBITDA**
- Same premium applied to the peer median.
- Base: FY25A EBITDA under IFRS 16.
- Bridge to equity: less leases, less minorities, plus net cash and other investments, plus stakes.

**DCF**
- RMB FCFF FY27–31E, lease-adjusted, discounted mid-year.
- Cost of equity = rf 1.591% + β 1.105 × ERP 5.14% + 1.5% offshore premium = 8.77%.
- Pre-tax cost of debt 2.3%; debt weight at market value 10.7%; WACC 8.02%; terminal growth 2.0%.
- Translated to HKD at the CFETS rate.

**All methods**
- Rolled forward 12 months at the cost of equity, less dividends received.
- If a method's value exceeds HK$99.80, the 2029 convertible is treated as converting.

**Triangulation and rating**
- Weights: P/E 40%, EV/EBITDA 20%, DCF 40%. TP = ROUND(blended value, 1).
- Rating: Buy if TSR > 15%, Sell if TSR < −5%, Neutral otherwise.

## 6. Quality control

- The Checks sheet runs 42 automated checks, and the Cover sheet shows the error count.
- `tests/test_model_integrity.py` runs 13 tests, including report-versus-model consistency for 379 printed
  numbers.
- `QUALITY_CONTROL.md` records the review, the errors found, the corrections made and the remaining limitations.
