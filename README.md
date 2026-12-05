# HK / China consumer equity research: ANTA Sports (2020.HK) initiation

This is an independent equity research project. It contains an initiation note, a formula-driven Excel model,
the source data and the code that produces the outputs. It covers a Hong Kong-listed Chinese consumer company,
with a data cut-off of 29-Nov-2026. It is an educational exercise, not investment advice: see the
[disclaimer](#14-disclaimer).

| | |
|---|---|
| **Rating** | **Buy** (12-month TSR 16.6%, against a 15% Buy hurdle; low conviction) |
| **Target price** | **HK$92.8** (price HK$82.40 at the 27-Nov-2026 close; upside 12.6%; dividend yield 4.0%) |
| **FY27E / FY28E EPS** | RMB5.34 / RMB5.87 (HK$6.23 / HK$6.86) |
| **FY27E P/E** | 13.2x headline; 11.4x excluding listed stakes |
| **Scenario TPs** | Bear HK$69.5 (Sell), Base HK$92.8 (Buy), Bull HK$109.9 (Buy); probability-weighted HK$91.25 (TSR 14.7%) |
| **Model checks** | 42 integrity checks, 0 errors; 13/13 tests pass; Excel and LibreOffice recalculations agree on 531 outputs |

Deliverables:
- [report/initiation_note.pdf](report/initiation_note.pdf) and [report/initiation_note.docx](report/initiation_note.docx)
- [model/consumer_equity_model.xlsx](model/consumer_equity_model.xlsx)
- [QUALITY_CONTROL.md](QUALITY_CONTROL.md)
- [design/](design/): a 10-slide web deck, a research one-pager and a dashboard concept (see [Presentation design](#presentation-design))

---

## 1. Objective

The aim is to research, model, value and write up a HK-listed consumer company with China exposure, to a
standard an equity research interviewer can challenge line by line. The work covers:

- primary-source data;
- a driver-based FY+1/FY+2 forecast;
- RMB/HKD translation;
- input-cost sensitivity;
- three valuation methods;
- a rating set by a fixed rule;
- a skeptical quality-control review.

## 2. Company selection

Seven candidates were scored on the brief's 100-point framework: ANTA, Li Ning, Bosideng, Nongfu Spring,
Pop Mart, Chow Tai Fook and Haidilao. The scoring is in
[research/company_selection_memo.md](research/company_selection_memo.md).

ANTA scored highest (87/100). It is the only candidate with all of the following:

- segment, channel and product disclosure;
- quarterly sell-through updates;
- disclosed self-production shares;
- official price series for its main raw materials;
- an RMB-reporting, HKD-trading structure;
- four close HK-listed peers.

## 3. Investment thesis

Full write-up: [research/investment_thesis.md](research/investment_thesis.md).

1. **The core is maturing.** ANTA-brand revenue grew 3.7% in FY25A. Q3-26 retail sales fell mid-single digits
   for the ANTA brand and low-single digits for FILA. We forecast group revenue growth of 8.0% in FY26E and 5.5%
   in FY27E.
2. **Growth comes from the smaller brands.** DESCENTE, KOLON SPORT and JACK WOLFSKIN rise from 21% of revenue
   (FY25A) to 30% (FY28E). This is what drives the DCF above the share price.
3. **Input costs are a FY27E headwind.** NBS prices for polyester, rubber and LLDPE rose sharply in 2026. We
   model a 78bp gross-margin drag in FY27E. Our FY27E EPS is 4.6% below consensus.
4. **The listed stakes are about 27% of market value.** Amer Sports and PUMA are valued at market, less a 20%
   holding discount.
5. **The methods disagree.** Peer multiples give HK$61–70; the DCF gives HK$132. The pre-committed 40/20/40
   blend gives HK$92.8, a TSR of 16.6%. That is a Buy under the rule, but only 1.6pp above the hurdle, and the
   probability-weighted TSR (14.7%) would be Neutral. We therefore describe it as a low-conviction Buy.

![Valuation](report/charts/fig05_valuation_football_field.png)

## 4. Research scope

- Company filings FY2021–1H2026 and the Q3-2026 operational update.
- China macro data from NBS:
  - retail sales by category, online, urban and rural;
  - household income and consumption;
  - CPI and clothing CPI;
  - means-of-production prices.
- Industry structure and four core peers (Li Ning, Xtep, 361 Degrees, Bosideng), plus Topsports as a reference.
- FX from the CFETS central parity.
- Cost of capital inputs from ADB and Damodaran.

Details: [research/industry_research.md](research/industry_research.md).

## 5. Modelling methodology

- The workbook has 20 sheets. Inputs are blue, formulas black and links green; negatives are in brackets.
- It is written by `src/modelling/build_workbook.py` with live formulas throughout.
- Actuals cover FY2021–FY2025. FY26E combines 1H26 actuals with a 2H26 estimate. Estimates run FY27–31E.
- Scenario switch: `Assumptions!K2`. Scenario and sensitivity tables come from full-model recalculations by
  `src/modelling/recalc.py`.
- Revenue = ANTA brand (direct retail stores × productivity + franchise/wholesale + e-commerce) + FILA (stores ×
  productivity) + other brands (organic + JACK WOLFSKIN).
- Channel, product and geography views reconcile to the same total and are never added to it.
- Integrity checks cover revenue and EPS reconciliation, the cash bridge, the FX convention, commodity
  allocation, valuation weights, stale tables and scenario ordering.

Full method: [research/research_methodology.md](research/research_methodology.md).

## 6. Forecast assumptions (base case)

| Driver | FY25A | FY26E | FY27E | FY28E |
|---|---:|---:|---:|---:|
| ANTA + KIDS stores | 9,855 | 9,620 | 9,550 | 9,500 |
| ANTA revenue per store growth | 1.5% | (1.9%) | 1.0% | 2.0% |
| FILA revenue per store growth | 5.1% | 4.8% | 4.0% | 4.0% |
| Other brands growth | 59.2% | 30.6% | 16.9% | 13.3% |
| Group revenue (RMB m) | 80,219 | 86,604 | 91,403 | 96,906 |
| Gross margin | 62.0% | 62.4% | 61.7% | 62.3% |
| Operating margin | 23.8% | 24.0% | 22.9% | 23.6% |
| Adjusted EPS (RMB) | 4.89 | 5.25 | 5.34 | 5.87 |

Every driver's bear, base and bull values, rationale and source are on the Assumptions sheet.

![Revenue](report/charts/fig01_revenue_by_segment.png)

## 7. FX methodology

- **Base rate:** HKD per RMB = 1 / CFETS central parity HKD/CNY 0.85580, observed and published at 09:15 China
  time on 27-Nov-2026 (chinamoney.com.cn). This gives 1.1685. The Yahoo market rate (1.1758) is used only as a
  cross-check.
- **Shocks:** ±3% and ±5% are applied to RMB vs HKD, with USD/HKD and EUR/HKD fixed by the HKD peg.
- **What moves:**
  - HKD EPS and P/E;
  - associate income, because the USD and EUR earnings of Amer Sports and PUMA translate into RMB at moving
    rates;
  - DCF value and TP.
- **What does not move:** the stakes and the euro convertible bond stay fixed in HKD.
- **Result:** a 5% stronger RMB raises FY27E HKD EPS by 4.2% but the TP by only 3.1%. Mechanical translation is
  reported separately from the small operating exposure.

## 8. Commodity sensitivity methodology

- **Prices:** NBS dekadal prices for cotton, polyester POY, natural rubber, butadiene rubber and LLDPE (as an
  EVA proxy), averaged over lagged windows that reflect about 140 inventory days.
- **Baskets:** separate footwear, apparel and accessories baskets. Raw materials are assumed to be 40/35/30% of
  COGS.
- **Pass-through steps:** 50% transmission into finished-goods cost; 30% supplier absorption on outsourced
  volume, using company-disclosed self-production shares; no hedging; consumer pass-through of 30%, then 60%,
  then 80%.
- **Shocks:** ±10% and ±20% flow through COGS, GP, GM, OP, NI, EPS and TP.
- **Result:** +10% in all inputs reduces FY27E EPS by 1.7% and the TP by 0.9%.

## 9. Valuation methods

| Method | Basis | 12m value HK$ | Weight |
|---|---|---:|---:|
| P/E | 9.3x CY27E: peer median 8.2x × 14% ROE-justified premium, on EPS excl. associates, + stakes | 69.7 | 40% |
| EV/EBITDA | 3.5x FY25A EBITDA, + net cash + stakes, − minorities | 61.4 | 20% |
| DCF | RMB FCFF FY27–31E, WACC 8.0% (Ke 8.8%), g 2.0%, translated to HKD | 131.7 | 40% |
| **TP** | ROUND(blend, 1) | **92.8** | |

Rating rule, fixed in advance: Buy if TSR > 15%, Sell if TSR < −5%, Neutral otherwise.

![Peers](report/charts/fig06_peers_pe_roe.png)

## 10. Repository structure

```
README.md, QUALITY_CONTROL.md, requirements.txt
research/   company_selection_memo, industry_research, investment_thesis, research_methodology
report/     initiation_note.pdf/.docx, charts/ (10 PNG), report_numbers.json (every model number printed in the note)
model/      consumer_equity_model.xlsx, run_spec.json (inputs, outputs, scenario runs, row map)
data/       source_register.csv; raw/ (macro, market, peers; filing PDFs are downloaded, not committed);
            processed/ (historical dataset, model outputs JSON, filing verification, outputs/*.csv)
src/        data_processing/ (fetch_filings, fetch_market_data, verify_filings)
            modelling/ (workbook_lib, build_workbook, recalc, excel_crosscheck.ps1)
            valuation/ (export_outputs)   reporting/ (model_data, charts, build_report)   run_all.py
tests/      test_model_integrity.py
career/     resume_bullets, interview_talking_points, project_walkthrough
design/     build_design.py, corp_kit.py; slides/ (web deck), canvas/ (one-pager, dashboard), preview/
```

### Presentation design

`design/` adds a presentation layer in the same navy and blue palette as the charts, note and workbook.
`python design/build_design.py` regenerates all of it from `report/report_numbers.json`:

- `design/slides/project/`: a 10-slide web deck (one HTML file per slide plus a shared `deck.css`)
- `design/canvas/project/`: a research one-pager (`Main.dc.html`) and a dashboard concept (`Dashboard.dc.html`)

Every figure is read from the model outputs. The rating, target price, forecasts and valuation weights are the
author's analyst view and are labelled as such.

| One-pager | Deck |
|---|---|
| ![Research one-pager](design/preview/one_pager.png) | ![Deck slides](design/preview/deck_slides_1.png) |

## 11. How to reproduce

Requirements: Python 3.12+ and LibreOffice. LibreOffice recalculates the workbook and converts the note to PDF.

```powershell
python -m venv .venv
```
```powershell
.venv\Scripts\pip install -r requirements.txt
```
```powershell
.venv\Scripts\python src\data_processing\fetch_filings.py
```
```powershell
.venv\Scripts\python src\run_all.py
```
```powershell
.venv\Scripts\python design\build_design.py
```

`run_all.py` runs these steps in order:

1. Build the workbook.
2. Run 29 full-model recalculations (about 1.5 minutes).
3. Write the CSV outputs and the charts.
4. Build the DOCX and PDF note.
5. Verify the filings, if the PDFs are present.
6. Run the tests.

Optional checks:
- `powershell -File src/modelling/excel_crosscheck.ps1` recalculates in Microsoft Excel and compares all
  outputs.
- `python src/data_processing/fetch_market_data.py --refresh` re-downloads prices and consensus. This changes
  the inputs.

## 12. Research limitations

- **Geography:** ANTA reports China as a single region, so international revenue is modelled as JACK WOLFSKIN
  only.
- **Input costs:** the raw-material share of COGS, transmission, supplier absorption and consumer pass-through
  are analyst estimates. They are shown with sensitivities.
- **Secondary data (Yahoo):** peer forward EPS and ANTA consensus. ANTA's quarterly updates before Q3-26 come
  from press summaries; they are used only in the macro chart. PUMA's Q3-26 data is unverified and immaterial
  to the TP.
- **Consumer confidence:** the NBS consumer confidence index was not available, so a consumption-to-income
  proxy is used.
- **Rating close to the threshold:** the rating sits 1.6pp above the Buy hurdle. The unfavourable side of seven
  of the nine tornado drivers would change it to Neutral, and the probability-weighted TSR (14.7%) is Neutral.
- **Late correction:** a currency error in Bosideng's consensus EPS (HKD treated as RMB) was found during QC.
  Fixing it raised the TP from HK$91.0 to HK$92.8 and moved the rating from Neutral to Buy (see
  QUALITY_CONTROL.md).
- **Divergent methods:** the multiples and DCF values diverge widely, so the TP depends on the pre-committed
  weights.

See [QUALITY_CONTROL.md](QUALITY_CONTROL.md) for the full review.

## 13. Data sources

The full register, with URLs, dates, pages and the use of each source, is in
[data/source_register.csv](data/source_register.csv).

| Source | Role |
|---|---|
| ANTA annual reports 2021–2025, interim reports 2025–2026, FY25 results release, Q3-2026 operational update | Primary |
| NBS: retail sales, household income and consumption, CPI, means-of-production prices | Primary |
| CFETS central parity | Primary |
| Amer Sports Q3-2026 6-K (SEC) | Primary |
| Peer results announcements | Primary |
| ADB AsianBondsOnline (China 10-year yield) | Secondary |
| Damodaran January 2026 country risk premia | Secondary |
| Yahoo Finance (prices, consensus) | Secondary |

## 14. Disclaimer

This repository is an independent educational research project. It was not prepared by, for or on behalf of
any bank, broker, investment manager or client. It has not been published by a regulated firm and was not used
to manage money. Nothing here is investment advice or an offer or solicitation to buy or sell any security.
Forecasts and target prices are the author's estimates, based on public information available at 29-Nov-2026,
and may be wrong. Company names are used only to identify the securities analysed. No proprietary broker
research was used.
