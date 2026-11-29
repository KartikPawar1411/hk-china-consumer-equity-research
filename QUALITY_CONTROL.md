# Quality-control review

**Reviewer stance:** a skeptical research director reviewing the analyst's work before publication.
**Review date:** 29-Nov-2026.

**Status:** passed with disclosed limitations. All automated checks pass. One material error found during this
review was corrected, and it changed the rating (see E1). Several inputs rest on secondary sources or analyst
assumptions; these are listed in section 4 and are not "validated".

## 1. Tests conducted

| Area | Test | Result |
|---|---|---|
| Model integrity | 42 checks on the Checks sheet (revenue / channel / product / geography reconciliation; GP, OP, PBT, NI and EPS reproduction against filings; cash bridge; FX convention and peg band; commodity allocation; valuation bridges; weights; TP rounding; stale-table tests; scenario ordering; tornado directions; S&D plausibility; g < WACC) | 0 errors |
| Recalculation engine | Full recalculation in Microsoft Excel compared with LibreOffice for all 531 tracked outputs (`src/modelling/excel_crosscheck.ps1`) | 0 differences |
| Formula integrity | Forecast rows (IS, CF, DCF) are formulas, not hard-coded values (`test_forecasts_are_formulas`) | Pass |
| Excel errors | No #DIV/0!, #REF!, #N/A or similar anywhere in the workbook | Pass |
| Source integrity | Historical values searched verbatim in the filing PDFs (`verify_filings.py`) | 430 / 438 found; the 8 not found are documented sums (e.g. FILA stores across three formats, current + non-current leases, FY24 one-off gains 1,579 + 2,090 + 34) |
| Source traceability | Every source ID used in the historical dataset exists in the register | Pass |
| Report vs model | 380 numbers printed in the note are recorded with their model key and re-tested against the model; each printed string is found in the DOCX | Pass |
| README vs model | Headline TP, rating, TSR and EPS in the README re-tested against the model | Pass |
| Sensitivity logic | EPS falls as input prices rise; HKD EPS rises with RMB; bull > base > bear TP | Pass |
| Rating rule | Rating equals the rule applied to TSR; TP = ROUND(blend, 1); weights sum to 100% | Pass |
| Charts | Each chart opened and inspected for label collisions, units, dates and source lines | Fixed (E8) |

## 2. Errors identified and corrections made

| # | Error | Impact | Correction |
|---|---|---|---|
| E1 | **Bosideng consensus EPS is published by Yahoo in HKD** (the `earnings_estimate` currency field says HKD for 3998.HK and CNY for the other peers) but was treated as RMB. Corroborated two ways: Yahoo's own forward P/E (9.65x) equals price ÷ the HKD figure, and its "year-ago EPS" (0.405) equals Bosideng's reported RMB0.343 converted to HKD. | Bosideng P/E understated (8.4x → 9.8x); core-peer median P/E 7.5x → 8.2x; P/E-method value HK$65.1 → 69.7; **TP HK$91.0 → 92.8; rating Neutral → Buy** (TSR 14.4% → 16.6%) | Added a `cons_currency` column to `data/raw/peers/peers_financials.csv`. The Trading Comparables formula now converts HKD consensus to RMB at the model rate. Report, README and thesis rebuilt; no weights or inputs changed to offset it. |
| E2 | The note's first draft claimed "13 of 18 tornado flexes would not change the rating", which was not true: the favourable side of all 9 drivers crossed the hurdle | Misleading statement of conviction | Narrative rewritten to be computed from the run results. The builder now counts the rating flips itself. |
| E3 | Commodity sensitivity table showed COGS with the Income Statement's negative sign while the check expected a positive cost | Check 12b failed | Table displays COGS as a positive cost (sign applied in `recalc.py`); check passes |
| E4 | FX table "TP vs base" formula was overwritten by a pending template | Stale/incorrect column | Formula written after the base row is known |
| E5 | Macro Bridge row offset (header vs data start) | Build assertion | Offset corrected; assertion retained |
| E6 | Draft text: "input prices for polyester, rubber and LLDPE are 14–58% higher". 14% is cotton | Factual slip | Range computed from data and the list now includes cotton |
| E7 | Unverifiable statements in the draft: FY25 payout "about 46% at the prevailing FX", "company does not disclose hedging", "largest Nike/adidas retailer", FILA margin range "25–26%" (actual 25–28%) | Unsupported claims | Replaced with disclosed facts (FY24–25 DPS and EPS), "we model no hedging", softer wording, correct range |
| E8 | Charts: tornado legend colours wrong; macro chart series clipped behind the legend; label collisions | Readability | Fixed and re-inspected |
| E9 | FY2021 annual-report URL in `fetch_filings.py` was first written from a pattern, not from the download log | Possible broken / wrong source link | Replaced with the URL actually used to download the file |

## 3. Review questions

### Research
- **Authentic, relevant sources?**
  - Primary: ANTA filings (wisdomir IR host and HKEXnews), NBS releases, CFETS and the SEC 6-K.
  - Secondary, labelled as such: Yahoo (prices, consensus, peer balance-sheet lines), press summaries of quarterly
    updates before Q3-26, and the PUMA Q3-26 summary.
- **Figures correct?** Historical P&L, segments and cash flow reproduce the reported totals (checks 1–8c). Reported
  EPS is reproduced within rounding.
- **Observation vs publication dates?** Kept separate in the NBS data file, the source register and the FX section
  (CFETS observed and published 27-Nov-2026, 09:15 China time; prices are 27-Nov closes retrieved 29-Nov).
- **Comparable macro periods?** Yes. Monthly YoY figures are compared with quarterly mid-points of the same
  calendar quarters. YTD series (online sales, urban/rural) are labelled YTD. The 9M26 household data is compared
  with 9M25.
- **Management statements vs analyst opinion?** The "Source / basis" column separates company disclosures
  (S-codes) from "Analyst:" assumptions. The note attributes the operational updates to the company.
- **Important risks omitted?** Now covered: PUMA mark-to-market loss (EUR23.29 vs EUR35 cost), FX, input costs,
  inventory, discounting. **Not covered:** regulatory or ESG supply-chain risk (cotton sourcing and Xinjiang).
  This is a real risk for apparel brands and is not modelled.

### Modelling
- **Revenue reconciles?** Yes. Segment sum equals group, channel, product and geography views reconcile, and
  FY26E equals 1H26A plus 2H26E.
- **Defensible assumptions?**
  - 2H26E implies +3.4% revenue growth against 2H25, consistent with weak Q3 sell-through and strong other
    brands.
  - FY27E +5.5% is below consensus (+8.5%).
  - Weakest assumptions: the raw-material share of COGS (40/35/30%) and the 38% blended minority share for other
    brands. The 38% is calibrated so that it reproduces FY25A NCI exactly, not taken from a disclosure.
- **EPS correct?** Basic EPS = attributable profit ÷ weighted basic shares. Diluted EPS adds the 2029 CB
  conversion shares and the after-tax interest add-back (method as in AR2025 note 8(b)). Adjusted EPS excludes the
  Amer placing gains.
- **Currency consistency?** All model values are in RMB. Translation happens only at the per-share level and
  for the stakes, which are valued in HKD. The peer consensus currency issue was found and fixed (E1).
- **Commodity effect realistic?** The FY27E net effect is RMB712m (78bp of GM). This is plausible against FY25A
  COGS of RMB30.5bn. However, transmission and pass-through are not observable, and a reviewer could argue for
  50% higher or lower values. The ±20% shock table brackets this.
- **DCF internally consistent?**
  - Mid-year discounting and a lease-adjusted FCFF are used consistently with WACC.
  - Terminal value is 76% of EV, and the implied exit EV/EBITDA is 10.3x, against a 3.1x peer median and 5.0x for
    ANTA today. **This is the main internal tension in the valuation.** The DCF implicitly assumes the market will
    eventually pay a "normal" multiple for a high-ROE consumer franchise.
- **Net cash and minorities treated correctly?** Yes:
  - Net cash excludes leases; leases are deducted in the EV methods.
  - Minorities are deducted at 18.2% of after-tax operating value.
  - The stakes are added once (not via both equity income and market value). The P/E method uses EPS excluding
    associates.
- **Comparable multiples?**
  - P/E uses calendarised CY27E consensus for peers and our estimate for ANTA. On consensus, ANTA's headline P/E
    would be 12.6x instead of 13.2x.
  - EV/EBITDA uses last reported FY and IFRS 16 for all.
  - Peers' "cash & ST investments" come from Yahoo balance-sheet lines and may treat long-dated deposits
    differently from ANTA's MD&A net cash.

### Investment thesis
- **Strongest argument against Buy:** both multiples methods value the shares below the current price (HK$61–70).
  The Buy depends on the DCF and its 10.3x implied exit multiple.
- **Is growth sustainable?** The ANTA brand (40% of revenue) is ex-growth near term. Sustaining 5–6% group growth
  depends on other brands compounding at mid-teens rates for several years, which is unproven beyond DESCENTE and
  KOLON SPORT.
- **Is good news priced in?** Partly. ANTA trades at a 39% ex-stakes P/E premium to peers, so its quality is
  recognised. The upside case rests on duration of growth, not on near-term earnings.
- **What might the market be overlooking?** The PUMA stake: it is loss-making near term, sits below cost, and
  could require further capital or restructuring support.
- **What could make the TP wrong?**
  - Cost of equity: ±1pp moves the TP by HK$10.
  - Target multiples: ±1x moves it by HK$8.
  - Other-brand growth: ±5pp moves it by HK$6.
- **What would invalidate the thesis?** Other brands' growth falling below 10% in 2027, or ANTA-brand
  productivity declining for a further two quarters.

### Report
- **Clear thesis?** Yes, stated on page 1 with the rating rule, TSR and conviction.
- **Logical progression?** Yes: thesis → macro → company and peers → forecasts → FX → input costs → valuation →
  scenarios → disclosures.
- **Charts readable?** Yes. Each has a title, units, period, source and A/E distinction where relevant.
- **Figures consistent with the workbook?** Yes, enforced by tests.
- **Valuation methodology explained?** Yes (section 7 of the note and `research/research_methodology.md`).
- **Rating justified by the calculated return?** Yes. The rating follows the pre-committed rule (TSR 16.6% > 15%).
  The note states that the probability-weighted TSR (14.7%) would be Neutral and labels the Buy as low
  conviction. The rating was not adjusted after E1 changed it.

## 4. Remaining limitations (not resolved)

1. **Rating sits 1.6pp above the hurdle.** The unfavourable side of seven of the nine tornado drivers, an RMB move
   of −3%, or a +20% input-price shock would each make it Neutral.
2. **Secondary data:**
   - Peer forward EPS and ANTA consensus (Yahoo).
   - Peer balance-sheet lines other than revenue and NI.
   - Quarterly ANTA updates before Q3-26 (press summaries; used only in the macro chart).
   - PUMA Q3-26 (unverified; PUMA profit is excluded from the TP).
   - 361 Degrees and Topsports headline figures were cross-checked against secondary reports, not fully read
     from the primary filings.
3. **Analyst assumptions without disclosure:**
   - raw-material share of COGS;
   - transmission, supplier absorption and consumer pass-through;
   - blended minority share for other brands;
   - payout ratio (50% of adjusted EPS);
   - deposit yield;
   - 20% holding discount;
   - 1.5% offshore premium in the cost of equity.
4. **No geographic split** beyond JACK WOLFSKIN as "international".
5. **Consumer confidence index not used** (not verifiable from a primary 2026 source); a proxy is used.
6. **Beta:** 5-year weekly against the HSI, R² 0.48 (moderate fit), Blume-adjusted.
7. **Full-model tables are values.** Scenario, FX, commodity and tornado tables are written from recalculation
   runs. If a user edits an input in Excel, these tables go stale until `recalc.py` is re-run. The stale-table
   checks (12c, 15b, 15d) will show errors when that happens.
8. **Not modelled:** cotton-sourcing / forced-labour regulatory risk; share buy-backs; any future acquisitions.

## 5. Final status

**Passed for publication as an independent educational research note, with the limitations above disclosed.**

- All 42 workbook checks and 13 automated tests pass.
- The Excel and LibreOffice recalculations agree.
- The report reconciles to the model.

The project is **not** described as fully validated: items 2–3 in section 4 rest on secondary sources or
unobservable assumptions. Their effect is bounded by the sensitivities shown but not eliminated.
