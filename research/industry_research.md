# Industry and China consumer research

Data cut-off: 29-Nov-2026. Each figure gives its observation period and source ID (see `data/source_register.csv`).
Monthly NBS data in `data/raw/macro/nbs_retail_monthly.csv` record both the month observed and the release date.

## 1. China consumer backdrop (latest observations)

| Indicator | Reading | Period observed | Published | Source |
|---|---:|---|---|---|
| Per-capita disposable income, nominal YoY | +5.3% (real +4.4%) | Jan–Sep 2026 | 20-Oct-2026 | S11 |
| Per-capita consumption expenditure, nominal YoY | +3.6% (real +2.7%) | Jan–Sep 2026 | 20-Oct-2026 | S11 |
| Per-capita clothing spending YoY | +4.1% | Jan–Sep 2026 | 20-Oct-2026 | S11 |
| Consumption / income ratio | 65.3% (66.4% a year earlier, implied from growth rates) | Jan–Sep 2026 | derived | S11 |
| CPI YoY | +0.7% | Oct 2026 | 10-Nov-2026 | S12 |
| Clothing CPI YoY | +1.1% | Oct 2026 | 10-Nov-2026 | S12 |
| Retail sales: clothing, shoes, hats, textiles YoY | −2.0% | Oct 2026 | 17-Nov-2026 | S10 |
| Retail sales, brand-exclusive stores YoY | −11.0% | Jan–Oct 2026 | 17-Nov-2026 | S10 |
| Online retail sales of goods YoY | +2.9% | Jan–Oct 2026 | 17-Nov-2026 | S10 |
| Retail sales, urban / rural YoY | +0.9% / +2.2% | Jan–Oct 2026 | 17-Nov-2026 | S10 |

**What this tells us**
- Households are saving a larger share of a still-growing income: the consumption/income ratio fell about 1pp.
- Goods prices are barely rising.
- Physical apparel retail is weak, and brand-exclusive stores are the weakest format.
- Online sales and rural spending are growing faster.

For a mass-market sportswear brand with about 9,600 stores, these conditions mean store productivity pressure
and discounting risk. They favour e-commerce, which was 35.8% of ANTA's FY25A revenue, and niche premium brands.

**Consumer confidence.** The NBS consumer confidence index could not be verified from a primary 2026 release in
the series used here. It is not used. The consumption/income ratio from S11 serves as the behavioural proxy.

## 2. Macro-to-earnings bridge

The bridge (Macro Bridge sheet; chart `report/charts/fig03_macro_bridge.png`) links each macro variable to a
model line:

- clothing retail sales → store traffic and full-price sell-through → ANTA and FILA revenue per store;
- online sales → e-commerce growth assumption;
- income growth → premium brand growth (FILA, DESCENTE, KOLON SPORT);
- CPI → average selling price and pricing power;
- input prices → gross margin.

ANTA's quarterly retail-sales ranges (low-, mid- and high-single digit, "LSD/MSD/HSD") have moved with the NBS
clothing series since Q2-2025. Q1-2026 was strongest and Q3-2026 weakest for both. That is six quarterly points,
and the company figures are ranges, so **no regression or causal claim is made**. The bridge is used to sanity-check
the direction of the 2H26E and FY27E assumptions:
- Q3-26 sell-through for the ANTA brand was down mid-single digits, so 2H26E ANTA direct retail is −4% in the
  base case.
- FILA was down low-single digits, so FY26E FILA revenue per store growth is 4.8%, after +6.1% FILA revenue
  growth in 1H26.

## 3. Industry structure: China sportswear

The domestic leaders are ANTA (multi-brand), Li Ning, Xtep and 361 Degrees. All of them sell mass-market
performance products through franchise, direct retail and e-commerce channels. Bosideng competes with ANTA's
premium brands (FILA, DESCENTE, KOLON SPORT) for higher-income urban consumers in outerwear. Topsports is a
large Nike/adidas retailer in China and is a reference point for the international-brand channel. It is a retailer,
not a brand owner.

Peer comparison (latest full fiscal year; prices at 27-Nov-2026; Trading Comparables sheet):

| Company | Rev. growth | GM | OPM | ROE | P/E CY27E | EV/EBITDA |
|---|---:|---:|---:|---:|---:|---:|
| Li Ning | 3.2% | 49.0% | 13.4% | 10.9% | 10.4x | 2.3x |
| Xtep | 4.2% | 42.8% | 12.7% | 14.5% | 6.6x | 3.4x |
| 361 Degrees | 10.6% | 41.5% | 15.0% | 13.5% | 5.1x | 2.8x |
| Bosideng (FY Mar-26) | 5.6% | 57.2% | 19.9% | 22.7% | 9.8x | 4.7x |
| Topsports (FY Feb-26, reference) | −4.7% | 38.0% | 6.4% | 14.3% | 7.7x | 2.5x |
| **ANTA (FY25A; FY27E P/E ex-stakes)** | **13.3%** | **62.0%** | **23.8%** | **21.3%** | **11.4x** | **5.0x** |

ANTA has the highest gross and operating margins in the group. Its scale also gives it the strongest sourcing
position: it makes 22% of ANTA-brand footwear in-house (AR2025 p.24). The sector trades at low absolute
multiples, and EV/EBITDA multiples are depressed further by large net cash balances.

## 4. Input costs

The main raw materials are:
- polyester and cotton for apparel;
- natural and synthetic rubber for outsoles;
- EVA/PU foams for midsoles (LLDPE is used as the observable polyolefin proxy).

NBS dekadal prices (S13) to 11–20 Nov 2026 show sharp year-on-year increases from Q2-2026: polyester +32%,
natural rubber +29%, butadiene rubber +58%, LLDPE +34% and cotton +14% (latest dekad YoY). The Commodity Analysis
sheet converts this into a FY27E cost effect after the following steps:
- material share of COGS (analyst estimate);
- transmission (50%);
- supplier absorption on outsourced volume (30%);
- self-production share (company-disclosed);
- consumer pass-through (30% in FY27E).
