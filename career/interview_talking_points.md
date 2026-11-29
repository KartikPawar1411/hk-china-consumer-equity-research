# Interview talking points

These answers use the project's actual numbers. Data cut-off is 29-Nov-2026; prices are as of 27-Nov-2026.

### 1. Walk me through your consumer equity research project.
I wrote an initiation note on ANTA Sports, the largest China-listed sportswear group. The work had four parts:

1. **Screening.** I compared seven HK-listed China consumer names on a 100-point framework and chose ANTA.
2. **Data.** I built the historical dataset from the 2021–2025 annual reports and 2025–2026 interim reports.
   430 of 438 figures were found verbatim in the PDFs; the rest are documented sums.
3. **Model.** I built a 20-sheet Excel model with formulas throughout, generated in Python. It covers a
   store-based revenue build, segment margins, an input-cost module from NBS price data, cash flow, three
   valuation methods and scenarios.
4. **Output.** I wrote an 8-page note and ran a QC review before finishing.

The result is a low-conviction Buy with a HK$92.8 TP: 12.6% upside plus a 4.0% dividend yield gives a 16.6% TSR
against a 15% Buy hurdle.

### 2. Why did you select this company?
It was the only candidate that supported every module with primary data:

- segment, channel and product revenue;
- store counts;
- quarterly sell-through updates;
- the share of footwear and apparel it makes itself, which anchors the input-cost model;
- official NBS prices for its main raw materials;
- four close HK-listed peers.

It also reports in RMB but trades in HKD. Li Ning was a close second, but it is a single-brand story. Pop Mart
had no defensible commodity angle. Chow Tai Fook reports in HKD.

### 3. What is your investment thesis?
1. **The core is maturing.** ANTA-brand revenue grew only 3.7% in FY25A. Q3-26 retail sales fell mid-single
   digits.
2. **Growth comes from the smaller premium brands.** DESCENTE, KOLON SPORT and JACK WOLFSKIN grew 59% in FY25A.
   We forecast them rising from 21% to 30% of revenue by FY28E. That runway is what the DCF captures and the
   market does not fully price.
3. **The listed stakes are about 27% of market value** and are volatile. The PUMA stake was bought at EUR35 per
   share and was worth EUR23.29 at the cut-off date.

Against this, the stock already trades at a 39% ex-stakes P/E premium to peers. That is why conviction is low.

### 4. How did you forecast revenue?
**Bottom-up by segment:**
- ANTA brand = direct retail (average stores × revenue per store) + franchise/wholesale + e-commerce.
- FILA = stores × revenue per store.
- Other brands = organic growth plus JACK WOLFSKIN.

**FY26E** is 1H26 actual plus a 2H26 estimate. The 2H26 assumption (ANTA direct retail −4%) is anchored on the
Q3-26 operational update.

Channel, product and geography are alternative views that must reconcile to the same total. They are never added
to it. Base case: group revenue grows 8.0% in FY26E, 5.5% in FY27E and 6.0% in FY28E. Our FY27E revenue is about
4% below consensus.

### 5. How did you estimate FY+1 and FY+2 EPS?
1. **Operating profit:** segment gross margin and segment operating margin. S&D is the balancing item, with a
   check that it stays within 30–40% of revenue.
2. **Input-cost effect:** subtracted by segment.
3. **Net finance income:** on opening cash, so there is no circular reference. It falls after the RMB11.4bn PUMA
   payment.
4. **Associates:** Amer Sports and PUMA.
5. **Tax:** 29% of profit before tax excluding associates.
6. **Minorities:** 15% of FILA and about 38% of the other brands, calibrated to the FY25A minority charge.
7. **EPS:** divided by basic shares. Diluted EPS adds the 2029 convertible.

Result: FY27E EPS of RMB5.34 and FY28E of RMB5.87, or HK$6.23 and HK$6.86 at the CFETS rate.

### 6. How did you incorporate China's macroeconomic conditions?
I linked each macro variable to a model line, rather than running a regression:

| Macro variable | Model line |
|---|---|
| Clothing retail sales (−2.0% YoY in Oct-26) | Store productivity |
| Online sales (+2.9%) | E-commerce growth |
| Disposable income (+5.3%) against consumption (+3.6%) | Premium-brand demand; the falling consumption/income ratio is my confidence proxy |
| CPI (+0.7%) and clothing CPI (+1.1%) | Pricing power |
| NBS input prices | Gross margin |

I charted ANTA's quarterly retail ranges against NBS clothing sales. They move together, but with six quarterly
points and range data I state explicitly that this is not a causal estimate.

### 7. How did you account for RMB/HKD movements?
**Base rate:** HKD per RMB = 1/0.85580, the CFETS central parity on 27-Nov-2026, so 1.1685. The Yahoo market
rate was a cross-check, 0.6% away.

**Shock design:** I shocked RMB by ±3% and ±5% and held USD/HKD and EUR/HKD fixed, because of the peg. The
Amer Sports (USD) and PUMA (EUR) associate income therefore translates differently. The stakes and the euro
convertible stay fixed in HKD.

**Result:** +5% RMB gives +4.2% HKD EPS, not +5%, because associate income falls in RMB terms. The TP moves only
+3.1%. Genuine operating exposure is small: sales and sourcing are RMB, and JACK WOLFSKIN is about 2% of
revenue.

### 8. How did commodity-price movements affect earnings?
**Inputs:** NBS dekadal prices for five inputs: cotton, polyester, natural rubber, butadiene rubber, and LLDPE as
an EVA proxy.

**From price to cost:**
- I built product baskets for footwear, apparel and accessories and assumed raw materials are 40%, 35% and 30% of
  their COGS.
- 50% of a price change transmits into finished-goods cost.
- Suppliers absorb 30% on outsourced volume, using ANTA's disclosed self-production share (22% of ANTA-brand
  footwear).
- Consumers absorb 30% in FY27E, rising to 80% later.
- A lag reflects about 140 inventory days.

**Result:**
- The 2026 price spike (14–58% YoY) gives a FY27E cost of RMB712m, about 78bp of gross margin.
- A further +10% on all inputs cuts FY27E EPS by 1.7% and the TP by 0.9%.
- It is a real but second-order driver.

### 9. Why did you use P/E, EV/EBITDA and DCF?
**P/E (40%)** is how the market prices China consumer stocks. I used the core-peer median CY27E P/E (8.2x) and
adjusted it for ANTA's higher ROE with the justified-P/E ratio, giving 9.3x. I applied it to EPS excluding
associates and added the stakes at market less a 20% discount, so the stakes are not counted twice.

**EV/EBITDA (20%)** is capital-structure neutral. It has a lower weight because peers' large cash piles push
their multiples to about 3x.

**DCF (40%)** is the only method that captures the longer growth runway of the smaller brands.

The weights were fixed before seeing the results.

### 10. How did you select comparable companies?
Core peers are HK-listed China brand owners with similar consumers and channels:
- Li Ning, Xtep and 361 Degrees for mass performance sportswear;
- Bosideng for ANTA's premium brands.

Topsports is a retailer of Nike and adidas, so it is reference only. I calendarised Bosideng (March year-end) and
Topsports (February year-end) to CY27.

In QC I found that Yahoo publishes Bosideng's consensus in HKD while the others are in RMB. Fixing that raised
Bosideng's P/E from 8.4x to 9.8x and the peer median from 7.5x to 8.2x.

### 11. What is your target price and investment recommendation?
**HK$92.8, Buy (low conviction).**

| Method | 12-month value |
|---|---|
| P/E | HK$69.7 |
| EV/EBITDA | HK$61.4 |
| DCF | HK$131.7 |
| Blend (40/20/40) | HK$92.8 |

The blend gives a TSR of 16.6% against the 15% hurdle.

I call it low conviction for two reasons. The probability-weighted TP (HK$91.25) implies 14.7%, which would be
Neutral. The rating was Neutral before I fixed the peer data error, and I did not change any weights or inputs
to get back to either answer.

### 12. What are the biggest risks to your thesis?
**Downside:**
- Continued ANTA-brand discounting and inventory build.
- PUMA restructuring losses, with the stake below cost.
- Amer Sports share-price volatility.
- RMB weakness: −3% takes the TSR below 15%.
- Input prices staying high.
- Cotton-sourcing regulatory risk, which I have not modelled.

**Valuation:** the Buy relies on the DCF, whose implied exit multiple is 10.3x EV/EBITDA against a 3.1x peer
median.

### 13. What would change your recommendation?
**To Neutral:**
- another quarter of ANTA-brand retail decline;
- other brands slowing below about 10% growth;
- inventory days above about 150.

Any of the unfavourable tornado flexes, such as +1pp cost of equity, would also do it.

**To Sell:** the bear case (HK$69.5). That has ANTA-brand productivity falling 4% and segment margins 3–4pp lower.

**Higher conviction:** two quarters of flat-or-better ANTA-brand sell-through and input prices reversing.

### 14. What was the most difficult part of the model?
1. **Keeping the listed stakes from being double-counted.** I used associate income for EPS and market value for
   valuation, so the P/E method uses EPS excluding associates. The comps EV uses the post-PUMA balance sheet.
2. **Running full-model scenarios** so that FX, commodity and scenario tables reflect every line, not just the
   EPS line. I wrote a script that recalculates 29 copies of the workbook in LibreOffice and writes the results
   back. Stale-table checks catch any edit that makes a table out of date.

### 15. Which assumptions have the greatest impact on valuation?
From the tornado:

| Assumption | Range tested | TP range |
|---|---|---|
| Cost of equity | ±1pp | HK$88.6–98.7 |
| Target multiples | ±1x | HK$88.6–97.0 |
| Other-brand growth | ±5pp | HK$90.1–95.9 |
| Segment margins | ±1pp | HK$89.9–95.7 |
| Terminal growth | ±0.5pp | HK$90.4–95.6 |

Store-productivity assumptions for the ANTA brand matter less: HK$92.2–93.4.
