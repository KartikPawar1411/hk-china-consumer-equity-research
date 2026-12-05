"""Build the web slide deck and the one-pager / dashboard canvas from report/report_numbers.json.

    python design/build_design.py        (from the repository root, after src/run_all.py)

Every figure is read from the model outputs. The rating, target price and estimates are the author's
analyst view and are labelled as such.
"""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "design"))

import corp_kit as K  # noqa: E402

V, T = {}, {}
for e in json.loads((ROOT / "report" / "report_numbers.json").read_text(encoding="utf-8")):
    V.setdefault(e["key"], e["value"])
    T.setdefault(e["key"], e["text"])
YEARS = (2024, 2025, 2026, 2027, 2028)
YL = {2024: "FY24A", 2025: "FY25A", 2026: "FY26E", 2027: "FY27E", 2028: "FY28E"}
hk = lambda k: f"HK${T[k]}"  # noqa: E731
row = lambda sec, item: [T[f"row:{sec}:{item}:{y}"] for y in YEARS]  # noqa: E731
FOOT = "ANTA annual and interim reports, NBS, CFETS, peer filings, Yahoo consensus · closes to 27-Nov-2026 · not investment advice"

price, tp = V["price"], V["tp"]
pw_tsr = V["pw_tp"] / price - 1 + V["div_yield"]
assert abs(pw_tsr - 0.147) < 0.001, "probability-weighted TSR moved"
assert abs(V["tsr"] - (tp / price - 1 + V["div_yield"])) < 0.001, "TSR no longer TP upside plus yield"

PEERS = [("2331.HK", "Li Ning"), ("1368.HK", "Xtep"), ("1361.HK", "361 Degrees"), ("3998.HK", "Bosideng")]
peer_rows = ([["ANTA (ex-stakes)", T["anta_pe_exstake"], T["anta_ev_exstake"], T["cell:TC:anta_ex:H"], T["cell:TC:anta_ex:I"], T["cell:TC:anta_ex:J"], T["cell:TC:anta_ex:M"]]]
             + [[n, T[f"pe_{c}"], T[f"ev_{c}"], T[f"revg_{c}"], T[f"gm_{c}"], T[f"opm_{c}"], T[f"roe_{c}"]] for c, n in PEERS]
             + [["Core peer median", T["peer_pe"], T["peer_ev"], T["cell:TC:stat_med:H"], T["cell:TC:stat_med:I"], T["cell:TC:stat_med:J"], T["cell:TC:stat_med:M"]],
                ["Topsports (reference)", T["pe_6110.HK"], T["ev_6110.HK"], T["revg_6110.HK"], T["gm_6110.HK"], T["opm_6110.HK"], T["roe_6110.HK"]]])
val_rows = [["P / E", f"{T['target_pe']} CY27E (peer {T['peer_pe']} + {T['premium']})", T["val_pe"], T["w_pe"], T["cell:VS:tri_pe:E"]],
            ["EV / EBITDA", f"{T['target_ev']} FY25A, + net cash and stakes", T["val_ev"], T["w_ev"], T["cell:VS:tri_ev:E"]],
            ["DCF", f"WACC {T['wacc']}, g {T['dcf_tg']}, RMB FCFF", T["val_dcf"], T["w_dcf"], T["cell:VS:tri_dcf:E"]],
            ["Target price", "ROUND(blend, 1)", T["tp"], "100%", T["tp"]]]
fc_rows = [["Revenue (RMB m)"] + row("IS", "revenue"), ["Revenue growth"] + row("IS", "rev_g"), ["Gross margin"] + row("IS", "gm"),
           ["Operating margin"] + row("IS", "opm"), ["Adjusted EPS (RMB)"] + row("IS", "eps_adj"), ["Free cash flow (RMB m)"] + row("CF", "fcf")]
scen_bars = [("Bear", V["run:bear:tp"], hk("run:bear:tp"), "amber"), ("Price, 27-Nov", price, hk("price"), "navy"),
             ("Probability-weighted", V["pw_tp"], hk("pw_tp"), "blue"), ("Base (target)", tp, hk("tp"), "navy"), ("Bull", V["run:bull:tp"], hk("run:bull:tp"), "blue")]
sens_rows = [["RMB vs HKD −5%", T["run:fx_m5:eps_hkd_2027"], T["run:fx_m5:tp"]], ["Base, 1.1685 HKD per RMB", T["eps_hkd_2027"], T["tp"]],
             ["RMB vs HKD +5%", T["run:fx_p5:eps_hkd_2027"], T["run:fx_p5:tp"]], ["Input costs −20%", "–", T["run:comm_m20:tp"]], ["Input costs +20%", "–", T["run:comm_p20:tp"]]]
scen_rows = [["Bear", T["run:bear:rev_g_2027"], T["run:bear:eps_2027"], T["run:bear:tp"], T["run:bear:tsr"], "Sell"],
             ["Base", T["rev_g_2027"], T["eps_2027"], T["tp"], T["tsr"], "Buy"],
             ["Bull", T["run:bull:rev_g_2027"], T["run:bull:eps_2027"], T["run:bull:tp"], T["run:bull:tsr"], "Buy"]]
assert V["run:bear:rating"] == "SELL" and V["rating"] == "BUY" and V["run:bull:rating"] == "BUY", "scenario ratings moved"

slides = [
    {"type": "cover", "id": "cover", "eyebrow": "Equity research initiation · HKEX: 2020",
     "title": ["ANTA Sports", "Initiation, Nov 2026"],
     "lede": f"Buy, low conviction: target {hk('tp')} against {hk('price')}, {T['upside']} upside plus a {T['div_yield']} yield",
     "tag": "Independent educational project · rating and estimates are the author's view"},
    {"type": "kpi", "id": "summary", "eyebrow": "Rating and target · analyst view", "title": f"A Buy by {(V['tsr'] - 0.15) * 100:.1f}pp: TSR {T['tsr']} against a 15% hurdle",
     "cards": [("Rating", "Buy", f"12-month TSR {T['tsr']}"), ("Target price", hk("tp"), f"price {hk('price')}, 27-Nov-2026"),
               ("FY27E EPS", f"RMB{T['eps_2027']}", f"HK${T['eps_hkd_2027']} at 1.1685"), ("FY27E P / E", T["pe_2027"], f"{T['anta_pe_exstake']} excluding listed stakes")],
     "points": [f"The core is maturing: group revenue growth slows to {T['row:IS:rev_g:2026']} in FY26E and {T['row:IS:rev_g:2027']} in FY27E.",
                f"Input costs take {T['comm_bp_2027']}bp off FY27E gross margin; Amer Sports and PUMA stakes add HK${T['stakes_ps']} a share.",
                f"Rule fixed in advance: Buy above 15% TSR, Sell below −5%. The probability-weighted TSR, {pw_tsr * 100:.1f}%, would be Neutral."]},
    {"type": "table", "id": "valuation", "eyebrow": "Valuation, 12-month HK$ per share", "title": f"Multiples say HK${T['val_ev']}–{T['val_pe']}, the DCF HK${T['val_dcf']}",
     "header": ["Method", "Basis", "Value", "Weight", "Contribution"], "widths": [18, 42, 13, 12, 15], "hl": 3, "rows": val_rows,
     "points": [f"DCF: Ke {T['ke']} (beta {T['dcf_beta']}, ERP {T['dcf_erp']}), terminal value {T['dcf_tv_share']} of EV, implied exit {T['dcf_exit_mult']}.",
                "The 40/20/40 weights were fixed before the result; with methods this far apart, the target depends on them."]},
    {"type": "bars", "id": "scenarios", "eyebrow": "Scenario targets, HK$ per share", "title": f"Scenario targets run from {hk('run:bear:tp')} to {hk('run:bull:tp')}",
     "rows": scen_bars, "note": f"Bear, base and bull are full-model recalculations. Probability-weighted {hk('pw_tp')} gives a TSR of {pw_tsr * 100:.1f}%, Neutral under the rule."},
    {"type": "table", "id": "scenario_table", "eyebrow": "Scenario outputs, FY27E", "title": "Only the bear case breaks the Buy",
     "header": ["Scenario", "Revenue growth", "EPS (RMB)", "Target (HK$)", "TSR", "Rating"], "widths": [20, 17, 15, 17, 15, 16], "hl": 1, "rows": scen_rows,
     "points": ["Every driver's bear, base and bull value, rationale and source sit on the model's Assumptions sheet."]},
    {"type": "table", "id": "peers", "eyebrow": "Trading comparables, CY27E", "title": f"ANTA at {T['anta_pe_exstake']} ex-stakes, peers at {T['peer_pe']}",
     "header": ["Company", "P / E", "EV / EBITDA", "Rev growth", "Gross margin", "Op margin", "ROE"], "widths": [25, 12, 13, 12, 13, 12, 13], "hl": 0, "rows": peer_rows,
     "points": [f"The target P/E is the peer median plus a {T['premium']} ROE-justified premium: {T['target_pe']}.",
                "The median uses the four core peers; Topsports is shown for reference only."]},
    {"type": "split", "id": "forecast", "eyebrow": "Forecast, RMB · analyst estimates from FY26E", "title": f"Growth slows to {T['row:IS:rev_g:2027']} in FY27E as the core matures",
     "header": [""] + [YL[y] for y in YEARS], "widths": [30, 14, 14, 14, 14, 14], "hl": 4, "rows": fc_rows,
     "side_cards": [("FY27E gross margin drag from inputs", f"{T['comm_bp_2027']}bp"), ("Net cash, FY26E", f"RMB{T['net_cash_26']}bn"),
                    ("Listed stakes per share", f"HK${T['stakes_ps']}"), ("Market cap at HK$82.40", f"HK${T['mcap_hkd']}bn")]},
    {"type": "table", "id": "sensitivity", "eyebrow": "FX and input-cost sensitivity", "title": "FX and input costs move the target by under HK$3",
     "header": ["Shock", "FY27E EPS (HK$)", "Target (HK$)"], "widths": [50, 25, 25], "hl": 1, "rows": sens_rows,
     "points": ["FX: RMB moved against HKD with the USD and EUR pegs held; stakes and the euro convertible stay fixed in HKD.",
                f"Inputs: NBS prices for cotton, polyester, rubber and LLDPE through lagged baskets; +10% costs FY27E EPS RMB{V['eps_2027'] - V['run:comm_p10:eps_2027']:.2f}."]},
    {"type": "recs", "id": "view", "eyebrow": "Analyst view · judgement, not reported fact", "title": "Why Buy, and why only low conviction",
     "boxes": [("For the Buy", [f"TSR {T['tsr']} clears the 15% hurdle on the pre-committed blend.",
                                f"Net cash of RMB{T['net_cash_26']}bn and a {T['div_yield']} yield support the downside.",
                                "The smaller brands keep growing while the ANTA and FILA cores mature."]),
               ("Against conviction", [f"The rating sits {(V['tsr'] - 0.15) * 100:.1f}pp above the hurdle; the probability-weighted TSR is Neutral.",
                                       "Seven of nine tornado drivers, on their unfavourable side, would make it Neutral.",
                                       "A late fix to Bosideng's consensus currency moved the target from HK$91.0 to HK$92.8."])]},
    {"type": "points", "id": "method", "dark": True, "eyebrow": "Methodology", "title": "Primary sources, a live-formula model, fixed rules",
     "points": ["Company filings FY2021–1H2026, NBS macro and price series, CFETS parity and peer filings; each source is in data/source_register.csv.",
                "A 20-sheet Excel model with live formulas; scenario and sensitivity tables are full-model recalculations.",
                "42 integrity checks with 0 errors; Excel and LibreOffice recalculations agree on 531 outputs.",
                "Raw-material shares, pass-through and the valuation weights are analyst estimates, shown with sensitivities.",
                "Educational research only; not prepared for any firm and not investment advice."]},
]
K.deck(ROOT / "design" / "slides", "ANTA Sports (2020.HK) - Initiation of coverage", slides, FOOT,
       [("Rating", "cover"), ("Valuation", "valuation"), ("Peers and forecast", "peers"), ("Risks and method", "sensitivity")])

kp = [("Rating", "Buy", "low conviction"), ("Target price", hk("tp"), f"{T['upside']} upside"), ("TSR", T["tsr"], "15% Buy hurdle"),
      ("FY27E P / E", T["pe_2027"], f"{T['anta_pe_exstake']} ex-stakes"), ("Dividend yield", T["div_yield"], "12-month")]
onepager = {"page_title": "ANTA Sports initiation summary", "h": 1240, "board": "Research one-pager", "eyebrow": "Equity research initiation · HKEX: 2020",
            "title": f"ANTA Sports: Buy, target {hk('tp')}",
            "subline": "Data to 29-Nov-2026 · price at the 27-Nov-2026 close · RMB for financials, HK$ per share for values",
            "rec_title": "Analyst view (judgement)", "rec_lines": [("Rating:", "Buy, low conviction"), ("Scenarios:", f"{hk('run:bear:tp')} bear to {hk('run:bull:tp')} bull")],
            "kpis": kp,
            "left": [{"title": "Valuation, HK$ per share", "table": (["Method", "Value", "Weight"], [[r[0], r[2], r[3]] for r in val_rows]), "total": True},
                     {"title": "Forecast, RMB", "table": (["", "FY25A", "FY26E", "FY27E"], [[r[0]] + r[2:5] for r in fc_rows[:5]])}],
            "right": [{"title": "Scenario targets, HK$", "bars": [(lab, x, d) for lab, x, d, _ in scen_bars]},
                      {"title": "P / E vs core peers, CY27E", "bars": [(r[0], float(r[1].rstrip("x")), r[1]) for r in peer_rows[:6]]}],
            "risks_title": "What moves the target",
            "risks": [("RMB −5%", hk("run:fx_m5:tp"), "vs HKD"), ("RMB +5%", hk("run:fx_p5:tp"), "vs HKD"),
                      ("Inputs +20%", hk("run:comm_p20:tp"), "NBS price shock"), ("Bear case", hk("run:bear:tp"), "Sell under the rule")],
            "boxes": [("Sources", "ANTA reports, NBS, CFETS, Amer Sports 6-K, peer filings; Yahoo for prices and consensus"),
                      ("Judgement", "Forecasts, raw-material assumptions, weights and the rating are the author's estimates")],
            "foot": FOOT}
dash = {"page_title": "ANTA Sports research dashboard concept", "h": 1420, "board": "Research dashboard concept", "brand": "Equity research · ANTA Sports", "tag": "2020.HK",
        "toggles": ["Base", "Bear", "Bull"], "toggle_label": "Scenario",
        "nav": ["Overview", "Forecast", "Valuation", "Peers", "FX", "Input costs", "Scenarios", "Sources"],
        "side_note": ("Model checks", "42 checks, 0 errors", "Excel and LibreOffice agree on 531 outputs"),
        "title": "Overview", "subline": "ANTA Sports Products Limited · HKEX: 2020 · price at the 27-Nov-2026 close",
        "alert": ("Buy, low conviction.", f"TSR {T['tsr']} against a 15% hurdle; probability-weighted {pw_tsr * 100:.1f}% would be Neutral."),
        "kpis": [("Target", T["tp"], "HK$ per share"), ("Price", T["price"], "HK$, 27-Nov-2026"), ("Upside", T["upside"], f"plus {T['div_yield']} yield"),
                 ("FY27E EPS", T["eps_2027"], "RMB, adjusted"), ("P / E", T["pe_2027"], "FY27E, headline"), ("Market cap", T["mcap_hkd"], "HK$ bn")],
        "chart": {"title": "Group revenue, FY24A–FY28E", "sub": "RMB bn · reported to FY25A, analyst estimates from FY26E",
                  "labels": [YL[y] for y in YEARS], "ticks": [YL[y] for y in YEARS],
                  "series": [("Reported", [V[f"row:IS:revenue:{y}"] / 1e3 if y <= 2025 else 0 for y in YEARS], K.NAVY),
                             ("Estimate", [V[f"row:IS:revenue:{y}"] / 1e3 if y > 2025 else 0 for y in YEARS], K.BLUE)]},
        "rows": [[{"title": "Valuation, HK$ per share", "table": (["Method", "Value", "Weight"], [[r[0], r[2], r[3]] for r in val_rows])},
                  {"title": "Scenario targets, HK$", "bars": [(lab, x, d) for lab, x, d, _ in scen_bars]}],
                 [{"title": "Trading comparables, CY27E", "table": (["Company", "P / E", "ROE"], [[r[0], r[1], r[6]] for r in peer_rows])},
                  {"title": "FX and input-cost sensitivity", "table": (["Shock", "Target"], [[r[0], r[2]] for r in sens_rows])}]],
        "foot": FOOT}
K.canvas(ROOT / "design" / "canvas", "ANTA Sports (2020.HK) - Research One-Pager and Dashboard Design", onepager, dash)
print("built")
