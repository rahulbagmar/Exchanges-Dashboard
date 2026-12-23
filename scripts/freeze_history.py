"""One-off: freezes the parts of the workbooks the website needs, so the daily build runs on CSVs alone.

Reads the NSE workbook aa.xlsx with nse_excel_v2.read_fy (same rates and rate periods as the workbook) and writes
  data/nse_hist.csv  FY22-FY26 per-day NSE revenue (Rs cr) and activity, exactly as build_combined.py computed it
  data/nseix.csv     FY27 NSE IX days (contracts, US$ mn) with the USD/INR used
  config/rates.json  NSE FY27 rates (updates the "nse" block; the "bse" block is kept)
Usage: python -I scripts/freeze_history.py <path to aa.xlsx> <folder holding nse_excel_v2.py>
Run again only if the older-year sheets of aa.xlsx change.
"""
import csv, json, os, sys
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def main(xl, backend):
    sys.path.insert(0, backend)
    import nse_excel_v2 as nx
    wb = openpyxl.load_workbook(xl)
    hist = {}
    for fy, suf in nx.FYS:
        day, periods, mfp, _, _ = nx.read_fy(wb, fy, suf)
        if fy == "FY27":
            p27, mfp27 = periods[-1], mfp
            with open(os.path.join(ROOT, "data", "nseix.csv"), "w", newline="", encoding="utf-8") as fh:
                w = csv.writer(fh); w.writerow(["date", "contracts", "fut_usdmn", "prem_usdmn", "usdinr"])
                for d in sorted(day):
                    x = day[d]
                    if x.get("ix_fx"):
                        w.writerow([d.date().isoformat(), x.get("ix_contracts") or 0, x["ix_fut_usd"], x["ix_prem_usd"], x["ix_fx"]])
            continue
        mrate = {}
        for q in mfp:
            orders = sum(x.get("mf_sub") or 0 for d, x in day.items() if q["from"] <= d <= q["to"])
            mrate[id(q)] = q["rate"] if q["rate"] is not None else q["rev_cr"] * 1e7 / orders
        for d, x in day.items():
            p = ([q for q in periods if q["from"] <= d] or [periods[0]])[-1]
            m = ([q for q in mfp if q["from"] <= d] or [mfp[0]])[-1]
            g = lambda k: x.get(k) or 0
            fx = g("ix_fx")
            r = [g("cash") * p["cash"] * 2, (g("sf") + g("if")) * p["fut"] * 2, (g("sop") + g("iop")) * p["opt"] * 2,
                 g("ix_fut_usd") * fx / 10 * p["ixf"] * 2 + g("ix_prem_usd") * fx / 10 * p["ixo"],
                 g("cf") * p["curf"] * 2 + g("cop") * p["curo"] * 2, g("com_fut") * p["comf"] * 2 + g("com_optprem") * p["como"] * 2,
                 g("mf_sub") * mrate[id(m)]]
            hist[d.date()] = [v / 1e7 for v in r] + [g("cash"), g("sf") + g("if"), g("son") + g("ion"), g("sop") + g("iop"), g("mf_sub"),
                                                     1 if g("cash") > 0 or g("sf") + g("if") > 0 else 0]
    cols = ["date", "rev_cash", "rev_fut", "rev_opt", "rev_nseix", "rev_currency", "rev_commodity", "rev_mf",
            "cash", "fut", "opt_notional", "opt_prem", "mf_orders", "equity_day"]
    with open(os.path.join(ROOT, "data", "nse_hist.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(cols)
        for d in sorted(hist):
            w.writerow([d.isoformat()] + [round(v, 8) for v in hist[d]])
    path = os.path.join(ROOT, "config", "rates.json")
    cfg = json.load(open(path, encoding="utf-8")) if os.path.exists(path) else {}
    cfg["nse"] = {k: p27[k] for k in ["cash", "fut", "opt", "ixf", "ixo", "curf", "curo", "comf", "como"]} | {"mf": mfp27[-1]["rate"]}
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(cfg, fh, indent=2)
    print(f"nse_hist.csv: {len(hist)} days to {max(hist)}; nseix.csv and rates.json written")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
