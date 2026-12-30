"""Builds site/index.html: the BSE + NSE revenue tracker (one self-contained page, data included).

Runs on the CSVs in data/ and the rates in config/rates.json alone, so it works on GitHub Actions.
  NSE FY19-FY21: data/nse_reported.csv, NSE's reported yearly transaction charges only (it gave no split by line)
  NSE FY22-FY26: data/nse_hist.csv (frozen from aa.xlsx by freeze_history.py); no NSE IX figures for FY22
  NSE FY27:      data/nse_eq.csv, nse_com.csv, nse_mf.csv, nseix.csv at the FY27 rates; MF = subscription
                 orders x the rate per subscription order in config/rates.json, as in aa.xlsx
  BSE FY19-FY22: data/bse_hist_fy19.csv (rates worked back from BSE's reported revenue; F&O charges were waived, so nil)
  BSE FY23-FY26: data/bse_hist.csv (the BSE workbook's own results)
  BSE FY27:      data/bse_fy27.csv at the rates in config/rates.json, each day at the rates in force on it
                 ("changes" lists revisions by effective date); StAR MF rate per order from
                 data/bse_mf_reported.csv, and cash scaled to BSE's reported normal-rate and special-rate cash revenue
                 from data/bse_cash_reported.csv (a quarter not yet reported carries the previous quarter's)
  MCX (from 2 Jan 2023): data/mcx_detail.csv at the flat rates in config/rates.json: futures (FUTCOM + FUTIDX) on
                 turnover, options (OPTFUT) on premium. MCX publishes daily option premium only from 2 Sep 2024, so
                 options revenue, notional and premium are left at 0 before that.
Usage: python scripts/build_site.py
"""
import csv, datetime as dt, json, os
from collections import defaultdict

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data")
FY27 = dt.date(2026, 4, 1)
EPOCH = dt.date(1970, 1, 1)
QUARTERS = [("Q1 FY27", "2026-04-01", "2026-06-30"), ("Q2 FY27", "2026-07-01", "2026-09-30"),
            ("Q3 FY27", "2026-10-01", "2026-12-31"), ("Q4 FY27", "2027-01-01", "2027-03-31")]
IST = dt.timezone(dt.timedelta(hours=5, minutes=30))


def f(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def rows(name):
    with open(os.path.join(DATA, name), encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def reported(name, col):
    return {r["quarter"]: f(r[col]) for r in rows(name) if r[col].strip()}


def nse(rates):
    p = rates["nse"]
    out = {dt.date.fromisoformat(r["date"]): [f(r[k]) for k in list(r)[1:]] for r in rows("nse_hist.csv")}
    D = defaultdict(dict)
    for r in rows("nse_eq.csv"):
        D[r["date"]].update({k: f(r[k]) for k in ["cash", "sf", "if", "son", "ion", "sop", "iop", "cf", "con", "cop"]})
    for r in rows("nse_com.csv"):
        D[r["date"]].update({"com_fut": f(r["fut"]), "com_optprem": f(r["opt_prem"])})
    for r in rows("nse_mf.csv"):
        D[r["date"]].update({"mf_sub": f(r["sub_orders"])})
    eq_last = max(r["date"] for r in rows("nse_eq.csv"))
    for r in rows("nseix.csv"):
        if r["date"] <= eq_last:
            D[r["date"]].update({"ix_fut_usd": f(r["fut_usdmn"]), "ix_prem_usd": f(r["prem_usdmn"]), "ix_fx": f(r["usdinr"])})
    # A day with no NSE IX figures yet (they come from the PC run) uses the average of the last 20 NSE IX days
    ix = sorted(r["date"] for r in rows("nseix.csv"))[-20:]
    ix_avg = {k: sum(D[d].get(k, 0) for d in ix) / len(ix) for k in ("ix_fut_usd", "ix_prem_usd", "ix_fx")} if ix else {}
    ix_est = 0
    for d, x in D.items():
        if "2026-04-01" <= d <= eq_last and "ix_fx" not in x and x.get("cash") and ix_avg:
            x.update(ix_avg); ix_est += 1
    for d, x in D.items():
        if not ("2026-04-01" <= d <= eq_last):
            continue
        g = lambda k: x.get(k) or 0
        fx = g("ix_fx")
        rev = [g("cash") * p["cash"] * 2, (g("sf") + g("if")) * p["fut"] * 2, (g("sop") + g("iop")) * p["opt"] * 2,
               g("ix_fut_usd") * fx / 10 * p["ixf"] * 2 + g("ix_prem_usd") * fx / 10 * p["ixo"],
               g("cf") * p["curf"] * 2 + g("cop") * p["curo"] * 2, g("com_fut") * p["comf"] * 2 + g("com_optprem") * p["como"] * 2,
               g("mf_sub") * p["mf"]]
        out[dt.date.fromisoformat(d)] = [v / 1e7 for v in rev] + [g("cash"), g("sf") + g("if"), g("son") + g("ion"),
                                                                  g("sop") + g("iop"), g("mf_sub"), 1 if g("cash") > 0 else 0]
    if ix_est:
        print(f"NSE IX: {ix_est} day(s) estimated from the 20-day average")
    return out, dt.date.fromisoformat(eq_last)


def bse_rates_on(b, day):
    """(cash rates by bucket, options rate) in force on an ISO date: the base rates plus every change effective by then."""
    cash, opt = dict(b["cash_per_cr"]), b["opt_per_cr_prem"]
    for c in sorted(b.get("changes", []), key=lambda c: c["from"]):
        if c["from"] <= day:
            cash.update(c.get("cash_per_cr", {}))
            opt = c.get("opt_per_cr_prem", opt)
    return cash, opt


def bse(rates):
    b = rates["bse"]
    out = {}
    hist = rows("bse_hist.csv")
    for r in rows("bse_hist_fy19.csv") + hist:
        out[dt.date.fromisoformat(r["date"])] = [f(r["rev_cash"]) / 1e7, f(r["rev_opt"]) / 1e7, f(r["rev_mf"]) / 1e7,
                                                f(r["cash"]), f(r["fut"]), f(r["opt_notional"]), f(r["opt_prem"]), f(r["mf_orders"])]
    q4 = [r for r in hist if "2026-01-01" <= r["date"] <= "2026-03-31"]
    rate = sum(f(r["rev_mf"]) for r in q4) / sum(f(r["mf_orders"]) for r in q4)   # Q4 FY26 StAR MF rate (Rs/order)
    q4fy26 = rate
    data = rows("bse_fy27.csv")
    rep = reported("bse_mf_reported.csv", "revenue_mn")
    qrate, qcash = [], []
    normal, special = ("cash_375", "cash_275"), ("cash_10000", "cash_100000")
    rep_n, rep_s = reported("bse_cash_reported.csv", "normal_mn"), reported("bse_cash_reported.csv", "special_mn")
    kn = ks = 1.0        # reported cash revenue / revenue at the published rates
    for q, a, z in QUARTERS:
        pub = lambda ks_: sum(f(r[k]) * bse_rates_on(b, r["date"])[0][k] for r in data if a <= r["date"] <= z for k in ks_) * b["sides"] / 1e6
        if q in rep_n and pub(normal):
            kn = rep_n[q] / pub(normal)
        if q in rep_s and pub(special):
            ks = rep_s[q] / pub(special)
        qcash.append((a, z, kn, ks))
        orders = sum(f(r["mf_orders"]) for r in data if a <= r["date"] <= z)
        if q in rep and orders:
            rate = rep[q] * 1e6 / orders
        qrate.append((a, z, rate))
    sides = b["sides"]
    for r in data:
        cr, optr = bse_rates_on(b, r["date"])
        mr = [q[2] for q in qrate if q[0] <= r["date"] <= q[1]][0]
        kn, ks = [q[2:] for q in qcash if q[0] <= r["date"] <= q[1]][0]
        cash = sum(f(r[k]) * v * (kn if k in normal else ks) for k, v in cr.items()) * sides
        out[dt.date.fromisoformat(r["date"])] = [cash / 1e7, f(r["index_opt_prem"]) * optr * sides / 1e7, f(r["mf_orders"]) * mr / 1e7,
                                                sum(f(r[k]) for k in cr), f(r["stock_fut"]) + f(r["index_fut"]),
                                                f(r["stock_opt_notional"]) + f(r["index_opt_notional"]), f(r["index_opt_prem"]), f(r["mf_orders"])]
    last = max(r["date"] for r in data)
    cr, optr = bse_rates_on(b, last)
    nxt = [{"from": c["from"], "cash": list(bse_rates_on(b, c["from"])[0].values()), "opt": bse_rates_on(b, c["from"])[1]}
           for c in b.get("changes", []) if c["from"] > last]
    brates = {"cash": list(cr.values()), "opt": optr, "next": nxt, "mf": [round(q[2], 4) for q in qrate], "q4fy26": round(q4fy26, 4)}
    return out, max(out), brates


# MCX commodity families, as in Rahul's "MCX quarterly commodity wise" workbook (sheet Summary 2). Every other
# commodity (base metals, agri, indices, SILVER100, ELECDMBL, ...) goes in "Base metals & others", so the families
# add up to MCX's total.
MCX_FAMILIES = [("Crude", ["CRUDEOIL", "CRUDEOILM"]), ("Gold", ["GOLD", "GOLDGUINEA", "GOLDM", "GOLDPETAL", "GOLDTEN"]),
                ("Silver", ["SILVER", "SILVERM", "SILVERMIC"]), ("Natural gas", ["NATGASMINI", "NATURALGAS"]),
                ("Base metals & others", [])]
MCX_FAM = {c: i for i, (_, cs) in enumerate(MCX_FAMILIES) for c in cs}
# contracts traded (futures + options) for the main commodities on the MCX screen (Rahul's list, 30 Dec 2026)
MCX_CONTRACTS = [("Crude oil", "CRUDEOIL"), ("Crude oil mini", "CRUDEOILM"), ("Gold", "GOLD"), ("Gold mini", "GOLDM"),
                 ("Silver", "SILVER"), ("Silver mini", "SILVERM"), ("Natural gas", "NATURALGAS")]
MCX_CON = {c: i for i, (_, c) in enumerate(MCX_CONTRACTS)}


def mcx(rates):
    m = rates["mcx"]
    rf, ro = m["fut"] * m["sides"] / 1e7, m["opt"] * m["sides"] / 1e7    # Rs cr of revenue per Rs cr traded
    nf = len(MCX_FAMILIES)
    nc = len(MCX_CONTRACTS)
    # futures turnover, options notional, options premium (Rs cr), lots, revenue by family (Rs cr), then contracts of
    # the main commodities (futures + options)
    D = defaultdict(lambda: [0.0] * (4 + nf + nc))
    for r in rows("mcx_detail.csv"):
        x, ins = D[r["date"]], r["instrument"]
        fam = 4 + MCX_FAM.get(r["commodity"], nf - 1)
        if ins in ("FUTCOM", "FUTIDX"):
            x[0] += f(r["total_value_lakhs"]) / 100
            x[fam] += f(r["total_value_lakhs"]) / 100 * rf
        elif ins == "OPTFUT" and r["date"] >= m["opt_start"]:
            x[1] += f(r["total_value_lakhs"]) / 100
            x[2] += f(r["premium_lakhs"]) / 100
            x[fam] += f(r["premium_lakhs"]) / 100 * ro
        x[3] += f(r["contracts"])
        if r["commodity"] in MCX_CON and ins in ("FUTCOM", "OPTFUT"):
            x[4 + nf + MCX_CON[r["commodity"]]] += f(r["contracts"])
    out = {}
    for d, (fut, optn, prem, lots, *rest) in D.items():
        if not lots:
            continue
        # columns as for BSE's activity: options rev, futures rev, (no cash), futures, options notional, premium, (no MF),
        # then revenue by commodity family (MCX_FAMILIES order), then contracts (MCX_CONTRACTS order)
        out[dt.date.fromisoformat(d)] = [prem * ro, fut * rf, 0.0, fut, optn, prem, 0.0] + rest
    return out, max(out)


def main():
    rates = json.load(open(os.path.join(ROOT, "config", "rates.json"), encoding="utf-8"))
    n, n_last = nse(rates)
    b, b_last, brates = bse(rates)
    m, m_last = mcx(rates)
    pack = lambda D: [[(d - EPOCH).days] + [round(v, 6) for v in D[d]] for d in sorted(D)]
    data = {"first": "2022-04-01", "bse_first": "2018-04-01", "nse_first": "2021-04-01",
            "nse_reported": {r["fy"]: f(r["total_cr"]) for r in rows("nse_reported.csv")},
            # NSE trading days with no cash turnover on NSE's site: shown as a dash, not as zero
            "nse_nocash": [(d - EPOCH).days for d, v in sorted(n.items()) if v[12] and not v[7]],
            "nse_asof": n_last.isoformat(), "bse_asof": b_last.isoformat(),
            "nse": pack(n), "bse": pack(b), "mcx": pack(m), "mcx_asof": m_last.isoformat(),
            "mcx_rates": {k: rates["mcx"][k] for k in ["fut", "opt", "sides", "opt_start"]},
            "mcx_families": [n for n, _ in MCX_FAMILIES], "mcx_contracts": [n for n, _ in MCX_CONTRACTS],
            "nse_rates27": {k: rates["nse"][k] for k in ["cash", "fut", "opt", "ixf", "ixo", "curf", "curo", "comf", "como", "mf"]},
            "bse_rates": brates, "built": dt.datetime.now(IST).strftime("%d %b %Y %H:%M IST")}
    blob = json.dumps(data, separators=(",", ":"))
    os.makedirs(os.path.join(ROOT, "site", "public"), exist_ok=True)
    # main page = site/template.html (index.html); preview.html is site/preview_template.html when there is one (changes
    # under review), otherwise the main page so old links still work; the previous layout stays as classic.html
    html = open(os.path.join(ROOT, "site", "template.html"), encoding="utf-8").read().replace("/*DATA*/null", blob)
    prev = os.path.join(ROOT, "site", "preview_template.html")
    for name, page in [("index.html", html),
                       ("preview.html", open(prev, encoding="utf-8").read().replace("/*DATA*/null", blob) if os.path.exists(prev) else html)]:
        with open(os.path.join(ROOT, "site", "public", name), "w", encoding="utf-8") as fh:
            fh.write(page)
    old = os.path.join(ROOT, "site", "template_classic.html")
    if os.path.exists(old):
        with open(os.path.join(ROOT, "site", "public", "classic.html"), "w", encoding="utf-8") as fh:
            fh.write(open(old, encoding="utf-8").read().replace("/*DATA*/null", blob))
    fy = lambda D, k, a, z: sum(sum(v[:k]) for d, v in D.items() if a <= d <= z)
    print("check NSE FY27 to date Rs cr", round(fy(n, 7, FY27, n_last), 2), "| BSE FY27 to date Rs cr", round(fy(b, 3, FY27, b_last), 2),
          "| NSE FY26", round(fy(n, 7, dt.date(2025, 4, 1), dt.date(2026, 3, 31)), 2),
          "| BSE FY26", round(fy(b, 3, dt.date(2025, 4, 1), dt.date(2026, 3, 31)), 2))
    print("check NSE", " | ".join(f"FY{y % 100} {fy(n, 7, dt.date(y - 1, 4, 1), dt.date(y, 3, 31)):.2f}" for y in range(2022, 2027)))
    print("check BSE", " | ".join(f"FY{y % 100} {fy(b, 3, dt.date(y - 1, 4, 1), dt.date(y, 3, 31)):.2f}" for y in range(2019, 2027)))
    print("check MCX FY27 to date Rs cr", round(fy(m, 2, FY27, m_last), 2), "| MCX FY26", round(fy(m, 2, dt.date(2025, 4, 1), dt.date(2026, 3, 31)), 2))
    gap = max(abs(sum(v[:2]) - sum(v[7:7 + len(MCX_FAMILIES)])) for v in m.values())
    if gap > 1e-6:
        print(f"!! MCX families do not add up to the MCX total (largest daily gap Rs {gap:.6f} cr)")
    print(f"Dashboard built: NSE to {n_last}, BSE to {b_last}, MCX to {m_last} ({len(html)//1024} KB)")


if __name__ == "__main__":
    main()
