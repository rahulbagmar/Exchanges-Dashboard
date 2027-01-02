"""Fetches NSE and BSE daily figures straight from the exchanges' APIs and merges them into data/*.csv.

Same sources and fields as fetch_nse_detail.js and fetch_bse.js (the browser scripts used on the PC).
Range: from the last day held minus 3 days (picks up late MF figures) to today after 6 PM India time, else yesterday.
Days already held are replaced. Each exchange is tried on its own: if one refuses (NSE often blocks
requests from cloud servers), its files are left as they are and the log says so. Always exits 0 so the
site is rebuilt from whatever data is there. Usage: python scripts/fetch_daily.py [FROM TO]
MCX (mcx()) is not fetched here: MCX's firewall refuses GitHub's servers (403 Access Denied, tested 22 Dec 2026),
so the PC job (pc/daily_pc.py) calls mcx() instead.
"""
import csv, datetime as dt, os, sys, time
import requests

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data")
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/131.0.0.0 Safari/537.36")
M = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
SPEC = {
    "nse_eq.csv": ["date", "cash", "sf", "if", "son", "ion", "sop", "iop", "cf", "con", "cop"],
    "nse_com.csv": ["date", "fut", "opt_notional", "opt_prem"],
    "nse_mf.csv": ["date", "sub_orders", "sub_amt", "red_orders", "red_amt", "tot_orders"],
    "bse_fy27.csv": ["date", "stock_fut", "index_fut", "stock_opt_notional", "index_opt_notional", "index_opt_prem",
                     "cash_375", "cash_275", "cash_10000", "cash_100000", "mf_orders"],
}


def merge(name, new):
    path = os.path.join(DATA, name)
    with open(path, encoding="utf-8") as fh:
        old = {r["date"]: r for r in csv.DictReader(fh)}
    for r in new:
        old[r["date"]] = {c: ("" if r.get(c) is None else r.get(c)) for c in SPEC[name]}
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(SPEC[name])
        for k in sorted(old):
            w.writerow([old[k].get(c, "") for c in SPEC[name]])
    print(f"  {name}: {len(new)} day(s) merged, last {max(old)}")


def months(a, b):
    y, m = a.year, a.month
    while (y, m) <= (b.year, b.month):
        yield y, m
        m += 1
        if m > 12:
            y, m = y + 1, 1


def get(s, url, tries=3):
    for t in range(tries):
        try:
            r = s.get(url, timeout=30)
            if r.ok:
                return r.json()
            err = f"HTTP {r.status_code}"
        except Exception as e:                       # noqa: BLE001 - logged and retried
            err = str(e)[:120]
        time.sleep(2 + t * 2)
    raise RuntimeError(f"{err} for {url}")


def nse(a, b):
    s = requests.Session()
    s.headers.update({"User-Agent": UA, "Accept": "application/json, text/plain, */*", "Accept-Language": "en-US,en;q=0.9",
                      "Referer": "https://www.nseindia.com/historical/MFSS-trade-statistics-data"})
    s.get("https://www.nseindia.com/", timeout=30)
    s.get("https://www.nseindia.com/historical/MFSS-trade-statistics-data", timeout=30)
    api = "https://www.nseindia.com/api/historicalOR"
    iso = lambda x: (lambda d, m, y: f"{y}-{M.index(m) + 1:02d}-{int(d):02d}")(*x.split("-"))
    data = lambda j: j.get("data", j) if isinstance(j, dict) else j
    D = {}
    row = lambda k: D.setdefault(k, {"date": k})
    for y, m in months(a, b):
        mon = M[m - 1]
        for x in data(get(s, f"{api}/fo/tbg/daily?month={mon}&year={y}")):
            d = x["data"]
            if d.get("type") != "daily": continue
            r = row(iso(d["date"]))
            r.update(sf=d.get("Stock_Futures_VAL") or 0, **{"if": d.get("Index_Futures_VAL") or 0}, son=d.get("Stock_Options_VAL") or 0,
                     ion=d.get("Index_Options_VAL") or 0, sop=d.get("Stock_Options_PREM_VAL") or 0, iop=d.get("Index_Options_PREM_VAL") or 0)
        for x in data(get(s, f"{api}/cm/tbg/daily?month={mon}&year={str(y)[2:]}")):
            d = x["data"]
            if d.get("TYPE") != "daily": continue
            row(iso(d["F_TIMESTAMP"]))["cash"] = d.get("CDT_TRADES_VALUES")
        for x in data(get(s, f"{api}/cd/tbg/daily?month={mon}&year={y}")):
            d = x["data"]
            if d.get("type") != "daily": continue
            row(iso(d["date"])).update(cf=d.get("FUTCUR_REVISED_CD_TOT_TRADED_VAL") or 0,
                                       con=d.get("OPTCUR_REVISED_CD_TOT_TRADED_VAL") or 0, cop=d.get("OPTCUR_CD_PREM") or 0)
        for x in data(get(s, f"{api}/comder/tbg/daily?month={mon}&year={y}")):
            d = x["data"]
            if d.get("type") != "daily": continue
            row(iso(d["date"])).update(com_fut=d.get("FUT_COM_TOT_TRADED_VAL") or 0, com_optnot=d.get("OPT_COM_TOT_TRADED_VAL") or 0,
                                       com_optprem=d.get("OPT_COM_PREM") or 0)
        print(f"  NSE {mon} {y}: ok")
    days = [D[k] for k in sorted(D) if a.isoformat() <= k <= b.isoformat()]
    eq = [r for r in days if r.get("iop") is not None and r.get("cash") is not None]
    com = [{"date": r["date"], "fut": r["com_fut"], "opt_notional": r["com_optnot"], "opt_prem": r["com_optprem"]} for r in days if "com_fut" in r]
    for name, part in [("nse_eq.csv", eq), ("nse_com.csv", com)]:
        if part:
            merge(name, part)
    # Mutual fund figures come from a separate NSE page. If it is down, the days above are still saved,
    # and the next run starts again from the last mutual fund day held, so nothing is skipped.
    with open(os.path.join(DATA, "nse_mf.csv"), encoding="utf-8") as fh:
        held = dt.date.fromisoformat(max(r["date"] for r in csv.DictReader(fh)))
    a = min(a, held)
    mf = {}
    try:
        for y, m in months(a, b):
            first = max(a, dt.date(y, m, 1))
            last = min(b, (dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)))
            for d in data(get(s, f"{api}/mfssTradeStatisticsData?from={first:%d-%m-%Y}&to={last:%d-%m-%Y}")):
                k = iso(d["MF_DATE"])
                if d.get("MF_NOS_OF_SUB_ORDER") is not None and a.isoformat() <= k <= b.isoformat():
                    mf[k] = {"date": k, "sub_orders": d.get("MF_NOS_OF_SUB_ORDER"), "sub_amt": d.get("MF_TOT_SUB_AMT"),
                             "red_orders": d.get("MF_NOS_OF_RED_ORDER"), "red_amt": d.get("MF_TOT_RED_AMT"),
                             "tot_orders": d.get("MF_TOT_ORDER")}
    except Exception as e:                           # noqa: BLE001 - keep the other NSE figures
        print(f"!! NSE mutual fund fetch failed, keeping existing mutual fund data: {e}")
    if mf:
        merge("nse_mf.csv", [mf[k] for k in sorted(mf)])


def bse(a, b):
    s = requests.Session()
    s.headers.update({"User-Agent": UA, "Accept": "application/json, text/plain, */*",
                      "Referer": "https://www.bseindia.com/", "Origin": "https://www.bseindia.com"})
    api = "https://api.bseindia.com/BseIndiaAPI/api"
    def n(x):
        try:
            return float(x or 0)
        except (TypeError, ValueError):
            return 0.0
    D = {}
    row = lambda k: D.setdefault(k, {})
    groups = {"cash_375": ["A", "B", "E", "F", "G", "T", "FC", "GC", "W", "NS", "NT"], "cash_275": ["M", "MT", "MS", "TS", "IF", "IT", "R"],
              "cash_10000": ["X", "XT", "Z"], "cash_100000": ["P", "ZP"]}
    for y, m in months(a, b):
        j = get(s, f"{api}/monthdisplay/w?year={y}&month={m}")
        for d in j["Table"]:
            o = row(d["Date"][:10])
            for k, ks in groups.items():
                o[k] = sum(n(d.get(c)) for c in ks)
            o["eq"] = True
        print(f"  BSE equity {y}-{m}: {len(j['Table'])} day(s)")
    MON = {v: f"{i + 1:02d}" for i, v in enumerate(M)}
    for pt in ["SF;", "IF;", "SO;C", "SO;P", "IO;C", "IO;P"]:
        j = get(s, f"{api}/Mkt_Deri_ArchiveSum_SearchProduct_beta/w?dttime={a:%d/%m/%Y}&dttimeTo={b:%d/%m/%Y}&product_type={pt}")
        for r in j["table"]:
            dd, mm, yy = r["dt_tm"].split(" ")[:3]
            o, k = row(f"{yy}-{MON[mm]}-{int(dd):02d}"), pt[:2]
            add = lambda key, v: o.__setitem__(key, o.get(key, 0) + n(v))
            if k == "SF": add("stock_fut", r.get("turnover"))
            if k == "IF": add("index_fut", r.get("turnover"))
            if k == "SO": add("stock_opt_notional", r.get("NotionalTurnover"))
            if k == "IO":
                add("index_opt_notional", r.get("NotionalTurnover")); add("index_opt_prem", r.get("PremTurnover"))
    j = get(s, f"{api}/MfMarketTurnOver_Bata/w?fromdate={a:%Y/%m/%d}&todate={b:%Y/%m/%d}")
    for r in j["Table"]:
        row(r["Date"][:10])["mf_orders"] = r.get("Total_order")
    r2 = lambda x: round(x or 0, 2)
    keep = [k for k in sorted(D) if a.isoformat() <= k <= b.isoformat() and D[k].get("eq") and (D[k].get("cash_375") or 0) > 0]
    out = [{"date": k, **{c: r2(D[k].get(c)) for c in SPEC["bse_fy27.csv"][1:-1]}, "mf_orders": D[k].get("mf_orders") or 0} for k in keep]
    if out:
        merge("bse_fy27.csv", out)
    else:
        print("  BSE: no new published days")


MCX_COLS = ["date", "instrument", "segment", "commodity", "contracts", "quantity", "total_value_lakhs", "premium_lakhs"]


def mcx(a, b):
    """MCX day-wise detail (same request as fetch_new_days.js in Rahul's MCX folder), merged into data/mcx_detail.csv.
    One row per date, instrument, segment and commodity, values in Rs lakhs. Only OPTFUT may carry a premium."""
    s = requests.Session()
    s.headers.update({"User-Agent": UA, "Accept": "application/json, text/javascript, */*; q=0.01", "Accept-Language": "en-US,en;q=0.9",
                      "X-Requested-With": "XMLHttpRequest", "Referer": "https://www.mcxindia.com/market-data/historical-data"})
    s.get("https://www.mcxindia.com/market-data/historical-data", timeout=30)
    num = lambda v: 0.0 if v in (None, "", "-") else float(str(v).replace(",", ""))
    new = []
    for y, m in months(a, b):
        first, last = max(a, dt.date(y, m, 1)), min(b, dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1))
        q = (f"GroupBy=D&Segment=ALL&CommodityHead=ALL&Commodity=ALL&Startdate={first:%m/%d/%Y}&EndDate={last:%m/%d/%Y}"
             "&InstrumentName=ALL")
        rows = get(s, f"https://www.mcxindia.com/GetHistoricalDataDetails?{q}")["Data"]["Data"] or []
        for x in rows:
            prem = x.get("PremiumTurnover")
            prem = "" if x.get("Instrumentname") != "OPTFUT" or prem in (None, "", "-") else num(prem)
            new.append([dt.datetime.strptime(x["Date"].strip(), "%d %b %Y").date().isoformat(), x["Instrumentname"], x["Segment"],
                        x["Commodity"], int(num(x.get("TradedContract"))), num(x.get("Quantity")), num(x.get("TotalValue")), prem])
        print(f"  MCX {M[m - 1]} {y}: {len(rows)} row(s)")
    if not new:
        print("  MCX: no new published days")
        return
    path = os.path.join(DATA, "mcx_detail.csv")
    days = {r[0] for r in new}
    with open(path, encoding="utf-8") as fh:
        old = [r for r in csv.reader(fh)][1:]
    out = sorted([r for r in old if r[0] not in days] + [[str(v) for v in r] for r in new], key=lambda r: (r[0], r[1], r[2], r[3]))
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(MCX_COLS); w.writerows(out)
    print(f"  mcx_detail.csv: {len(days)} day(s) merged, last {out[-1][0]}")


def main(argv):
    today = dt.datetime.now(dt.timezone(dt.timedelta(hours=5, minutes=30))).date()
    with open(os.path.join(DATA, "nse_eq.csv"), encoding="utf-8") as fh:
        last = max(r["date"] for r in csv.DictReader(fh))
    a = dt.date.fromisoformat(argv[0]) if argv else dt.date.fromisoformat(last) - dt.timedelta(days=3)
    now = dt.datetime.now(dt.timezone(dt.timedelta(hours=5, minutes=30)))
    # after 6 PM India time the day's figures are out, so include today; before that, up to yesterday
    b = dt.date.fromisoformat(argv[1]) if len(argv) > 1 else (today if now.hour >= 18 else today - dt.timedelta(days=1))
    print(f"Fetching {a} to {b}")
    for name, fn in [("NSE", nse), ("BSE", bse)]:
        try:
            fn(a, b)
        except Exception as e:                       # noqa: BLE001 - one exchange failing must not stop the other
            print(f"!! {name} fetch failed, keeping existing {name} data: {e}")


if __name__ == "__main__":
    main(sys.argv[1:3])
