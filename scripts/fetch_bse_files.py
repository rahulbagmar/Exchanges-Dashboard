"""Adds missing BSE days to data/bse_fy27.csv from the daily bhavcopy files BSE publishes on www.bseindia.com.

For when no PC browser is available: api.bseindia.com refuses cloud servers, these public files do not.
- Cash: turnover (TtlTrfVal) by scrip group, summed into the same buckets as fetch_daily.bse().
- Futures and options: TtlTrfVal; index option premium = TtlTrfVal - strike x quantity.
- StAR MF orders are not in these files, so mf_orders is left blank until fetch_daily.bse() reads that day.
The files are read with plain curl under its own name; www.bseindia.com refuses Python's requests library. If BSE
refuses curl as well, the run stops and says so: don't disguise the request to get past it.
Days already held are never changed: they are only compared, and nothing is written if one differs by more than
TOL (Rs cr). BSE's own daily summary differs from the files by a few hundredths because it adds rounded figures.
Usage: python scripts/fetch_bse_files.py [TO]   (from 3 days before the last day held to TO, default yesterday)
"""
import csv, datetime as dt, io, os, subprocess, sys
from decimal import Decimal

from fetch_daily import DATA, SPEC, merge

BASE = "https://www.bseindia.com/download/"
FILES = {"CM": "BhavCopy/Equity/BhavCopy_BSE_CM_0_0_0_{:%Y%m%d}_F_0000.CSV",
         "FO": "Bhavcopy/Derivative/BhavCopy_BSE_FO_0_0_0_{:%Y%m%d}_F_0000.CSV"}
GROUPS = {"cash_375": "A B E F G T FC GC W NS NT", "cash_275": "M MT MS TS IF IT R",
          "cash_10000": "X XT Z", "cash_100000": "P ZP"}
BUCKET = {g: k for k, gs in GROUPS.items() for g in gs.split()}
KIND = {"STF": "stock_fut", "IDF": "index_fut", "STO": "stock_opt_notional", "IDO": "index_opt_notional"}
TOL = 0.1


def read(day, seg):
    """Rows of one day's file, or None when BSE has no file for that day (weekend, holiday, not out yet)."""
    p = subprocess.run(["curl", "-sS", "--max-time", "60", "-w", "\n%{http_code}", BASE + FILES[seg].format(day)],
                       capture_output=True, text=True, encoding="utf-8", check=True)
    text, _, status = p.stdout.rpartition("\n")
    if status == "404" or (status == "200" and text.lstrip().lower().startswith("<!doctype html")):   # BSE's own page: no file
        return None
    if status != "200" or not text.startswith("TradDt,"):
        raise SystemExit(f"!! BSE refused or changed the {seg} file for {day} (HTTP {status}), nothing written")
    rows = list(csv.DictReader(io.StringIO(text)))
    if not rows or any(x["TradDt"] != day.isoformat() for x in rows):
        raise RuntimeError(f"{seg} file for {day} is empty or holds another date")
    return rows


def day_row(day):
    cm, fo = read(day, "CM"), read(day, "FO")
    if cm is None and fo is None:
        return None
    if cm is None or fo is None:
        raise RuntimeError(f"{day}: only one of the cash and derivatives files is out")
    o = {k: Decimal(0) for k in SPEC["bse_fy27.csv"][1:-1]}
    for r in cm:
        g = r["SctySrs"].strip()
        if g not in BUCKET:
            if Decimal(r["TtlTrfVal"] or 0):
                print(f"  note: {day} group {g!r} is in no cash bucket, left out as in fetch_daily.bse()")
            continue
        o[BUCKET[g]] += Decimal(r["TtlTrfVal"] or 0)
    for r in fo:
        v = Decimal(r["TtlTrfVal"] or 0)
        o[KIND[r["FinInstrmTp"]]] += v
        if r["FinInstrmTp"] == "IDO":
            o["index_opt_prem"] += v - Decimal(r["StrkPric"]) * Decimal(r["TtlTradgVol"])
    return {"date": day.isoformat(), **{k: float(round(v / 10**7, 2)) for k, v in o.items()}, "mf_orders": ""}


def main(argv):
    with open(os.path.join(DATA, "bse_fy27.csv"), encoding="utf-8") as fh:
        held = {r["date"]: r for r in csv.DictReader(fh)}
    ist = dt.datetime.now(dt.timezone(dt.timedelta(hours=5, minutes=30))).date()
    day = dt.date.fromisoformat(max(held)) - dt.timedelta(days=3)
    to = dt.date.fromisoformat(argv[0]) if argv else ist - dt.timedelta(days=1)
    new, checked = [], 0
    while day <= to:
        row = day_row(day)
        old = held.get(day.isoformat())
        if row and old:
            bad = {k: (row[k], old[k]) for k in SPEC["bse_fy27.csv"][1:-1] if abs(row[k] - float(old[k] or 0)) > TOL}
            if bad:
                raise SystemExit(f"!! {day} differs from the held figures, nothing written (file, held): {bad}")
            checked += 1
        elif row:
            new.append(row)
        day += dt.timedelta(days=1)
    if not checked:
        raise SystemExit("!! no held day could be compared, nothing written")
    print(f"BSE files: {checked} held day(s) match, new: {', '.join(r['date'] for r in new) or 'none'}")
    if new:
        merge("bse_fy27.csv", new)


if __name__ == "__main__":
    main(sys.argv[1:])
