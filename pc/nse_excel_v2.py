"""Builds NSE_Daywise_Turnover_v2.xlsx: the NSE workbook aa.xlsx laid out like the BSE workbook.

One sheet per year ('NSE FY27' ... 'NSE FY22'; FY19-FY21 are NSE's reported yearly totals only, on their own sheet), one row per day with every segment's turnover and
revenue, and one 'Transaction Charges' sheet with all rates and their basis. Inputs, rates and rate
periods are read from aa.xlsx (its formulas say which rate row each day uses), so the revenue is the
same as aa.xlsx; nothing is re-estimated. aa.xlsx is not changed. Usage: python -I nse_excel_v2.py
"""
import datetime as dt, os, re, sys
from collections import defaultdict
import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter as CL

# Paths: this file sits in <Exchange folder>\exchanges dashboard x claude\backend; the workbooks are in the
# "NSE data" and "BSE data" folders next to it. Set EXCH_BASE to point somewhere else.
BASE = os.environ.get("EXCH_BASE") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(BASE, "NSE data", "aa.xlsx")
OUT = os.path.join(BASE, "NSE data", "NSE_Daywise_Turnover_v2.xlsx")
FYS = [("FY27", " FY27"), ("FY26", ""), ("FY25", " FY25"), ("FY24", " FY24"), ("FY23", " FY23"), ("FY22", " FY22")]
REP = "NSE reported FY19-FY22"   # sheet of aa.xlsx with the reported yearly totals, copied as it is
NUM2 = "[>=10000000]##\\,##\\,##\\,##0.00;[>=100000]##\\,##\\,##0.00;##,##0.00"
NUM0 = "[>=10000000]##\\,##\\,##\\,##0;[>=100000]##\\,##\\,##0;##,##0"
THIN = Side(style="thin")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BOLD = Font(name="Calibri", size=11, bold=True)
BLUE = Font(name="Calibri", size=11, color="0000FF")
PLAIN = Font(name="Calibri", size=11)
SEG = ["cash", "fut", "opt", "ixf", "ixo", "curf", "curo", "comf", "como"]
SEG_COL = {"cash": "AB", "fut": "AC", "opt": "AD", "curf": "AG", "curo": "AH"}  # rate columns in 'Cash & Stock'


def num(v):
    return v if isinstance(v, (int, float)) else None


def read_fy(wb, fy, suf):
    """Returns {date: inputs}, [periods], mf_periods, notes for one year of aa.xlsx."""
    cs, co, mf = (wb[n + suf] for n in ("Cash & Stock", "Commodity", "Mutual Fund"))
    gi = wb["GIFT Nifty" + suf] if "GIFT Nifty" + suf in wb.sheetnames else None   # FY22 has no NSE IX figures
    day = defaultdict(dict)
    rate_rows = {}
    for r in range(2, cs.max_row + 1):
        a = cs.cell(r, 1).value
        if not isinstance(a, dt.datetime) or all(num(cs.cell(r, c).value) is None for c in (2, 3, 10)):
            continue
        x = day[a]
        assert "cash" not in x, f"{fy}: duplicate date {a}"
        for k, c in [("cash", 2), ("sf", 3), ("if", 4), ("son", 6), ("ion", 7), ("sop", 8), ("iop", 9), ("cf", 10), ("con", 11), ("cop", 12)]:
            x[k] = num(cs.cell(r, c).value) or 0
        if x["sf"] and num(cs.cell(r, 2).value) is None:
            x["cash"] = None                             # equity traded but the cash turnover is missing: keep it blank
        rows_used = {int(m) for c in range(13, 18) for m in re.findall(r"[A-Z]{2}\$(\d+)", str(cs.cell(r, c).value))}
        assert len(rows_used) == 1, (fy, r, rows_used)
        rate_rows[a] = rows_used.pop()
    gs = set()
    for r in range(2, gi.max_row + 1) if gi else ():
        a = gi.cell(r, 1).value
        if not isinstance(a, dt.datetime) or num(gi.cell(r, 3).value) is None:
            continue
        x = day[a]
        assert "ix_fx" not in x, f"{fy}: duplicate NSE IX date {a}"
        x["ix_contracts"], x["ix_fx"], x["ix_fut_usd"], x["ix_prem_usd"] = (num(gi.cell(r, c).value) or 0 for c in (2, 3, 4, 6))
        gs.add((re.findall(r"\$S\$(\d+)", str(gi.cell(r, 10).value))[0], re.findall(r"\$T\$(\d+)", str(gi.cell(r, 11).value))[0]))
    if gi:
        assert len(gs) == 1, (fy, gs)
        srow, trow = (int(v) for v in gs.pop())
        ixf_rate, ixo_rate = gi.cell(srow, 19).value, gi.cell(trow, 20).value
    else:
        ixf_rate = ixo_rate = 0
    cr = set()
    for r in range(2, co.max_row + 1):
        a = co.cell(r, 1).value
        if not isinstance(a, dt.datetime):
            continue
        x = day[a]
        assert "com_fut" not in x, f"{fy}: duplicate commodity date {a}"
        x["com_fut"], x["com_optnot"], x["com_optprem"] = (num(co.cell(r, c).value) or 0 for c in (2, 3, 4))
        ai_row, aj_row = (int(v) for v in re.findall(r"A[IJ]\$(\d+)", str(co.cell(r, 6).value) + str(co.cell(r, 7).value)))
        cr.add((cs.cell(ai_row, 35).value, cs.cell(aj_row, 36).value))
    assert len(cr) == 1, (fy, cr)   # one commodity rate per year (where rows 4 and 5 are used, they hold the same value)
    comf_rate, como_rate = cr.pop()
    # MF: rate cell each row points at, its period and how the rate was set
    mf_ref = {}
    for r in range(5, mf.max_row + 1):
        a = mf.cell(r, 1).value
        if not isinstance(a, dt.datetime) or num(mf.cell(r, 2).value) is None:
            continue
        x = day[a]
        assert "mf_sub" not in x, f"{fy}: duplicate MF date {a}"
        x["mf_sub"], x["mf_amt"], x["mf_red"], x["mf_red_amt"] = (num(mf.cell(r, c).value) or 0 for c in (2, 3, 9, 10))
        q = int(re.findall(r"\$Q\$(\d+)", str(mf.cell(r, 6).value))[0])
        mf_ref.setdefault(q, []).append((r, a))
    mf_periods = []
    for q, lst in sorted(mf_ref.items()):
        qv, ov, pv = mf.cell(q, 17).value, mf.cell(q, 15).value, mf.cell(q, 16).value
        lab = mf.cell(q, 14).value
        if isinstance(qv, str):                          # rate = revenue / orders over a row range
            r1, r2 = (int(v) for v in re.findall(r"B(\d+)", pv))
            assert [r for r, _ in lst] == list(range(r1, r2 + 1)) or (r1 == lst[0][0] and r2 >= lst[-1][0]), (fy, q, r1, r2)
            mf_periods.append({"label": lab, "from": lst[0][1], "to": lst[-1][1], "rev_cr": ov, "rate": None,
                               "basis": mf.cell(q, 18).value})
        else:
            mf_periods.append({"label": lab, "from": lst[0][1], "to": lst[-1][1], "rev_cr": None, "rate": qv,
                               "basis": mf.cell(q, 18).value})
    # equity rate periods (by date) from the rate row each Cash & Stock row uses
    dates = sorted(rate_rows)
    periods = []
    for d in dates:
        rr = rate_rows[d]
        if not periods or periods[-1]["row"] != rr:
            assert rr not in [p["row"] for p in periods], (fy, "rate row used twice", rr)
            periods.append({"row": rr, "from": d, "label": cs.cell(rr, 27).value,
                            "cash": cs.cell(rr, 28).value, "fut": cs.cell(rr, 29).value, "opt": cs.cell(rr, 30).value,
                            "curf": cs.cell(rr, 33).value, "curo": cs.cell(rr, 34).value,
                            "ixf": ixf_rate, "ixo": ixo_rate, "comf": comf_rate, "como": como_rate})
    notes = [cs.cell(r, 27).value for r in range(7, 12) if isinstance(cs.cell(r, 27).value, str)]
    mf_note = mf.cell(2, 1).value
    return day, periods, mf_periods, notes, mf_note


def fy_start(fy):
    y = 2000 + int(fy[2:]) - 1
    return dt.datetime(y, 4, 1), dt.datetime(y + 1, 3, 31)


def cell(ws, r, c, v, font=PLAIN, fmt=None, wrap=False):
    x = ws.cell(r, c, v)
    x.font, x.border = font, BOX
    if fmt:
        x.number_format = fmt
    if wrap:
        x.alignment = Alignment(wrap_text=True, vertical="top")
    return x


HEAD = ["Date", "Cash Turnover", "Stock Futures Turnover", "Index Futures Turnover", "Total Futures Turnover",
        "Stock Options Notional Turnover", "Index Options Notional Turnover", "Stock Options Premium Turnover",
        "Index Options Premium Turnover", "Currency Futures Turnover", "Currency Options Notional Turnover",
        "Currency Options Premium Turnover", "Commodity Futures Turnover", "Commodity Options Notional Turnover",
        "Commodity Options Premium Turnover", "NSE IX Contracts", "NSE IX Futures Turnover (US$ mn)",
        "NSE IX Options Premium (US$ mn)", "USD/INR", "NSE IX Futures Turnover (Rs cr)", "NSE IX Options Premium (Rs cr)",
        "MF Subscription Orders", None,
        "Cash Revenue (Rs)", "Futures Revenue (Rs)", "Options Revenue (Rs)", "NSE IX Futures Revenue (Rs)",
        "NSE IX Options Revenue (Rs)", "Currency Futures Revenue (Rs)", "Currency Options Revenue (Rs)",
        "Commodity Futures Revenue (Rs)", "Commodity Options Revenue (Rs)", "MF Rate (Rs/order)", "MF Revenue (Rs)",
        "Total Revenue (Rs)"]
# rate-table column (in 'Transaction Charges') for each revenue column, and the turnover it applies to
REV = [("X", "B", "C", 2), ("Y", "E", "D", 2), ("Z", "H{r}+I", "E", 2), ("AA", "T", "F", 2), ("AB", "U", "G", 1),
       ("AC", "J", "H", 2), ("AD", "L", "I", 2), ("AE", "M", "J", 2), ("AF", "O", "K", 2)]


def main():
    src = openpyxl.load_workbook(SRC)
    years = {fy: read_fy(src, fy, suf) for fy, suf in FYS}
    out = openpyxl.Workbook()
    out.remove(out.active)
    tc = out.create_sheet("Transaction Charges")
    # ---------------- Transaction Charges ----------------
    tc["A1"] = "NSE - Transaction Charges and MF rate used in each year (Rs per crore of turnover, each side, unless stated)"
    tc["A1"].font = BOLD
    tc["A2"] = ("Same rates and periods as aa.xlsx (Cash & Stock / GIFT Nifty / Commodity / Mutual Fund sheets of each year). "
                "Blue cells are inputs - edit to change revenue. A day uses the row whose 'From' date is the latest on or before it.")
    tc["A4"], tc["C4"] = "Sides multiplier (buy + sell)", 2
    tc["A4"].font = BOLD
    cell(tc, 4, 3, 2, BLUE)
    tc["A5"] = "NSE IX options are charged on one side only (as in aa.xlsx); every other segment uses the multiplier in C4."
    hdr = ["Period", "From", "Cash", "Futures", "Options (premium)", "NSE IX Futures", "NSE IX Options (premium)",
           "Currency Futures", "Currency Options (premium)", "Commodity Futures", "Commodity Options (premium)", "Year"]
    r0 = 7
    tc.cell(r0, 1, "Equity, currency, commodity and NSE IX rates").font = BOLD
    for c, h in enumerate(hdr, 1):
        cell(tc, r0 + 1, c, h, BOLD, wrap=True)
    eq_rows = []
    for fy, _ in sorted(FYS, key=lambda t: t[0]):
        for p in years[fy][1]:
            eq_rows.append((fy, p))
    first = r0 + 2
    for i, (fy, p) in enumerate(eq_rows):
        r = first + i
        cell(tc, r, 1, f"{fy}: {p['label']}")
        cell(tc, r, 2, fy_start(fy)[0] if p is years[fy][1][0] else p["from"], fmt="dd-mmm-yyyy")
        for c, k in enumerate(["cash", "fut", "opt", "ixf", "ixo", "curf", "curo", "comf", "como"], 3):
            cell(tc, r, c, p[k] or None, BLUE, fmt="#,##0.00")
        cell(tc, r, 12, fy)
    last = first + len(eq_rows) - 1
    nr = last + 2
    tc.cell(nr, 1, "Basis (as written in aa.xlsx)").font = BOLD
    nr += 1
    for fy, _ in sorted(FYS, key=lambda t: t[0]):
        for n in years[fy][3]:
            tc.cell(nr, 1, fy).font = BOLD
            tc.cell(nr, 2, n)
            nr += 1
    # MF block
    mr0 = nr + 2
    tc.cell(mr0, 1, "Mutual fund (NSE MF Invest) - Rs per subscription order").font = BOLD
    for c, h in enumerate(["Period", "From", "To", "MF revenue used (Rs cr)", "Subscription orders", "Rate (Rs/order)", "Basis"], 1):
        cell(tc, mr0 + 1, c, h, BOLD, wrap=True)
    mf_rows = []
    for fy, _ in sorted(FYS, key=lambda t: t[0]):
        for p in years[fy][2]:
            mf_rows.append((fy, p))
    mfirst = mr0 + 2
    for i, (fy, p) in enumerate(mf_rows):
        r = mfirst + i
        fs = f"'NSE {fy}'"
        start = fy_start(fy)[0] if p is years[fy][2][0] else p["from"]
        nxt = mf_rows[i + 1] if i + 1 < len(mf_rows) else None
        end = (fy_start(fy)[1] if nxt is None or nxt[0] != fy else nxt[1]["from"] - dt.timedelta(days=1))
        cell(tc, r, 1, f"{fy}: {p['label']}")
        cell(tc, r, 2, start, fmt="dd-mmm-yyyy"); cell(tc, r, 3, end, fmt="dd-mmm-yyyy")
        cell(tc, r, 5, f'=SUMIFS({fs}!$V:$V,{fs}!$A:$A,">="&B{r},{fs}!$A:$A,"<="&C{r})', fmt=NUM0)
        if p["rate"] is None:
            cell(tc, r, 4, p["rev_cr"], BLUE, fmt="#,##0.000")
            cell(tc, r, 6, f"=D{r}*10000000/E{r}", fmt="0.0000")
        else:
            cell(tc, r, 4, None)
            cell(tc, r, 6, p["rate"], BLUE, fmt="0.0000")
        cell(tc, r, 7, p["basis"], wrap=False)
    mlast = mfirst + len(mf_rows) - 1
    nr = mlast + 2
    for fy, _ in sorted(FYS, key=lambda t: t[0]):
        tc.cell(nr, 1, fy).font = BOLD
        tc.cell(nr, 2, years[fy][4]); nr += 1
    for k, w in {"A": 44, "B": 14, "C": 13, "D": 14, "E": 15, "F": 14, "G": 16, "H": 14, "I": 16, "J": 14, "K": 16, "L": 8}.items():
        tc.column_dimensions[k].width = w
    TC = "'Transaction Charges'"
    rate = lambda col, r: f"INDEX({TC}!${col}${first}:${col}${last},MATCH(A{r},{TC}!$B${first}:$B${last},1))"

    # ---------------- year sheets ----------------
    for fy, _ in FYS:
        day = years[fy][0]
        a, b = fy_start(fy)
        assert all(a <= d <= b for d in day), fy
        ws = out.create_sheet(f"NSE {fy}", index=len(out.sheetnames) - 1)
        for c, h in enumerate(HEAD, 1):
            if h:
                cell(ws, 1, c, h, BOLD, wrap=True)
        ws.row_dimensions[1].height = 45
        for i, d in enumerate(sorted(day)):
            r = i + 2
            x = day[d]
            g = lambda k: x.get(k)
            vals = [d, g("cash"), g("sf"), g("if"), None, g("son"), g("ion"), g("sop"), g("iop"), g("cf"), g("con"), g("cop"),
                    g("com_fut"), g("com_optnot"), g("com_optprem"), g("ix_contracts"), g("ix_fut_usd"), g("ix_prem_usd"),
                    g("ix_fx"), None, None, g("mf_sub")]
            for c, v in enumerate(vals, 1):
                fmt = "dd-mmm-yyyy" if c == 1 else ("0.000" if c == 19 else (NUM0 if c in (16, 22) else NUM2))
                cell(ws, r, c, v, fmt=fmt)
            ws.cell(r, 5).value = f"=C{r}+D{r}"
            has_ix = years[fy][1][0]["ixf"]
            if has_ix:
                ws.cell(r, 20).value = f"=Q{r}*S{r}/10"
                ws.cell(r, 21).value = f"=R{r}*S{r}/10"
            for col, base, rc, sides in REV:
                if (col in ("AA", "AB") and not has_ix) or (col == "X" and "cash" in x and x["cash"] is None):
                    cell(ws, r, openpyxl.utils.column_index_from_string(col), None)   # no data: blank, not zero
                    continue
                turn = f"({base.format(r=r)}{r})" if "{r}" in base else f"{base}{r}"
                mult = f"*{TC}!$C$4" if sides == 2 else ""
                cell(ws, r, openpyxl.utils.column_index_from_string(col), f"={turn}*{rate(rc, r)}{mult}", fmt=NUM0)
            cell(ws, r, 33, f"=IF(V{r}=\"\",0,INDEX({TC}!$F${mfirst}:$F${mlast},MATCH(A{r},{TC}!$B${mfirst}:$B${mlast},1)))", fmt="0.0000")
            cell(ws, r, 34, f"=V{r}*AG{r}", fmt=NUM0)
            cell(ws, r, 35, f"=SUM(X{r}:AF{r})+AH{r}", fmt=NUM0)
        widths = [12] + [16] * 21 + [3] + [16] * 13
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[CL(c)].width = w
        ws.freeze_panes = "B2"
    if REP in src.sheetnames:
        ws = out.create_sheet(REP, index=len(out.sheetnames) - 1)
        for row in src[REP].iter_rows():
            for c in row:
                if c.value is not None:
                    v = c.value
                    if isinstance(v, str) and "'Total FY22'" in v:
                        v = "=SUM('NSE FY22'!AI:AI)/10000000"
                    y = ws.cell(c.row, c.column, v)
                    y.font, y.number_format = (BOLD if c.font.b else PLAIN), c.number_format
        for k, dim in src[REP].column_dimensions.items():
            ws.column_dimensions[k].width = dim.width
    try:
        out.save(OUT)
    except PermissionError:
        print("NSE_Daywise_Turnover_v2.xlsx is open in Excel - not updated. Close it and run again."); sys.exit(2)
    # Python check of what the sheets will show (Rs cr), to compare with aa.xlsx 'Total' sheets
    for fy, _ in FYS:
        day, periods, mfp = years[fy][:3]
        def per(d):
            p = [q for q in periods if q["from"] <= d] or [periods[0]]
            return p[-1]
        tot = defaultdict(float)
        for d, x in day.items():
            p = per(d)
            tot["cash"] += (x.get("cash") or 0) * p["cash"] * 2
            tot["fut"] += ((x.get("sf") or 0) + (x.get("if") or 0)) * p["fut"] * 2
            tot["opt"] += ((x.get("sop") or 0) + (x.get("iop") or 0)) * p["opt"] * 2
            tot["ix"] += (x.get("ix_fut_usd") or 0) * (x.get("ix_fx") or 0) / 10 * p["ixf"] * 2 + (x.get("ix_prem_usd") or 0) * (x.get("ix_fx") or 0) / 10 * p["ixo"]
            tot["cur"] += (x.get("cf") or 0) * p["curf"] * 2 + (x.get("cop") or 0) * p["curo"] * 2
            tot["com"] += (x.get("com_fut") or 0) * p["comf"] * 2 + (x.get("com_optprem") or 0) * p["como"] * 2
        for q in mfp:
            orders = sum(x.get("mf_sub") or 0 for d, x in day.items() if q["from"] <= d <= q["to"])
            rt = q["rate"] if q["rate"] is not None else q["rev_cr"] * 1e7 / orders
            tot["mf"] += orders * rt
        print(fy, {k: round(v / 1e7, 2) for k, v in tot.items()}, "total", round(sum(tot.values()) / 1e7, 2))
    print("saved", OUT)


if __name__ == "__main__":
    main()
