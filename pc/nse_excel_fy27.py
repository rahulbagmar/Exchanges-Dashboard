"""Rebuilds the FY27 sheets of the NSE workbook aa.xlsx ('Cash & Stock FY27', 'GIFT Nifty FY27',
'Commodity FY27', 'Mutual Fund FY27', 'Total FY27') from the daily data files, laid out like FY25.
Inputs: data/nse_eq.csv, data/nse_com.csv, data/nse_mf.csv (this folder) and data/nseix.csv (NSE IX days with USD/INR). Rates are the FY27 rates below (same as the tracker). The FY27 sheets are rewritten
on every run, so edits typed into them are not kept. Usage: python -I nse_excel_fy27.py --write
"""
import sys, csv, copy, os, datetime as dt, openpyxl
sys.stdout.reconfigure(encoding="utf-8")
# Paths: this file sits in <Exchange folder>\exchanges dashboard x claude\backend; the workbooks are in the
# "NSE data" and "BSE data" folders next to it. Set EXCH_BASE to point somewhere else.
BASE = os.environ.get("EXCH_BASE") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
S = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
F = os.path.join(BASE, "NSE data", "aa.xlsx")
WRITE = "--write" in sys.argv
with open(os.path.join(S, "nse_eq.csv"), encoding="utf-8") as _f:
    END = max(r["date"] for r in csv.DictReader(_f))

# NSE IX days and the USD/INR used, from data/nseix.csv (date, contracts, fut_usdmn, prem_usdmn, usdinr)
with open(os.path.join(S, "nseix.csv"), encoding="utf-8") as f:
    _ix = [r for r in csv.DictReader(f) if "2026-04-01" <= r["date"] <= END]
fx = sorted((dt.date.fromisoformat(r["date"]), float(r["usdinr"])) for r in _ix)
def usdinr(d):
    v = None
    for fd, c in fx:
        if fd <= d: v = c
        else: break
    return v

def rd(path, ncols):
    with open(path, encoding="utf-8") as f:
        r = list(csv.reader(f))
    out = []
    for x in r[1:]:
        if not x or x[0] < "2026-04-01" or x[0] > END: continue
        out.append([dt.datetime.strptime(x[0], "%Y-%m-%d")] + [float(v) if v not in ("", "NaN") else None for v in x[1:ncols + 1]])
    return out

eq = rd(os.path.join(S, "nse_eq.csv"), 10)
gift = [[dt.datetime.strptime(r["date"], "%Y-%m-%d"), float(r["contracts"] or 0), float(r["fut_usdmn"] or 0), float(r["prem_usdmn"] or 0)] for r in _ix]
com = rd(os.path.join(S, "nse_com.csv"), 3)
mf = rd(os.path.join(S, "nse_mf.csv"), 5)
print("rows eq/gift/com/mf", len(eq), len(gift), len(com), len(mf))

# FY27 rates: latest implied (from 1 Mar 2026, back-solved to Q4 FY26), same as the tracker
rate = {"cash": 306.99, "fut": 182.99, "opt": 3552.99}
GF, GO = 52.25, 5000
MFR = 1.7436           # latest implied Rs per subscription order (Q3/Q4 FY26), same as the tracker
H1REP = 66580.0        # NSE reported transaction charges Q1 FY27 3,623 cr + Q2 FY27 3,035 cr, Rs mn

# Python check of what the sheets will show
cash_r = sum(r[1] for r in eq) * rate["cash"] * 2
fut_r = sum(r[2] + r[3] for r in eq) * rate["fut"] * 2
opt_r = sum(r[6] + r[7] for r in eq) * rate["opt"] * 2
ixf = sum(g[2] * usdinr(g[0].date()) / 10 for g in gift) * GF * 2
ixo = sum((g[3] or 0) * usdinr(g[0].date()) / 10 for g in gift) * GO
cf = sum(r[8] or 0 for r in eq) * 35 * 2; co = sum(r[10] or 0 for r in eq) * 3110 * 2
kf = sum(r[1] for r in com) * 10 * 2; ko = sum(r[3] for r in com) * 100 * 2
mfr = sum(r[1] for r in mf) * MFR
parts = [cash_r, fut_r, opt_r, ixf, ixo, cf, co, kf, ko, mfr]
print("Rs cr:", [round(p / 1e7, 2) for p in parts], "total", round(sum(parts) / 1e7, 2))
if not WRITE:
    sys.exit()

wb = openpyxl.load_workbook(F)
def fresh_copy(src_name, new_name, before):
    if new_name in wb.sheetnames: del wb[new_name]
    ws = wb.copy_worksheet(wb[src_name]); ws.title = new_name
    wb._sheets.remove(ws); wb._sheets.insert(wb.sheetnames.index(before), ws)
    return ws
def clear(ws, r1, r2, c1, c2):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).value = None
def sty(ws, src, sr, dr, c1, c2):
    for c in range(c1, c2 + 1):
        ws.cell(dr, c)._style = copy.copy(src.cell(sr, c)._style)
CS = "'Cash & Stock FY27'"

# ================= Cash & Stock FY27 =================
src = wb["Cash & Stock FY25"]
ws = fresh_copy("Cash & Stock FY25", "Cash & Stock FY27", "Cash & Stock")
clear(ws, 2, ws.max_row, 1, 25)
clear(ws, 6, 20, 27, 36)
last = len(eq) + 1
for i, (d, cash, sf, fi, son, ion, sop, iop, cfu, con, cop_) in enumerate(eq):
    r = i + 2
    sty(ws, src, 2, r, 1, 25)
    vals = {1: d, 2: cash, 3: sf, 4: fi, 6: son, 7: ion, 8: sop, 9: iop, 10: cfu, 11: con, 12: cop_}
    for c, v in vals.items(): ws.cell(r, c, v)
    ws.cell(r, 5, f"=C{r}+D{r}")
    ws.cell(r, 13, f"=(B{r}*AB$4*2)")
    ws.cell(r, 14, f"=((C{r}+D{r})*AC$4*2)")
    ws.cell(r, 15, f"=((H{r}+I{r})*AD$4*2)")
    ws.cell(r, 16, f"=(J{r}*AG$4*2)")
    ws.cell(r, 17, f"=(L{r}*AH$4*2)")
    ws.cell(r, 25, f"=M{r}+N{r}+O{r}+P{r}+Q{r}+R{r}+S{r}")
tr = last + 2
for k in range(4): sty(ws, src, 252 + k, tr + k, 1, 25)
ws.cell(tr, 1, "FY27 to date Total")
for c in list(range(2, 20)) + [25]:
    L = openpyxl.utils.get_column_letter(c)
    ws[f"{L}{tr}"] = f"=SUM({L}2:{L}{last})"
cs_last, cs_tr = last, tr
ws.cell(tr + 1, 12, "Rs mn (incl NSE IX)")
ws.cell(tr + 2, 12, "NSE reported txn charges H1 FY27 (Q1 3,623 + Q2 3,035 cr), Rs mn")
ws.cell(tr + 3, 12, "Gap % (model Apr-Sep, all segments, vs reported H1)")
ws.cell(tr + 1, 13, f"=M{tr}/1000000")
for L in "PQRS": ws[f"{L}{tr+1}"] = f"={L}{tr}/1000000"
ws.cell(tr + 2, 13, H1REP)
ws[f"M{tr+3}"] = "=SUMPRODUCT(('Total FY27'!A2:A366<=DATE(2026,9,30))*'Total FY27'!B2:K366)/1000000/M" + str(tr + 2) + "-1"
ws["AA4"] = "FY27 (latest implied, from 1 Mar 26)"; ws["AB4"], ws["AC4"], ws["AD4"] = rate["cash"], rate["fut"], rate["opt"]
ws["AA5"] = "FY26 rates before 1 Mar 26 (ref)"; ws["AB5"], ws["AC5"], ws["AD5"] = 297, 173, 3503
ws["AA7"] = ("FY27: cash / futures / options at the latest implied rates (306.99 / 182.99 / 3,552.99 per cr per side), "
             "the 'March 1st 26 onwards' rates in the FY26 sheet, back-solved to Q4 FY26 reported. Same rates as the tracker.")
ws["AA8"] = "Fee formulas use row 4 for the whole year. Check below totals: model Apr-Sep vs NSE reported Q1+Q2 FY27 transaction charges."
ws["AA9"] = "Currency: Rs 0.35/lakh futures, Rs 31.10/lakh of premium options, each side (NSE/FA/64232)."
ws["AA10"] = "Commodity (R, S) from 'Commodity FY27'. GIFT Nifty in 'GIFT Nifty FY27'. Data to " + END + " (NSE daily business growth)."
ws.freeze_panes = src.freeze_panes

# ================= GIFT Nifty FY27 =================
src = wb["GIFT Nifty FY25"]
ws = fresh_copy("GIFT Nifty FY25", "GIFT Nifty FY27", "GIFT Nifty")
clear(ws, 2, ws.max_row, 1, 13)
last = len(gift) + 1
for i, (d, n, fut, prem) in enumerate(gift):
    r = i + 2
    sty(ws, src, 2, r, 1, 13)
    ws.cell(r, 1, d); ws.cell(r, 2, int(n)); ws.cell(r, 3, usdinr(d.date())); ws.cell(r, 4, fut)
    ws.cell(r, 5, f"=D{r}*C{r}/10"); ws.cell(r, 6, prem or 0); ws.cell(r, 7, f"=F{r}*C{r}/10")
    ws.cell(r, 8, f'=IF(COUNTIF({CS}!$A$2:$A${cs_last},A{r})>0,"Yes","No")')
    ws.cell(r, 10, f"=E{r}*$S$3*2"); ws.cell(r, 11, f"=G{r}*$T$3"); ws.cell(r, 13, f"=K{r}+J{r}")
tr = last + 2
sty(ws, src, 263, tr, 1, 13); sty(ws, src, 265, tr + 2, 1, 13)
ws.cell(tr, 1, "Total")
for L in "BDEFGJKM": ws[f"{L}{tr}"] = f"=SUM({L}2:{L}{last})"
ws.cell(tr + 2, 1, src.cell(265, 1).value)
ws["O3"], ws["O4"] = "FY27 (latest implied)", "FY26 before 1 Mar 26 (ref)"
ws["P3"], ws["Q3"], ws["R3"], ws["S3"], ws["T3"] = rate["cash"], rate["fut"], rate["opt"], GF, GO
ws["P4"], ws["Q4"], ws["R4"], ws["S4"], ws["T4"] = 297, 173, 3503, GF, GO
ws.freeze_panes = "A2"
g_last, g_tr = last, tr

# ================= Commodity FY27 =================
src = wb["Commodity FY25"]
ws = fresh_copy("Commodity FY25", "Commodity FY27", "Commodity")
clear(ws, 2, ws.max_row, 1, 7)
last = len(com) + 1
for i, (d, fu, on, op) in enumerate(com):
    r = i + 2
    sty(ws, src, 2, r, 1, 7)
    ws.cell(r, 1, d); ws.cell(r, 2, fu); ws.cell(r, 3, on); ws.cell(r, 4, op)
    ws.cell(r, 5, f'=IF(COUNTIF({CS}!$A$2:$A${cs_last},A{r})>0,"Yes","No")')
    ws.cell(r, 6, f"=(B{r}*{CS}!AI$4*2)"); ws.cell(r, 7, f"=(D{r}*{CS}!AJ$4*2)")
tr = last + 2
sty(ws, src, 262, tr, 1, 7); sty(ws, src, 264, tr + 2, 1, 7)
ws.cell(tr, 1, "Total")
for L in "BCDFG": ws[f"{L}{tr}"] = f"=SUM({L}2:{L}{last})"
ws.cell(tr + 2, 1, src.cell(264, 1).value)
ws.freeze_panes = "A2"
c_last = last
cs = wb["Cash & Stock FY27"]
for r in range(2, cs_last + 1):
    cs.cell(r, 18, f"=SUMIFS('Commodity FY27'!$F$2:$F${c_last},'Commodity FY27'!$A$2:$A${c_last},A{r})")
    cs.cell(r, 19, f"=SUMIFS('Commodity FY27'!$G$2:$G${c_last},'Commodity FY27'!$A$2:$A${c_last},A{r})")
cs.cell(cs_tr + 1, 14, f"=(N{cs_tr}+'GIFT Nifty FY27'!J{g_tr})/1000000")
cs.cell(cs_tr + 1, 15, f"=(O{cs_tr}+'GIFT Nifty FY27'!K{g_tr})/1000000")

# ================= Mutual Fund FY27 =================
src = wb["Mutual Fund FY25"]
ws = fresh_copy("Mutual Fund FY25", "Mutual Fund FY27", "Mutual Fund")
clear(ws, 5, ws.max_row, 1, 11)
clear(ws, 5, 12, 14, 20)
last = len(mf) + 4
for i, (d, so, sa, ro, ra, to) in enumerate(mf):
    r = i + 5
    sty(ws, src, 5, r, 1, 11)
    ws.cell(r, 1, d); ws.cell(r, 2, int(so)); ws.cell(r, 3, round(sa / 1e7, 2))
    ws.cell(r, 5, f"=IF(B{r}>0, (C{r}*10000000)/B{r}, 0)")
    ws.cell(r, 6, "=$Q$5"); ws.cell(r, 7, f"=F{r}*B{r}")
    ws.cell(r, 9, int(ro)); ws.cell(r, 10, round(ra / 1e7, 2)); ws.cell(r, 11, f"=B{r}+I{r}")
ws["A1"] = "FY27 to date Est. MF Revenue (₹ Cr)"; ws["B1"] = f"=SUM(G5:G{last})/10000000"
ws["D1"] = "FY27 Realization (₹/Subscription Order)"; ws["E1"] = f"=IFERROR(SUM(G5:G{last})/SUM(B5:B{last}), 0)"
ws["A2"] = ("Source: NSE 'MFSS Trade Statistics Data' (NSE MF Invest), daily. Income charged on subscription orders only, "
            "at the latest implied rate per order (Q5, Q3/Q4 FY26). Redemptions shown for reference.")
ws["N5"], ws["O5"], ws["Q5"] = "FY27 to date", "=Q5*P5/10000000", MFR
ws["P5"] = f"=SUM(B5:B{last})"
ws["R5"] = "Latest implied Rs 1.7436/order (Q3/Q4 FY26). Q2 FY27 reported Rs 13 cr implies ~Rs 2.30/order."
ws.freeze_panes = "A5"
m_last = last

# ================= Total FY27 =================
src = wb["Total FY25"]
ws = fresh_copy("Total FY25", "Total FY27", "Total")
clear(ws, 2, ws.max_row, 1, 12)
days = [dt.datetime(2026, 4, 1) + dt.timedelta(days=i) for i in range(365)]
assert days[-1] == dt.datetime(2027, 3, 31)
G = "'GIFT Nifty FY27'"; M = "'Mutual Fund FY27'"; CO = "'Commodity FY27'"
for i, d in enumerate(days):
    r = i + 2
    sty(ws, src, 2, r, 1, 11)
    ws.cell(r, 1, d)
    ws.cell(r, 2, f"=SUMIF({CS}!$A$1:$A${cs_last},$A{r},{CS}!M$1:M${cs_last})")
    ws.cell(r, 3, f"=SUMIF({CS}!$A$1:$A${cs_last},$A{r},{CS}!N$1:N${cs_last})")
    ws.cell(r, 4, f"=SUMIF({CS}!$A$1:$A${cs_last},$A{r},{CS}!O$1:O${cs_last})")
    ws.cell(r, 5, f"=SUMIF({G}!A$1:A${g_last},$A{r},{G}!J$1:J${g_last})")
    ws.cell(r, 6, f"=SUMIF({G}!A$1:A${g_last},$A{r},{G}!K$1:K${g_last})")
    ws.cell(r, 7, f"=SUMIF({CS}!$A$1:$A${cs_last},$A{r},{CS}!P$1:P${cs_last})")
    ws.cell(r, 8, f"=SUMIF({CS}!$A$1:$A${cs_last},$A{r},{CS}!Q$1:Q${cs_last})")
    ws.cell(r, 9, f"=SUMIF({CO}!$A$1:$A${c_last},$A{r},{CO}!F$1:F${c_last})")
    ws.cell(r, 10, f"=SUMIF({CO}!$A$1:$A${c_last},$A{r},{CO}!G$1:G${c_last})")
    ws.cell(r, 11, f"=SUMIF({M}!$A$1:$A${m_last},$A{r},{M}!G$1:G${m_last})")
sty(ws, src, 367, 367, 1, 11); sty(ws, src, 368, 368, 1, 11)
ws["A367"], ws["A368"] = "Total Revenue", "Total Revenue in crores"
for L in "BCDEFGHIJK":
    ws[f"{L}367"] = f"=SUM({L}2:{L}366)/1000000"
    ws[f"{L}368"] = f"={L}367/10"
ws.freeze_panes = "B2"

try:
    wb.save(F)
except PermissionError:
    print('aa.xlsx is open in Excel - not updated. Close it and run again.'); sys.exit(2)
print("saved", wb.sheetnames)
print("cs_last", cs_last, "g_last", g_last, "c_last", c_last, "m_last", m_last)

