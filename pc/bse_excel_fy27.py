"""Adds / refreshes the 'BSE FY27' sheet in the BSE workbook from data/bse_fy27.csv.

Same columns and formulas as the FY26 'BSE' sheet. Rates from 'Transaction Charges': cash buckets C6:C8; the Rs 375
bucket and options by date from the block at rows 98-101 (rates in force to 31 Dec 2026, and from 1 Jan 2027); StAR MF rate from the FY27 block (rows 88-95) of that
sheet: each quarter's reported MF revenue / orders, or, while the revenue cell is blank, the
previous quarter's rate (Q1 FY27 starts from Q4 FY26). Rebuilding is harmless: the sheet and block
are rewritten each time. Usage: python -I bse_excel_fy27.py
"""
import copy, csv, datetime as dt, os, sys
import openpyxl

ROOT = os.path.dirname(os.path.abspath(__file__))
# Paths: this file sits in <Exchange folder>\exchanges dashboard x claude\backend; the workbooks are in the
# "NSE data" and "BSE data" folders next to it. Set EXCH_BASE to point somewhere else.
BASE = os.environ.get("EXCH_BASE") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XL = os.path.join(BASE, "BSE data", "BSE_Daywise_Turnover_FY26_v2.xlsx")
SHEET = "BSE FY27"
TC = "'Transaction Charges'"
QUARTERS = [("Q1 FY27", dt.datetime(2026, 4, 1), dt.datetime(2026, 6, 30)),
            ("Q2 FY27", dt.datetime(2026, 7, 1), dt.datetime(2026, 9, 30)),
            ("Q3 FY27", dt.datetime(2026, 10, 1), dt.datetime(2026, 12, 31)),
            ("Q4 FY27", dt.datetime(2027, 1, 1), dt.datetime(2027, 3, 31))]
B0 = 88  # first row of the FY27 block in 'Transaction Charges'
# FY27 Sensex/Bankex options rate (Rs per crore of premium, each side), back-solved to BSE's reported H1 FY27
# transaction charges (Q1 Rs 1,327.7 cr, Q2 Rs 1,127.8 cr, incl. StAR MF Rs 145.7 cr for H1). At the published
# Rs 3,250 the model ran 2.9% (Q1) and 2.8% (Q2) under reported; 3,353.2 closes the H1 gap. Written to C96.
OPT27 = 3353.22
# BSE notices 20261217-21 and 20261217-22 (17 Dec 2026), effective 1 Jan 2027: cash groups A, B, E, F, FC, G, GC, NS, NT,
# W, T from Rs 375 to Rs 300; Sensex/Bankex options from Rs 3,250 to Rs 3,550 of premium. Applied by date from the block at R0.
CHANGE, CASH_NEW, OPT_NEW = dt.datetime(2027, 1, 1), 300, 3550
R0 = B0 + 10  # rates-by-date block: title, header, then one row per period


def rows():
    with open(os.path.join(ROOT, "data", "bse_fy27.csv"), encoding="utf-8") as f:
        return list(csv.DictReader(f))


def main():
    data = rows()
    wb = openpyxl.load_workbook(XL)
    tc = wb["Transaction Charges"]
    keep = {r: tc.cell(B0 + 2 + i, 2).value for i, r in enumerate(range(4))}  # typed-in reported MF revenue survives
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    src = wb["BSE"]
    ws = wb.copy_worksheet(src)
    ws.title = SHEET
    wb._sheets.remove(ws)
    wb._sheets.insert(0, ws)
    for r in range(2, ws.max_row + 1):
        for c in range(1, 25):
            ws.cell(r, c).value = None
    for i, x in enumerate(data):
        r = i + 2
        for c in range(1, 25):
            ws.cell(r, c)._style = copy.copy(src.cell(2, c)._style)
        d = dt.datetime.strptime(x["date"], "%Y-%m-%d")
        sf, fi = float(x["stock_fut"]), float(x["index_fut"])
        vals = {1: d, 2: sf, 3: fi, 4: round(sf + fi, 2), 5: float(x["stock_opt_notional"]), 6: float(x["index_opt_notional"]),
                7: float(x["index_opt_prem"]), 8: float(x["cash_375"]), 9: float(x["cash_275"]), 10: float(x["cash_10000"]),
                11: float(x["cash_100000"]), 21: int(float(x["mf_orders"] or 0))}
        for c, v in vals.items():
            ws.cell(r, c, v)
        ws.cell(r, 12, f"=SUM(H{r}:K{r})")
        on = lambda col: f"INDEX({TC}!${col}${R0+2}:${col}${R0+3},MATCH(A{r},{TC}!$E${R0+2}:$E${R0+3},1))"  # rate on that date
        ws.cell(r, 14, f"=H{r}*{on('C')}*{TC}!$C$11")
        for c, L, k in [(15, "I", 6), (16, "J", 7), (17, "K", 8)]:
            ws.cell(r, c, f"={L}{r}*{TC}!$C${k}*{TC}!$C$11")
        ws.cell(r, 18, f"=SUM(N{r}:Q{r})")
        ws.cell(r, 19, f"=G{r}*{on('G')}*{TC}!$C$11")
        ws.cell(r, 20, f"=R{r}+S{r}")
        ws.cell(r, 22, f"=INDEX({TC}!$C${B0+2}:$C${B0+5},MATCH(A{r},{TC}!$E${B0+2}:$E${B0+5},1))")
        ws.cell(r, 23, f"=U{r}*V{r}")
        ws.cell(r, 24, f"=T{r}+W{r}")
    ws.freeze_panes = "B2"

    # FY27 StAR MF block in 'Transaction Charges' (styles from the FY26 block, rows 18-23)
    for r in range(B0, R0 + 4):
        for c in range(1, 9):
            tc.cell(r, c).value = None
    for c in range(1, 9):
        tc.cell(B0, c)._style = copy.copy(tc.cell(18, c)._style)
        tc.cell(B0 + 1, c)._style = copy.copy(tc.cell(19, c)._style)
        for i in range(4):
            tc.cell(B0 + 2 + i, c)._style = copy.copy(tc.cell(20 + i, c)._style)
    tc.cell(B0, 1, "FY27 sheet - BSE StAR MF implied revenue per order")
    for c, h in enumerate(["Quarter", "Reported MF revenue (Rs mn)", "Rate applied (Rs/order)", "Basis", "From", "To",
                           "Orders (BSE daily StAR MF data, BSE FY27 sheet)"], 1):
        tc.cell(B0 + 1, c, h)
    S = f"'{SHEET}'"
    for i, (q, a, b) in enumerate(QUARTERS):
        r = B0 + 2 + i
        prev = "$C$23" if i == 0 else f"C{r-1}"
        tc.cell(r, 1, q)
        tc.cell(r, 2, keep.get(i))
        tc.cell(r, 3, f'=IF(B{r}="",{prev},B{r}*1000000/G{r})')
        tc.cell(r, 4, ("Blank until BSE reports the quarter's StAR MF revenue: the rate carries forward the previous "
                       "quarter's (Q1 FY27 starts from Q4 FY26). Type the reported Rs mn in column B when it is out."))
        tc.cell(r, 5, a); tc.cell(r, 6, b)
        tc.cell(r, 7, f'=SUMIFS({S}!$U:$U,{S}!$A:$A,">="&E{r},{S}!$A:$A,"<="&F{r})')
    for c in range(1, 9):
        tc.cell(B0 + 8, c)._style = copy.copy(tc.cell(20, c)._style)
    tc.cell(B0 + 8, 1, "FY27 Sensex/Bankex options rate (Rs/cr premium/side)")
    tc.cell(B0 + 8, 3, OPT27)
    tc.cell(B0 + 8, 4, ("Back-solved to BSE's reported H1 FY27 transaction charges (published rate C16 = Rs 3,250 ran ~2.9% "
                        "under in both Q1 and Q2). Feeds column G of the rates-by-date block below."))
    tc.cell(B0 + 7, 1, ("FY27 cash buckets C6:C8 are unchanged from FY26. The Rs 375 bucket and the options rate change on 1-Jan-2027: "
                        "see the rates-by-date block in rows 98-101."))
    for c in range(1, 9):
        tc.cell(R0, c)._style = copy.copy(tc.cell(18, c)._style)
        tc.cell(R0 + 1, c)._style = copy.copy(tc.cell(19, c)._style)
        for i in range(2):
            tc.cell(R0 + 2 + i, c)._style = copy.copy(tc.cell(20 + i, c)._style)
    tc.cell(R0, 1, "FY27 sheet - Rs 375 cash bucket and Sensex/Bankex options rate by date")
    for c, h in enumerate(["Period", "Published options rate (Rs/cr premium)", "Cash rate applied, groups A, B, E, F, G, T (Rs/cr)", "Basis",
                           "From", "To", "Options rate applied (Rs/cr premium)"], 1):
        tc.cell(R0 + 1, c, h)
    blocks = [("1-Apr-2026 to 31-Dec-2026", "=$C$16", "=$C$5", "Published cash rate; options rate is the calibrated C96.",
               QUARTERS[0][1], CHANGE - dt.timedelta(days=1), f"=$C${B0+8}"),
              ("1-Jan-2027 onwards", OPT_NEW, CASH_NEW,
               "BSE notices 20261217-21 (cash) and 20261217-22 (options), 17-Dec-2026. Options rate applied = C96 x new / old published "
               "rate, so the calibration to reported revenue is kept.",
               CHANGE, QUARTERS[-1][2], f"=$C${B0+8}*B{R0+3}/B{R0+2}")]
    for i, vals in enumerate(blocks):
        for c, v in enumerate(vals, 1):
            tc.cell(R0 + 2 + i, c, v)
        for c in (3, 7):
            tc.cell(R0 + 2 + i, c).number_format = "#,##0.00"
    wb.save(XL)
    print(f"BSE workbook: '{SHEET}' {len(data)} days, {data[0]['date']} to {data[-1]['date']}")


if __name__ == "__main__":
    try:
        main()
    except PermissionError:
        print("BSE workbook is open in Excel - not updated. Close it and run again.")
        sys.exit(2)
