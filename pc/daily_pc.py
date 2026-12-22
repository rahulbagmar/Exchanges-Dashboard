"""Daily PC job: keeps the Excel workbooks in step with the website. Run by the Windows scheduled task
"Exchanges Dashboard daily" (10 PM every night, set up by setup_task.ps1), or by hand:  python daily_pc.py

1. Downloads the NSE data files from GitHub (GitHub fetches NSE itself every evening and morning).
2. Fetches new BSE days from BSE, and new MCX days from MCX (both refuse GitHub's servers, so this part runs here).
   MCX is fetched to yesterday only, because MCX trades until late evening.
3. Sends BSE and MCX days and the reported MF revenue (BSE workbook 'Transaction Charges' B90-B93, cash B121-C124, and
   data/nse_mf_reported.csv) to GitHub, which rebuilds the website within a minute.
4. Rebuilds the FY27 sheets of aa.xlsx and the BSE workbook, rebuilds NSE_Daywise_Turnover_v2.xlsx, and has
   Excel recalculate all three. A workbook open in Excel is skipped and reported; close it and run again.
A log of each run is kept in backend\\logs. Sending to GitHub needs backend\\github_token.txt (see README).
"""
import base64, csv, datetime as dt, json, os, subprocess, sys, traceback
import requests

BACKEND = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(BACKEND)
DATA = os.path.join(BACKEND, "data")
AA = os.path.join(BASE, "NSE data", "aa.xlsx")
NSE_V2 = os.path.join(BASE, "NSE data", "NSE_Daywise_Turnover_v2.xlsx")
BSE_XL = os.path.join(BASE, "BSE data", "BSE_Daywise_Turnover_FY26_v2.xlsx")
REPO = "rahulbagmar/Exchanges-Dashboard"
API = f"https://api.github.com/repos/{REPO}/contents/data"
FROM_GITHUB = ["nse_eq.csv", "nse_com.csv", "nse_mf.csv", "nseix.csv", "bse_fy27.csv", "mcx_detail.csv"]
TO_GITHUB = ["bse_fy27.csv", "bse_mf_reported.csv", "bse_cash_reported.csv", "nse_mf_reported.csv", "mcx_detail.csv"]
os.makedirs(os.path.join(BACKEND, "logs"), exist_ok=True)
LOG = open(os.path.join(BACKEND, "logs", f"daily_{dt.date.today():%Y-%m-%d}.txt"), "a", encoding="utf-8")


class Tee:
    def __init__(self, *streams): self.streams = streams
    def write(self, x):
        for st in self.streams: st.write(x); st.flush()
    def flush(self):
        for st in self.streams: st.flush()


sys.stdout = Tee(sys.__stdout__, LOG) if sys.__stdout__ else LOG


def say(*a):
    print(" ".join(str(x) for x in a))


def token():
    p = os.path.join(BACKEND, "github_token.txt")
    return open(p, encoding="utf-8").read().strip() if os.path.exists(p) else None


def gh(tok):
    s = requests.Session()
    s.headers.update({"Accept": "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28"})
    if tok:
        s.headers["Authorization"] = f"Bearer {tok}"
    return s


def download(s):
    for name in FROM_GITHUB:
        r = s.get(f"{API}/{name}", params={"ref": "main"}, headers={"Accept": "application/vnd.github.raw+json"}, timeout=60)
        r.raise_for_status()
        with open(os.path.join(DATA, name), "wb") as fh:
            fh.write(r.content)
    with open(os.path.join(DATA, "nse_eq.csv"), encoding="utf-8") as fh:
        say("GitHub: NSE data to", max(r["date"] for r in csv.DictReader(fh)))


def upload(s, names):
    for name in names:
        body = open(os.path.join(DATA, name), "rb").read()
        cur = s.get(f"{API}/{name}", params={"ref": "main"}, timeout=60)
        sha = cur.json().get("sha") if cur.ok else None
        if cur.ok:       # files over 1 MB (mcx_detail.csv) come without content here, so compare with the raw file
            raw = s.get(f"{API}/{name}", params={"ref": "main"}, headers={"Accept": "application/vnd.github.raw+json"}, timeout=60)
            if raw.ok and raw.content == body:
                continue
        r = s.put(f"{API}/{name}", timeout=60, data=json.dumps({
            "message": f"PC data {dt.date.today():%d %b %Y}: {name}", "content": base64.b64encode(body).decode(),
            "branch": "main", **({"sha": sha} if sha else {})}))
        r.raise_for_status()
        say("GitHub: sent", name)


def bse_mf_reported():
    import openpyxl
    tc = openpyxl.load_workbook(BSE_XL, read_only=True, data_only=True)["Transaction Charges"]
    with open(os.path.join(DATA, "bse_mf_reported.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(["quarter", "revenue_mn", "source"])
        for q, ref in [("Q1 FY27", "B90"), ("Q2 FY27", "B91"), ("Q3 FY27", "B92"), ("Q4 FY27", "B93")]:
            v = tc[ref].value
            w.writerow([q, "" if v in (None, "") else v, "" if v in (None, "") else f"BSE workbook Transaction Charges {ref}"])
    if tc["A121"].value == "Q1 FY27":        # reported cash revenue: normal rate in column B, special rate in column C
        with open(os.path.join(DATA, "bse_cash_reported.csv"), "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh); w.writerow(["quarter", "normal_mn", "special_mn", "source"])
            for r in range(121, 125):
                n, sp = tc[f"B{r}"].value, tc[f"C{r}"].value
                w.writerow([tc[f"A{r}"].value, "" if n is None else n, "" if sp is None else sp,
                            "" if n is None else f"BSE workbook Transaction Charges B{r}:C{r}"])


def run(*args):
    p = subprocess.run(list(args), cwd=BACKEND, capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = (p.stdout + p.stderr).strip()
    for line in out.splitlines()[-6:]:
        say("   ", line)
    if p.returncode:
        say(f"!! {os.path.basename(args[2] if len(args) > 2 else args[-1])} failed (exit {p.returncode})")
    return p.returncode == 0


def recalc(*paths):
    return run("powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", os.path.join(BACKEND, "excel_recalc.ps1"), *paths)


def main():
    say(f"===== {dt.datetime.now():%d %b %Y %H:%M} =====")
    s = gh(token())
    try:
        download(s)
    except Exception as e:                                   # noqa: BLE001
        say("!! GitHub download failed, using the data already here:", e)
    sys.path.insert(0, BACKEND)
    import fetch_daily
    fetch_daily.DATA = DATA
    with open(os.path.join(DATA, "bse_fy27.csv"), encoding="utf-8") as fh:
        last = dt.date.fromisoformat(max(r["date"] for r in csv.DictReader(fh)))
    now = dt.datetime.now(dt.timezone(dt.timedelta(hours=5, minutes=30)))
    upto = now.date() if now.hour >= 18 else now.date() - dt.timedelta(days=1)   # evening run includes today
    try:
        fetch_daily.bse(last - dt.timedelta(days=3), upto)
    except Exception as e:                                   # noqa: BLE001
        say("!! BSE fetch failed, BSE stays at", last, ":", e)
    if os.path.exists(os.path.join(DATA, "mcx_detail.csv")):
        with open(os.path.join(DATA, "mcx_detail.csv"), encoding="utf-8") as fh:
            mlast = dt.date.fromisoformat(max(r["date"] for r in csv.DictReader(fh)))
        try:
            fetch_daily.mcx(mlast - dt.timedelta(days=3), now.date() - dt.timedelta(days=1))
        except Exception as e:                               # noqa: BLE001
            say("!! MCX fetch failed, MCX stays at", mlast, ":", e)
    else:
        say("!! mcx_detail.csv not found in", DATA)
    if os.path.exists(BSE_XL):
        try:
            bse_mf_reported()
        except Exception as e:                               # noqa: BLE001
            say("!! could not read BSE MF revenue from the workbook:", e)
    if token():
        try:
            upload(s, [n for n in TO_GITHUB if os.path.exists(os.path.join(DATA, n))])
        except Exception as e:                               # noqa: BLE001
            say("!! sending to GitHub failed:", e)
    else:
        say("!! no github_token.txt: BSE and MCX data not sent to the website")
    py = [sys.executable, "-I"]
    say("Excel: aa.xlsx FY27 sheets"); run(*py, "nse_excel_fy27.py", "--write")
    books = [AA]
    if os.path.exists(BSE_XL):
        say("Excel: BSE workbook FY27 sheet"); run(*py, "bse_excel_fy27.py"); books.append(BSE_XL)
    else:
        say("!! BSE workbook not found:", BSE_XL)
    recalc(*books)
    say("Excel: NSE_Daywise_Turnover_v2.xlsx"); run(*py, "nse_excel_v2.py")
    recalc(NSE_V2)
    say("Done.")


if __name__ == "__main__":
    try:
        main()
    except Exception:                                        # noqa: BLE001
        say("!! " + traceback.format_exc())
        sys.exit(1)
