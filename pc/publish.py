"""PC side: sends the morning's data to the website repository; GitHub then rebuilds and publishes the site.

Replaces the old publish.py (which pushed GitHub/index.html). Copies the data files the website uses into the
clone in GitHub/ (same folder as before), converts the NSE IX files, reads the BSE StAR MF revenue typed into the
BSE workbook ('Transaction Charges' B90-B93), then commits and pushes. A push to data/ starts the
"Daily update" workflow on GitHub, which builds and publishes the page in about a minute.
Set up once:  git clone https://github.com/rahulbagmar/Exchanges-Dashboard.git GitHub   (sign in once when asked)
If git is not installed or GitHub/ is not a clone, it says so and does nothing.
"""
import csv, datetime as dt, os, shutil, subprocess, sys

ROOT = os.path.dirname(os.path.abspath(__file__))
SITE = os.path.join(ROOT, "GitHub")
NSE_DATA = r"C:\Users\vishn\Downloads\NSE x Claude\nse-dashboard\data"
BSE_XL = r"C:\Users\vishn\OneDrive\Shravas Capital\Companies\BSE\BSE_Daywise_Turnover_FY26_v2.xlsx"
COPY = ["nse_eq.csv", "nse_com.csv", "nse_mf.csv", "nse_mf_reported.csv", "bse_fy27.csv"]
EPOCH = dt.datetime(1970, 1, 1)


def git(*args):
    p = subprocess.run(["git", "-C", SITE, *args], capture_output=True, text=True, encoding="utf-8", errors="replace")
    return p.returncode, (p.stdout + p.stderr).strip()


def nseix(dest):
    with open(os.path.join(NSE_DATA, "usdinr.csv"), encoding="utf-8") as fh:
        fx = sorted(((EPOCH + dt.timedelta(seconds=int(r["t"]) + 7200)).date().isoformat(), float(r["close"])) for r in csv.DictReader(fh))
    def usdinr(d):
        v = None
        for fd, c in fx:
            if fd <= d: v = c
            else: break
        return v
    with open(os.path.join(NSE_DATA, "nseix_raw.csv"), encoding="utf-8") as fh:
        rows = [r for r in csv.DictReader(fh) if r["date"] >= "2026-04-01"]
    with open(dest, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(["date", "fut_usdmn", "prem_usdmn", "usdinr"])
        for r in sorted(rows, key=lambda r: r["date"]):
            w.writerow([r["date"], r["fut_usdmn"], r["prem_usdmn"], usdinr(r["date"])])


def bse_mf(dest):
    import openpyxl
    tc = openpyxl.load_workbook(BSE_XL, read_only=True, data_only=True)["Transaction Charges"]
    with open(dest, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(["quarter", "revenue_mn", "source"])
        for q, cell in [("Q1 FY27", "B90"), ("Q2 FY27", "B91"), ("Q3 FY27", "B92"), ("Q4 FY27", "B93")]:
            v = tc[cell].value
            w.writerow([q, "" if v in (None, "") else v, f"BSE workbook Transaction Charges {cell}" if v not in (None, "") else ""])


def main():
    if not shutil.which("git"):
        print("Publish skipped: git is not installed."); return 0
    if not os.path.isdir(os.path.join(SITE, ".git")):
        print("Publish skipped: GitHub/ is not a clone of the Exchanges-Dashboard repository yet."); return 0
    code, out = git("pull", "--rebase", "--autostash")
    if code:
        print("Publish failed at pull:", out); return 1
    d = os.path.join(SITE, "data")
    for name in COPY:
        shutil.copy2(os.path.join(ROOT, "data", name), os.path.join(d, name))
    for fn, name in [(nseix, "nseix.csv"), (bse_mf, "bse_mf_reported.csv")]:
        try:
            fn(os.path.join(d, name))
        except Exception as e:                       # noqa: BLE001 - keep the repository's copy
            print(f"!! {name} not updated: {e}")
            git("checkout", "--", f"data/{name}")
    git("add", "data")
    code, out = git("diff", "--cached", "--quiet")
    if code == 0:
        print("Publish: data unchanged, nothing to push."); return 0
    code, out = git("commit", "-m", f"PC data {dt.date.today():%d %b %Y}")
    if code:
        print("Publish failed at commit:", out); return 1
    code, out = git("push")
    if code:
        print("Publish failed at push (sign-in may be needed):", out); return 1
    print("Published: data pushed; GitHub rebuilds the site in about a minute.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
