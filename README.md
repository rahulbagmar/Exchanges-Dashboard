# Exchanges Dashboard

Daily NSE + BSE transaction-revenue tracker. The site is one self-contained page built from the CSVs in `data/`
and published with GitHub Pages.

## How it updates

| When | What runs | What it does |
|---|---|---|
| 6:00 AM IST daily (one Claude scheduled task) | starts the `Daily update` workflow | Fetches new NSE days (`scripts/fetch_daily.py`), saves them to `data/`, rebuilds and publishes the site |
| same 6:00 AM run, via the browser on Rahul's PC | pushes BSE and MCX `data/`, which reruns the workflow | Rebuilds and publishes; then updates the Excel files on the PC |

Tested 21 Dec 2026: the NSE APIs answer from GitHub's servers, so NSE equity, F&O, currency, commodity and MF
days update with no PC involved. BSE's API refuses GitHub's servers (HTTP 403), so BSE days, NSE IX days and the
reported BSE StAR MF revenue come from the PC job `pc/daily_pc.py`, which also rebuilds the Excel workbooks.
If a fetch fails, the log says `!! ... fetch failed` and the site keeps the last day it has for that exchange.
Until NSE IX days arrive, a day's NSE IX revenue uses the last 20 NSE IX days' average.

Run it by hand: **Actions → Daily update → Run workflow** (optionally with a from/to date).

## Files

- `data/nse_eq.csv`, `nse_com.csv`, `nse_mf.csv`, `nseix.csv`, `bse_fy27.csv`: FY27 daily figures
- `data/nse_hist.csv`: NSE FY22–FY26 daily revenue, frozen from `aa.xlsx` (`scripts/freeze_history.py`)
- `data/nse_reported.csv`: NSE's reported yearly transaction charges for FY19–FY21 (no split by line was published)
- `data/bse_hist_fy19.csv`: BSE FY19–FY22 daily revenue, rates worked back from BSE's reported revenue
- `data/bse_hist.csv`: BSE FY23–FY26 daily revenue from the BSE workbook
- `data/bse_mf_reported.csv` (Rs mn): reported BSE StAR MF revenue by quarter, from 'Transaction Charges' B90-B93 of the
  BSE workbook; a blank quarter carries the previous quarter's rate
- `data/bse_cash_reported.csv` (Rs mn): BSE's reported cash revenue by quarter, normal and special rate, from rows 121-124 of the same sheet
- `data/nse_mf_reported.csv`: not used. NSE MF is subscription orders x the rate in `config/rates.json`
- `config/rates.json`: FY27 rates (NSE per crore per side; BSE cash buckets, options per crore of premium)
- `scripts/build_site.py`: builds `site/public/index.html` (and `preview.html`, the same page) from `site/template.html`, and `classic.html` (the previous layout) from `site/template_classic.html`
- `scripts/fetch_bse_files.py`: adds missing BSE days from the daily files on www.bseindia.com, for when no PC browser is
  available. Those files have no StAR MF orders, so `mf_orders` stays blank (and BSE MF revenue nil) for these days until
  the PC run reads them again
- `pc/`: the PC job (`daily_pc.py`, scheduled by `setup_task.ps1`) and the Excel rebuild scripts it runs

Build locally: `python scripts/build_site.py`, then open `site/public/index.html`.
