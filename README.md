# Exchanges Dashboard

Daily NSE + BSE transaction-revenue tracker. The site is one self-contained page built from the CSVs in `data/`
and published with GitHub Pages.

## How it updates

| When | What runs | What it does |
|---|---|---|
| 22:30 IST and 07:00 IST, weekdays | `Daily update` workflow on GitHub | Fetches new NSE days (and tries BSE) (`scripts/fetch_daily.py`), saves them to `data/`, rebuilds and publishes the site |
| Whenever the PC run pushes `data/` | same workflow | Rebuilds and publishes from the pushed data |

Tested 21 Dec 2026: the NSE APIs answer from GitHub's servers, so NSE equity, F&O, currency, commodity and MF
days update with no PC involved. BSE's API refuses GitHub's servers (HTTP 403), so BSE days, NSE IX days and the
reported BSE StAR MF revenue come from the PC run (browser on the PC, then `pc/publish.py` pushes `data/`).
If a fetch fails, the log says `!! ... fetch failed` and the site keeps the last day it has for that exchange.
Until NSE IX days arrive, a day's NSE IX revenue uses the last 20 NSE IX days' average.

Run it by hand: **Actions → Daily update → Run workflow** (optionally with a from/to date).

## Files

- `data/nse_eq.csv`, `nse_com.csv`, `nse_mf.csv`, `nseix.csv`, `bse_fy27.csv`: FY27 daily figures
- `data/nse_hist.csv`: NSE FY23–FY26 daily revenue, frozen from `aa.xlsx` (`scripts/freeze_history.py`)
- `data/bse_hist.csv`: BSE FY23–FY26 daily revenue from the BSE workbook
- `data/nse_mf_reported.csv` (Rs cr) and `data/bse_mf_reported.csv` (Rs mn): reported MF revenue by quarter; type a
  new quarter's figure in and commit, and the MF rate per order updates on the next build
- `config/rates.json`: FY27 rates (NSE per crore per side; BSE cash buckets, options per crore of premium)
- `scripts/build_site.py`: builds `site/public/index.html` from `site/template.html`
- `pc/publish.py`: replaces the PC tracker's `publish.py`; pushes the PC's data files here

Build locally: `python scripts/build_site.py`, then open `site/public/index.html`.
