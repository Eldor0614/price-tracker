# Material Price Tracker

Tracks daily prices of two materials from Investing.com and shows them on a web page with a **Download as Excel** button.

**Live page:** https://eldor0614.github.io/price-tracker/

| Material | Source | Currency |
|---|---|---|
| Aluminium (LME, MAL3) | [investing.com/commodities/aluminum](https://www.investing.com/commodities/aluminum) | USD |
| Polyvinyl Chloride Futures (DPVc1, Dalian) | [investing.com/commodities/pvc-com-futures](https://www.investing.com/commodities/pvc-com-futures) | CNY |

## Features

- **Web page**: current price, change (green ▲ / red ▼), last fetch time in Tashkent time, price chart per material, filterable history table.
- **Download as Excel**: a formatted workbook with three sheets:
  - **Dashboard**: latest prices, data status, and a price chart per material;
  - **History**: every fetch as an Excel table with filters, colour-coded changes;
  - **Chart data**: the numbers behind the charts.
- **Data quality check**: if the source has not traded for more than 5 days, the page and Excel flag it as **Stale**. The PVC quote on Investing.com has not updated since 7 March, and the page says so instead of presenting it as a current price.
- **Scheduled updates**: weekdays at 08:00, 12:00, 16:00 and 20:00 (Tashkent).

## Architecture

```
Windows Task Scheduler (cron)  ──►  publish.ps1
                                      ├─ scraper.py   Selenium + Chrome → Investing.com
                                      ├─ storage.py   data/prices.csv → docs/prices.xlsx, docs/data.json
                                      └─ git push     → GitHub
                                                          └─ GitHub Pages serves docs/ (index.html)
```

- `scraper.py` opens each page with Selenium, waits for the price element and reads it by its `data-test` attributes (stable test hooks rather than styling classes). Values are cleaned into numbers (`"2,744.20"` → `2744.2`, `"(+0.67%)"` → `0.67`).
- `storage.py` appends every fetch to `data/prices.csv` (the history) and rebuilds the Excel file and `data.json` from it.
- `docs/index.html` is a static page (HTML + CSS + Chart.js) that reads `data.json`. No backend server is needed.

## Why the schedule runs locally, not in the cloud

The scraper was first deployed to **GitHub Actions** (`.github/workflows/scrape.yml`). It failed there, so the workflow saves a screenshot and the page HTML as an artifact on failure. The artifact showed that Investing.com returns **HTTP 403** to the runner. The same test on a separate VPS gave the same 403, while a home connection works.

So the block is based on the IP reputation of datacenter addresses. Instead of bypassing it with proxies, scraping runs from a regular connection via Windows Task Scheduler, and the results are pushed to GitHub. The page stays on GitHub Pages and is always available. The workflow is kept as a manual, reproducible diagnostic.

Polite scraping: at most 4 runs a day, a 5 second pause between pages, and a clear error when a bot check appears.

## Run it locally

Requires Python 3.11+ and Google Chrome.

```powershell
git clone https://github.com/Eldor0614/price-tracker.git
cd price-tracker
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

python scraper.py                                  # scrape and rebuild Excel + JSON
python -m http.server 8000 --directory docs        # open http://localhost:8000
```

Set `HEADLESS=1` to run Chrome without a window.

### Schedule (Windows)

```powershell
$action   = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$PWD\publish.ps1`""
$triggers = 8, 12, 16, 20 | ForEach-Object { New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday, Tuesday, Wednesday, Thursday, Friday -At "$($_):00" }
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 15)
Register-ScheduledTask -TaskName "PriceTracker" -Action $action -Trigger $triggers -Settings $settings
```

Each run is logged to `logs/publish.log`.

## Project structure

```
scraper.py                  Selenium scraper, data cleaning, entry point
storage.py                  CSV history, Excel (openpyxl) and JSON export
publish.ps1                 scrape + commit + push, run by Task Scheduler
data/prices.csv             full fetch history
docs/index.html             web page (GitHub Pages)
docs/data.json              data for the page
docs/prices.xlsx            Excel download
.github/workflows/scrape.yml  manual CI run with debug artifacts
```

## Tech stack

Python 3.13 · Selenium 4 · pandas · openpyxl · Chart.js · GitHub Pages · Windows Task Scheduler

## Limitations and next steps

- Updates depend on the local machine being on. A residential-IP host (for example a small always-on home device) would remove this dependency.
- The PVC source on Investing.com is stale since 7 March. A different source for Dalian PVC would be needed for live values.
- Backfill daily history from the Historical Data pages so charts show longer trends from day one.
- Run the scraper under a dedicated non-admin user and add unit tests for the cleaning functions.
