# StockUpdater

StockUpdater is a Windows-friendly stock workbook utility that replaces unreliable Excel `STOCKHISTORY()` output with Yahoo Finance data. It refreshes CMP, low, and high values in a copied workbook, and it also includes a desktop app with buttons to refresh prices, add a stock, and remove a stock.

The app uses the workbook structure dynamically instead of hardcoding columns. It preserves the original workbook during refresh runs, updates the output workbook end date to today by default, and keeps the spreadsheet formulas and formatting intact outside the cells that are intentionally replaced.

## Two Ways To Try It

### 1. Download the ready-made Windows app

Use the GitHub Releases page and download the ZIP asset for Windows.
For this workspace, the packaged asset is [Satyen Stock Updater Release.zip](</D:/Dad shares/satyen/Satyen Stock Updater Release.zip>).

After extracting it, keep the whole folder together and run:

```text
Satyen Stock Updater.exe
```

The packaged app folder contains:

- `Satyen Stock Updater.exe`
- `_internal/`
- the workbook needed to test the app

### 2. Run from source

Python 3.12 or newer is recommended.

Install dependencies:

```powershell
python -m pip install -r requirements.txt
```

Run the desktop app:

```powershell
python StockUpdaterApp.py
```

Run the command-line refresh:

```powershell
python -m StockUpdater.update_stocks "data\Satyen Share Prediction data updated 6th Juky 2026.xlsx"
```

Inspect only, without downloading or saving:

```powershell
python -m StockUpdater.update_stocks "data\Satyen Share Prediction data updated 6th Juky 2026.xlsx" --scan-only
```

## Test Workbook

This repo includes a public sample workbook here:

```text
sample-data\Satyen Share Prediction data updated 6th Juky 2026.xlsx
```

The source app code defaults to the workbook under `data/` for local development. If someone downloads the repo ZIP and wants to test it without changing code, they can either:

- copy the workbook from `sample-data/` into `data/`, or
- use the app's `Choose Workbook` button and point to the sample workbook directly

## What The Desktop App Does

- `Refresh Prices`: downloads market data and creates `Updated_<original filename>.xlsx`
- `Add New Stock`: adds a stock row while copying formulas and formatting from the previous stock row
- `Remove Stock`: removes the first row matching the entered ticker or share name

Close Excel before using Add or Remove, otherwise Windows may block saving.

## Build The Windows EXE

Run:

```text
build_windows_app.bat
```

The executable is created in:

```text
dist\Satyen Stock Updater\Satyen Stock Updater.exe
```

## Project Layout

- `StockUpdater/`: application source code
- `data/`: local development workbook and local backups
- `sample-data/`: public workbook copy for GitHub users to test
- `artifacts/`: local generated outputs and logs
- `dist/`: packaged Windows app output

## Expected Output

- `Updated_<original workbook>.xlsx`
- `failed_tickers.xlsx`
- `artifacts/logs/update.log`
- backup workbooks before Add or Remove actions

## Ticker Conversion

Ticker conversion is centralized in `StockUpdater/ticker_parser.py`.

Examples:

- `XNSE:TCS` becomes `TCS.NS`
- `XBOM:500325` becomes `500325.BO`

## Configuration

Edit `StockUpdater/config.py` to change defaults:

- maximum worker threads
- retry count
- request timeout
- output folder
- logging level
- automatic end-date behavior

Use `--no-auto-end-date` if you want to keep the workbook end date unchanged instead of setting `Data Setup!B3` to today.

## Troubleshooting

- If many tickers fail, check your internet connection and confirm the ticker exists on Yahoo Finance.
- If Add or Remove fails, close Excel and try again.
- If someone is testing from source, make sure they point the app to a real `.xlsx` workbook.

## Future Extension Points

The project is structured so new modules can be added later for RSI, MACD, moving averages, volume analysis, financial news, AI-generated analysis, and notifications through Telegram, WhatsApp, or email.
