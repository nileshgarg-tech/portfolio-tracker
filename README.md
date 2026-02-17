# Portfolio Tracker

A local portfolio tracker that reads **Webull CSV exports**, enriches them with
live market data via **yfinance**, and produces a fully formatted
**Bloomberg-style Excel workbook** — no API keys, no credentials, no data
leaves your machine.

---

## Features

- Parses Webull order history CSV exports (filled orders only)
- Tracks deposits and computes a correct running cash balance, including
  deposits that fall on weekends or market holidays
- Fetches daily closing prices and reference data (sector, industry, beta)
  via yfinance
- Auto-classifies asset types: Equities use `sector`, ETFs use `category`,
  commodity ETFs (gold, silver, etc.) are grouped as **Commodities**
- Outputs a multi-sheet Excel workbook with Bloomberg Terminal styling

---

## Output Sheets

| Sheet | Description |
|---|---|
| `Trade_Log` | Chronological log of all deposits and filled trades with running cash balance |
| `Market_Data` | Daily closing prices for every traded ticker |
| `Reference_Data` | Company name, sector, industry, country, beta, asset type |
| `Daily_Units` | Shares held per ticker per trading day |
| `Daily_Cash` | End-of-day cash balance per trading day |
| `Positions` | Open positions with live Excel formulas for P&L and portfolio weight |
| `Equity_Curve` | Daily NAV, returns, cumulative return, drawdown |
| `Sector_Exposure` | Sector breakdown including Cash & Equivalents |
| `Dashboard` | Key metrics panel + equity curve, sector pie, and position bar charts |

---

## Folder Structure

```
portfolio-tracker/
├── data/              # Drop your Webull CSV exports here (gitignored)
├── output/            # Generated Excel workbook (gitignored)
├── scripts/
│   ├── build_portfolio.py   # Step 1 — builds Trade_Log sheet
│   └── build_sheets.py      # Step 2 — builds all other sheets
├── .gitignore
├── requirements.txt
└── README.md
```

---

## Setup

```bash
git clone https://github.com/your-username/portfolio-tracker.git
cd portfolio-tracker
pip install -r requirements.txt
```

---

## Usage

### 1. Export your data from Webull

In the Webull app or website:
- Go to **Orders** → export as CSV → save to `data/my_orders.csv`
- Create a `data/deposits.csv` with your deposit history:

```csv
Date,Type,Amount
2026-02-06,Deposit,100.00
2026-02-09,Deposit,84.00
```

### 2. Build the Trade Log

```bash
python3 scripts/build_portfolio.py
```

This reads all CSVs in `data/`, filters for filled orders, merges deposits,
and writes `output/portfolio.xlsx` with the `Trade_Log` sheet.

### 3. Build all sheets

```bash
python3 scripts/build_sheets.py
```

This fetches live market data and adds all remaining sheets to the workbook.
The `Trade_Log` sheet is never overwritten.

### Refresh after new exports

Drop the new CSV into `data/` and re-run both scripts in order:

```bash
python3 scripts/build_portfolio.py && python3 scripts/build_sheets.py
```

---

## Formula-Driven Cells

The following cells use live Excel formulas — they recalculate automatically
if you update `Market_Data` with new prices:

- `Positions` → Current Price, Cost Basis, Market Value, Unrealized P&L, P&L %, Portfolio Weight
- `Equity_Curve` → Total NAV, Daily Return, Cumulative Return, Drawdown
- `Sector_Exposure` → Portfolio Weight per sector
- `Dashboard` → All metric values

---

## Notes

- **No credentials or API keys required.** yfinance fetches public market data.
- **Your data never leaves your machine.** `data/` and `output/` are gitignored.
- **Sector classification is automatic.** Equities use yfinance `sector`,
  ETFs use `category`, commodity ETFs are grouped as Commodities, cash is
  shown as Cash & Equivalents.
- Prices from yfinance are end-of-day closing prices and may differ slightly
  from your broker's real-time values.

---

## Requirements

- Python 3.10+
- See `requirements.txt`
