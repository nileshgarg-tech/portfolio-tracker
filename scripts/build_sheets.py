#!/usr/bin/env python3
"""
Full portfolio tracker builder.
Adds: Market_Data, Reference_Data, Daily_Units, Daily_Cash,
      Positions, Equity_Curve, Sector_Exposure, Dashboard
on top of the existing Trade_Log sheet (never overwritten).

Bloomberg Terminal styling: dark navy headers, green/red P&L,
zebra striping, Segoe UI font, no gridlines.
"""

import warnings; warnings.filterwarnings('ignore')
import pandas as pd
import numpy as np
from pathlib import Path
from datetime import date, timedelta
import yfinance as yf
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule

BASE     = Path(__file__).resolve().parent.parent
OUT_FILE = BASE / "output" / "portfolio.xlsx"

# ─── Palette ──────────────────────────────────────────────────────────────────
C_NAV_BG   = "1C2541"  # dark navy header
C_NAV_FG   = "FFFFFF"  # white text
C_GREEN    = "007A33"  # positive
C_RED      = "B81D13"  # negative
C_ACCENT   = "2E86AB"  # blue accent
C_ZEBRA_A  = "EDF2F4"  # light stripe
C_ZEBRA_B  = "FFFFFF"  # white stripe
C_DASH_BG  = "0D1B2A"  # dashboard dark background
C_GOLD     = "F0A500"  # dashboard accent
FONT       = "Segoe UI"

# ─── Style helpers ─────────────────────────────────────────────────────────────
def fill(hex_color): return PatternFill("solid", fgColor=hex_color)
def font(bold=False, color="000000", size=9, italic=False):
    return Font(name=FONT, bold=bold, color=color, size=size, italic=italic)
def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
def border_bottom():
    s = Side(style='thin', color='CCCCCC')
    return Border(bottom=s)

def header_row(ws, row, ncols, height=22):
    ws.row_dimensions[row].height = height
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill      = fill(C_NAV_BG)
        cell.font      = font(bold=True, color=C_NAV_FG, size=10)
        cell.alignment = align("center")

def data_row(ws, row, ncols, even=True):
    bg = C_ZEBRA_A if even else C_ZEBRA_B
    ws.row_dimensions[row].height = 16
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        if cell.fill.fill_type == "none":
            cell.fill = fill(bg)
        cell.font      = font(size=9)
        cell.alignment = align()

def wc(ws, col, width): ws.column_dimensions[get_column_letter(col)].width = width
def hide_grid(ws): ws.sheet_view.showGridLines = False
def freeze(ws, row=1): ws.freeze_panes = f"A{row+1}"

def cell(ws, r, c, value=None, bold=False, clr="000000", halign="left",
         fmt=None, bg=None, size=9, italic=False, formula=None):
    cc = ws.cell(row=r, column=c)
    cc.value     = formula if formula else value
    cc.font      = font(bold=bold, color=clr, size=size, italic=italic)
    cc.alignment = align(halign)
    if fmt: cc.number_format = fmt
    if bg:  cc.fill = fill(bg)
    return cc

def delete_sheets_except(wb, keep):
    for name in [s for s in wb.sheetnames if s not in keep]:
        del wb[name]

def or_sheet(wb, name):
    """Get or create a sheet, clearing it if it already exists."""
    if name in wb.sheetnames:
        ws = wb[name]
        ws.delete_rows(1, ws.max_row + 1)
    else:
        ws = wb.create_sheet(name)
    return ws

# ─── 1. Read Trade_Log ─────────────────────────────────────────────────────────
print("Reading Trade_Log …")
tl = pd.read_excel(OUT_FILE, sheet_name="Trade_Log")
tl["Date"] = pd.to_datetime(tl["Date"], format="mixed")

trades   = tl[tl["Ticker"] != "CASH"].copy()
deposits = tl[tl["Ticker"] == "CASH"].copy()

all_tickers  = sorted(trades["Ticker"].unique().tolist())
print(f"All traded tickers: {all_tickers}")

start_date = tl["Date"].min().normalize().date()
end_date   = date.today()
print(f"Date range: {start_date} → {end_date}")

# ─── 2. Fetch Market Data ──────────────────────────────────────────────────────
print("\nFetching market data …")
price_series = {}
for tk in all_tickers:
    try:
        hist = yf.Ticker(tk).history(
            start=start_date.strftime('%Y-%m-%d'),
            end=(end_date + timedelta(days=1)).strftime('%Y-%m-%d'),
            auto_adjust=True
        )
        if not hist.empty:
            hist.index = hist.index.tz_localize(None).normalize()
            price_series[tk] = hist['Close'].round(4)
            print(f"  {tk}: {len(hist)} sessions")
        else:
            print(f"  {tk}: no data")
            price_series[tk] = pd.Series(dtype=float)
    except Exception as e:
        print(f"  {tk}: error — {e}")
        price_series[tk] = pd.Series(dtype=float)

# Build aligned price DataFrame (trading days only)
all_price_dates = sorted(set(
    d for tk in all_tickers for d in price_series[tk].index
))

prices_df = pd.DataFrame({"Date": all_price_dates})
for tk in all_tickers:
    s = price_series[tk]
    prices_df[tk] = prices_df["Date"].map(lambda d, s=s: float(s.get(d, np.nan)))
# Forward-fill any gaps
prices_df[all_tickers] = prices_df[all_tickers].ffill()
prices_df["Date"] = prices_df["Date"].dt.date
print(f"Market data: {len(prices_df)} trading days × {len(all_tickers)} tickers")

# ─── 3. Fetch Reference Data ───────────────────────────────────────────────────
print("\nFetching reference data …")
ref_rows = []
for tk in all_tickers:
    try:
        info = yf.Ticker(tk).info
        quote_type = info.get("quoteType", "EQUITY")
        category   = info.get("category", "") or ""

        COMMODITY_KEYWORDS = {"gold","silver","precious","commodit",
                              "metal","energy","oil","gas","copper","platinum"}
        if quote_type == "EQUITY":
            sector = info.get("sector") or "N/A"
        elif quote_type == "ETF":
            if any(kw in category.lower() for kw in COMMODITY_KEYWORDS):
                sector = "Commodities"
            else:
                sector = category if category else "ETF"
        else:
            sector = quote_type.title() if quote_type else "N/A"

        ref_rows.append({
            "Ticker":     tk,
            "Name":       info.get("longName") or info.get("shortName", tk),
            "Sector":     sector,
            "Industry":   info.get("industry") or "N/A",
            "Country":    info.get("country")  or "N/A",
            "Beta":       info.get("beta"),
            "Quote_Type": quote_type,
            "Category":   category or "N/A",
        })
        print(f"  {tk} [{quote_type}]: {sector}")
    except Exception as e:
        print(f"  {tk}: ref error — {e}")
        ref_rows.append({"Ticker":tk,"Name":tk,"Sector":"N/A","Industry":"N/A",
                         "Country":"N/A","Beta":None,"Quote_Type":"N/A","Category":"N/A"})
ref_df = pd.DataFrame(ref_rows)

# ─── 4. Daily Units (shares held each trading day) ────────────────────────────
trades_sorted = trades.sort_values("Date").copy()
trades_sorted["trade_date"] = trades_sorted["Date"].dt.date

running = {tk: 0.0 for tk in all_tickers}
units_rows = []
for d in prices_df["Date"]:
    day_trades = trades_sorted[trades_sorted["trade_date"] == d]
    for _, r in day_trades.iterrows():
        if r["Action"] == "Buy":
            running[r["Ticker"]] += r["Shares"]
        else:
            running[r["Ticker"]] -= r["Shares"]
    units_rows.append({"Date": d, **{tk: round(running[tk], 6) for tk in all_tickers}})

units_df = pd.DataFrame(units_rows)

# ─── 5. Daily Cash ─────────────────────────────────────────────────────────────
cash_events = []
for _, r in tl.iterrows():
    cash_events.append({"date": pd.to_datetime(r["Date"]).date(),
                        "effect": -r["Net_Cost"]})   # -Net_Cost = actual cash flow
events_df = pd.DataFrame(cash_events).sort_values("date")

running_cash = 0.0
cash_rows    = []
prev_td      = None   # previous trading day
for d in prices_df["Date"]:
    if prev_td is None:
        # First trading day: capture everything up to and including today
        mask = events_df["date"] <= d
    else:
        # Subsequent days: capture everything AFTER the last trading day
        # (picks up weekend/holiday deposits that fell between sessions)
        mask = (events_df["date"] > prev_td) & (events_df["date"] <= d)
    running_cash += events_df[mask]["effect"].sum()
    cash_rows.append({"Date": d, "Cash_Balance": round(running_cash, 4)})
    prev_td = d
cash_df = pd.DataFrame(cash_rows)

# ─── 6. Current Positions (Python-computed avg cost) ──────────────────────────
pos = {}
for _, r in trades_sorted.iterrows():
    tk = r["Ticker"]
    if tk not in pos:
        pos[tk] = {"Shares": 0.0, "Total_Cost": 0.0}
    if r["Action"] == "Buy":
        pos[tk]["Shares"]     += r["Shares"]
        pos[tk]["Total_Cost"] += r["Net_Cost"]
    else:
        avg = pos[tk]["Total_Cost"] / pos[tk]["Shares"] if pos[tk]["Shares"] else 0
        pos[tk]["Total_Cost"] -= avg * r["Shares"]
        pos[tk]["Shares"]     -= r["Shares"]

pos_rows = []
for tk in sorted(pos.keys()):
    sh = round(pos[tk]["Shares"], 6)
    if sh <= 0:
        continue
    avg = round(pos[tk]["Total_Cost"] / sh, 4)
    pos_rows.append({"Ticker": tk, "Shares": sh, "Avg_Cost": avg})
pos_df = pd.DataFrame(pos_rows)
current_tickers = pos_df["Ticker"].tolist()

# ─── 7. Equity Curve (Python base values, Excel formulas for derived metrics) ─
latest_price = {}
for tk in all_tickers:
    s = price_series[tk]
    latest_price[tk] = float(s.iloc[-1]) if not s.empty else 0.0

equity_rows = []
for _, u_row in units_df.iterrows():
    d = u_row["Date"]
    cash = cash_df[cash_df["Date"] == d]["Cash_Balance"].values[0]
    inv  = sum(u_row[tk] * (prices_df[prices_df["Date"] == d][tk].values[0]
                             if len(prices_df[prices_df["Date"] == d]) else 0)
               for tk in all_tickers)
    equity_rows.append({"Date": d,
                         "Cash": round(cash, 4),
                         "Invested_Value": round(inv, 4)})
eq_df = pd.DataFrame(equity_rows)
# Total_NAV, returns, drawdown will be Excel formulas in the sheet

# ─── 8. Sector Exposure ────────────────────────────────────────────────────────
sector_map = dict(zip(ref_df["Ticker"], ref_df["Sector"].fillna("N/A")))
sec_vals = {}
for _, r in pos_df.iterrows():
    tk  = r["Ticker"]
    sec = sector_map.get(tk, "N/A") or "N/A"
    mv  = r["Shares"] * latest_price.get(tk, 0)
    sec_vals[sec] = sec_vals.get(sec, 0) + mv

# Add cash as its own sector
cash_balance_final = cash_rows[-1]["Cash_Balance"]
sec_vals["Cash & Equivalents"] = cash_balance_final

# Sort: Cash last, rest alphabetical
def sec_sort_key(k): return ("z" + k) if k == "Cash & Equivalents" else k
sec_df = pd.DataFrame([{"Sector": k, "Market_Value": round(v, 4)}
                        for k, v in sorted(sec_vals.items(), key=lambda x: sec_sort_key(x[0]))])
total_mv = sec_df["Market_Value"].sum()

# ─── 9. Dashboard metrics ──────────────────────────────────────────────────────
total_deposited = deposits["Gross_Value"].sum()
total_invested  = sum(r["Shares"] * latest_price.get(r["Ticker"], 0)
                      for _, r in pos_df.iterrows())
total_cost_basis = sum(r["Shares"] * r["Avg_Cost"] for _, r in pos_df.iterrows())
total_nav   = cash_rows[-1]["Cash_Balance"] + total_invested
total_unrealized = total_invested - total_cost_basis

# Equity curve for Sharpe / drawdown
navs = []
running_cash_tmp = 0.0
for _, u_row in units_df.iterrows():
    d    = u_row["Date"]
    running_cash_tmp = cash_df[cash_df["Date"] == d]["Cash_Balance"].values[0]
    inv  = sum(u_row[tk] * (prices_df[prices_df["Date"] == d][tk].values[0]
                             if len(prices_df[prices_df["Date"] == d]) else 0)
               for tk in all_tickers)
    navs.append(running_cash_tmp + inv)

navs = np.array(navs)
daily_rets = np.diff(navs) / navs[:-1]
sharpe     = (daily_rets.mean() / daily_rets.std() * np.sqrt(252)
              if daily_rets.std() > 0 else 0)
running_max = np.maximum.accumulate(navs)
drawdowns   = (navs - running_max) / running_max
max_dd      = drawdowns.min()
total_return = (total_nav - total_deposited) / total_deposited

# ─── 10. Open workbook ─────────────────────────────────────────────────────────
print("\nOpening workbook …")
wb = openpyxl.load_workbook(OUT_FILE)
KEEP = {"Trade_Log"}
SHEETS_TO_BUILD = ["Market_Data","Reference_Data","Daily_Units","Daily_Cash",
                   "Positions","Equity_Curve","Sector_Exposure","Dashboard"]
for name in SHEETS_TO_BUILD:
    if name in wb.sheetnames:
        del wb[name]

# ─── SHEET: Market_Data ───────────────────────────────────────────────────────
print("Writing Market_Data …")
ws_md = wb.create_sheet("Market_Data")
hide_grid(ws_md); freeze(ws_md)
headers_md = ["Date"] + all_tickers
for c, h in enumerate(headers_md, 1):
    ws_md.cell(row=1, column=c, value=h)
header_row(ws_md, 1, len(headers_md))
wc(ws_md, 1, 14)
for c in range(2, len(headers_md)+1): wc(ws_md, c, 12)

for r_idx, row in prices_df.iterrows():
    r = r_idx + 2
    even = r_idx % 2 == 0
    cell(ws_md, r, 1, row["Date"], bg=C_ZEBRA_A if even else C_ZEBRA_B,
         fmt="YYYY-MM-DD", halign="center")
    for c_idx, tk in enumerate(all_tickers, 2):
        v = row[tk]
        cc = ws_md.cell(row=r, column=c_idx)
        cc.value          = None if pd.isna(v) else round(v, 4)
        cc.number_format  = '$#,##0.0000'
        cc.font           = font(size=9)
        cc.alignment      = align("right")
        cc.fill           = fill(C_ZEBRA_A if even else C_ZEBRA_B)

# ─── SHEET: Reference_Data ────────────────────────────────────────────────────
print("Writing Reference_Data …")
ws_rd = wb.create_sheet("Reference_Data")
hide_grid(ws_rd); freeze(ws_rd)
headers_rd = ["Ticker","Name","Sector","Industry","Country","Beta","Quote_Type","Category"]
widths_rd  = [8, 38, 22, 28, 12, 8, 12, 28]
for c, (h, w) in enumerate(zip(headers_rd, widths_rd), 1):
    ws_rd.cell(row=1, column=c, value=h)
    wc(ws_rd, c, w)
header_row(ws_rd, 1, len(headers_rd))

for r_idx, row in ref_df.iterrows():
    r    = r_idx + 2
    even = r_idx % 2 == 0
    bg   = C_ZEBRA_A if even else C_ZEBRA_B
    vals = [row["Ticker"], row["Name"], row["Sector"], row["Industry"],
            row["Country"], row["Beta"], row["Quote_Type"], row["Category"]]
    fmts = [None, None, None, None, None, "0.00", None, None]
    alns = ["center","left","left","left","center","center","center","left"]
    for c, (v, fmt, aln) in enumerate(zip(vals, fmts, alns), 1):
        cc = ws_rd.cell(row=r, column=c)
        cc.value          = v
        cc.font           = font(size=9)
        cc.alignment      = align(aln)
        cc.fill           = fill(bg)
        if fmt: cc.number_format = fmt

# ─── SHEET: Daily_Units ───────────────────────────────────────────────────────
print("Writing Daily_Units …")
ws_du = wb.create_sheet("Daily_Units")
hide_grid(ws_du); freeze(ws_du)
headers_du = ["Date"] + all_tickers
for c, h in enumerate(headers_du, 1):
    ws_du.cell(row=1, column=c, value=h)
header_row(ws_du, 1, len(headers_du))
wc(ws_du, 1, 14)
for c in range(2, len(headers_du)+1): wc(ws_du, c, 10)

for r_idx, row in units_df.iterrows():
    r = r_idx + 2; even = r_idx % 2 == 0
    bg = C_ZEBRA_A if even else C_ZEBRA_B
    cc = ws_du.cell(row=r, column=1)
    cc.value = row["Date"]; cc.number_format = "YYYY-MM-DD"
    cc.font = font(size=9); cc.alignment = align("center"); cc.fill = fill(bg)
    for c_idx, tk in enumerate(all_tickers, 2):
        cc = ws_du.cell(row=r, column=c_idx)
        cc.value = row[tk]; cc.number_format = "#,##0.0000"
        cc.font = font(size=9); cc.alignment = align("right"); cc.fill = fill(bg)

# ─── SHEET: Daily_Cash ────────────────────────────────────────────────────────
print("Writing Daily_Cash …")
ws_dc = wb.create_sheet("Daily_Cash")
hide_grid(ws_dc); freeze(ws_dc)
for c, h in enumerate(["Date","Cash_Balance"], 1):
    ws_dc.cell(row=1, column=c, value=h)
header_row(ws_dc, 1, 2)
wc(ws_dc, 1, 16); wc(ws_dc, 2, 18)

for r_idx, row in cash_df.iterrows():
    r = r_idx + 2; even = r_idx % 2 == 0
    bg = C_ZEBRA_A if even else C_ZEBRA_B
    cc = ws_dc.cell(row=r, column=1)
    cc.value = row["Date"]; cc.number_format = "YYYY-MM-DD"
    cc.font = font(size=9); cc.alignment = align("center"); cc.fill = fill(bg)
    cc2 = ws_dc.cell(row=r, column=2)
    cc2.value = row["Cash_Balance"]; cc2.number_format = '$#,##0.00'
    cc2.font = font(size=9); cc2.alignment = align("right"); cc2.fill = fill(bg)

# ─── SHEET: Positions ─────────────────────────────────────────────────────────
# Columns: Ticker | Name | Shares | Avg_Cost | Current_Price |
#          Cost_Basis | Market_Value | Unrealized_P&L | P&L_% | Portfolio_Weight
# Current_Price, Cost_Basis, Market_Value, P&L, Weight → Excel formulas
print("Writing Positions …")
ws_pos = wb.create_sheet("Positions")
hide_grid(ws_pos); freeze(ws_pos)

pos_headers = ["Ticker","Name","Shares","Avg_Cost","Current_Price",
               "Cost_Basis","Market_Value","Unrealized_P&L","P&L_%","Portfolio_Weight"]
pos_widths  = [8, 38, 10, 12, 14, 14, 14, 16, 10, 17]
for c, (h, w) in enumerate(zip(pos_headers, pos_widths), 1):
    ws_pos.cell(row=1, column=c, value=h)
    wc(ws_pos, c, w)
header_row(ws_pos, 1, len(pos_headers))

n_pos = len(pos_df)
md_last_row = len(prices_df) + 1   # last data row in Market_Data

for r_idx, row in pos_df.iterrows():
    r = r_idx + 2
    tk = row["Ticker"]
    even = r_idx % 2 == 0
    bg = C_ZEBRA_A if even else C_ZEBRA_B
    ws_pos.row_dimensions[r].height = 18

    # Find which column the ticker is in Market_Data (B=2 for first ticker)
    md_col = all_tickers.index(tk) + 2   # 1-based column in Market_Data
    md_col_letter = get_column_letter(md_col)

    last_pos_row = n_pos + 1  # last data row in Positions

    def pc(col, val=None, fmt=None, fa=None, bold=False, clr="000000"):
        cc = ws_pos.cell(row=r, column=col)
        cc.value     = fa if fa else val
        cc.font      = font(size=9, bold=bold, color=clr)
        cc.fill      = fill(bg)
        cc.alignment = align("right" if col > 2 else ("center" if col == 1 else "left"))
        if fmt: cc.number_format = fmt
        return cc

    # A: Ticker
    pc(1, tk)
    ws_pos.cell(r,1).alignment = align("center")
    # B: Name — VLOOKUP from Reference_Data
    cc = ws_pos.cell(row=r, column=2)
    cc.value     = f'=IFERROR(VLOOKUP(A{r},Reference_Data!$A:$B,2,0),A{r})'
    cc.font      = font(size=9); cc.fill = fill(bg); cc.alignment = align("left")
    # C: Shares (Python-computed, static)
    pc(3, row["Shares"], fmt="#,##0.0000")
    # D: Avg_Cost (Python-computed, static)
    pc(4, row["Avg_Cost"], fmt="$#,##0.0000")
    # E: Current_Price — INDEX into Market_Data last row, correct ticker column
    pc(5, fa=f'=INDEX(Market_Data!${md_col_letter}:${md_col_letter},COUNTA(Market_Data!${md_col_letter}:${md_col_letter}))',
       fmt="$#,##0.0000")
    # F: Cost_Basis = Shares × Avg_Cost
    pc(6, fa=f'=C{r}*D{r}', fmt="$#,##0.00")
    # G: Market_Value = Shares × Current_Price
    pc(7, fa=f'=C{r}*E{r}', fmt="$#,##0.00")
    # H: Unrealized P&L = Market_Value - Cost_Basis
    pc(8, fa=f'=G{r}-F{r}', fmt="$#,##0.00")
    # I: P&L %
    pc(9, fa=f'=IFERROR(H{r}/F{r},0)', fmt='0.00%')
    # J: Portfolio Weight
    pc(10, fa=f'=IFERROR(G{r}/SUM($G$2:$G${last_pos_row}),0)', fmt='0.00%')

# Conditional formatting: green/red on P&L columns (H, I)
from openpyxl.formatting.rule import CellIsRule
green_fill = PatternFill(start_color=C_GREEN, end_color=C_GREEN, fill_type="solid")
red_fill   = PatternFill(start_color=C_RED,   end_color=C_RED,   fill_type="solid")
green_font = Font(name=FONT, color="FFFFFF", bold=True, size=9)
red_font   = Font(name=FONT, color="FFFFFF", bold=True, size=9)
pnl_range  = f"H2:I{n_pos+1}"
ws_pos.conditional_formatting.add(pnl_range,
    CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill, font=green_font))
ws_pos.conditional_formatting.add(pnl_range,
    CellIsRule(operator="lessThan",    formula=["0"], fill=red_fill,   font=red_font))

# ─── SHEET: Equity_Curve ──────────────────────────────────────────────────────
# Columns: Date | Cash | Invested_Value | Total_NAV | Daily_Return |
#          Cumulative_Return | Drawdown
# Total_NAV, Daily_Return, Cumulative_Return, Drawdown → Excel formulas
print("Writing Equity_Curve …")
ws_eq = wb.create_sheet("Equity_Curve")
hide_grid(ws_eq); freeze(ws_eq)

eq_headers = ["Date","Cash","Invested_Value","Total_NAV",
              "Daily_Return","Cumulative_Return","Drawdown"]
eq_widths   = [14, 14, 16, 14, 14, 18, 14]
for c, (h, w) in enumerate(zip(eq_headers, eq_widths), 1):
    ws_eq.cell(row=1, column=c, value=h)
    wc(ws_eq, c, w)
header_row(ws_eq, 1, len(eq_headers))

n_eq = len(eq_df)
for r_idx, row in eq_df.iterrows():
    r = r_idx + 2; even = r_idx % 2 == 0
    bg = C_ZEBRA_A if even else C_ZEBRA_B
    ws_eq.row_dimensions[r].height = 16

    def ec(col, val=None, fmt=None, fa=None):
        cc = ws_eq.cell(row=r, column=col)
        cc.value     = fa if fa else val
        cc.font      = font(size=9)
        cc.fill      = fill(bg)
        cc.alignment = align("right" if col > 1 else "center")
        if fmt: cc.number_format = fmt
        return cc

    # A: Date
    ec(1, row["Date"], fmt="YYYY-MM-DD")
    # B: Cash (static)
    ec(2, row["Cash"], fmt='$#,##0.00')
    # C: Invested_Value (static)
    ec(3, row["Invested_Value"], fmt='$#,##0.00')
    # D: Total_NAV = Cash + Invested_Value (formula)
    ec(4, fa=f'=B{r}+C{r}', fmt='$#,##0.00')
    # E: Daily_Return (formula)
    if r == 2:
        ec(5, 0, fmt='0.00%')
    else:
        ec(5, fa=f'=IFERROR((D{r}-D{r-1})/D{r-1},0)', fmt='0.00%')
    # F: Cumulative_Return (formula from first NAV)
    ec(6, fa=f'=IFERROR((D{r}-D$2)/D$2,0)', fmt='0.00%')
    # G: Drawdown = (NAV - running_max) / running_max (formula)
    ec(7, fa=f'=IFERROR((D{r}-MAX($D$2:D{r}))/MAX($D$2:D{r}),0)', fmt='0.00%')

# Conditional formatting: Daily_Return green/red (col E)
eq_ret_range = f"E2:G{n_eq+1}"
ws_eq.conditional_formatting.add(eq_ret_range,
    CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill, font=green_font))
ws_eq.conditional_formatting.add(eq_ret_range,
    CellIsRule(operator="lessThan",    formula=["0"], fill=red_fill,   font=red_font))

# ─── SHEET: Sector_Exposure ───────────────────────────────────────────────────
# Columns: Sector | Market_Value | Portfolio_Weight (formula)
print("Writing Sector_Exposure …")
ws_se = wb.create_sheet("Sector_Exposure")
hide_grid(ws_se); freeze(ws_se)

se_headers = ["Sector","Market_Value","Portfolio_Weight"]
se_widths   = [30, 16, 18]
for c, (h, w) in enumerate(zip(se_headers, se_widths), 1):
    ws_se.cell(row=1, column=c, value=h)
    wc(ws_se, c, w)
header_row(ws_se, 1, len(se_headers))

n_se = len(sec_df)
for r_idx, row in sec_df.iterrows():
    r = r_idx + 2; even = r_idx % 2 == 0
    bg = C_ZEBRA_A if even else C_ZEBRA_B
    ws_se.row_dimensions[r].height = 16

    cc = ws_se.cell(row=r, column=1)
    cc.value = row["Sector"]; cc.font = font(size=9)
    cc.fill = fill(bg); cc.alignment = align("left")

    cc2 = ws_se.cell(row=r, column=2)
    cc2.value = row["Market_Value"]; cc2.number_format = '$#,##0.00'
    cc2.font = font(size=9, bold=True); cc2.fill = fill(bg); cc2.alignment = align("right")

    # Weight = this sector MV / SUM of all sector MVs (formula)
    cc3 = ws_se.cell(row=r, column=3)
    cc3.value  = f'=IFERROR(B{r}/SUM($B$2:$B${n_se+1}),0)'
    cc3.number_format = '0.00%'; cc3.font = font(size=9)
    cc3.fill = fill(bg); cc3.alignment = align("right")

# Total row
r_tot = n_se + 2
ws_se.row_dimensions[r_tot].height = 18
for c in range(1, 4):
    ws_se.cell(row=r_tot, column=c).fill = fill(C_NAV_BG)
    ws_se.cell(row=r_tot, column=c).font = font(bold=True, color=C_NAV_FG, size=9)
ws_se.cell(r_tot,1).value = "TOTAL"
ws_se.cell(r_tot,1).alignment = align("center")
ws_se.cell(r_tot,2).value = f'=SUM(B2:B{n_se+1})'
ws_se.cell(r_tot,2).number_format = '$#,##0.00'
ws_se.cell(r_tot,2).alignment = align("right")
ws_se.cell(r_tot,3).value = '=SUM(C2:C' + str(n_se+1) + ')'
ws_se.cell(r_tot,3).number_format = '0.00%'
ws_se.cell(r_tot,3).alignment = align("right")

# ─── SHEET: Dashboard ─────────────────────────────────────────────────────────
print("Writing Dashboard …")
ws_db = wb.create_sheet("Dashboard")
hide_grid(ws_db)
ws_db.sheet_view.showGridLines = False
ws_db.sheet_properties.tabColor = "F0A500"

# Column widths
for c in range(1, 20): wc(ws_db, c, 4)
wc(ws_db, 1, 2); wc(ws_db, 2, 18); wc(ws_db, 3, 16)
wc(ws_db, 5, 18); wc(ws_db, 6, 16)
wc(ws_db, 8, 18); wc(ws_db, 9, 16)

# ── Title banner
ws_db.row_dimensions[1].height = 32
ws_db.row_dimensions[2].height = 6
for c in range(1, 12):
    ws_db.cell(row=1, column=c).fill = fill(C_NAV_BG)
cc = ws_db.cell(row=1, column=2, value="PORTFOLIO TRACKER  |  BLOOMBERG STYLE")
cc.font = Font(name=FONT, bold=True, color=C_GOLD, size=14)
cc.alignment = align("left", "center")

# ── Helper to write a metric box (label in col, value in col+1)
eq_last = n_eq + 1   # last data row in Equity_Curve

def metric(r, label_col, label, value_formula, fmt, clr=None):
    ws_db.row_dimensions[r].height = 22
    lc = ws_db.cell(row=r, column=label_col, value=label)
    lc.font = Font(name=FONT, bold=True, color="888888", size=9)
    lc.alignment = align("left", "center")

    vc = ws_db.cell(row=r, column=label_col+1, value=value_formula)
    vc.font = Font(name=FONT, bold=True, color=clr or "000000", size=14)
    vc.number_format = fmt
    vc.alignment = align("right", "center")
    return vc

# Section header helper
def sec_header(r, col, text, n_merge=2):
    ws_db.row_dimensions[r].height = 18
    cc = ws_db.cell(row=r, column=col, value=text)
    cc.font = Font(name=FONT, bold=True, color=C_NAV_FG, size=9)
    cc.fill = fill(C_NAV_BG); cc.alignment = align("left", "center")
    ws_db.merge_cells(start_row=r, start_column=col,
                      end_row=r, end_column=col+n_merge-1)

# ── Metrics block
sec_header(3, 2, "📈  PORTFOLIO SNAPSHOT", n_merge=2)
metric(4, 2, "Total NAV",
       f'=Equity_Curve!D{eq_last}', '$#,##0.00', C_ACCENT)
metric(5, 2, "Total Deposited",
       f'=SUM(Daily_Cash!B2:B{len(cash_df)+1})-Daily_Cash!B{len(cash_df)+1}+Daily_Cash!B{len(cash_df)+1}',
       '$#,##0.00', "000000")

# Simpler: just use hardcoded deposited total as formula from Daily_Cash
# Total deposited = last cash balance + total cost of open positions - sell proceeds
# Actually easiest: reference total invested cost
ws_db.cell(5,3).value = total_deposited   # static since deposits don't change with prices
ws_db.cell(5,3).number_format = '$#,##0.00'
ws_db.cell(5,3).font = Font(name=FONT, bold=True, size=14, color="000000")
ws_db.cell(5,3).alignment = align("right","center")
ws_db.cell(5,2).value = "Total Deposited"
ws_db.cell(5,2).font = Font(name=FONT, bold=True, color="888888", size=9)

metric(6, 2, "Total Return",
       f'=IFERROR((Equity_Curve!D{eq_last}-{total_deposited})/{total_deposited},0)',
       '0.00%', C_GREEN if total_return >= 0 else C_RED)

metric(7, 2, "Unrealized P&L",
       f'=SUM(Positions!H2:H{n_pos+1})', '$#,##0.00',
       C_GREEN if total_unrealized >= 0 else C_RED)

metric(8, 2, "Cash Balance",
       f'=Daily_Cash!B{len(cash_df)+1}', '$#,##0.00', "000000")

metric(9, 2, "Invested Value",
       f'=SUM(Positions!G2:G{n_pos+1})', '$#,##0.00', C_ACCENT)

# ── Risk metrics block
sec_header(3, 5, "📊  RISK METRICS", n_merge=2)
ws_db.cell(4, 5).value = "Sharpe Ratio (ann.)"
ws_db.cell(4, 5).font = Font(name=FONT, bold=True, color="888888", size=9)
ws_db.cell(4, 5).alignment = align("left","center")
ws_db.cell(4, 6).value = round(sharpe, 4)
ws_db.cell(4, 6).number_format = "0.0000"
ws_db.cell(4, 6).font = Font(name=FONT, bold=True, size=14,
                               color=C_GREEN if sharpe >= 0 else C_RED)
ws_db.cell(4, 6).alignment = align("right","center")

ws_db.cell(5, 5).value = "Max Drawdown"
ws_db.cell(5, 5).font = Font(name=FONT, bold=True, color="888888", size=9)
ws_db.cell(5, 5).alignment = align("left","center")
ws_db.cell(5, 6).value = f'=MIN(Equity_Curve!G2:G{eq_last})'
ws_db.cell(5, 6).number_format = '0.00%'
ws_db.cell(5, 6).font = Font(name=FONT, bold=True, size=14, color=C_RED)
ws_db.cell(5, 6).alignment = align("right","center")

ws_db.cell(6, 5).value = "Trading Days"
ws_db.cell(6, 5).font = Font(name=FONT, bold=True, color="888888", size=9)
ws_db.cell(6, 5).alignment = align("left","center")
ws_db.cell(6, 6).value = n_eq
ws_db.cell(6, 6).font = Font(name=FONT, bold=True, size=14, color="000000")
ws_db.cell(6, 6).alignment = align("right","center")

ws_db.cell(7, 5).value = "Open Positions"
ws_db.cell(7, 5).font = Font(name=FONT, bold=True, color="888888", size=9)
ws_db.cell(7, 5).alignment = align("left","center")
ws_db.cell(7, 6).value = n_pos
ws_db.cell(7, 6).font = Font(name=FONT, bold=True, size=14, color="000000")
ws_db.cell(7, 6).alignment = align("right","center")

ws_db.cell(8, 5).value = "Total Trades"
ws_db.cell(8, 5).font = Font(name=FONT, bold=True, color="888888", size=9)
ws_db.cell(8, 5).alignment = align("left","center")
ws_db.cell(8, 6).value = len(trades)
ws_db.cell(8, 6).font = Font(name=FONT, bold=True, size=14, color="000000")
ws_db.cell(8, 6).alignment = align("right","center")

# ── Chart 1: Equity Curve (line chart)
ws_db.row_dimensions[11].height = 6
sec_header(12, 2, "EQUITY CURVE  —  Total NAV", n_merge=4)

lc = LineChart()
lc.title  = None
lc.style  = 10
lc.width  = 20; lc.height = 10
lc.grouping = "standard"
lc.y_axis.numFmt = '$#,##0'
lc.y_axis.title  = "NAV ($)"
lc.x_axis.title  = "Date"
lc.x_axis.numFmt = 'dd-mmm'

nav_data  = Reference(ws_eq, min_col=4, min_row=1, max_row=n_eq+1)
nav_dates = Reference(ws_eq, min_col=1, min_row=2, max_row=n_eq+1)
lc.add_data(nav_data, titles_from_data=True)
lc.set_categories(nav_dates)
lc.series[0].graphicalProperties.line.solidFill = "2E86AB"
lc.series[0].graphicalProperties.line.width = 20000  # 2pt
ws_db.add_chart(lc, "B13")

# ── Chart 2: Sector Exposure (pie chart)
sec_header(12, 8, "SECTOR EXPOSURE", n_merge=3)
pc_chart = PieChart()
pc_chart.title  = None
pc_chart.style  = 10
pc_chart.width  = 14; pc_chart.height = 10

pie_vals  = Reference(ws_se, min_col=2, min_row=1, max_row=n_se+1)
pie_cats  = Reference(ws_se, min_col=1, min_row=2, max_row=n_se+1)
pc_chart.add_data(pie_vals, titles_from_data=True)
pc_chart.set_categories(pie_cats)
pc_chart.dataLabels = openpyxl.chart.label.DataLabelList()
pc_chart.dataLabels.showPercent = True
ws_db.add_chart(pc_chart, "H13")

# ── Chart 3: Positions bar chart (market value by ticker)
sec_header(28, 2, "POSITION MARKET VALUE  —  BY TICKER", n_merge=4)
bc = BarChart()
bc.type    = "col"
bc.style   = 10
bc.title   = None
bc.width   = 20; bc.height = 10
bc.y_axis.numFmt = '$#,##0'
bc.y_axis.title  = "Market Value ($)"

bar_vals = Reference(ws_pos, min_col=7, min_row=1, max_row=n_pos+1)
bar_cats = Reference(ws_pos, min_col=1, min_row=2, max_row=n_pos+1)
bc.add_data(bar_vals, titles_from_data=True)
bc.set_categories(bar_cats)
bc.series[0].graphicalProperties.solidFill = "1C2541"
ws_db.add_chart(bc, "B29")

# ── Sheet ordering: Dashboard first
wb.move_sheet("Dashboard", offset=-len(wb.sheetnames)+1)
wb.move_sheet("Trade_Log", offset=-len(wb.sheetnames)+2)

# ─── Save ──────────────────────────────────────────────────────────────────────
wb.save(OUT_FILE)
print(f"\n✓ Saved → {OUT_FILE}")
print(f"  Sheets: {wb.sheetnames}")
print(f"\n── Summary ──────────────────────────────────────────")
print(f"  Total NAV        : ${total_nav:,.2f}")
print(f"  Total Deposited  : ${total_deposited:,.2f}")
print(f"  Total Return     : {total_return:.2%}")
print(f"  Unrealized P&L   : ${total_unrealized:,.2f}")
print(f"  Cash Balance     : ${cash_rows[-1]['Cash_Balance']:,.2f}")
print(f"  Sharpe Ratio     : {sharpe:.4f}")
print(f"  Max Drawdown     : {max_dd:.2%}")
print(f"  Open Positions   : {n_pos}")
print(f"  Trading Days     : {n_eq}")
