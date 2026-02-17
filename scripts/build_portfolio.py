#!/usr/bin/env python3
"""
Reads Webull order exports + deposits from data/, builds a Trade_Log
with correct Cash_Balance, and saves to output/portfolio.xlsx.
"""

import pandas as pd
from pathlib import Path

BASE     = Path(__file__).resolve().parent.parent
DATA_DIR = BASE / "data"
OUT_FILE = BASE / "output" / "portfolio.xlsx"

# ── Load orders ───────────────────────────────────────────────────────────────
orders_raw = pd.read_csv(DATA_DIR / "my_orders.csv")
filled = orders_raw[orders_raw["Status"] == "Filled"].copy()

filled["Filled Time"] = pd.to_datetime(
    filled["Filled Time"], format="%m/%d/%Y %H:%M:%S EST"
)
filled["Avg Price"] = filled["Avg Price"].astype(str).str.lstrip("@").astype(float)

# Build trade rows
trade_rows = []
for _, r in filled.iterrows():
    gross = round(r["Filled"] * r["Avg Price"], 4)
    net   = round(gross if r["Side"] == "Buy" else -gross, 4)
    trade_rows.append({
        "sort_dt": r["Filled Time"],
        "Date":    r["Filled Time"].strftime("%Y-%m-%d %H:%M"),
        "Ticker":  r["Symbol"],
        "Action":  r["Side"],
        "Shares":  r["Filled"],
        "Price":   r["Avg Price"],
        "Gross_Value": gross,
        "Commission":  0.0,
        "Net_Cost":    net,           # +buy, -sell  (cash effect is opposite)
        "Notes":   r["Name"],
    })

# ── Load deposits ─────────────────────────────────────────────────────────────
dep_raw = pd.read_csv(DATA_DIR / "deposits.csv")
dep_raw["Date"] = pd.to_datetime(dep_raw["Date"])

deposit_rows = []
for _, r in dep_raw.iterrows():
    deposit_rows.append({
        "sort_dt": r["Date"],                         # start of day → sorts before intraday trades
        "Date":    r["Date"].strftime("%Y-%m-%d"),
        "Ticker":  "CASH",
        "Action":  "Deposit",
        "Shares":  0.0,
        "Price":   0.0,
        "Gross_Value": r["Amount"],
        "Commission":  0.0,
        "Net_Cost":    -r["Amount"],                  # negative = cash flows IN
        "Notes":   "Cash Deposit",
    })

# ── Merge & sort chronologically ──────────────────────────────────────────────
all_events = pd.DataFrame(trade_rows + deposit_rows)
all_events = all_events.sort_values("sort_dt").reset_index(drop=True)

# ── Compute running Cash_Balance ──────────────────────────────────────────────
# Cash effect: Deposit → +amount, Buy → -gross, Sell → +gross
cash_effect = -all_events["Net_Cost"]          # flip sign: Net_Cost is +buy/-sell/-deposit
all_events["Cash_Balance"] = cash_effect.cumsum().round(4)

# ── Assign Trade_IDs ──────────────────────────────────────────────────────────
all_events.insert(0, "Trade_ID", range(1, len(all_events) + 1))
log = all_events.drop(columns=["sort_dt"])

# ── Derive current positions (trades only) ────────────────────────────────────
pos = {}
for _, row in log[log["Action"].isin(["Buy", "Sell"])].iterrows():
    sym = row["Ticker"]
    if sym not in pos:
        pos[sym] = {"Shares": 0.0, "Total_Cost": 0.0, "Name": row["Notes"]}

    if row["Action"] == "Buy":
        pos[sym]["Shares"]     += row["Shares"]
        pos[sym]["Total_Cost"] += row["Net_Cost"]
    else:
        avg = pos[sym]["Total_Cost"] / pos[sym]["Shares"] if pos[sym]["Shares"] else 0
        pos[sym]["Total_Cost"] -= avg * row["Shares"]
        pos[sym]["Shares"]     -= row["Shares"]

positions_rows = []
for sym, d in sorted(pos.items()):
    shares = round(d["Shares"], 6)
    if shares <= 0:
        continue
    avg_cost = round(d["Total_Cost"] / shares, 4) if shares else 0
    positions_rows.append({
        "Ticker":     sym,
        "Name":       d["Name"],
        "Shares":     shares,
        "Avg_Cost":   avg_cost,
        "Total_Cost": round(d["Total_Cost"], 4),
    })
positions_df = pd.DataFrame(positions_rows)

# ── Write to Excel ────────────────────────────────────────────────────────────
with pd.ExcelWriter(OUT_FILE, engine="openpyxl") as writer:
    log.to_excel(writer, sheet_name="Trade_Log", index=False)
    positions_df.to_excel(writer, sheet_name="Positions", index=False)

print(f"Saved → {OUT_FILE}")
print(f"  Trade_Log : {len(log)} rows ({len(deposit_rows)} deposits + {len(trade_rows)} trades)")
print(f"  Positions : {len(positions_df)} open position(s)")
print(f"  Final Cash Balance : ${log['Cash_Balance'].iloc[-1]:,.2f}\n")

print("── Trade Log ──")
print(log.to_string(index=False))
print("\n── Current Positions ──")
print(positions_df.to_string(index=False))
