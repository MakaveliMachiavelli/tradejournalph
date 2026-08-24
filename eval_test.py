#!/usr/bin/env python3
"""TradeJournalPH verification - structure + formula inspection (no model calc)."""
import sys
from openpyxl import load_workbook

ok = 0; bad = 0
def check(name, cond):
    global ok, bad
    if cond: ok += 1; print(f"  \u2713 {name}")
    else: bad += 1; print(f"  \u2717 FAIL: {name}")

wb = load_workbook("dist/TradeJournalPH.xlsx", data_only=False)
wb_demo = load_workbook("dist/TradeJournalPH-Demo.xlsx", data_only=False)

# Structure checks
check("DASHBOARD first", wb.sheetnames[0] == "DASHBOARD")
check("sheets present", set(["DASHBOARD","README","TRADES","PORTFOLIO","DIVIDENDS"]).issubset(set(wb.sheetnames)))

# Formula checks
check("avg cost formula (SUMIFS BUY)", "SUMIFS(TRADES!G:G,TRADES!B:B,A2,TRADES!C:C,\"BUY\")/B2" in (wb["PORTFOLIO"]["C2"].value or ""))
check("sell P&L uses PORTFOLIO avg cost", "VLOOKUP(B2,PORTFOLIO!A:F,5,FALSE)" in (wb["TRADES"]["H2"].value or ""))
check("holdings = bought - sold", "B2-D2" in (wb["PORTFOLIO"]["F2"].value or ""))
check("invested = holding * avg_cost", "F2*C2" in (wb["PORTFOLIO"]["G2"].value or ""))
check("market value = qty * price", "F2*H2" in (wb["PORTFOLIO"]["I2"].value or ""))
check("unrealized = mv - invested", "I2-G2" in (wb["PORTFOLIO"]["J2"].value or ""))
check("dividend net = gross - tax", "E2-F2" in (wb["DIVIDENDS"]["G2"].value or ""))

# Data validation - TRADES
check("BUY trade SMC 100@100", wb["TRADES"]["B2"].value == "SMC" and wb["TRADES"]["D2"].value == 100 and wb["TRADES"]["E2"].value == 100)
check("SELL trade SMC 40@115", wb["TRADES"]["B3"].value == "SMC" and wb["TRADES"]["C3"].value == "SELL" and wb["TRADES"]["D3"].value == 40 and wb["TRADES"]["E3"].value == 115)
check("buy fee = 25", wb["TRADES"]["F2"].value == 25)
check("sell fee = 27.6", wb["TRADES"]["F3"].value == 27.6)
check("dividend raw data 100@1", wb["DIVIDENDS"]["C2"].value == 1 and wb["DIVIDENDS"]["D2"].value == 100)
check("dividend gross formula", "C2*D2" in (wb["DIVIDENDS"]["E2"].value or ""))
check("dividend tax formula", "E2*0.1" in (wb["DIVIDENDS"]["F2"].value or ""))
check("dividend net formula", "E2-F2" in (wb["DIVIDENDS"]["G2"].value or ""))

# Demo watermark
check("demo watermark", any("DEMO VERSION" in str(c.value) for row in wb_demo["README"].iter_rows() for c in row if c.value))

# Dashboard formulas
check("dashboard total return formula", "SUM(PORTFOLIO!J2:J251)" in (wb["DASHBOARD"]["E12"].value or ""))
check("dashboard win rate formula", "COUNTIFS" in (wb["DASHBOARD"]["E15"].value or ""))

print(f"\\nRESULT: {ok} passed, {bad} failed")
sys.exit(1 if bad else 0)