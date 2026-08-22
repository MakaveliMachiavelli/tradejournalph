#!/usr/bin/env python3
"""TradeJournalPH verification: structure + real formula evaluation."""
import sys, formulas
from openpyxl import load_workbook

ok = 0; bad = 0
def check(name, cond):
    global ok, bad
    if cond: ok += 1; print(f"  ✓ {name}")
    else: bad += 1; print(f"  ✗ FAIL: {name}")

wb = load_workbook("dist/TradeJournalPH.xlsx")
check("DASHBOARD first", wb.sheetnames[0] == "DASHBOARD")
check("sheets present", set(["DASHBOARD","README","TRADES","PORTFOLIO","DIVIDENDS"]).issubset(set(wb.sheetnames)))
check("sell P&L uses PORTFOLIO avg cost", "VLOOKUP(B2,PORTFOLIO!A:F,5,FALSE)" in (wb["TRADES"]["H2"].value or ""))

xl = formulas.ExcelModel().loads("dist/TradeJournalPH.xlsx").finish()
sol = xl.calculate()
def get(sheet, cell):
    v = sol[f"'[TradeJournalPH.xlsx]{sheet}'!{cell}"].value
    try: return float(v[0][0])
    except Exception:
        try: return float(v)
        except Exception: return v

# BUY SMC 100@100 +25 fee → amount 10,025 → avg 100.25; SELL 40@115 −27.6 → P&L (115−100.25)×40−27.6 = 562.40
check("avg cost = 100.25", abs(get("PORTFOLIO","C2") - 100.25) < 0.001)
check("holding = 60", get("PORTFOLIO","F2") == 60)
check("invested = 6,015", abs(get("PORTFOLIO","G2") - 6015) < 0.001)
check("sell amount = 4,572.40", abs(get("TRADES","G3") - 4572.40) < 0.01)
check("realized P&L = 562.40", abs(get("TRADES","H3") - 562.40) < 0.01)
check("market value = 6,900", abs(get("PORTFOLIO","I2") - 6900) < 0.001)
check("unrealized = 885", abs(get("PORTFOLIO","J2") - 885) < 0.001)
check("dividend net = 90 (10% tax)", abs(get("DIVIDENDS","G2") - 90) < 0.001)
check("total return = 1,537.40", abs(get("DASHBOARD","E12") - 1537.40) < 0.01)
check("win rate = 100%", abs(get("DASHBOARD","E15") - 1.0) < 0.001)

d = load_workbook("dist/TradeJournalPH-Demo.xlsx")
check("demo watermark", any("DEMO VERSION" in str(c.value) for row in d["README"].iter_rows() for c in row if c.value))
print(f"\nRESULT: {ok} passed, {bad} failed")
sys.exit(1 if bad else 0)
