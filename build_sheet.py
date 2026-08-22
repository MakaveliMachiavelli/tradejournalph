#!/usr/bin/env python3
"""TradeJournalPH — PSE trading journal + dividend tracker workbook.
Usage: python3 build_sheet.py full|demo"""
import sys, datetime, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule

MODE = sys.argv[1] if len(sys.argv) > 1 else "full"
DIST = os.path.join(os.path.dirname(__file__), "dist")
os.makedirs(DIST, exist_ok=True)

GREEN = "065F46"; DARK = "101828"; GREY = "667085"
HEAD_FILL = PatternFill("solid", fgColor=GREEN)
HEAD_FONT = Font(color="FFFFFF", bold=True, size=11)
TITLE_FONT = Font(bold=True, size=16, color=DARK)
THIN = Border(*[Side(style="thin", color="E4E7EC")]*4)
MONEY = '#,##0.00'
DATEF = 'yyyy-mm-dd'
N = 6 if MODE == "demo" else 250
last = N + 1

wb = Workbook()

def style_header(ws):
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = HEAD_FILL; cell.font = HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")

# ================= README =================
ws = wb.active; ws.title = "README"
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 3; ws.column_dimensions["B"].width = 100
rows = [
    ("title", "TRADEJOURNALPH — PSE Trading Journal at Dividend Tracker"),
    ("sub", "Para sa Pilipinong stock investor. Gumagana sa Excel at Google Sheets."),
    ("blank", ""),
    ("h", "PAANO GAMITIN:"),
    ("li", "1. I-log ang bawat buy/sell sa TRADES (date, ticker, side, qty, presyo, fees)."),
    ("li", "2. Sa PORTFOLIO, i-list ang mga hawak mong stocks — kusang-compute ang avg cost at holdings galing TRADES."),
    ("li", "3. I-log ang dividends sa DIVIDENDS — kusang-bawas ang 10% withholding tax."),
    ("li", "4. DASHBOARD = buong kuwento: invested, market value, realized P&L, dividends net."),
    ("blank", ""),
    ("h", "MGA SHEET:"),
    ("li", "• TRADES — buy/sell log. Ang SELL rows ay kusang-compute ng realized P&L gamit ang avg cost mo."),
    ("li", "• PORTFOLIO — per-ticker: total bought, avg cost, total sold, hawak na shares, market value, unrealized P&L."),
    ("li", "• DIVIDENDS — cash dividends: gross, 10% tax (auto), net. Per ticker totals sa dashboard."),
    ("li", "• DASHBOARD — lahat ng totals + win rate ng sells."),
    ("blank", ""),
    ("h", "IMPORTANTE:"),
    ("li", "• Wag i-edit ang grey formula cells. Ang 'market price' sa PORTFOLIO ang i-update manually."),
    ("li", "• PSE settlement fees default: buy 0.25% ng presyo, sell 0.60% (may VAT) — edit lang sa TRADES kung iba."),
    ("li", "• Ang realized P&L ng SELL = (sell presyo − avg cost) × qty − fees."),
    ("blank", ""),
    ("sub2", f"TradeJournalPH v1.0 · {datetime.date.today().isoformat()}"),
]
r = 2
for kind, text in rows:
    cell = ws.cell(row=r, column=2, value=text)
    if kind == "title": cell.font = TITLE_FONT
    elif kind == "sub": cell.font = Font(size=12, color=GREY)
    elif kind == "sub2": cell.font = Font(size=9, color=GREY)
    elif kind == "h": cell.font = Font(bold=True, size=12, color=DARK)
    elif kind == "li": cell.font = Font(size=11)
    r += 1
if MODE == "demo":
    ws.cell(row=r+1, column=2, value="*** DEMO VERSION — limited rows. Full version = 250 rows + free updates. ***").font = Font(bold=True, color="DC2626")

# ================= TRADES =================
ws = wb.create_sheet("TRADES")
headers = ["Date", "Ticker", "Side", "Qty", "Price (₱)", "Fees (₱)", "Amount (₱)", "Realized P&L (₱)", "Notes"]
for i, h in enumerate(headers, 1): ws.cell(row=1, column=i, value=h)
style_header(ws)
for i, w in enumerate([12, 10, 8, 9, 12, 11, 13, 15, 22], 1): ws.column_dimensions[get_column_letter(i)].width = w
today = datetime.date.today()
samples = [
    (today.replace(day=1), "SMC", "BUY", 100, 100.00, 25.00, "Opening position"),
    (today, "SMC", "SELL", 40, 115.00, 27.60, "Trim"),
]
for j, s in enumerate(samples, start=2):
    for i, v in enumerate(s, 1):
        if i not in (7, 8): ws.cell(row=j, column=i, value=v)
for r in range(2, last+1):
    ws.cell(row=r, column=7, value=f'=IF(C{r}="","",IF(C{r}="BUY",D{r}*E{r}+F{r},D{r}*E{r}-F{r}))')
    # SELL P&L = (price − avg cost) × qty − fees ; BUY rows blank
    ws.cell(row=r, column=8, value=f'=IF(C{r}<>"SELL","",IFERROR((E{r}-VLOOKUP(B{r},PORTFOLIO!A:F,5,FALSE))*D{r}-F{r},""))')
    for c in range(1, 10):
        cell = ws.cell(row=r, column=c); cell.border = THIN
        if c in (5, 6, 7, 8): cell.number_format = MONEY
        if c == 1: cell.number_format = DATEF
ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:I{last}"
dvSide = DataValidation(type="list", formula1='"BUY,SELL"', allow_blank=True, showDropDown=False)
ws.add_data_validation(dvSide); dvSide.add(f"C2:C{last}")
ws.conditional_formatting.add(f"H2:H{last}",
    CellIsRule(operator="greaterThan", formula=["0"], font=Font(color="065F46", bold=True)))
ws.conditional_formatting.add(f"H2:H{last}",
    CellIsRule(operator="lessThan", formula=["0"], font=Font(color="DC2626", bold=True)))

# ================= PORTFOLIO =================
ws = wb.create_sheet("PORTFOLIO")
headers = ["Ticker", "Bought Qty", "Avg Cost (₱)", "Sold Qty", "Avg Cost basis (₱)", "Holding Qty", "Invested (₱)", "Market Price (₱)", "Market Value (₱)", "Unrealized P&L (₱)"]
for i, h in enumerate(headers, 1): ws.cell(row=1, column=i, value=h)
style_header(ws)
for i, w in enumerate([10, 11, 12, 10, 16, 11, 12, 13, 13, 15], 1): ws.column_dimensions[get_column_letter(i)].width = w
for j, tk in enumerate(["SMC"], start=2):
    ws.cell(row=j, column=1, value=tk)
    ws.cell(row=2, column=8, value=115.00)  # sample market price
for r in range(2, last+1):
    ws.cell(row=r, column=2, value=f'=IF(A{r}="","",SUMIFS(TRADES!D:D,TRADES!B:B,A{r},TRADES!C:C,"BUY"))')
    ws.cell(row=r, column=3, value=f'=IF(OR(A{r}="",B{r}=0),"",IFERROR(SUMIFS(TRADES!G:G,TRADES!B:B,A{r},TRADES!C:C,"BUY")/B{r},""))')  # avg cost incl fees (amount/qty)
    ws.cell(row=r, column=4, value=f'=IF(A{r}="","",SUMIFS(TRADES!D:D,TRADES!B:B,A{r},TRADES!C:C,"SELL"))')
    ws.cell(row=r, column=5, value=f'=IF(OR(A{r}="",C{r}=""),"",C{r})')
    ws.cell(row=r, column=6, value=f'=IF(A{r}="","",B{r}-D{r})')
    ws.cell(row=r, column=7, value=f'=IF(A{r}="","",F{r}*C{r})')
    ws.cell(row=r, column=9, value=f'=IF(OR(A{r}="",H{r}=""),"",F{r}*H{r})')
    ws.cell(row=r, column=10, value=f'=IF(OR(A{r}="",I{r}=""),"",I{r}-G{r})')
    for c in range(1, 11):
        cell = ws.cell(row=r, column=c); cell.border = THIN
        if c in (3, 5, 7, 8, 9, 10): cell.number_format = MONEY
ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:J{last}"

# ================= DIVIDENDS =================
ws = wb.create_sheet("DIVIDENDS")
headers = ["Ex-Date", "Ticker", "₱ per Share", "Qty Held", "Gross (₱)", "Tax 10% (₱)", "Net (₱)"]
for i, h in enumerate(headers, 1): ws.cell(row=1, column=i, value=h)
style_header(ws)
for i, w in enumerate([12, 10, 12, 10, 12, 12, 12], 1): ws.column_dimensions[get_column_letter(i)].width = w
for j, s in enumerate([(today.replace(day=10), "SMC", 1.00, 100)], start=2):
    for i, v in enumerate(s, 1):
        if i not in (5, 6, 7): ws.cell(row=j, column=i, value=v)
for r in range(2, last+1):
    ws.cell(row=r, column=5, value=f'=IF(B{r}="","",C{r}*D{r})')
    ws.cell(row=r, column=6, value=f'=IF(B{r}="","",ROUND(E{r}*0.1,2))')
    ws.cell(row=r, column=7, value=f'=IF(B{r}="","",E{r}-F{r})')
    for c in range(1, 8):
        cell = ws.cell(row=r, column=c); cell.border = THIN
        if c in (3, 5, 6, 7): cell.number_format = MONEY
        if c == 1: cell.number_format = DATEF
ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:G{last}"

# ================= DASHBOARD =================
ws = wb.create_sheet("DASHBOARD", 0)
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 3
for col, w in zip("BCDEFG", [32, 18, 4, 32, 18, 4]): ws.column_dimensions[col].width = w
ws.cell(row=2, column=2, value="📈 PSE PORTFOLIO DASHBOARD").font = TITLE_FONT
ws.cell(row=3, column=2, value="Auto-compute — update 'Market Price' sa PORTFOLIO").font = Font(color=GREY, size=10)

def card(ws, row, col, label, formula, fmt=MONEY, fill="ECFDF5"):
    ws.cell(row=row, column=col, value=label).font = Font(bold=True, size=11, color=GREY)
    c = ws.cell(row=row+1, column=col, value=formula)
    c.font = Font(bold=True, size=18, color=DARK); c.number_format = fmt
    for cc in (col, col+1):
        for rr in (row, row+1):
            ws.cell(row=rr, column=cc).fill = PatternFill("solid", fgColor=fill)

card(ws, 5, 2, "TOTAL INVESTED (cost ng hawak)", f"=SUM(PORTFOLIO!G2:G{last})")
card(ws, 5, 5, "MARKET VALUE (sa current presyo)", f"=SUM(PORTFOLIO!I2:I{last})")
card(ws, 8, 2, "UNREALIZED P&L", f"=SUM(PORTFOLIO!J2:J{last})", fill="FEF3C7")
card(ws, 8, 5, "REALIZED P&L (lahat ng sell)", f'=SUMIF(TRADES!C2:C{last},"SELL",TRADES!H2:H{last})', fill="FEF3C7")
card(ws, 11, 2, "DIVIDENDS NET (after 10% tax)", f"=SUM(DIVIDENDS!G2:G{last})", fill="ECFDF5")
card(ws, 11, 5, "TOTAL RETURN (realized+unrealized+divs)", f'=SUM(PORTFOLIO!J2:J{last})+SUMIF(TRADES!C2:C{last},"SELL",TRADES!H2:H{last})+SUM(DIVIDENDS!G2:G{last})', fill="ECFDF5")
card(ws, 14, 2, "SELL WINS", f'=COUNTIFS(TRADES!C2:C{last},"SELL",TRADES!H2:H{last},">0")', fmt='0', fill="F0F9FF")
card(ws, 14, 5, "WIN RATE", f'=IF(COUNTIF(TRADES!C2:C{last},"SELL")=0,0,COUNTIFS(TRADES!C2:C{last},"SELL",TRADES!H2:H{last},">0")/COUNTIF(TRADES!C2:C{last},"SELL"))', fmt='0.0%', fill="F0F9FF")

ws.cell(row=17, column=2, value="PER-TICKER SNAPSHOT").font = Font(bold=True, size=11)
ws.cell(row=18, column=2, value="Ticker").font = Font(bold=True, size=9, color=GREY)
ws.cell(row=18, column=3, value="Holding").font = Font(bold=True, size=9, color=GREY)
ws.cell(row=18, column=4, value="Value (₱)").font = Font(bold=True, size=9, color=GREY)
ws.cell(row=18, column=5, value="Div net (₱)").font = Font(bold=True, size=9, color=GREY)
for r in range(2, min(12, last+1)):
    rr = 17 + r - 1
    ws.cell(row=rr+1, column=2, value=f"=IF(PORTFOLIO!A{r}=\"\",\"\",PORTFOLIO!A{r})").font = Font(size=10)
    c1 = ws.cell(row=rr+1, column=3, value=f"=IF(PORTFOLIO!A{r}=\"\",\"\",PORTFOLIO!F{r})")
    c2 = ws.cell(row=rr+1, column=4, value=f"=IF(PORTFOLIO!A{r}=\"\",\"\",IF(PORTFOLIO!I{r}=\"\",PORTFOLIO!G{r},PORTFOLIO!I{r}))")
    c3 = ws.cell(row=rr+1, column=5, value=f"=IF(PORTFOLIO!A{r}=\"\",\"\",SUMIF(DIVIDENDS!B:B,PORTFOLIO!A{r},DIVIDENDS!G:G))")
    for c in (c1, c2, c3): c.number_format = MONEY; c.font = Font(size=10)

if MODE == "demo":
    ws.cell(row=31, column=2, value="DEMO VERSION — limited rows. Full version: 250 rows per sheet.").font = Font(bold=True, color="DC2626")

out = os.path.join(DIST, "TradeJournalPH.xlsx" if MODE == "full" else "TradeJournalPH-Demo.xlsx")
wb.save(out)
print("saved", out, os.path.getsize(out), "bytes")
