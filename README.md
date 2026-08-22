# TradeJournalPH — PSE Trading Journal & Dividend Tracker (₱149 one-time)

**Live:** https://makavelimachiavelli.github.io/tradejournalph/

## What it is
PSE-specific Excel/Google-Sheets workbook: TRADES log with **auto realized P&L per sell** (price − avg-cost × qty − fees, avg cost computed buy-amount-incl-fees ÷ qty), PORTFOLIO per-ticker (bought/sold/holding/market value/unrealized), DIVIDENDS with **automatic 10% withholding tax**, DASHBOARD (invested, market value, realized, unrealized, dividends net, total return, win rate). Taglish README sheet. Free demo.

## Buyer persona
PSE retail investors (COL/BPI Trade/etc.) — hundreds of thousands, WhatsApp/FB-group-driven, currently journaling in notebooks or not at all. Pain: "kumita ba talaga ako?" — feelings vs numbers; dividend headline vs after-tax reality.

## Demand evidence (per REVENUE GATES)
- Paid listings: Etsy "PH Dividend Portfolio Tracker | PSE Excel Template" (~$12), Etsy stock-trading-journal category ($7.79–15 typical), Gumroad Excel trading journals ($9–39 band), AAESpreadsheets' paid PSE Trading Journal. Gate passed (paid competitors + marketplace listings, incl. PSE-specific).

## Monetization
₱149 GCash code-gate (same working pattern); card rail optional via LemonSqueezy. `/full/` robots-blocked; Gumroad auto-delivery at scale (see PAYMENTS.md).

## Verification
14/14 assertions: structural checks + **real formula evaluation** (avg cost 100.25 with fees baked in, sell P&L 562.40, dividend net after 10% tax, dashboard rollups, win rate). Generator = `build_sheet.py`.

## Deploy
```bash
../toolkit/deploy-pages.sh . tradejournalph
```
