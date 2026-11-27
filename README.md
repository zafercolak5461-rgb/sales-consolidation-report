# Multi-Branch Sales Consolidation & Monthly Report (Google Sheets + Apps Script)

Every branch keeps its own sales spreadsheet, and every branch does it differently: other column names, other date formats, prices typed as text, rows pasted twice, subtotal lines in the middle of the data.
This script pulls all of them into **one clean table**, removes the duplicates, flags the rows that need a human look and builds a **monthly report** that is emailed automatically on the 1st of every month.

> Portfolio demo for **Brew & Co.**, a fictional 3-branch coffee shop chain. All names and data are sample data.
> Companion projects: [Live Sales Dashboard](https://zafercolak5461-rgb.github.io/coffee-sales-dashboard/) · [Catering Request Automation](https://github.com/zafercolak5461-rgb/catering-request-automation)

## The problem it solves

| Branch | How its sheet looks |
|---|---|
| Downtown | Tidy columns, but some rows were pasted twice and there are blank rows between weeks |
| Riverside | Own column names (`date`, `order #`, `item`, `price`), everything typed as text, `$4.50` prices, typos (`cappucino`), `visa` / `CARD` / `apple pay`, hand-made `TOTAL JUNE` lines, some orders typed twice with different spelling (`RV-2045` vs `#rv-2045`) |
| University | Title rows above the header, day-first dates (`03/06/2026`, `3 Jun 2026`), no time or unit price column, one whole week exported twice, a new seasonal product nobody added to the list |

## What it does

| Step | Result |
|---|---|
| **1. Merge & clean** | Reads every branch file listed in the **Sources** tab, finds the header row and the columns by name, cleans dates, numbers, product and payment names, and writes one table to **Combined** |
| Duplicates | Removed and listed in the **Duplicates** tab next to the row they copy, both shown exactly as they were written, so nothing disappears without a trace |
| Problem rows | Listed in the **Issues** tab with the reason (missing date, unknown product, missing quantity…) and whether the row was skipped or kept |
| **2. Monthly report** | Branch KPIs (revenue, orders, average order, change vs. last month, best seller), top 10 products, payment mix, monthly trend with a chart, and a data-cleaning summary |
| **3. Email** | A branded HTML summary with a link to the full report |
| Automatic | On the 1st of every month at 7:00 all three steps run on their own |

## Screenshots

**Before:** one of the branch sheets. Own column names, mixed date formats, `#RV-` / `rv-` order numbers, typos, text prices and a hand-made `TOTAL JUNE` line

![Messy branch sheet](screenshots/1-messy-branch-sheet.png)

**After:** one clean table. Every row shows the file and row it came from

![Combined clean table](screenshots/2-combined-clean.png)

**Duplicates** are removed but never lost: each one is listed next to the row it copies, exactly as both were written

![Duplicates](screenshots/3-duplicates.png)

**Issues:** rows that need a human look, with the reason and whether they were skipped or kept

![Issues](screenshots/4-issues.png)

**Products tab:** a new product or a new typo is fixed here, no code change needed

![Products](screenshots/5-products-list.png)

**Monthly Report** tab

![Monthly report](screenshots/6-monthly-report.png)

**Monthly email**, sent automatically on the 1st of every month

![Monthly email](screenshots/7-email-report.png)

## Features

- **No code changes for new sources:** branch files, accepted column names (Column Map) and the product list with typo aliases (Products) all live in tabs
- **Header detection:** the header row does not have to be row 1, and columns can be in any order
- **Date handling:** Date cells, ISO dates, `6/3/2026`, `03/06/2026` (month-first or day-first per source), `3 Jun 2026`, `Jun 3, 2026`
- **Smart fixes:** quantity missing → calculated from the list price; unit price missing → total ÷ quantity; unknown products are kept and flagged instead of silently lost
- **Transparent:** every removed or changed row can be traced back to its source file and row number; a Log tab records every run and error
- **Re-runnable:** the source files are never modified, the output tabs are rebuilt on each run

## How to install

1. Create a new Google Sheet.
2. Open **Extensions → Apps Script**, replace the code with [`Code.gs`](Code.gs) and save.
3. Select `setup` in the toolbar, click **Run** and approve the permissions.
   `setup()` also creates 3 sample branch spreadsheets with messy data in your Drive.
4. Reload the spreadsheet and use the **Sales Demo** menu: *1. Merge & clean*, *2. Build monthly report*, *3. Email monthly report*.

To use it with real data, replace the links in the **Sources** tab with your own branch files and adjust the **Column Map** and **Products** tabs.

## Built with

Google Apps Script · Google Sheets (SpreadsheetApp, embedded charts) · MailApp · PropertiesService · time-driven trigger
