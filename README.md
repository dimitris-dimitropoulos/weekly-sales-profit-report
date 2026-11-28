# Weekly Sales & Profit Report – Google Sheets + Apps Script

A Google Sheets tool for a small online shop. It reads the weekly **Shopify orders export** and **Meta Ads spend export** from a Google Drive folder, cleans the data and builds a one-page weekly report: revenue, product costs, payment fees, ad spend, net profit, ROAS and data-quality checks. The report can be emailed as a PDF every Monday.

![Weekly report](screenshots/report.png)

> All data in this repository is **synthetic**. "Pecan & Pine Provisions" is a fictional shop and every customer email uses `example.com`.

## What it does

- **Refresh report**: picks the newest `shopify_orders_export*` and `meta_ads_spend*` CSV in the Drive folder and rebuilds the report.
- **Cleans the data**:
  - removes duplicate order rows
  - excludes test orders (by email) and voided orders
  - handles refunds and discounts
  - parses mixed date formats
- **Calculates**:
  - net revenue
  - cost of goods (from the *Product costs* tab)
  - payment fees (percentage + fixed fee per order)
  - ad spend, net profit, ROAS and average order value
- **Breakdowns**: by product (SKU) and by day, with charts.
- **Data checks**: lists problems instead of hiding them, for example products sold that have no cost in the *Product costs* tab.
- **Email report (PDF)**: exports the report tab to PDF and emails it.
- **Weekly schedule**: an optional time trigger runs the refresh and sends the email every Monday at 8:00.
- **Run log**: every run is recorded in a *Run log* tab.

## Files

| Path | Contents |
|---|---|
| `src/Code.gs` | Menu, Drive/Sheets I/O, report layout, PDF email, triggers |
| `src/Logic.gs` | Pure JavaScript cleaning and calculation rules (no Google services, so it can be unit-tested outside Apps Script) |
| `template/Weekly_Report_Template.xlsx` | Sheet structure with the *Settings*, *Product costs* and *Report* tabs |
| `sample-data/` | Synthetic Shopify orders export, Meta Ads export and product costs for one week |
| `screenshots/report.png` | The generated report for the sample week |

## Setup (about 10 minutes)

1. **Create the sheet.** Upload `template/Weekly_Report_Template.xlsx` to Google Drive and open it with Google Sheets (*File → Save as Google Sheets*).
2. **Add the code.**
   1. Open *Extensions → Apps Script*.
   2. Create two script files, `Code.gs` and `Logic.gs`, and paste in the contents of `src/`.
   3. Save the project.
3. **Prepare the data folder.**
   1. Create a Drive folder and upload the files from `sample-data/`.
   2. Copy the folder ID from its URL into *Settings → Raw files folder ID*.
4. **Run it.**
   1. Reload the sheet.
   2. Choose *Weekly Report → Refresh report*.
   3. The first time, Google asks you to authorize the script.

### Settings

| Setting | Meaning |
|---|---|
| Raw files folder ID | Drive folder with the weekly exports |
| Payment fee % / Fixed fee per order ($) | Card processing fees (e.g. 2.9% + $0.30) |
| Test order email | Orders from this address are excluded |
| Send report to | Recipient of the PDF email |
| Company name | Shown in the report title |

## Testing

The calculation rules in `Logic.gs` were checked against an independent calculation written in Python, using the sample week. Both produce the same results:

- 93 orders
- net revenue **$5,819.90**
- net profit **$1,834.18**
- ROAS **3.05**
- 3 duplicate rows, 2 test orders and 1 voided order excluded
- 1 SKU flagged with missing cost

## Notes

- The tool works from CSV files the shop owner downloads. It does not connect to the Shopify or Meta APIs and needs no store passwords.
- Single currency (USD in the sample).

---

Built by **Dimitris D.**: Excel VBA & Google Sheets automation. Shared as a portfolio sample.
