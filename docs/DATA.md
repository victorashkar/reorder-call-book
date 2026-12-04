# Data

## Source

| Item | Value |
|---|---|
| Dataset | Online Retail II |
| Creator | Chen, D. (2012). Online Retail II [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5CG6D |
| Dataset page | https://archive.ics.uci.edu/dataset/502/online+retail+ii |
| Download URL | https://archive.ics.uci.edu/static/public/502/online+retail+ii.zip |
| Licence | Creative Commons Attribution 4.0 International (CC BY 4.0) |
| Retrieved | 2026-12-04 08:32 UTC |
| Zip SHA-256 | `572e36277c2390fbfde10664750731e0a86f55e33470d91919085f0408e67bfb` |
| Rows | 1,067,371 invoice lines: 525,461 in sheet "Year 2009-2010", 541,910 in sheet "Year 2010-2011" |

The dataset holds the invoice lines of one UK-based online retailer that sells
giftware, mostly to wholesale customers, from 1 December 2009 to 9 December 2011.
Columns: Invoice, StockCode, Description, Quantity, InvoiceDate, Price (GBP per
unit), Customer ID, Country.

It is public research data. It is not the data of any employer of the author,
and nothing in this repository describes that retailer's real sales team,
quotas or results.

## How to get it

```
callbook fetch            # downloads to data/raw/ (not committed), writes data/raw/manifest.json
```

`fetch` downloads the zip, records its SHA-256, and streams both sheets into
`data/raw/online_retail_ii.csv` with snake_case column names plus
`source_sheet` and `source_row` (the Excel row number), so every line can be
traced back to the original workbook.

## Committed extract

`data/extract/online_retail_ii_extract.csv` (18,905 lines, 150 customers) is
a cut of the real data so that tests and CI run offline. It keeps every line
of the customers whose MD5(customer ID) falls in bucket 0 of 40, plus the
anonymous invoices whose MD5(invoice) falls in bucket 0 of 200. Choosing by hash
rather than by size keeps the sample unbiased and reproducible. Its counts and
checksum are in `data/extract/extract_manifest.json`. Rebuild it with
`callbook extract` after `callbook fetch`.

## Things found in the raw file

These were measured on the full file with DuckDB and shape the cleaning rules:

- The two sheets overlap: 1 to 9 December 2010 appears in both, 22,523 lines each.
- 243,007 lines have no Customer ID.
- 19,494 lines are on cancellation invoices (number starts with `C`); 6 are bad-debt adjustments (`A`).
- Stock codes such as `POST`, `DOT`, `M`, `C2`, `D`, `BANK CHARGES`, `AMAZONFEE`, `CRUK`, `ADJUST`, `TEST001` and gift vouchers are not products.
- 34,335 lines are exact copies of another line (this count includes the sheet overlap).

## Synthetic data

Test fixtures under `tests/` that are built in code (small workbooks and order
tables with made-up customers) are synthetic and say so in their docstrings.
They are not real data.
