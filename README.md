# Inventory Valuation Workbook (Excel + VBA)

An Excel workbook that values a grocery store's month-end inventory four ways (**Specific Identification, Weighted Average, FIFO and LIFO**) and compares the effect on cost of goods sold (COGS) and gross profit.

Built for **IDS 331: Business Analysis Using Spreadsheets** at the University of Illinois Chicago (Fall 2026) by team *Excel Masters*.

![Title slide](images/cover.png)

## The business question

Campus Fresh Market, the grocery business in our class case, bought and produced the same products at different costs during October 2026. Using a single cost per product misstates the value of what is left on the shelf. The workbook tracks every purchase or production batch (a "lot") at its own cost, links each sale to the lot it came from, and calculates ending inventory and COGS under each method in one report.

## Results (October 2026 data)

- **5 products** and **825 units** available for sale: 225 in beginning inventory, plus purchases and production
- **20 lots** and **21 sales** recorded; **468 units sold** and **357 units left** at month end
- **$3,655.00** cost of goods available and **$3,103.50** sales revenue

| Method | Ending inventory | COGS | Gross profit |
| --- | ---: | ---: | ---: |
| FIFO | $1,807.00 | $1,848.00 | $1,255.50 |
| Specific Identification | $1,772.00 | $1,883.00 | $1,220.50 |
| Weighted Average | $1,732.47 | $1,922.53 | $1,180.97 |
| LIFO | $1,650.00 | $2,005.00 | $1,098.50 |

FIFO valued ending inventory **$157.00 higher** than LIFO, which gives FIFO the highest gross profit. For every method, ending inventory + COGS = $3,655.00. The workbook checks this on the Report sheet.

![Ending inventory by method](images/method-comparison.png)

## How the workbook works

| Sheet | Purpose |
| --- | --- |
| **Home** | Enter the company name and month, then click START |
| **Report** | Goods available, ending inventory by method, COGS by method, a method dropdown and a chart |
| **Transactions** | Lot table (purchases and production) beside the sales table |
| **Input Data** | Product list, lot sources and method list. Hidden and protected. |

![Report sheet](images/report-sheet.png)

**Excel features used:** SUMIF, VLOOKUP, IF, named ranges (`LotProduct`, `LotUnitsLeft`, `SaleQty`, `ProductList`, `MethodList`), data-validation dropdowns, a combo box, a dynamic column chart, and sheet protection. Only the yellow input cells are unlocked.

**VBA** (source in [`vba/`](vba/)):

- [`FunctionsFifoLifo.bas`](vba/FunctionsFifoLifo.bas): user-defined functions `EndValueFIFO` and `EndValueLIFO`. Each uses a `For` loop over the lot table: bottom-up for FIFO (the newest lots remain), top-down for LIFO (the oldest lots remain). It takes whole or partial lots until the ending unit count is covered.
- [`ButtonMacros.bas`](vba/ButtonMacros.bas): navigation buttons and an **Add Transaction** macro. It uses `InputBox` prompts to add a purchase or sale, checks that the product ID exists and that the lot has enough units left, and copies the row formulas down.

## Try it

1. Download [`Inventory_Valuation.xlsm`](Inventory_Valuation.xlsm) and open it in Excel for Windows or Mac.
2. Click **Enable Content** so the macros can run.
3. Click **START** to see the report, or **Add Transaction** to record a new purchase or sale.

## Files

- [`Inventory_Valuation.xlsm`](Inventory_Valuation.xlsm): the macro-enabled workbook
- [`docs/Inventory_Valuation_Report.pdf`](docs/Inventory_Valuation_Report.pdf): written report with user directions
- [`docs/Inventory_Valuation_Slides.pdf`](docs/Inventory_Valuation_Slides.pdf): class presentation
- [`vba/`](vba/): the VBA modules exported as plain text

## Team

Shiv Patel, **Neel Vhanesa**, Panth Shah and Mohammed Saifuddin. IDS 331, Professor Ozdogru.

Neel built the workbook and wrote the VBA. Shiv, Panth and Mohammed wrote the report and slides, and each team member presented a section.
