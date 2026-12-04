# Records to request

Ask the finance owner for the last closed month, forecast horizon, reporting currency and display unit. Ask whether a board budget, sales target, committed purchase or familiar workbook layout has already been approved. Use the files the business actually maintains. Begin with the smallest set that can support the decision. Keep source files in `Input/`.

| Priority | Records | What the model can do with them |
|---|---|---|
| Essential | Monthly account-level income statements or a general ledger with a chart of accounts and close entries. Request 12 months at minimum and preferably 24 or more. | Establish revenue, margins, seasonality and the last closed month. Without either set of records there is no defensible historical base. |
| Recommended | Monthly balance sheets, or a trial balance with opening and closing balances | Reconcile assets to liabilities and equity, calculate working capital and forecast a balance sheet. If unavailable, obtain cutoff cash and use an income statement and cash summary. |
| Recommended | Facility agreements and current loan register with balance, rate, amortization, maturity, renewal decision and revolver limits | Build debt service, interest and funding. If no register is available, confirm whether the business is debt-free or agree an explicit simplified balance and rate. |
| Recommended | Monthly sales plan, pipeline, backlog, contract list or subscription register | Drive forecasts from signed contracts, expected renewals or customer counts. Use historical trends for lines lacking operational evidence. |
| Recommended | Units sold, billed hours, service visits, customers, transactions and realized prices | Separate volume, utilization and price. For an activity business, ask for both supply and sold units. Without these measures, forecast from revenue amounts. |
| Useful | Current budget and actual-to-budget bridge | Compare the forecast to the existing budget. A missing budget simply removes this comparison. |
| Useful | Payroll by role and pay period, approved hires and wage settlements | Model starts, pay increases and back pay. Role-level counts and pay suffice. Omit employee names and identifiers. |
| Useful | Fixed-asset register, purchase plan, useful lives and depreciation method | Separate existing depreciation from growth and replacement capex. |
| Useful | Tax workpapers, loss balance, payment history and tax-owner assumptions | In flat mode, ask for the planning rate even if the files are missing. In Korean mode, request prior filings, fiscal year, tax adjustment and credit schedules. |
| Useful | Operating metrics, usage and purchase invoices | Calibrate unit costs or consumption. Match physical quantity, ledger expense, credits or subsidies and the metric used to measure efficiency. |

Confirm minimum cash, revolver limits, maturity treatment, capex, wage increases and the Base/Up/Down definitions during design. For a foreign currency subsidiary, obtain accounts in the agreed common reporting currency before combining models. For a cash item such as dividends or settlement of a shareholder loan, confirm both amount and month.

A concise first request might say “Please put your most recent 24 months of monthly P&Ls, the latest balance sheet and the debt schedule in Input. Let me know the cutoff month and the reporting currency. If sales or capex plans have already been approved, include them so I can use the approved numbers.”

## When several full years of actuals arrive

Users often supply everything for the two years before the plan, for example all of 2025 and 2026. Accept all of it. More than 24 months is fine.

- **Decide first whether the cutoff is a year-end or midyear.** If the year before the plan is closed through December there are no estimate months. The comparison base is the prior-year actual and no current-year estimate column is produced. With a midyear cutoff the remaining months are estimated and the base is the current-year estimate, actual plus remaining forecast. Ask whether a provisional close counts as actual, then use that decision in `last_actual` and in every note.
- **`first_month` is the earliest month with a continuous chart of accounts.** The first year need not start in January. Request any missing month. If it cannot be supplied, load from the month after the gap.
- **Choose one source where files overlap.** Annual statements, monthly trial balances and pre- and post-adjustment files may cover the same period. Record the chosen source in `Work/inventory.md` and use the others for reconciliation only. Never load a month twice.
- **Reconcile each year separately.** Tie revenue, operating profit and net income by year to the statements or audit report. A whole-period total can hide one year that ties and one that does not.
- **Align account names and classifications to the latest year.** Find renamed, merged or split accounts and accounts moved between cost of sales and SG&A. Load them under one name and record the mapping in `_reconcile.md`.
- **Use both years.** Start from the year-by-year comparison in `Work/profile.md` to see which revenue rose or fell. Use seasonality only where both years show a similar shape. The default basis for assumptions is the latest 12 months. Where the two years differ materially or one contains a one-off event, ask the user which period to use and state the reason. Explain the plan-year change as a continuation of, or a break from, the two-year movement.
