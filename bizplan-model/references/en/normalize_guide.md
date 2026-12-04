# Prepare the monthly source files

Write the standard files to `Work/normalized/`. Keep the original files unchanged. Use UTF-8 CSV (a BOM works), a header row, commas and `YYYY-MM` for monthly dates. Use full amounts of the reporting currency in source files and the specification. A USD-thousands source showing 250 represents 250,000 USD. Enter amounts without thousands separators. Non-KRW currencies accept fractional amounts such as 8500.50. KRW monetary CSV fields take whole won. Display scaling happens in the workbook. Read the source captions and check its figures before choosing a unit.

The income statement uses monthly flows. For cumulative reports, subtract the preceding close within the same fiscal year. Enter expense sections as zero or positive charges. Reconcile any credit against the source. If a month’s net cost would be negative, agree an account presentation with the financial owner that preserves the monthly profit and documents the treatment. Balance sheets contain month-end balances. Copy leaf accounts and reconcile against source subtotals. An observed zero and a missing month have different meanings. Keep the exact account names the business uses.

## Financial actuals

`is_monthly.csv` is required. English `section` values are `revenue`, `cogs`, `sga`, `non_operating_income`, `non_operating_expense` and `income_tax`. Korean classifications continue to work. Map each operating account to exactly one line in its section. Group accounts in the specification so the original amounts remain traceable.

~~~csv
month,account,section,amount
2026-12,Service retainer fees,revenue,120000
2026-12,Contract labor,cogs,44000
2026-12,Office rent,sga,7000
2026-12,Interest expense,non_operating_expense,1300
2026-12,Income tax expense,income_tax,4800
~~~

`bs_monthly.csv` uses the same header. Use `current_assets`, `noncurrent_assets`, `current_liabilities`, `noncurrent_liabilities` or `equity`. Preserve contra-assets as negative amounts. Keep retained earnings, contributed capital and other equity distinct if available. Keep a cutoff receivable or non-operating loan balance in the source even if part of it will be collected during the plan. Enter the future movement separately. Check assets = liabilities + equity every month.

## Supporting schedules

| File | Header or required columns | Interpretation |
|---|---|---|
| `debt.csv` | `facility,lender,type,balance,rate,maturity,note` | Cutoff balance by facility. `type` is `term`, `revolver`, `bond` or `lease`. Use 0.045 for an annual rate of 4.5%. Match balances to balance-sheet debt. |
| `debt_schedule.csv` | `facility,month,principal` | Contractual principal by month. With a known maturity but no schedule, confirm a bullet payment or other treatment with the owner. |
| `journal.csv` | `date,account,counterparty,debit,credit,memo` | Optional source for deriving monthly actuals. Keep debit/credit direction and distinguish closing, opening and operating entries. |
| `revenue_items.csv` | `item,line,start,end,amount,probability,note` | Monthly contractual revenue in full currency. Use an explicit probability for an unsigned contract. A confirmed contract has probability 1. |
| `sales_volume.csv` | `month,line,quantity,price`, optionally `activity` | Point to the revenue line ID. Verify units × price against the assigned accounts. Express rebates or returns explicitly if needed. |
| `metrics_monthly.csv` | `month,metric,line,value` | One observed physical measure per month, metric ID and activity line ID. Use one consistent unit per metric. |
| `headcount.csv` | `role,count,monthly_cost,start,end`, optionally `raise_from` | Role-level full-time equivalents and monthly cost per employee. Preserve distinct hire periods. Store role raises and retroactive agreements in `wages`. |
| `fixed_assets.csv` | `asset_class,cost,accumulated_dep,method,rate_or_life` | Enter cost and accumulated depreciation as positive amounts here. Verify the net total against the cutoff balance sheet. For existing groups provide remaining life and method in the specification. |

Operating examples below are in full reporting currency and physical units. During December, 120 service visits generated 960 billed units at 25 each, or 24,000 of sales. Annual or blended price equals total revenue divided by units. Never average transaction prices without their quantities.

~~~csv
month,line,quantity,price,activity
2026-11,field_service,800,25,100
2026-12,field_service,960,25,120
2027-03,field_service,1050,26,125
~~~

Provide one row for every historical month of an activity line. Where both activity and quantity are zero, yield is zero. Positive activity with no units sold is valid. Zero activity with positive units sold requires investigation. Aggregate multiple source rows by summing activity and quantities and computing the weighted price. A planning CSV row sets all three forecast factors. To override only one factor, set its monthly value in the specification. A price-volume line without activity uses the four required columns.

~~~csv
month,metric,line,value
2026-11,field_hours,field_service,240
2026-12,field_hours,field_service,288
~~~

Here the coefficient is 2.4 hours per visit. A metric with `base: "actual"` needs observations for every historical month. An observed month with zero activity and zero metric has a zero coefficient. A fixed coefficient also works without the CSV, but an observed historical metric takes precedence. A forecast coefficient override belongs in `metrics[].lines.<line>.monthly` under `base: "actual"`.

For `consumption`, collect the quantity actually purchased or consumed separately from its operating metric. The ratio of assigned historical expense to observed units is a unit-cost reference. Put measured quantities in `params.actual_usage`. Record forecast efficiency, purchase price and unit subsidy separately, with an opening forecast value for each monthly series and any later change dates. If a subsidy or adjustment is embedded in ledger expense, reconcile the gross amount, credits and net amount before interpreting the historical unit cost.

## Reconciliation

For a historical profile in source currency before the specification exists, run `python scripts/profile_history.py --data Work/normalized --out Work/profile.md --language en --currency USD`. Substitute the source currency. Later, `--spec Work/model_spec.json` supplies the workbook language and currency. Save the checks in `Work/normalized/_reconcile.md`. For every actual month, tie revenue, operating profit (revenue less COGS and SG&A), net income and total assets to the originals. Tie debt to the facility register and the cutoff ledger. For each activity line, tie activity × yield × price to its assigned revenue, and each physical measure to its operating schedule.

If only a journal is available, classify accounts using the company's chart of accounts. Revenue is credits less debits, expense is debits less credits. Exclude fiscal close-out entries from P&L and apply opening entries only to balances. Match debits to credits for each journal, and check vendor, customer, debt and cash totals against independent schedules. With opening balances and balance-sheet accounts, confirm whether the user wants to derive monthly balance sheets and verify that every month balances. Otherwise obtain actual cutoff cash and debt.

Investigate every unexplained difference, including small differences. Common causes are duplicate subtotals, a different presentation unit, year-to-date figures treated as flows, hidden rows or reversed signs. Document which source controls a genuine source discrepancy and tell the owner.

## Loading several years together

Run the reconciliation by year as well as in total. Where account names or classifications changed between years, load them on the latest-year basis and record the mapping in `_reconcile.md`. Where two files cover the same period, load one. See "When several full years of actuals arrive" in `intake_checklist.md`.
