# Model specification

`Work/model_spec.json` defines account mappings and planning assumptions. Use the [English example](../../assets/example_spec.en.json) as a starting point and the [JSON Schema](../../assets/spec.schema.json) for allowed properties and types. `scripts/spec_io.py` applies the schema and financial cross-checks locally. The figures in the example describe a fictional company. Replace them with approved assumptions and matching normalized accounts.

## Identity and periods

| Field | What to enter |
|---|---|
| `company` | Company name as it should appear. Preserve user-provided names and descriptions. |
| `language` | `"en"` or `"ko"`. Explicitly choose English for English output. Omission preserves the legacy Korean workbook, even if source account names are English. |
| `currency`, `unit` | Three-letter reporting currency code and the positive integer value of one display unit. The default currency is KRW, including for an English workbook. For USD thousands use `"USD"` and `1000`. Supply full source-currency amounts in CSV and JSON. Workbook monetary inputs and reports show their stated units. A Korean-language flat-tax plan also uses the selected currency. A currency code labels the figures without converting them. |
| `first_month`, `last_actual`, `plan_end` | Required `YYYY-MM` months. The first month is no later than the cutoff, and the cutoff precedes the last forecast month. |
| `statements.bs` | Include a forecast balance sheet when cutoff balance-sheet data is available. Set false to omit it. Without balance-sheet data the model still supports P&L, cash and funding. |
| `tax.regime` | `"flat"` is the English default and requires `tax.rate`. `"kr"` retains the Korean statutory calculation and uses KRW. The Korean-language default is `"kr"`. |

## Operating lines

Provide at least one `revenue_lines` entry and a `cost_lines` array, empty if appropriate. Each line has a unique `id`, display `label`, `accounts`, `basis` and `params`. Map every historical **(section, account)** operating pair to exactly one line. New lines without history use `accounts: []`. Revenue uses `driver`. A cost line uses `method` and `section: "cogs"` or `"sga"`. A source account may have the same label in two different statement sections. Verify both mappings.

| Revenue driver | Key parameters |
|---|---|
| `growth` | `base_monthly`, `annual_growth`, `seasonal`. Anchor the representative monthly amount to actuals. |
| `price_volume` | `quantity`, `price`, `annual_growth`, `seasonal` and optional `monthly` overrides for one or both factors. |
| `activity` | `activity`, `yield`, `price`, `yield_growth`, `price_steps` and optional `increment`. See below. |
| `contracts` | Measured contracts in `revenue_items.csv`, `new_monthly` for expected unidentified awards, and optional `renewal`. `new_monthly_recurring` and `churn` can carry new billings into future months. |
| `cohort` | `opening_customers`, `new_customers`, `churn`, `arpu` and optional `new_probability`. Fractions may represent expected customers. |
| `pct_of_line` | `line_ids` references other revenue, with a signed `rate`. Useful for rebates. |
| `manual` | `monthly` maps forecast months to full currency. Optional `nonnegative: true` restricts a receipts-only line. |

For `price_volume`, an explicit month overrides the baseline for that factor, including zero. A missing month can inherit the base and a seasonal unit index. If the same value is given in the specification and `sales_volume.csv` it must agree. The line multiplier adjusts quantity, while `price_multiplier` adjusts price. A monthly input designated in display units must be entered in those display units.

For `contracts`, use the inclusive start and end dates and the contract's monthly amount and probability. Set `renewal: {"probability":0.8,"term_months":12}` to carry the expected value of an expiring contract forward. `drivers.<line>.renewal_probability` can set an absolute scenario probability. Specify whether unidentified new awards are monthly one-offs or recur, with churn. For `cohort`, closing customers equal surviving opening customers plus expected new customers. Multiply by ARPU to obtain monthly revenue.

### Activity, metrics and initiatives

Activity revenue is activity × units sold per activity × price per sold unit. Provide actual activity, quantity and price for all historical months in `sales_volume.csv`. Annual yield is total sold units divided by total activity. Annual selling price is total activity revenue divided by units sold.

~~~json
{
  "id": "visits", "label": "Field service", "driver": "activity",
  "accounts": ["Field service fees"],
  "params": {
    "activity": {"base": "last_12m"},
    "yield": {"base": "seasonal_avg", "start": "2025-01", "end": "2026-12"},
    "price": {"base": "base_month", "month": "2026-12", "seasonal": false},
    "yield_growth": 0.02,
    "price_steps": [{"month":"2027-03","pct":0.04,"apply_to":"all","basis":"Approved March price list"}]
  },
  "basis": "Visit and billable unit records, realized prices and approved price list."
}
~~~

Choose a baseline for each factor. `last_12m` uses the same calendar month in the last twelve actual months. `seasonal_avg` uses the average for that calendar month during the chosen actual period. `manual` requires a planned value for every forecast month. `base_month` is price-only and refers to an observed month with optional seasonal adjustment. `monthly` overrides the corresponding factor. A plan CSV row sets all three. `yield_growth` compounds annually starting after the cutoff calendar year. For an increase already reflected in some actual months, `apply_to: "pre_step_months"` applies the adjustment only to qualifying pre-change reference observations. Enter increases as 0.04 for 4%, and keep any price change above −100%.

When a subset of visits is directly controlled, `params.increment` creates a monthly editable activity increment. Include its label, `monthly` and any `included_monthly` volume already in the original plan to avoid double counting. Use `whole` for whole-unit counts and supply `yield_per_activity` and `metric_factors` for the incremental sales/physical quantities where relevant. A `fixed_inflation` cost line can link to this driver with `params.activity_increment: {"line":"visits","unit_cost":63.5}`. The engine applies the per-activity cost to the monthly change, then the selected wage assumptions if enabled. Preserve and reconcile any baseline volume and baseline cost already in the plan.

`metrics[].lines` maps activity lines to operating quantities. A fixed coefficient such as `{"visits":2.4}` gives 2.4 billable field-hours per visit. `{"visits":{"base":"actual","monthly":{"2027-03":2.6}}}` uses observed hours per activity, with a forecast override. Supply `metrics_monthly.csv` for historically inferred coefficients. The metric sums its constituent lines without a duplicate total row.

`initiatives` contains business-unit actions. Each needs a unique `id`, `name`, target activity `line` and forecast `start`. Optional fields include `end`, `enabled`, a signed `activity_delta`, increment-only `yield` or `price`, whole-line `yield_pct` or `price_pct`, `metric_factors`, and `cost_line` with a signed `fixed_cost`. Rows apply in order. The workbook attributes each initiative's incremental sales and linked cost to its own row. `initiative_blank_rows` reserves editable rows. An initiative must be switched on in the operating plan and enabled in the selected case. Omitted scenario initiative lists include registered initiatives, while an empty list disables all. A case-specific list overrides the underlying scenario.

### Cost methods

| Method | Parameters and behavior |
|---|---|
| `pct_of_revenue` | `revenue_ids` or `base_lines`, and `rate`. Select at least one eligible revenue ID. |
| `fixed_inflation` | `base_monthly`, `annual_growth` and optional forecast `monthly` amounts before escalation. Supports linked activity increments. |
| `mixed` | A fixed monthly amount and annual escalation plus `rate` applied to `revenue_ids`. |
| `pct_of_line` | `line_ids` of other cost or revenue lines and `rate`. Uses the referenced lines' final monthly amounts. Keep dependencies acyclic. |
| `per_headcount` | Optional `role` and `monthly_cost`. Without an explicit unit cost, use the role's payroll schedule. |
| `per_activity` | `base_lines` selects activity lines. `unit_cost` is a number or `"actual"`, plus optional `annual_growth`. |
| `per_metric` | `metric` and `unit_cost` specified as a number, monthly series or `"actual"`. Optionally grow the rate annually. An actual-based rate uses cost divided by quantity for the most recent available twelve months. |
| `consumption` | `metric`, positive `efficiency`, `price`, optional `subsidy`, signed forecasts in `adjustments` and historical usage in `actual_usage`. |
| `manual` | Full-currency `monthly` amounts. Unspecified months are zero. |

`fixed_inflation`, `mixed` and `pct_of_line` accept `months` to limit application to selected calendar months, such as a June/December bonus. Put `follows_wage_raise: true` on the cost line to link the fixed component of `fixed_inflation` or `mixed` to pay increases. Select a named role in `params.role` for role-specific timing. A `noncash` expense is added back in cash flow and, as applicable, increases the relevant liability. Dedicated depreciation has its own addback.

For consumption, usage equals metric quantity divided by efficiency. Net cost is usage × (purchase price − subsidy per unit) plus the signed monthly adjustment. `efficiency`, `price` and `subsidy` accept a constant or a month-keyed series. For a series, include the first forecast month and subsequent changes. Excel exposes monthly values separately so an owner can change one month or an entire run of months. Actual observed consumption belongs in `actual_usage` and remains in its own unit.

~~~json
{
  "metric": "machine_hours", "efficiency": 4,
  "price": {"2027-01": 12, "2027-04": 14}, "subsidy": 1,
  "actual_usage": {"2026-12": 350}, "adjustments": {"2027-02": -100},
  "subsidy_link": {"threshold": 10, "rate": 0.50, "cap": 2, "eligible_share": 0.90, "baseline_amount": 0}
}
~~~

Let P be the monthly purchase price after the scenario price multiplier. The total subsidy per unit is `(subsidy + eligible_share × min(max(P − threshold, 0) × rate, cap) − baseline_amount) × subsidy_multiplier`. Put any price-linked component already included in the baseline subsidy in `baseline_amount`. `annual_rates` can specify a different rate for a calendar year. Explain purchase price basis, excluded volumes and estimates in `basis`. Sensitivity offers a direct purchase price multiplier by case. Clearing it restores the inherited multiplier.

## People, investment and working capital

- **Wages.** Use `wages.annual_raise` and `roles[]` with role, count, monthly cost and employment interval. Each role may set its own `annual_raise` and `raise_from`. With `headcount.csv` the CSV supplies staffing and monthly cost, and matching specification rows can add pay policy. If a role has multiple hire cohorts, supply the intended dates so the match is unambiguous. Expected FTEs may be fractional.
- **Back pay.** `wages.retro` accepts `effective_from`, `settled` and `recognition`. With `"accrual"`, recognize the raise monthly and accrue unpaid increases until settlement. With `"lump"`, recognize and pay the catch-up at settlement. Enter the dates and an approved policy. Avoid also assigning the same payment to another expense or working-capital adjustment.
- **Investment.** Enter `investment.monthly_capex` and select `straight_line` or `declining`. For the basic schedule specify `life_months` or `annual_rate`, `opening_net_assets` and `existing_monthly_dep`. `dep_starts` accepts `same_month` or `next_month`. Detailed groups in `asset_classes` can carry `opening.cost`, `opening.accumulated_dep` and `opening.remaining_life_months`, and forecast `purchases` containing month, quantity and unit price. `whole_units: true` requires integer counts and a positive unit price at purchase. Assign distinct purchases to group or basic schedules. Map actual depreciation accounts in `investment.depreciation_accounts` so EBITDA, cash flow and asset schedules reconcile.

For a declining asset class, `declining_convention` defaults to `monthly`. Set it to `fiscal_year` to depreciate each acquisition at its opening fiscal-year carrying value times the annual rate divided by 12. The year starts in `tax.fy_start_month` (January by default). Use acquisition cost for the first year, begin in the month selected by `dep_starts`, and charge the remaining carrying value in the last service month. Fiscal-year treatment requires a class without an `opening` balance. An explicitly configured acquisition class can switch between monthly (0) and fiscal-year (1) treatment in Excel.
- **Working capital.** Use `dso`, `dio`, `dpo` and `day_basis` (`calendar` or `month30`). Receivables may exclude cash sales through `cash_revenue_lines`. Select `dio_base_lines` and `dpo_base_lines` separately where a measured cost base differs from COGS. Otherwise inventory uses COGS and payables use purchases (COGS + inventory movement) or COGS per `ap_base`. Match closing balances to the same month's flow and calculate the cash impact of movement in balances.
- **Cash items.** Dividends and capital movements go into `equity.dividends` and `equity.contributions` by forecast month in full currency, including fractions for non-KRW amounts. Dividends are positive payments. Negative contributions represent a return of capital where sufficient opening capital is identifiable. A non-operating asset or liability movement in `other_items[]` needs `label`, exact source `bs_account`, supported `bs_section`, `month` and signed `amount`. A 10,000 repayment of an asset loan is a −10,000 asset movement and a 10,000 cash inflow. Use the historical closing balance when a balance sheet is supplied. Items already covered by dedicated financing, working-capital, capital and tax schedules belong in those schedules.
- **Other P&L.** `non_operating.income_monthly` and `other_expense_monthly` accept a recurring monthly amount or amounts by forecast month. Exclude borrowing interest already generated by the financing schedule.

## Financing and tax

Confirm `financing.min_cash`, `revolver_limit`, `opening_cash`, `new_rate` and `revolver_rate`. A drawn revolver uses part of its total limit. Set `financing.funding_enabled` to false when the user wants to show the cash position without automatic incremental borrowing. Registered facilities and their principal schedule come from the normalized debt files or the specification. `maturity_treatment` can set `"repay"` or `"rollover"`. Set `at_maturity` on an individual facility to override the default. Include term, revolver, bond and lease commitments as relevant. Scheduled principal must be covered by the cutoff balance and planned draws and must fall on or before maturity. Review the first incremental funding month, remaining revolver capacity and new funding required.

Add a `draws` object to a facility for dated borrowing, for example `"draws":{"2026-12":300000000,"2027-01":900000000}`. Enter nonnegative amounts in source currency units for forecast months through contractual maturity. Match existing CSV facilities by name. A new facility also specifies lender, type, maturity and a zero cutoff balance. Draws increase financing cash flow and debt before the minimum-cash funding calculation. Interest is based on the opening balance and starts the following month.

Flat tax calculates cumulative fiscal-year income tax with `rate`, opening losses, the approved loss use limit, optional quarterly prepayments and final payment lag. Supply the rate even when it is zero. A KRW entity can use the Korean corporate tax calculation in an English workbook, including vintage-level losses and credits, minimum tax, rural special tax, local income tax and payment schedules. Use the company's filings and confirmed rates. [Flat tax and worked example](tax_flat.md) · [Korean tax inputs and evidence](tax_kr_summary.md)

## Scenarios, adjustments and Excel operations

Use `scenarios.Base`, `scenarios.Up` and `scenarios.Down`. `multipliers` and `additions` refer to line IDs. An addition is a monthly amount in full currency. Under `drivers`, use `price_multiplier` for price-volume lines, `activity_multiplier`/`yield_multiplier`/`price_multiplier` for activity lines, or `efficiency_multiplier`/`price_multiplier`/`subsidy_multiplier` for consumption. Contracts and cohorts can use `new_multiplier` and `exclude_unconfirmed`. Contracts also support `exclude_items` and an absolute renewal probability. Explicit zero and absence have different meanings. Document the reason for each scenario.

`cases[]` adds named sensitivities after Base, Up and Down. Each has a unique `label`, base `scenario` and optional `multipliers`, `additions` or initiative settings. `extensions[]` makes a traceable monthly adjustment to a registered line with `line_id`, `label` and a signed `monthly` map. Assign each change once. For an industry-specific extension sheet, agree the calculation first, apply workbook style rules, record its inputs and metadata and feed the registered adjustment row. Preserve monthly financial formulas and rebuild supporting outputs. [Format and extension conventions](format_rules.md)

When the user changes a yellow cell, refresh stored scenarios. Use the baseline button only to approve a new comparison baseline. The VBA entry points for automation are `RefreshSensitivity` and `RefreshBaselines`. On a disposable or authorized copy, `RefreshBaselinesSilent` accepts an optional context string and returns the number of differences before updating.

## Run and review

~~~console
python scripts/build_model.py --spec Work/model_spec.json --data Work/normalized --out Output/Example_BP2027_Model.xlsm
python scripts/verify_model.py Output/Example_BP2027_Model.xlsm --data Work/normalized --spec Work/model_spec.json --out Work/verify_report.md
python scripts/make_model_map.py Output/Example_BP2027_Model.xlsm --out Output/Example_BP2027_Model_Map.html
~~~

Input validation distinguishes blanks from zero and permits signed adjustments where a credit, reversal or reduction is meaningful. Minimum cash, positive efficiencies, scenario multipliers, price changes above −100%, integer switches and whole-unit acquisitions have their own checks. A direct paste can bypass a sheet's data-entry dialog, so inspect the Results check count and the Checks sheet after an edit. Review `build_log.md` and `verify_report.md`, investigate failures and explain unresolved warnings. Reconcile the last actual month and first forecast month, then inspect annual statements, cash, DSCR and tax. [Normalized inputs](normalize_guide.md) · [Combining verified plans](combine_guide.md)

