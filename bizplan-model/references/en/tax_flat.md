# Flat-rate income tax for planning

Use `tax.regime: "flat"` when the owner supplies an effective planning rate and wants a transparent schedule of tax expense, loss utilization, cash payments and balances. This is the default regime for an English model. Always obtain `tax.rate`, including an explicit zero if that is the approved assumption. Workbook language and reporting currency do not establish a statutory rate.

~~~json
{
  "regime": "flat",
  "rate": 0.25,
  "fy_start_month": 1,
  "loss_carryforward": 20000,
  "loss_limit_override": 0.80,
  "payment_lag_months": 3,
  "quarterly_prepayment_rate": 0.50
}
~~~

The rates and amounts above describe a fictional planning policy. Supply the `tax` object in the specification. Amounts are in full reporting currency, even when the workbook displays thousands.

| Input | Meaning |
|---|---|
| `rate` | Approved income tax rate from 0 to 1 inclusive. Required. |
| `fy_start_month` | First fiscal month, 1–12. Default 1. |
| `loss_carryforward` | Opening unused losses at the start of the fiscal year containing the first forecast month. Default 0. |
| `loss_limit_override` | Maximum fraction of positive annual pretax profit that can be absorbed by available losses. Default 1. |
| `payment_lag_months` | Month of final settlement, 1–12 months after fiscal year end. Default 3. |
| `quarterly_prepayment_rate` | Proportion of cumulative assessed tax targeted for advances at each fiscal quarter end. Default 0. |
| `opening.national_payable`, `opening.national_prepaid` | Actual payable and prepaid tax balances at cutoff, where available. |
| `paid_to_date.national` | Actual advances already paid for the current fiscal year through the last closed month, where known. |

Monthly expense is the change in fiscal-year cumulative tax after loss use, net of tax expense already recognized. Historical booked expense remains in actual months. Before the first forecast fiscal year snapshot, historical loss balances, tax bases and assessed tax are shown as unavailable. A later loss can reverse an accrual within the same fiscal year. A full-year loss adds to the carryforward at fiscal year end. The flat regime does not apply a statutory loss expiration, graduated brackets, separate national/local tax, credits or a minimum tax.

In fiscal months 3, 6, 9 and 12, any advance equals the excess of the elected fraction of cumulative calculated tax over advances already paid for that year, floored at zero. Final settlement deducts all four quarters' advances, including the last one. An overpayment can produce a refund. Cutoff payable and prepaid amounts come from mapped balance-sheet accounts unless the specification overrides them. After current-year accruals and advances are identified, an unpaid prior-year return settles in its scheduled month or the first forecast month if the due date has passed. Reconcile tax expense, cash tax and the balance carried into the next period separately.

**Worked example.** Suppose a calendar-year business earns 25,000 per quarter, has 20,000 of opening losses and uses the assumptions above. Annual pretax profit is 100,000. The loss cap is 80,000, so all 20,000 is used. Taxable profit is 80,000 and annual tax is 20,000. At Q1, cumulative tax is 1,250, so the advance is 625. At Q2, cumulative tax is 7,500 and total required advances are 3,750, so a further 3,125 is paid. At Q3 and Q4, the two additional advances are 3,125 each. Full-year advances total 10,000 and the final 10,000 is payable in March of the following year. Set the forecast horizon long enough to display the payment.

If the entity needs separate statutory rates, temporary differences, detailed deductions or credits, confirm how those are handled outside this flat calculation. For a Korean corporate tax computation in an English workbook, use `regime: "kr"` in a KRW model. [Korean tax implementation summary](tax_kr_summary.md)
