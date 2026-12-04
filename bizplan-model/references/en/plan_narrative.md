# Plan logic and explanatory text

Read this when designing the forecast (step 3) and when writing `basis` notes, sheet captions and the results summary (steps 3 and 5). A model whose numbers tie but whose reason cannot be stated in a sentence is not yet a business plan.

## 1. Establish one line of reasoning that runs through the model

Complete this statement before presenting the design. If it cannot be completed, the design is unfinished.

```
[Plan year] revenue [rises/falls] by [amount] ([%]) against [prior-year actual or current-year estimate].
The largest cause is [revenue stream], where [driver] moves from [level] to [level].
That level comes from actuals for [period]: [value].
If it falls to [lower case], revenue becomes [amount] and operating profit [amount].
```

The comparison base depends on the cutoff. If the year before the plan is closed through December it is the prior-year actual. With a midyear cutoff it is the current-year estimate, actual plus remaining forecast. State which one applies and label it the same way throughout the model. With two or more years of actuals, explain the plan-year change as a continuation of, or a break from, the two-year movement.

- Split the revenue change by stream so the parts sum to the total change, for example contracted business, deals in progress and the portion filled from the historical run rate. The stream and driver that explain more than half of the change form the central assumption.
- The central assumption must be a number observable in actuals. Keep its observation period, count and formula in one place in the workbook and have the calculation sheets reference that cell. Do not enter the same value twice.
- Show weak evidence openly. Report committed revenue separately from revenue filled by estimate, and always include a sensitivity case in which the central assumption is lower.
- Treat costs the same way. Separate costs that rise with revenue from those that do not, so one sentence can state how much of the revenue increase reaches operating profit.
- Use the same driver along the chain from revenue to cost, investment, debt and cash. If revenue grows through more sites, the assets and start-up costs for those sites come from the same site count.

## 2. Keep explanatory text short and direct

A reader should learn from one reading which revenue grew in this plan and why.

- Order: result, size, cause, evidence. State the amount and change first, then one reason.
- One point per cell. Use the same sentence style throughout a sheet.
- Give every number its unit and comparison base ("up 900 against the prior year", not "up 900").
- Leave calculation steps, work history, version tags, check numbers and internal codes (L1, L2, policy 3, check row 6) out of explanatory text. Put them in the change log or Checks sheet if needed.
- Remove hedging, repetition and general statements.
- Link numbers in narrative text to formulas where practical. A typed number goes stale when a case or assumption changes, so mark typed text as "base case".

| Avoid | Write |
| --- | --- |
| Type B unidentified new volume has been estimated on the assumption that the 18-month average inflow frequency will be maintained, net of pipeline. | New contract revenue 1,200, up 900 against the prior year. Assumes two new contracts a month, the average of the last 18 months, with deals already in progress excluded to avoid double counting |
| Gross margin is expected to improve owing to a combination of factors. | Gross margin 20% to 26%. Revenue rises 3,000 while depreciation rises only 100 |

## 3. Use standard professional terms and words people already know

- For financial items use the terms found in financial statements and management reports: revenue, cost of sales, gross profit, SG&A, operating profit, EBITDA, depreciation, working capital, debt, actual, estimate and plan, year on year, change, share.
- For the business itself use the words the company's own people use. Replace names invented during modeling (profile, roster, active item, steady state, inflow factor) with plain descriptions such as revenue curve, list, sites in progress or monthly revenue when starts continue at the same rate.
- Call each thing by one name throughout the model. Fix the names of revenue streams and main drivers at design stage, record them in a table and use them in sheet titles, row labels, notes and the summary. A renamed term is renamed on every sheet.
- Spell out abbreviations at first use. Keep calculation symbols (N, V, LT) on calculation sheets and use words in summaries and evidence notes.
- Each month is actual, estimate or plan. Headers and every note must agree.

## Before handover

1. The statement in section 1 is completed with real figures and opens the results summary.
2. Changes by revenue stream sum to the total revenue change, and numbers in text equal model values.
3. No item goes by two names. Search the workbook for the main terms.
4. The last actual month is labeled the same in headers, assumption notes and the summary.
5. Visible sheets contain no internal codes, version tags or mixed sentence styles.
