# Choose forecast drivers

Explain the business in one paragraph. Identify what is sold, how the buyer pays, when revenue is recognized, what constrains deliveries and which costs move when activity changes. Compare that explanation with `Work/profile.md` and the source schedules. Use different lines for materially different economics, while grouping minor accounts only where a common driver is defensible.

## Revenue

| Driver | Use when | Source and control |
|---|---|---|
| `price_volume` | Units and realized prices can be forecast separately | Reconcile quantities and prices to sales. Monthly planning quantities remain editable separately from price. |
| `activity` | Management schedules supply and sells units against that supply | Model activity × units sold per activity × unit price. Check operating capacity, utilization and realized prices separately. |
| `contracts` | Awards, customer engagements, rentals or subscriptions have start and end dates | Use contract register amounts, probabilities and renewals. Compare unidentified new awards with historical wins and their size. |
| `cohort` | A repeating customer base generates monthly billings | Gather opening paid customers, monthly entrants, churn and revenue per customer. |
| `growth` | History is informative and physical or commercial drivers are unavailable | Cite the representative monthly base, annual growth and seasonal pattern. |
| `manual` | A signed operating plan fixes amounts in particular months | Enter the approved month and amount. A blank forecast month can mean zero. |
| `pct_of_line` | A distinct line is proportional to one or more sales lines, including a discount | Specify referenced revenue IDs and a signed rate. Model the effect once and avoid circular dependencies. |

A service business with 100 visits, six billable units per visit and a price of 40 earns 24,000. Scheduling five more visits adds 1,200 if yield and price hold. A different yield for the added visits belongs on the initiative. A repricing of the whole line belongs on the price assumption. Where awards expire before the end of the plan, ask how often they renew, for how long, and how many new contracts ordinarily replace them. An unexamined expiration pattern can produce an artificial revenue cliff.

## Operating costs

| Method | Commercial basis |
|---|---|
| `pct_of_revenue` | A selected revenue base times a stable cost ratio, such as commissions on eligible sales. |
| `per_activity` | A unit cost per delivery, visit or other activity. |
| `per_metric` | Charges per operating hour, mile, item handled or another measured quantity. |
| `consumption` | Quantity of the operating metric divided by efficiency gives usage. Apply purchase price less the unit subsidy and any documented adjustments. |
| `fixed_inflation` | Monthly rent, insurance or another recurring charge escalated by a documented rate. |
| `per_headcount` | Staff cost from role-level staffing and monthly cost per person. Verify start dates and pay increases. |
| `mixed` | A fixed component and a component proportional to selected revenues, such as a cloud bill with a minimum charge and usage overage. |
| `pct_of_line` | A rate applied to specified sales or cost lines, such as benefits on eligible payroll. |
| `manual` | A specific month and amount for one-off costs or a confirmed budget. |

Use historical ratios, correlations and the intercept reported in the profile as evidence. A stable ratio to one product line can be more meaningful than a ratio to total sales. Keep a mixed cost in one calculation so it responds properly to volume scenarios. Where monthly payroll by role is unavailable, use actual monthly salary expense and an approved raise, separating any known additional hires. Preserve genuine seasonal bonus months.

Calibrate consumption from matched physical and accounting records. Distinguish distance or output, physical consumption, recoverable amounts, gross purchase price, subsidy and booked net expense. If support is linked to price, obtain the threshold, participation rate, cap, eligible volume and baseline already included in the booked subsidy. State how recent actuals reproduce the formula. For an activity increment with directly linked labor, identify where activity already exists in the base and charge only the intended change.

## Financing and scenario questions

Check signs and amounts of recurring capex, operating assets nearing full depreciation, noncash charges, non-operating income, working-capital days, dividends, capital changes and loans to others. Confirm revolver capacity and maturity decisions against agreements. Look for a forecast jump between the last actual and first plan month.

Start scenario discussions with a named driver and measure. Where management has not fixed a range, use observed variation to propose one and seek approval. For contracts vary new awards or renewal probability. For a plant vary units or unit price, and for a service business vary utilization or yield. Keep fixed costs fixed unless the scenario actually changes capacity. Give the user a short table of each line, its share of business, driver, planned level and source.

If a sector constraint is essential, establish that the sources support it and agree how to handle it. Compare capacity to sales, discuss overtime, outsourcing, investment or a sales cap, then use the documented monthly extension mechanism. [Specification and extension guide](spec_schema.md)
