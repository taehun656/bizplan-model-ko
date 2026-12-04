# Korean corporate tax in an English workbook

Set `language: "en"`, `currency: "KRW"` and `tax.regime: "kr"` to use Korean tax rules with English workbook labels. Korean models without a regime retain the existing Korean calculation. The following is a summary of the rules implemented for the reference date of **November 2026**. Establish which fiscal years, rates and filing positions apply to the company. The preserved Korean reference contains the detailed tables, article references and examples. [Korean implementation basis](../ko/tax_rules_kr.md)

## Annual assessment

Start from pretax book profit, add taxable inclusions and disallowed expenses, and subtract allowable deductions. Deduct eligible loss carryforwards, non-taxable income and income deductions to determine the tax base. Apply the national graduated rates. Calculate local corporate income tax from its own rate schedule. Apply confirmed national tax reliefs and credits and calculate rural special tax on the applicable relief actually used. Apply installments and prepaid balances when determining cash due. Korean Corporate Tax Act Articles 13, 14, 55 and 64 and Local Tax Act Article 103-20 govern the principal steps in the supplied reference.

The ordinary national marginal rates for fiscal years starting in 2023–2025 are 9%, 19%, 21% and 24%. For starts from 2026 the supplied schedule uses 10%, 20%, 22% and 25%. Breakpoints are KRW 200 million, 20 billion and 300 billion. The standard local brackets are 0.9%, 1.9%, 2.1%, 2.4% and 1.0%, 2.0%, 2.2%, 2.5% for those respective periods. The statute also provides separate schedules for specified small corporations subject to verified filing. Verify their classification, actual filing and period. Data supplied by the company determine whether an adjustment or exemption is included.

Losses are tracked by originating fiscal year and used oldest first. The cited carryforward period is 15 years for vintages starting from 2020, and 10 years for earlier vintages. The usual annual deduction cap is 80% of eligible income, with a 100% limit for qualifying SMEs and some other cases. If vintage is unknown, record the limitation on expiry analysis.

## Credits, minimum tax and rural special tax

Obtain the tax return and the credit reconciliation as of the supplied fiscal year end. List each unutilized vintage with `year`, `label`, `amount`, `minimum_tax_applies` and `rural_tax`. Store it in `credit_vintages` with `credit_balance_as_of`. Specify `new_credits` for forecast years and confirm each credit's treatment before applying it. These flags address two different tests.

Under the cited Restriction of Special Taxation Act Articles 132 and 144, credits subject to minimum tax can use only the positive difference between assessed national tax and minimum tax. Qualifying credits outside the floor can use the remaining national assessment. The supplied minimum rates are 7% for SMEs, transitional rates of 8% and 9% when applicable, and graduated rates of 10%, 12% and 17% for other entities, with KRW 10 billion and 100 billion breakpoints. Confirm the transition period and supply the correct override. Carried credits are used before current credits within a common limit. Vintages expire after the reference carry period of ten years.

The cited Special Tax for Rural Areas Act Articles 4, 5 and 7 apply a 20% charge to the amount of qualifying relief **used**. Exempt relief must be identified separately. For example, in the Korean reference a qualifying SME with KRW 4 billion of taxable income and sufficient qualifying investment credits has KRW 780 million national tax before credits, a KRW 280 million minimum, KRW 500 million credits used, KRW 100 million rural special tax and KRW 78 million local tax. Total current tax expense is KRW 458 million.

## Monthly expense and cash

The income statement recognizes the change in fiscal-year cumulative liability after prior months' booked expense. If actuals end midyear, the first forecast month accounts for the cumulative position while preserving historical expense. Cash settlements have a separate schedule. For an ordinary December close, national tax normally settles in March, local tax in April, and the national interim payment normally falls in August. Rural special tax settles with final national tax and is excluded from the interim amount. Short periods, initial years, qualifying filing status, SME exemptions and elected installments can change the dates or amounts.

Ask for prior assessed national tax, credits, withholding, interim amounts, opening payable and prepaid balances and tax paid through cutoff. Total P&L income tax expense can include local tax or prior-period adjustments and is not a substitute for prior national assessment. The statutory worksheets support planning, and reported tax remains subject to the company's actual filings. [Detailed Korean rules and input checks](../ko/tax_rules_kr.md)
