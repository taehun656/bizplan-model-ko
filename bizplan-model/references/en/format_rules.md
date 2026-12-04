# Read and extend the workbook

## Workbook layout

| Section | Purpose |
|---|---|
| Navigation and main schedules | Contents, Sensitivity, Assumptions and Results lead to financing terms, monthly timeline, Capex, Funding, Revenue, Operating costs, IS, BS and CF. Balance sheet detail reconciles account openings and movements. |
| Assumptions and detail | One detail schedule per revenue line, Payroll, Initiatives, Activity metrics and Adjustments when configured. |
| Actuals and sources | Actual IS, Actual BS, Actual debt and supplemental data, separate from operating calculations. |
| Controls and metadata | Checks, Baselines, Style guide and Model info. The map reads the workbook's registered sheets, named ranges and input definitions. |

The top of Results presents the active case, revenue, EBITDA, operating profit, ending cash, DSCR and peak new funding. Its charts show annual revenue, the change in revenue, comparative DSCR and monthly results. Large revenue bridges summarize the largest absolute drivers and group the remaining movement as Other. Annual results, case comparisons and checks follow. The result print area contains the cards, charts and annual table and scales to one page **wide**. Depending on the number of rows it may use more than one page vertically.

## Formatting

Use Arial for all English text and numbers. The usual body size is 10 pt. Preserve the workbook's date, percentage and multiple formats. English multiples use `x`. Amount captions use the currency code and scaling chosen in the specification. Negative amounts use red parentheses. Input switches use explicit 0 and 1.

| Purpose | Format |
|---|---|
| Main sections, active case, action buttons and primary chart series | Orange `#FF6600`; white type on solid section banners. |
| Actuals source banner | Charcoal `#595959` and white type. |
| Title bands and table headers | Silver `#C0C0C0`. |
| Editable assumptions | Yellow fill `#FFFF00` and blue type `#0000FF`. |
| Formulas and links | Black on unfilled cells. |
| Warnings and negative amounts | Red `#FF0000`. |
| Tab grouping | Light orange `#FFB380` for detail, gray `#A6A6A6` for controls. |

Use explicit colors on chart series. Revenue increases and the active DSCR case are orange. Revenue decreases and the dashed 1.0x DSCR benchmark are red. In the monthly operating chart, revenue is orange, EBITDA gray and operating profit black. The liquidity chart uses orange for cash, charcoal for debt and a dashed red line for minimum cash. Consult the embedded style guide before extending the model.

## Formula and control conventions

Actual columns link to source sheets. Forecast columns use a consistent monthly formula and designated input cells. Keep driver assumptions out of hard-coded formulas. Avoid volatile indirect references, array formulas, external workbook formula links and circular references. Where one company model is combined with another, the group file stores snapshots and should be rebuilt after the entities change.

Cases 1, 2 and 3 are Base, Up and Down. Additional sensitivity cases and the free-input case are available in company workbooks. Choose a case on **Sensitivity**. **Refresh scenarios** recalculates and stores comparisons. The workbook can still show old stored comparisons after a user changes assumptions. **Update baselines** resets the approved reference series used by checks and should be run only when the revised plan is approved.

Checks cover source ties, monthly balance, cash-flow linkage, financing, minimum cash, facility limits, principal and spreadsheet errors as applicable. A failed input check appears in the Results verification count. The standalone verifier also checks engine-generated English labels, fonts and colors, while retaining names and descriptions supplied by the user.

For an approved industry extension, place the calculation on a detail sheet using the same conventions. Route its output through the registered adjustment for the target line and register its metadata so the model map can display the connection. [Specification](spec_schema.md) · [Terminology](glossary.md)
