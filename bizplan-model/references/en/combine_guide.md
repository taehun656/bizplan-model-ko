# Combine company plans

Use a combined workbook to view two or more separately built plans together. Keep the original entity files. Each company calculates its own tax, debt service, drawdowns and new funding requirement. Surplus cash in one entity does not automatically fund the other.

~~~console
python scripts/combine_models.py --models Output/CompanyA.xlsm Output/CompanyB.xlsm --name "Group operating plan" --language en --out Output/Group_Plan.xlsm --log Work/combine_log.md
python scripts/verify_model.py Output/Group_Plan.xlsm --sources Output/CompanyA.xlsm Output/CompanyB.xlsm --out Work/combine_verify.md
python scripts/make_model_map.py Output/Group_Plan.xlsm --out Output/Group_Plan_Map.html
~~~

Append additional paths to `--models` and `--sources` for more companies. The output language follows the first source unless overridden. Source languages may differ. Use the same currency, display unit, cutoff month, case numbers and case names for every source. No automatic exchange-rate translation occurs. For different model horizons, `--align intersect` uses months that exist in every source. Use distinct entity models and company identities. A combined workbook is not an eligible input.

## Intercompany eliminations

Pass `--eliminations Work/eliminations.csv` for adjustments supported by both sides of the transaction. Amounts are in the **common display unit**, unlike the normalization files. For a USD-thousands model, 12.5 means USD 12,500. Positive entries are subtracted, negative entries added. Rows with the same period and line are summed. The same eliminations apply to all cases.

~~~csv
month,statement,line,amount,description
2027-03,IS,revenue,12.5,Internal engineering fees
2027-03,IS,cogs,12.5,Matching engineering cost
~~~

| Statement | Supported line keys | Effect |
|---|---|---|
| IS | `revenue`, `cogs`, `sga`, `non_operating_income`, `non_operating_expense`, `interest_expense`, `depreciation` | Gross profit, operating profit, pretax profit, net income and EBITDA follow the applicable signs. An interest elimination also adjusts non-operating expense. Depreciation is an EBITDA addback. Specify any matching operating expense removal separately. |
| BS | `current_assets`, `non_current_assets`, `current_liabilities`, `non_current_liabilities`, `equity` | Eliminate month-end balances and verify assets equal liabilities plus equity after the entries. |
| BS | `ending_cash`, `current_debt`, `non_current_debt` | Cash also adjusts ending cash in the CF and current assets. Debt also adjusts the applicable liabilities and ending funding balance. |

Use monthly transaction flows for IS and month-end balances for BS. Avoid entering a balance twice through a detail line and its subtotal. Income tax remains the sum of company amounts. If one entity lacks a balance sheet, the group omits the balance sheet, but supported cash and debt adjustments can still affect the funding summary.

## Read and refresh

Select a case on **Sensitivity**. Expand the outlines in IS, BS, CF or Funding to see each entity. Supporting sheets record the source workbook, last build or read time and case-specific monthly values. The contribution table uses the last displayed year. P&L figures are period totals, cash and debt are ending balances. Missing material source values can leave the combined amount blank. With no debt service, DSCR is blank. Combined DSCR uses aggregate operating cash flow divided by aggregate principal and interest. Individual entity DSCR uses its own cash available for debt service.

After any source model or eliminations file changes, build a new combined workbook. Verify with `--sources` to compare the snapshot against the current originals and detect a stale output. The source workbooks are opened read-only in a separate Excel instance. The combined output retains its prior version in `.xlsm.prev`.

This is a planning aggregation. It does not calculate equity-method adjustments, non-controlling interests, unrealized profit or group tax relief. The user identifies and documents intercompany eliminations. A single-company license and the rights to each company output are described in the [terms](../../LICENSE.md).
