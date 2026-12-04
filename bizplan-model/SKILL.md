---
name: bizplan-model
description: Build or update a monthly business plan model, budget model, financial forecast workbook, or multi-year forecast in Excel from financial statements, journals, debt and operating data. Use for scenarios, cash shortfalls, DSCR, actuals roll-forwards, model maps and combined plans. Korean requests include “사업계획 모델”, “내년 사업계획”, “예산 모델”, “재무모델 만들어 줘”, “3개년 추정”, “실적 월 갱신”, and “사업계획 합산”. Use for a linked financial model rather than a standalone arithmetic question or a single chart.
compatibility: Windows, Microsoft Excel desktop, Python 3.10+, pywin32 and openpyxl. English models also use lxml for workbook rendering and oletools for complete VBA source verification. The scripts run locally without a network connection.
---

# Business plan financial model

Work in the user's language. For a Korean request, read `references/ko/` and set `language: "ko"`. For other requests, read `references/en/` and set `language: "en"`. Honor an explicit request for the workbook language. An existing specification without `language` retains its Korean output. Keep company names, account names, facility IDs, job titles and source notes exactly as supplied. Confirm the reporting currency, display unit and tax regime separately from the workbook language.

Deliver the macro-enabled workbook, its offline HTML model map and a short management summary in `Output/`. For example, an English engagement produces `<Company>_BP<Year>_Model.xlsm`, `<Company>_BP<Year>_Model_Map.html` and `00_Results_Summary.md`. Use `00_결과요약.md` for a Korean summary.

## Responsibilities

You interpret the evidence and design the forecast. The builder assembles the linked Excel formulas from the specification. Use the supplied scripts for the workbook and its map. Saving a model with openpyxl can discard or alter Excel objects and macros.

Ask for an unknown input, derive it from identifiable actuals with a stated basis, or list it as an outstanding question. Explain choices to the financial owner in terms of customers, volume, pricing, cost behavior, funding and tax. Reserve implementation terms and file formats for people who will work on the implementation. Keep the data on the approved computer. Do not send source data to web search or external services.

## Plan logic and wording

These three rules apply to every model. The detail and a handover checklist are in the language-specific `plan_narrative.md`. Read it before designing the forecast and again before writing notes and the summary.

1. **One strong line of reasoning.** Design the model around a central argument that a reader can follow from revenue through cost, investment, debt and cash: which revenue stream changes, which driver moves it, which actuals support that driver, and what happens if it comes in lower. Split the revenue change by stream so the parts sum to the total. Show committed revenue separately from revenue filled by estimate.
2. **Short, direct explanations.** Text in `basis`, sheet notes and the summary states the result, its size, the cause and the evidence, in that order and without preamble. Anyone reading it should be able to say which revenue grew in this plan and why. Leave out work history, version tags, internal codes, hedging and repetition.
3. **Familiar terms.** Use the standard vocabulary of finance, accounting and corporate planning for financial items, and the everyday words of the business for operations. Replace names invented during modeling with plain descriptions. Give each item one name and use it on every sheet.

## Workflow

The two decision points are receipt of the source files and approval of the forecast design. Carry out the remaining steps together. If `company_profile.md` exists in the working directory, read it first. Its approved mappings, reporting conventions and assumptions take precedence over starting defaults.

### 1. Check the environment and collect source files

Run `python scripts/check_env.py`, with `--language en` for an English session. If something required is missing, identify the install requirement. An existing `Work/model_spec.json` means this is a revision. Use the revision workflow below.

Create `Input/`, `Work/` and `Output/` in the user's working directory. Consult the language-specific `intake_checklist.md`. Tell the user which documents are essential, which improve the forecast and what can still be produced if an optional source is unavailable. Ask for the planning horizon, last closed month, management targets and any customary reporting format. Users often supply every actual for the two years before the plan. Accept all of it and follow "When several full years of actuals arrive" in `intake_checklist.md`. **Wait for the user to confirm the files are available.**

### 2. Inspect and reconcile

Run `python scripts/inventory_inputs.py Input --out Work/inventory.md` and read the inventory. For English output include `--language en`. Open the underlying files. Check units, signs, merged headings, hidden rows, subtotals, fiscal year-to-date figures and posting dates.

Using `normalize_guide.md`, put standard CSV files in `Work/normalized/`. Reconcile monthly revenue, operating profit, net income, assets and cutoff debt to the source. Record differences, accounts and adjustments in `Work/normalized/_reconcile.md`. Resolve unexplained differences before modeling. Request missing essential data. For recommended data, explain the substitute assumption and its effect.

### 3. Design the plan and confirm with management

Run `python scripts/profile_history.py --data Work/normalized --out Work/profile.md`. For an English first build, add `--language en --currency USD`, replacing USD with the source currency. Once a specification exists, supply `--spec Work/model_spec.json` to use its language, currency, operating metrics and unit-cost assumptions. With two or more years of actuals, start from the year-by-year comparison in the profile. Read the appropriate `driver_guide.md`, `plan_narrative.md` and `spec_schema.md`. Write `Work/model_spec.json`. For each material assumption, document the source, observation period and method in `basis`.

Open the design with the central argument from `plan_narrative.md`, completed with figures, and the agreed names for revenue streams and main drivers. Then give the user a compact table of revenue drivers, fixed and variable costs, baseline amounts and the decisions required. Confirm all of the following that apply.

- Minimum cash, total revolver limit **including amounts already drawn**, facility-by-facility maturity treatment, payroll increases, capex and the meaning of Base, Up and Down.
- Contract renewal probability and term for contracts expiring during the plan. Carry expected renewals through the driver instead of duplicating contracts.
- The sales and cost lines used to derive receivable, inventory and payable days. Check recurring investment, non-operating income and assets reaching the end of their useful lives against actuals.
- For a `flat` tax plan, get the approved rate, fiscal year start, loss balance and annual use limit, payment lag, and any quarterly advance policy. An English flat-rate model requires an explicit rate, including an explicit zero if appropriate.
- For a Korean corporate tax plan, confirm entity classification, fiscal year, loss vintages, recurring tax adjustments, local income tax, payments through cutoff and prior filing. For credits, obtain the opening statement date, carryforward by originating year and type, expected new credits, minimum-tax applicability and rural special tax status separately for each type. Confirm the post-SME transition rate where relevant. Use `references/en/tax_kr_summary.md` or `references/ko/tax_rules_kr.md`.
- The parts of the design where the evidence is weak and how the forecast would change under another assumption.

**Confirm the design with the financial owner.** Incorporate corrections. If the user delegates judgment, proceed from historical evidence and disclose unresolved assumptions in the summary. An explicit rate is still required for flat tax.

### 4. Build and verify

Run the commands from the user's project folder. Replace `scripts/` in these examples with the absolute path to this skill's scripts directory if it is installed elsewhere.

~~~console
python scripts/build_model.py --spec Work/model_spec.json --data Work/normalized --out Output/Example_BP2027_Model.xlsm
python scripts/verify_model.py Output/Example_BP2027_Model.xlsm --data Work/normalized --spec Work/model_spec.json --out Work/verify_report.md
python scripts/make_model_map.py Output/Example_BP2027_Model.xlsm --out Output/Example_BP2027_Model_Map.html
~~~

Read `build_log.md` next to the workbook, even after a successful build. The builder retains the previous output as `.prev`. If the build fails, read the log, correct the specification or normalized data, and retry. For a transient execution error, retry once after checking the cause. Generate the map and verify only the successfully built current file. Use the documented extension mechanism for necessary company-specific logic.

Supply `--spec` to verification so an older workbook can be identified after a design change. Review all failures and warnings. Correct the causes and rebuild. Keep the checks in place and report any failure you cannot resolve. In addition to automated checks, review forecast revenue, margins and cash against history. Explain any abrupt movement from the last actual month to the first forecast month. The scripts use their own hidden Excel instance. Leave the user's open workbooks and Excel process alone.

### 5. Write the summary and hand over the model

Open the summary with the central argument: the revenue change, the stream and driver behind it, the supporting actuals and the downside case. Run the handover checklist in `plan_narrative.md`. Include the output list and the last full actual year, current-year estimate if cutoff is midyear, and plan year in a table. Show revenue, EBITDA, operating profit, income tax, net income, ending debt and ending cash across scenarios. For a Korean credit model, include credits used and the closing carryforward. Report the timing and amount of cash shortfalls, revolver use, new funding required and DSCR. Give the evidence for the major assumptions, outstanding questions in priority order and what was verified or remains unverified.

Give the user the main figures, the most material risk, open decisions and the file locations. Show how to choose the case on **Sensitivity** and change yellow input cells on **Assumptions**. **Refresh scenarios** recalculates stored comparisons after a change. **Update baselines** replaces the check baselines and should be used once the revised plan has been approved. For a group view, use `scripts/combine_models.py` and the applicable `combine_guide.md`. Keep the company files alongside the combined snapshot.

## Revisions and company conventions

For a new actual month, changed assumption or new account, update `Work/normalized/` and `Work/model_spec.json`, then rebuild, verify and regenerate the map and summary. Archive the prior version in `Output/_archive/` and increment the version. A single `.prev` file holds only the most recent prior output. If the user made edits directly in Excel, identify what a rebuild would overwrite and obtain their confirmation before proceeding.

At the end of the first engagement, ask whether to save the approved conventions in `company_profile.md`. Use the language-specific `company_profile_template.md`. Store reusable mappings, assumptions and reporting preferences in the company workspace. Keep private source material out of the skill itself.

## References

The English and Korean folders both contain `intake_checklist.md`, `normalize_guide.md`, `driver_guide.md`, `spec_schema.md`, `format_rules.md`, `plan_narrative.md`, `combine_guide.md` and `company_profile_template.md`. English tax references are [Flat-rate tax](references/en/tax_flat.md) and [Korean corporate tax](references/en/tax_kr_summary.md). The detailed Korean implementation basis is [Korean tax rules](references/ko/tax_rules_kr.md). Use the [English glossary](references/en/glossary.md) for consistent financial terminology.

