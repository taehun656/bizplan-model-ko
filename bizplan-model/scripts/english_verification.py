"""Stable financial verification bindings for English workbooks and their native Excel audit."""
from collections import defaultdict
from common import source_amount_tolerance

from openpyxl.utils.cell import absolute_coordinate, get_column_letter


def add_english_verify_names(model):
    """Record calculation addresses before translating the visible model. No caption lookups."""
    if model.spec.get("language", "ko") != "en":
        return
    from dashboard import ANNUAL, FIRST_METRIC
    first, end = model.col(0), model.col(len(model.months) - 1)

    def series(key, sheet, row):
        model.named("Audit_" + key, sheet, f"${first}${row}:${end}${row}")

    for key in ("revenue", "cogs", "sga", "dep", "op", "tax", "pretax"):
        series(key, "IS", model.is_rows[key])
    series("month_axis", "IS", 5)
    if model.activity_lines:
        series("revenue_driver", "운영수입", 8)
        series("cost_driver", "운영비용", 10)
    for key, row in (("cash", 8), ("receivables", 20), ("inventory", 21), ("payables", 22)):
        series(key, "CF", row)
    for key, row in (("revolver_new", 18), ("revolver_existing", 21)):
        series(key, "재원조달", row)
    for key, row in (("min_cash", 12), ("revolver_limit", 13)):
        address = model.scalar_input_cells["금융조건", row]
        model.named("Audit_" + key, "전제사항", absolute_coordinate(address))
    if model.bs:
        series("assets", "BS", 8)
        series("liabilities_equity", "BS", 11)
    for row in sorted(model.monthly_rows["재원조달"]):
        if row >= 44 and (row - 44) % 7 == 0:
            series(f"balloon_{(row - 44) // 7 + 1}", "재원조달", row)
    dscr_row = FIRST_METRIC + next(i for i, (_, key) in enumerate(ANNUAL) if key == "dscr")
    latest = get_column_letter(3 + 2 * (len(model.years) - 1))
    model.named("Audit_dscr", "민감도및결과", absolute_coordinate(f"{latest}{dscr_row}"))
    if model.spec["tax"].get("regime", "kr") == "kr":
        for era in (2023, 2026):
            for kind in ("national", "local"):
                for entity in ("general", "small"):
                    ref = model.tax_refs["rate", kind, era, entity, 0]
                    sheet, addr = ref.rsplit("!", 1)
                    row = int(addr.replace("$", "")[1:])
                    model.named(f"Audit_kr_{era}_{kind}_{entity}", sheet.strip("'"),
                                f"$K${row}:$N${row}")


METRICS = {"revenue": "Revenue", "cogs": "Cost of sales", "sga": "SG&A",
           "dep": "Depreciation and amortization", "op": "Operating profit"}


def assess_continuity(months, cutoff, series):
    from verify_model import numeric_at, shift_year
    actual = [i for i, month in enumerate(months) if month <= cutoff]
    forecast = [i for i, month in enumerate(months) if month > cutoff]
    if not actual or not forecast:
        return ["Insufficient actual and forecast months for a continuity comparison."]
    warnings = []
    window = min(len(actual), len(forecast), 12)
    indices = {month: i for i, month in enumerate(months)}

    def compare(label, period, head, trail):
        if not head or not trail or any(v is None for v in head + trail):
            warnings.append(f"{label} — {period}: incomplete comparison periods.")
            return
        a, b = sum(head), sum(trail)
        if abs(b) < 1e-9:
            if abs(a) >= 1e-9:
                warnings.append(f"{label} — {period}: prior total zero, forecast {a:,.4g}.")
        elif abs(a / b - 1) > .25:
            warnings.append(f"{label} — {period}: forecast {a:,.4g}, prior {b:,.4g}, "
                            f"change {(a / b - 1):+.1%}.")

    for key, label in METRICS.items():
        vals = series[key]
        compare(label, f"first {window} months", [numeric_at(vals, i) for i in forecast[:window]],
                [numeric_at(vals, i) for i in actual[-window:]])
        pairs = [(numeric_at(vals, i), numeric_at(vals, indices.get(shift_year(months[i], -1))))
                 for i in forecast[:3]]
        pairs = [(a,b) for a,b in pairs if a is not None and b is not None]
        compare(label, "first forecast months against prior year", [a for a,b in pairs], [b for a,b in pairs])
    return warnings


def audit_financials(book, meta, folder, result):
    from verify_model import TAX_RATES, flat, months_of, month_text, num, read_csv
    info = meta["info"]
    months = months_of(info["first_month"], info["plan_end"])
    cutoff, unit = info["last_actual"], float(info["unit"])
    currency = info.get("currency", "KRW")

    def named(key):
        return book.Names("Audit_" + key).RefersToRange

    def values(key):
        vals = flat(named(key).Value2)
        if len(vals) != len(months):
            raise ValueError(f"Audit_{key}: expected {len(months)} months, found {len(vals)}")
        return vals

    if len(months) != int(info["last_month_col"]) - int(info["first_month_col"]) + 1:
        result.failures.append("Metadata month count does not match the worksheet timeline.")
    statements = {key: values(key) for key in METRICS}
    periods = values("month_axis")
    history = defaultdict(lambda: defaultdict(float))
    from input_sections import canonical_section
    keys = {"매출":"revenue", "매출원가":"cogs", "판관비":"sga"}
    for row in read_csv(folder / "is_monthly.csv"):
        section = canonical_section(row["section"])
        group = keys.get(section, section)
        history[row["month"]][group] += num(row["amount"])
    checks = defaultdict(int)
    fail_counts = defaultdict(int)

    threshold = source_amount_tolerance(currency)

    def check(label, month, observed, expected):
        checks[label] += 1
        if observed is None or abs(observed - expected) > threshold:
            fail_counts[label] += 1
            if fail_counts[label] <= 6:
                result.failures.append(f"{month} {label}: {observed} vs {expected} {currency}.")

    for i, month in enumerate(months):
        if month_text(periods[i]) != month:
            result.failures.append(f"Income statement timeline mismatch: expected {month}.")
        if month <= cutoff:
            src = history[month]
            for key, expected in (("revenue",src["revenue"]),
                                  ("op",src["revenue"]-src["cogs"]-src["sga"])):
                actual = statements[key][i]
                check(METRICS[key], month, None if actual is None else float(actual)*unit, expected)
    if any(row.get("sheet") == "BS" for row in meta["sheets"]):
        # An enabled balance sheet must have both bindings; a missing one is a verification failure.
        assets, claims = values("assets"), values("liabilities_equity")
        for month, a, b in zip(months,assets,claims):
            if a is not None or b is not None:
                check("Balance sheet totals",month,(a or 0)*unit,(b or 0)*unit)
    else:
        result.tie_lines.append("- Balance sheet disabled.")
    floor, limit = named("min_cash").Value2, named("revolver_limit").Value2
    cash, extra, used = (values(key) for key in ("cash","revolver_new","revolver_existing"))
    for i, month in enumerate(months):
        if month <= cutoff:
            continue
        check("Minimum cash",month,None if cash[i] is None else min(cash[i]-floor,0)*unit,0.)
        check("Revolving credit limit",month,max((extra[i] or 0)+(used[i] or 0)-limit,0)*unit,0.)
    for label,n in checks.items():
        result.tie_lines.append(f"- {label}: {n-fail_counts[label]}/{n} monthly checks passed.")
    result.continuity = assess_continuity(months, cutoff, statements)
    result.tax_lines = []
    regime = info.get("tax_regime", info.get("regime", "kr"))
    if regime == "flat" or "Tax_Regime_Flat" in meta["defined"]:
        from tax_flat_verify import verify_flat_workbook
        errors, notes = verify_flat_workbook(book,meta)
        result.failures.extend(errors)
        result.tax_lines.extend(notes)
    else:
        for era, policy in ((2023,"2025"),(2026,"2026")):
            for kind, code in (("national","corp"),("local","local")):
                for entity in ("general","small"):
                    rates = flat(named(f"kr_{era}_{kind}_{entity}").Value2)
                    expected = TAX_RATES[policy][code+"_"+entity]
                    label = f"Korean {kind} rates, {policy} schedule, {entity}"
                    if tuple(round(x,6) for x in rates) != expected:
                        result.extra_warnings.append(f"{label} differ from the reference schedule.")
                    result.tax_lines.append(f"- {label}: " + ", ".join(f"{x:.1%}" for x in rates))
    tax, pretax = values("tax"), values("pretax")
    result.tax_lines += ["", "| Year | Income tax expense | Profit before tax | Effective rate |",
                         "|---|---:|---:|---:|"]
    for year in sorted({t[:4] for t in months}):
        selected = [i for i,t in enumerate(months) if t[:4] == year]
        amount = sum(tax[i] or 0 for i in selected)
        profit = sum(pretax[i] or 0 for i in selected)
        display = f"{amount/profit:.1%}" if profit>0 else "N/A"
        result.tax_lines.append(f"| {year} | {amount:,.1f} | {profit:,.1f} | {display} |")
    result.balance_lines = []
    last = months.index(cutoff)
    if last + 1 < len(months):
        for key,label in (("receivables","Trade receivables"),("inventory","Inventory"),
                          ("payables","Trade payables")):
            balances = values(key)
            before, after = balances[last:last+2]
            if before is None or after is None:
                result.balance_lines.append(f"- {label}: incomplete closing/opening values.")
                continue
            result.balance_lines.append(f"- {label}: {before:,.4g} at cutoff; {after:,.4g} in the first forecast month.")
            if (abs(before)<1e-9 and abs(after)>=1e-9) or (abs(before)>=1e-9 and abs(after/before-1)>.20):
                result.extra_warnings.append(f"{label} changes materially at the forecast boundary.")
    dscr = named("dscr").Value2
    result.dscr_lines = [f"- {months[-1][:4]} debt service coverage ratio: " +
                         (f"{dscr:.2f}x" if isinstance(dscr,(int,float)) else "N/A")]
    if isinstance(dscr,(int,float)) and dscr < 1:
        result.extra_warnings.append("Debt service coverage below 1.0x.")
        balloon = sum(sum((x or 0) for i,x in enumerate(values(k.removeprefix("Audit_"))) if i>last)
                      for k in meta["defined"] if k.startswith("Audit_balloon_"))
        result.dscr_lines.append(f"- Forecast balloon repayments: {balloon:,.4g} in display units.")
