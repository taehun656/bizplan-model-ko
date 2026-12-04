"""Render the standard verification sections in English, using actual audit results."""
def render_english(path, data, meta, formula, failures, notes, warnings, continuity,
                   case_text, tax_lines, balance_lines, dscr_report):
    all_warnings = [*(continuity or ()), *formula.get("extra_warnings", ()), *(warnings or ())]
    lines = ["# Model verification", "", f"Workbook: {path.name}", f"Source data: {data.name}", "",
             "Result: " + ("FAIL" if failures else "PASS"),
             f"{len(failures)} failures, {len(all_warnings)} warnings."]
    lines += [f"- {w}" for w in all_warnings]
    lines += ["", "## Registered workbook checks", "", *["- "+n for n in notes],
              "", "## Formulas, external links and Excel errors", ""]
    for key, label in (("offset","OFFSET"), ("indirect","INDIRECT"), ("array","Array formulas"),
                       ("external","External references"), ("ref","Broken references")):
        hits = formula["forbidden"][key]
        lines.append(f"- {label}: {len(hits)}" + (" ("+", ".join(hits[:8])+")" if hits else ""))
    for title, rows, empty in (
        ("Historical and forecast reconciliations", formula.get("tie_lines"), "No comparison available."),
        ("Forecast continuity", continuity, "No change above the 25% reporting threshold." if formula.get("tie_lines") else "Not verified."),
        ("Income tax", tax_lines, "No tax periods available."),
        ("Working-capital balances", balance_lines, "No forecast months available."),
        ("Debt service coverage", dscr_report, "Not available."),
        ("Scenario snapshots", [case_text], "No scenario snapshots available.")):
        lines += ["", "## "+title, "", *(rows or ["- "+empty])]
    checks_sheet = next((c.get("sheet") for c in meta.get("checks",())), "Checks")
    stored = formula.get("constants", [])
    counts = {"Test reference values":0, "Calendar years":0, "Scenario numbers":0}
    other = []
    for sheet, addr, number in stored:
        if sheet == checks_sheet:
            counts["Test reference values"] += 1
        elif number == int(number) and 1990 <= number <= 2100:
            counts["Calendar years"] += 1
        elif sheet == "Sensitivity" and number == int(number) and 1 <= number <= 30:
            counts["Scenario numbers"] += 1
        else:
            other.append((sheet,addr,number))
    lines += ["", "## Numeric constants outside registered inputs", ""]
    lines += [f"- {label}: {count}" for label,count in counts.items()]
    lines.append(f"- Other constants: {len(other)}")
    lines.extend(f"  - {s}!{a} = {n}" for s,a,n in other[:40])
    if len(other)>40:
        lines.append(f"  - {len(other)-40} further locations omitted.")
    lines += ["", "## Inputs without a formula reference", ""]
    lines += [f"- {w}" for w in warnings[:30]] if warnings else ["- None."]
    audit = formula.get("english_package", {})
    lines += ["", "## English workbook content", "",
              f"- Generated Hangul characters in workbook XML, controls, charts and VBA: {audit.get('characters', 0)}."]
    if failures:
        lines += ["", "## Failures", "", *[f"- {f}" for f in failures]]
    return "\n".join(lines)+"\n"
