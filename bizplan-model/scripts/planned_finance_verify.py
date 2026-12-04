"""Independent monthly checks for optional planned draws and cohort depreciation."""
import csv
import json
import math
from collections import defaultdict
from pathlib import Path

from common import source_amount_tolerance
from openpyxl.utils.cell import range_boundaries, get_column_letter


def cohort_schedule(months, costs, life, delay, rate, fiscal_start, convention):
    """Track each purchase's own remaining cost and fiscal opening balance."""
    charges, closing = [0.0] * len(months), [0.0] * len(months)
    for bought, cost in enumerate(costs):
        remaining = fiscal_open = cost
        for index in range(bought, len(months)):
            age = index - bought - delay
            if 0 <= age < life:
                if age == 0 or int(months[index][-2:]) == fiscal_start:
                    fiscal_open = remaining
                basis = fiscal_open if convention else remaining
                charge = remaining if age == life - 1 else min(remaining, basis * rate / 12)
                charges[index] += charge
                remaining -= charge
            closing[index] += remaining
    return charges, closing


def facility_schedule(months, opening, rate, draws, scheduled, maturity, repay, revolving, future_due):
    """Roll the contractual balance in source currency, before automatic financing."""
    for index, month in enumerate(months):
        draw = draws[index]
        principal = min(scheduled[index], opening + draw)
        after_principal = opening + draw - principal
        balloon = after_principal if repay and month == maturity else 0
        ending = after_principal - balloon
        next_year = f"{int(month[:4]) + 1:04d}{month[4:]}"
        current = ending if revolving or (maturity and maturity <= next_year) else min(ending, future_due[index])
        yield opening, principal, balloon, ending, opening * rate / 12, current, draw
        opening = ending


def _rows(directory, filename):
    path = Path(directory) / filename
    if not path.is_file():
        return []
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))


def _months_after(cutoff, end):
    year, month = map(int, cutoff.split("-"))
    months = []
    while (year, month) < tuple(map(int, end.split("-"))):
        year, month = year + (month == 12), month % 12 + 1
        months.append(f"{year:04d}-{month:02d}")
    return months


def _sheet(book, name, en):
    if en:
        from english_locale import SHEETS
        name = SHEETS.get(name, name)
    return book.Worksheets(name)


def _block(sheet, first_row, last_row, first_col, last_col):
    first = f"{get_column_letter(first_col)}{first_row}"
    last = f"{get_column_letter(last_col)}{last_row}"
    values = sheet.Range(f"{first}:{last}").Value2
    if first_row == last_row and first_col == last_col:
        values = ((values,),)
    return {row: values[row - first_row] for row in range(first_row, last_row + 1)}


class Audit:
    def __init__(self, tolerance):
        self.tolerance = tolerance
        self.checked = self.bad = 0
        self.examples = []

    def check(self, label, got, expected, tolerance=None):
        tolerance = self.tolerance if tolerance is None else tolerance
        self.checked += 1
        if isinstance(expected, str):
            ok = got == expected
        else:
            ok = isinstance(got, (int, float)) and math.isfinite(got) and abs(got - expected) <= tolerance
        if not ok:
            self.bad += 1
            if len(self.examples) < 8:
                self.examples.append(f"{label}: actual {got!r}, expected {expected!r}")


def _verify_assets(book, meta, spec, audits, months, first, end, unit, en):
    audit = audits["Depreciation"]
    sheet = _sheet(book, "투자비", en)
    classes = spec.get("investment", {}).get("asset_classes", [])
    expected_ids = {i for i, item in enumerate(classes, 1) if "declining_convention" in item}
    prefix = "Asset_DecliningConvention_"
    ids = {int(key[len(prefix):]) for key in meta["defined"] if key.startswith(prefix)}
    if spec:
        audit.check("asset class switches", str(sorted(ids)), str(sorted(expected_ids)))
    if not ids:
        return
    fy = book.Names("Asset_FYStartMonth").RefersToRange.Value2
    delay = sheet.Range("G26").Value2
    if not fy or int(fy) != fy or not 1 <= fy <= 12 or delay not in (0, 1):
        raise ValueError(f"Invalid fiscal start month or depreciation start switch: {fy}, {delay}")
    if spec:
        audit.check("fiscal start month", fy, spec.get("tax", {}).get("fy_start_month", 1), 0)
        audit.check("depreciation start", delay, int(spec["investment"].get("dep_starts", "next_month") == "next_month"), 0)
    for index in sorted(ids):
        base = 34 + 15 * (index - 1)
        item = classes[index - 1] if index <= len(classes) else {}
        title = item.get("asset_class", f"Asset {index}")
        scalar = _block(sheet, base + 1, base + 3, 7, 7)
        life, rate, convention = (row[0] for row in scalar.values())
        if not life or int(life) != life or life < 1 or not 0 < rate <= 1 or convention not in (0, 1):
            raise ValueError(f"{title}: invalid asset assumptions {life}, {rate}, {convention}")
        values = _block(sheet, base + 4, base + 8, first, end)
        purchases = {p["month"]: p for p in item.get("purchases", [])}
        if item:
            audit.check(title + " life", life, item["life_months"], 0)
            audit.check(title + " rate", rate, item["annual_rate"], 1e-12)
            audit.check(title + " convention", convention, int(item["declining_convention"] == "fiscal_year"), 0)
        costs = []
        for t, month in enumerate(months):
            quantity, price = values[base + 4][t], values[base + 5][t]
            if item:
                plan = purchases.get(month, {})
                audit.check(f"{title} {month} quantity", quantity, plan.get("quantity", 0), 1e-9)
                audit.check(f"{title} {month} unit price", price, plan.get("unit_price", 0))
            costs.append(quantity * price)
        charges, closing = cohort_schedule(months, costs, int(life), int(delay), rate, fy, convention)
        for t, month in enumerate(months):
            for offset, name, expected in ((6, "cost", costs), (7, "depreciation", charges), (8, "closing", closing)):
                audit.check(f"{title} {month} {name}", values[base + offset][t] * unit, expected[t])


def _verify_draws(book, meta, spec, data, audits, months, first, end, unit, en):
    audit = audits["Funding"]
    marker = meta["defined"].get("Facility_PlannedDraws")
    if not marker:
        audit.check("Facility_PlannedDraws", "missing", "present")
        return
    c1, r1, c2, r2 = range_boundaries(marker.rsplit("!", 1)[1].replace("$", ""))
    n = r2 - r1 + 1
    if (c1, c2) != (first, end):
        raise ValueError("Facility_PlannedDraws does not cover the forecast month axis.")
    funding = _sheet(book, "재원조달", en)
    terms = _sheet(book, "금융조건", en)
    actual_debt = _sheet(book, "실적_차입", en)
    cash = _sheet(book, "CF", en)
    terms_table = _block(terms, 28, 27 + n, 2, 9)
    source = _block(actual_debt, 12, 11 + 3 * n, first - 1, end)
    values = _block(funding, 8, 41 + 7 * n, first, end)
    draw_inputs = _block(terms, r1, r2, first, end)
    cf = _block(cash, 8, 76, first - 1, end)
    # The financing sheet's scalar inputs move to Assumptions during layout.
    assumptions = _sheet(book, "전제사항", en)
    prefixes = (
        (12, "최소 보유현금", "Minimum cash"),
        (13, "한도대출 총 한도", "Total credit line limit"),
        (15, "신규 조달 연이율", "Annual interest rate on new funding"),
        (16, "추가 한도 사용 연이율", "Annual interest rate on additional credit line draws"),
        (22, "추가 조달 스위치", "Enable additional funding"),
        (23, "만기 처리 (0 상환", "Debt maturity treatment"),
    )
    scalars = {}
    for row, ko, english in prefixes:
        prefix = english if en else ko
        entry = next(e for e in meta["inputs"] if e["sheet"] == assumptions.Name and e["label"].startswith(prefix))
        value = assumptions.Range(entry["cell"]).Value2
        scalars[row] = value * unit if row in (12, 13) else value
    finance = spec.get("financing", {})
    sources = {row["facility"]: row for row in _rows(data, "debt.csv")}
    for row in finance.get("facilities", []):
        sources[row["facility"]] = {**sources.get(row["facility"], {}), **row}
    schedule_rows = {(row["facility"], row["month"]): row for row in finance.get("schedule", [])}
    for row in _rows(data, "debt_schedule.csv"):
        schedule_rows[row["facility"], row["month"]] = row
    schedule = defaultdict(lambda: defaultdict(float))
    for row in schedule_rows.values():
        schedule[row["facility"]][row["month"]] += float(str(row["principal"]).replace(",", ""))
    if spec:
        audit.check("facility count", n, len(sources), 0)
    aggregate = [defaultdict(float) for month in months]
    for i in range(n):
        key, _, kind, _, maturity, rate, _, override = terms_table[28 + i]
        contract = sources.get(key, {})
        if spec:
            audit.check("facility identity", str(key), list(sources)[i] if i < len(sources) else "<missing>")
        src, base = 12 + 3 * i, 42 + 7 * i
        opening = source[src][0]
        # Months after maturity lie outside the editable range and are blank.
        draws = [0 if value is None and maturity and month > maturity else value
                 for month, value in zip(months, draw_inputs[r1 + i])]
        if contract:
            audit.check(f"{key} opening", opening, float(contract.get("balance", 0)))
            audit.check(f"{key} type", kind, contract["type"])
            audit.check(f"{key} maturity", maturity, str(contract["maturity"])[:7])
            audit.check(f"{key} rate", rate, float(contract.get("rate", 0)), 1e-12)
        if spec and contract:
            audit.check(f"{key} maturity override", override, {None: -1, "repay": 0, "rollover": 1}[contract.get("at_maturity")], 0)
            for t, month in enumerate(months):
                audit.check(f"{key} {month} planned draw", draws[t], contract.get("draws", {}).get(month, 0))
        has_schedule = key in schedule or bool(spec)
        scheduled = [schedule[key][month] for month in months] if has_schedule else source[src + 1][1:]
        if has_schedule:
            future_due = [sum(v for m, v in schedule[key].items() if month < m <= f"{int(month[:4]) + 1}{month[4:]}") for month in months]
        else:
            future_due = source[src + 2][1:]
        repay = (scalars[23] if override == -1 else override) == 0
        revolving = kind == "revolver"
        results = facility_schedule(months, opening, rate, draws, scheduled, maturity, repay, revolving, future_due)
        for t, amounts in enumerate(results):
            for offset, name in enumerate(("opening", "principal", "balloon", "ending", "interest", "current", "draw")):
                audit.check(f"{key} {months[t]} {name}", values[base + offset][t] * unit, amounts[offset])
                aggregate[t][name] += amounts[offset]
            if revolving:
                aggregate[t]["revolver"] += amounts[3]
    min_cash, limit = scalars[12], scalars[13]
    new_rate, rev_rate = scalars[15], scalars[16]
    enabled = scalars[22] == 1
    previous_cash = cf[8][0] * unit
    auto_rev = new_debt = 0.0
    bs_name = "Balance sheet detail" if en else "BS명세"
    bs = _block(book.Worksheets(bs_name), 15, 17, first, end) if any(row.get("sheet") == bs_name for row in meta["sheets"]) else None
    funding_name = funding.Name
    for t, month in enumerate(months):
        totals, j = aggregate[t], t + 1
        contractual_paid = totals["principal"] + totals["balloon"]
        other_financing = sum((cf[r][j] or 0) for r in (73, 74, 76)) * unit
        pre_auto = previous_cash + (cf[13][j] + cf[14][j]) * unit + totals["draw"] - contractual_paid + other_financing
        shortfall = max(0, min_cash - pre_auto)
        rev_draw = min(shortfall, max(0, limit - totals["revolver"] - auto_rev)) if enabled else 0
        rev_paid = min(auto_rev, max(0, pre_auto - min_cash))
        fresh = shortfall - rev_draw if enabled else 0
        interest = totals["interest"] + (auto_rev * rev_rate + new_debt * new_rate) / 12
        auto_rev += rev_draw - rev_paid
        new_debt += fresh
        debt = totals["ending"] + auto_rev + new_debt
        current = totals["current"] + auto_rev + new_debt
        financing_flow = totals["draw"] - contractual_paid + rev_draw - rev_paid + fresh + other_financing
        audit.check(f"{month} CF opening cash", cf[12][j] * unit, previous_cash)
        audit.check(f"{month} CF financing", cf[15][j] * unit, financing_flow)
        previous_cash = pre_auto + rev_draw - rev_paid + fresh
        audit.check(f"{month} CF closing cash", cf[8][j] * unit, previous_cash)
        for row, expected in ((8, debt), (9, new_debt), (11, contractual_paid), (12, totals["ending"]),
                              (13, interest), (14, pre_auto), (15, shortfall), (16, rev_draw), (17, rev_paid),
                              (18, auto_rev), (19, fresh), (20, totals["draw"]), (21, totals["revolver"]), (24, current)):
            audit.check(f"{month} {funding_name} row {row}", values[row][t] * unit, expected)
        if bs:
            audit.check(f"{month} BS current debt", bs[15][t] * unit, current)
            audit.check(f"{month} BS noncurrent debt", bs[17][t] * unit, debt - current)


def feature_case_check(book, meta, data, spec_path, result):
    spec = {}
    if spec_path and Path(spec_path).is_file():
        spec = json.loads(Path(spec_path).read_text(encoding="utf-8-sig"))
    has_draws = ("Facility_PlannedDraws" in meta["defined"] or
                 any("draws" in f for f in spec.get("financing", {}).get("facilities", [])))
    has_assets = (any(name.startswith("Asset_DecliningConvention_") for name in meta["defined"]) or
                  any("declining_convention" in a for a in spec.get("investment", {}).get("asset_classes", [])))
    if not has_draws and not has_assets:
        return None
    info = meta["info"]
    months = _months_after(info["last_actual"], info["plan_end"])
    end = int(info["last_month_col"])
    first = end - len(months) + 1
    args = months, first, end, float(info["unit"]), info.get("language") == "en"
    tolerance = source_amount_tolerance(info.get("currency", "KRW"))

    def check(case):
        audits = {}
        if has_draws:
            audits["Funding"] = Audit(tolerance)
            _verify_draws(book, meta, spec, data, audits, *args)
        if has_assets:
            audits["Depreciation"] = Audit(tolerance)
            _verify_assets(book, meta, spec, audits, *args)
        for title, audit in audits.items():
            summary = f"{title} independent check, case {case:g}: {audit.checked} cells, {audit.bad} mismatches"
            result.notes.append(summary)
            if audit.bad:
                result.failures.append(summary + ". " + " | ".join(audit.examples))
    return check
