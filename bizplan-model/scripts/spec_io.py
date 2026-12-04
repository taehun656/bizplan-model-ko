"""Validate the bundled business-plan format and load normalized local CSVs."""
from __future__ import annotations

from calendar import monthrange
from collections import defaultdict
import copy
import csv
from datetime import date
from decimal import Decimal
from graphlib import CycleError, TopologicalSorter
import json
import math
from pathlib import Path
import re
import sys
import unicodedata
import warnings


from input_language import display_section, english, legacy_diagnostics, reporting, input_text
from input_sections import SECTION_CODES, canonical_section, canonical_spec_sections
from tax_policy import normalize_tax, shift_month, warn_zero_tax_payable


SCHEMA_PATH = Path(__file__).resolve().parents[1] / "assets" / "spec.schema.json"
OPERATING = ("매출", "매출원가", "판관비")
IS_SECTIONS = (*OPERATING, "영업외수익", "영업외비용", "법인세")
BS_SECTIONS = ("유동자산", "비유동자산", "유동부채", "비유동부채", "자본")
HEADERS = {
    "is_monthly": ("month", "account", "section", "amount"),
    "bs_monthly": ("month", "account", "section", "amount"),
    "debt": ("facility", "lender", "type", "balance", "rate", "maturity", "note"),
    "debt_schedule": ("facility", "month", "principal"),
    "journal": ("date", "account", "counterparty", "debit", "credit", "memo"),
    "revenue_items": ("item", "line", "start", "end", "amount", "probability", "note"),
    "headcount": ("role", "count", "monthly_cost", "start", "end"),
    "fixed_assets": ("asset_class", "cost", "accumulated_dep", "method", "rate_or_life"),
    "sales_volume": ("month", "line", "quantity", "price"),
    "metrics_monthly": ("month", "metric", "line", "value"),
}
OPTIONAL_HEADERS = {"debt": {"at_maturity"}, "headcount": {"raise_from"}, "sales_volume": {"activity"}}
UNIQUE_KEYS = {
    "is_monthly": ("month", "section", "account"),
    "bs_monthly": ("month", "section", "account"),
    "debt": ("facility",),
    "debt_schedule": ("facility", "month"),
    "revenue_items": ("line", "item"),
    "headcount": ("role", "start", "end"),
    "sales_volume": ("line", "month"),
    "metrics_monthly": ("metric", "line", "month"),
}
INTEGER_COLUMNS = {
    "amount", "balance", "principal", "debit", "credit", "monthly_cost",
    "cost", "accumulated_dep",
}
MONTH_PATTERN = r"(?!0000)[0-9]{4}-(?:0[1-9]|1[0-2])"


def fail(location, message):
    raise ValueError(f"{location}: {message}")


def read_json(path):
    def unique_object(pairs):
        result = {}
        for key, value in pairs:
            if key in result:
                fail(path, input_text('중복 JSON 키 {0}', repr(key)))
            result[key] = value
        return result

    try:
        return json.loads(path.read_text(encoding="utf-8-sig"),
                          object_pairs_hook=unique_object,
                          parse_constant=lambda token: fail(path, input_text('유효하지 않은 숫자 {0}', token)))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise ValueError(f"{path}: {exc}") from exc


def resolve(rule, definitions):
    if "$ref" in rule:
        return definitions[rule["$ref"].removeprefix("#/$defs/")]
    return rule


def validate(value, rule, definitions, location):
    """Apply defaults and the keywords used by our local schema (no network resolver)."""
    rule = resolve(rule, definitions)
    if "anyOf" in rule:
        errors = []
        for branch in rule["anyOf"]:
            try:
                value = validate(copy.deepcopy(value), branch, definitions, location)
                break
            except ValueError as exc:
                errors.append(str(exc))
        else:
            fail(location, input_text('허용 형식과 일치하지 않습니다. ') + " / ".join(errors))
    if "oneOf" in rule:
        # Each branch has a unique constant discriminator, either driver or method.
        if not isinstance(value, dict):
            fail(location, input_text('라인은 JSON 객체여야 합니다'))
        branches = rule["oneOf"]
        discriminator = next(k for k, v in branches[0]["properties"].items() if "const" in v)
        choices = {b["properties"][discriminator]["const"]: b for b in branches}
        selected = value.get(discriminator)
        if not isinstance(selected, str) or selected not in choices:
            fail(f"{location}.{discriminator}", input_text('{0} 중 하나를 지정하세요', ', '.join(choices)))
        return validate(value, choices[selected], definitions, location)

    kind = rule.get("type")
    if kind == "object":
        if not isinstance(value, dict):
            fail(location, input_text('JSON 객체가 필요합니다'))
        if len(value) < rule.get("minProperties", 0):
            fail(location, input_text('하나 이상의 필드를 지정하세요'))
        properties = rule.get("properties", {})
        for key in rule.get("required", []):
            if key not in value:
                fail(location, input_text('필수 필드 {0} 누락', repr(key)))
        for key, child in properties.items():
            resolved = resolve(child, definitions)
            if key not in value and "default" in resolved:
                value[key] = copy.deepcopy(resolved["default"])
        for key, item in value.items():
            if "propertyNames" in rule:
                validate(key, rule["propertyNames"], definitions, f"{location}[{key!r}]")
            child = properties.get(key, rule.get("additionalProperties", True))
            if child is False:
                fail(location, input_text('정의되지 않은 필드 {0}', repr(key)))
            if isinstance(child, dict):
                value[key] = validate(item, child, definitions, f"{location}.{key}")
    elif kind == "array":
        if not isinstance(value, list):
            fail(location, input_text('JSON 배열이 필요합니다'))
        if len(value) < rule.get("minItems", 0) or len(value) > rule.get("maxItems", math.inf):
            fail(location, input_text('항목 수 {0}개가 허용 범위를 벗어났습니다', len(value)))
        for idx, item in enumerate(value):
            value[idx] = validate(item, rule["items"], definitions, f"{location}[{idx}]")
        if rule.get("uniqueItems") and len(set(value)) != len(value):
            fail(location, input_text('중복 항목'))
    elif kind == "string":
        if not isinstance(value, str) or not re.fullmatch(rule.get("pattern", r"[\s\S]*"), value):
            fail(location, input_text('문자열 형식 오류 {0}', repr(value)))
    elif kind == "boolean":
        if type(value) is not bool:
            fail(location, input_text('true 또는 false가 필요합니다'))
    elif kind in ("number", "integer"):
        if type(value) not in (float, int) or abs(value) > sys.float_info.max or not math.isfinite(value):
            fail(location, input_text('유한한 JSON 숫자가 필요합니다'))
        if kind == "integer":
            if int(value) != value:
                fail(location, input_text('정수가 필요합니다'))
            value = int(value)
        if value < rule.get("minimum", -math.inf) or value > rule.get("maximum", math.inf) or value <= rule.get("exclusiveMinimum", -math.inf):
            fail(location, input_text('허용 범위를 벗어난 숫자 {0}', repr(value)))
    if "enum" in rule and value not in rule["enum"]:
        choices = rule['enum']
        if any(choice in SECTION_CODES.values() for choice in choices):
            choices = [choice for choice in choices if (choice in SECTION_CODES.values()) != english()]
        fail(location, input_text('{0} 중 하나를 지정하세요', choices))
    if "const" in rule and value != rule["const"]:
        fail(location, input_text('{0} 값이 필요합니다', repr(rule['const'])))
    return value


def parse_cell(stem, column, raw, where, currency="KRW"):
    raw = raw.strip()
    if not raw and column not in ("note", "memo", "counterparty"):
        fail(where, input_text('빈 필수 값'))
    if column == "maturity" and re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}",raw):
        try:
            date.fromisoformat(raw)
        except ValueError:
            fail(where, input_text('존재하지 않는 만기일 {0}', repr(raw)))
        raw=raw[:7]
    if column in ("month", "maturity", "start", "end", "raise_from"):
        if not re.fullmatch(MONTH_PATTERN, raw):
            fail(where, input_text('YYYY-MM 월 형식 오류 {0}', repr(raw)))
    elif column == "date":
        if not re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", raw):
            fail(where, input_text('YYYY-MM-DD 날짜 형식 오류 {0}', repr(raw)))
        try:
            date.fromisoformat(raw)
        except ValueError:
            fail(where, input_text('존재하지 않는 날짜 {0}', repr(raw)))
    elif column in INTEGER_COLUMNS:
        if re.fullmatch(r"[+-]?[0-9]+", raw):
            value = int(raw)
        elif currency != "KRW" and re.fullmatch(r"[+-]?(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+)", raw):
            value = float(raw)
        else:
            fail(where, input_text('원 단위 금액은 정수로 적으세요 {0}', repr(raw)) if currency == "KRW"
                 else input_text('{0} 단위의 십진수 금액을 입력하세요: {1}', currency, repr(raw)))
        if abs(value) > sys.float_info.max:
            fail(where, input_text('Excel 숫자 범위를 초과했습니다'))
        if value < 0 and not (column == "amount" and stem in ("is_monthly", "bs_monthly")):
            fail(where, input_text('0 이상이어야 합니다'))
        return value
    elif column in ("rate", "probability", "rate_or_life", "count", "quantity", "price", "activity", "value"):
        if not re.fullmatch(r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?", raw):
            fail(where, input_text('십진수 형식 오류 {0}', repr(raw)))
        value = float(raw)
        if not math.isfinite(value) or value < 0 or (column in ("rate", "probability") and value > 1):
            fail(where, input_text('허용 범위를 벗어난 숫자 {0}', repr(raw)))
        return value
    elif column == "at_maturity" and raw not in ("repay", "rollover"):
        fail(where, input_text('at_maturity는 repay 또는 rollover여야 합니다'))
    return canonical_section(raw) if column == "section" else raw


def read_table(path, currency="KRW"):
    stem = path.stem
    columns = HEADERS[stem]
    optional = OPTIONAL_HEADERS.get(stem, set())
    rows = []
    seen = set()
    try:
        with path.open(encoding="utf-8-sig", newline="") as stream:
            reader = csv.reader(stream, strict=True)
            header = next(reader, [])
            names = set(header)
            if len(header) != len(names) or not set(columns) <= names <= set(columns) | optional:
                fail(path, input_text('열 이름을 확인하세요. 필수 {0}, 선택 {1}, 입력 {2}', ','.join(columns), sorted(optional), header))
            for cells in reader:
                where = f"{path.name}:{reader.line_num}"
                if len(cells) != len(header):
                    fail(where, input_text('{0}열 필요, {1}열 입력', len(header), len(cells)))
                row = {key: parse_cell(stem, key, raw, f"{where}.{key}", currency)
                       for key, raw in zip(header, cells) if key not in optional or raw.strip()}
                if "start" in row and row["start"] > row["end"]:
                    fail(where, input_text('start가 end보다 늦습니다'))
                if stem in UNIQUE_KEYS:
                    key = tuple(row[c] for c in UNIQUE_KEYS[stem])
                    if key in seen:
                        if stem in ('is_monthly', 'bs_monthly'):
                            key = (key[0], display_section(key[1]), key[2])
                        fail(where, input_text('중복 행 키 {0}', key))
                    seen.add(key)
                if stem in ("is_monthly", "bs_monthly"):
                    allowed = IS_SECTIONS if stem == "is_monthly" else BS_SECTIONS
                    if row["section"] not in allowed:
                        fail(where, input_text('section은 {0} 중 하나여야 합니다', [key for key, section in SECTION_CODES.items() if section in allowed] if english() else allowed))
                    if stem == "is_monthly" and row["section"] in ("매출원가", "판관비", "영업외비용", "법인세") and row["amount"] < 0:
                        fail(where, input_text('비용은 양수 또는 0으로 적으세요'))
                if stem == "debt" and row["type"] not in ("term", "revolver", "bond", "lease"):
                    fail(where, input_text('알 수 없는 약정 유형 {0}', repr(row['type'])))
                if stem == "fixed_assets":
                    if row["accumulated_dep"] > row["cost"]:
                        fail(where, input_text('상각누계액이 취득원가보다 큽니다'))
                    life = row["rate_or_life"]
                    if row["method"] == "straight_line":
                        if life < 1 or not life.is_integer():
                            fail(where, input_text('정액법 내용연수는 양의 정수 개월입니다'))
                        row["rate_or_life"] = int(life)
                    elif row["method"] != "declining" or life > 1:
                        fail(where, input_text('method와 rate_or_life를 확인하세요 (declining은 연 0~1)'))
                rows.append(row)
    except (OSError, UnicodeError, csv.Error) as exc:
        raise ValueError(f"{path}: {exc}") from exc
    return rows


def indexed(rows, keys, where):
    result = {}
    for index, row in enumerate(rows):
        key = tuple(row[k] for k in keys)
        if key in result:
            fail(f"{where}[{index}]", input_text('중복 키 {0}', repr(key)))
        result[key] = row
    return result


def next_month(month):
    year, number = map(int, month.split("-"))
    return f"{year + (number == 12):04d}-{number % 12 + 1:02d}"


def validation_amount(value, currency):
    """Compare fractional monetary inputs exactly without changing worksheet values."""
    return value if currency == "KRW" else Decimal(str(value))


def check_actuals(spec, data):
    first, last = spec["first_month"], spec["last_actual"]
    historical_months = set()
    month = first
    while month <= last:
        historical_months.add(month)
        month = next_month(month)
    for stem in ("is_monthly", "bs_monthly"):
        rows = data[stem]
        if stem == "bs_monthly" and not rows:
            continue
        observed = {row["month"] for row in rows}
        extra = observed - historical_months
        if extra:
            fail(f"{stem}.csv", input_text('실적 기간 밖의 월 {0}', min(extra)))
        missing = historical_months - observed
        if stem == "bs_monthly" and spec["statements"]["bs"] and last not in observed:
            fail("bs_monthly.csv", input_text('실적 마감 월 {0}의 월말 잔액 누락', last))
        if missing and stem == "is_monthly":
            fail(f"{stem}.csv", input_text('월 실적 누락 {0}', min(missing)))
    balances = {}
    for row in data["bs_monthly"]:
        sign = 1 if row["section"] in BS_SECTIONS[:2] else -1
        month = row["month"]
        amount = validation_amount(row["amount"], spec.get("currency", "KRW"))
        balances[month] = balances.get(month, 0) + sign * amount
    for month, difference in balances.items():
        if difference:
            fail("bs_monthly.csv", input_text('{0} 자산과 부채·자본 차이 {1}원', month, format(difference, ',')))


def warn_working_capital(spec, data):
    """Rebuild cutoff balances with the same BS groups and activity bases as the forecast."""
    if not spec["statements"]["bs"]:
        return
    from finance_blocks import _bucket

    cutoff = spec["last_actual"]
    previous = shift_month(cutoff, -1)
    balances = defaultdict(int)
    observed = set()
    for row in data["bs_monthly"]:
        month = row["month"]
        if month in (previous, cutoff):
            observed.add(month)
            balances[month, _bucket(row["section"], row["account"])] += row["amount"]
    activity = defaultdict(int)
    accounts = defaultdict(int)
    for row in data["is_monthly"]:
        if row["month"] == cutoff:
            activity[row["section"]] += row["amount"]
            accounts[row["section"], row["account"]] += row["amount"]
    wc = spec["working_capital"]
    days = 30 if wc["day_basis"] == "month30" else monthrange(*map(int, cutoff.split("-")))[1]
    cogs = activity["매출원가"]
    # Match by account and its section: identically named COGS and SG&A
    # accounts can belong to different lines. An unreported month contributes 0.
    line_amounts = {line["id"]: sum(accounts[line["section"], account] for account in line["accounts"])
                    for line in spec["cost_lines"]}
    inventory_base = (sum(line_amounts[key] for key in wc["dio_base_lines"])
                      if "dio_base_lines" in wc else cogs)
    cash_ids = set(wc.get("cash_revenue_lines", []))
    cash_revenue = sum(accounts["매출", account] for line in spec["revenue_lines"]
                       if line["id"] in cash_ids for account in line["accounts"])
    bases = [("dso", 9, activity["매출"] - cash_revenue), ("dio", 10, inventory_base)]
    if "dpo_base_lines" in wc:
        bases.append(("dpo", 14, sum(line_amounts[key] for key in wc["dpo_base_lines"])))
    elif wc["ap_base"] == "cogs":
        bases.append(("dpo", 14, cogs))
    elif previous in observed:
        bases.append(("dpo", 14, cogs + balances[cutoff, 10] - balances[previous, 10]))
    else:
        warnings.warn(input_text('working_capital.dpo: {0} 재고 원천이 없어 매입액 기준 검사를 생략합니다', previous),
                      UserWarning, stacklevel=2)
    for key, group, base in bases:
        actual = balances[cutoff, group]
        estimated = max(0, base) * wc[key] / days
        if abs(estimated - actual) > abs(actual) * .05:
            warnings.warn(input_text('working_capital.{0}: {1} 계산 잔액 {2}원, 실제 잔액 {3}원 (5% 초과)', key, cutoff, format(estimated, ',.2f'), format(actual, ',')), UserWarning, stacklevel=2)


def check_lines(spec, data):
    revenue = spec["revenue_lines"]
    lines = revenue + spec["cost_lines"]
    indexed(lines, ("id",), "revenue_lines / cost_lines")
    ids = {line["id"] for line in lines}
    revenue_ids = {line["id"] for line in revenue}
    cost_ids = {line["id"] for line in spec["cost_lines"]}
    invalid_cash_lines = set(spec["working_capital"].get("cash_revenue_lines", [])) - revenue_ids
    if invalid_cash_lines:
        fail("working_capital.cash_revenue_lines", input_text('정의된 매출 라인 ID가 필요합니다: {0}', sorted(invalid_cash_lines)))
    for key in ("dio_base_lines", "dpo_base_lines"):
        invalid = set(spec["working_capital"].get(key, [])) - cost_ids
        if invalid:
            fail(f"working_capital.{key}", input_text('정의된 비용 라인 ID가 필요합니다: {0}', sorted(invalid)))
    observed = {(r["section"], r["account"]) for r in data["is_monthly"] if r["section"] in OPERATING}
    owners = {}
    for line in lines:
        for account in line["accounts"]:
            key = (line.get("section", "매출"), account)
            if key in owners:
                fail(line["id"], input_text('계정 {0}를 {1}에도 배정했습니다', (display_section(key[0]), key[1]), owners[key]))
            if key not in observed:
                fail(line["id"], input_text('is_monthly.csv에 배정 계정 {0}가 없습니다', (display_section(key[0]), key[1])))
            owners[key] = line["id"]
        if line.get("method") == "pct_of_revenue" and "base_lines" in line["params"]:
            p = line["params"]
            if "revenue_ids" in p and set(p["base_lines"]) != set(p["revenue_ids"]):
                fail(line["id"], input_text('base_lines와 revenue_ids의 대상이 다릅니다'))
            p["revenue_ids"] = p["base_lines"]
        if line.get("method") in ("pct_of_revenue", "mixed"):
            unknown = set(line["params"]["revenue_ids"]) - revenue_ids
            if unknown:
                fail(line["id"], input_text('revenue_ids에 없는 매출 ID {0}', sorted(unknown)))
        check_forecast(spec, line["params"].get("monthly", {}), f"{line['id']}.params.monthly")
    dependencies = {}
    for line in lines:
        params = line["params"]
        if line.get("driver") == "contracts" and params.get("churn") and not params["new_monthly_recurring"]:
            fail(line["id"], input_text('contracts.churn은 반복 청구하는 신규 계약에만 적용합니다'))
        if line.get("method") == "pct_of_line" or line.get("driver") == "pct_of_line":
            targets = line["params"]["line_ids"]
            unknown = set(targets) - (revenue_ids if "driver" in line else ids)
            if unknown:
                fail(line["id"], input_text('line_ids에 정의되지 않은 라인 ID {0}', sorted(unknown)))
            dependencies[line["id"]] = targets
    try:
        TopologicalSorter(dependencies).prepare()
    except CycleError as exc:
        fail("pct_of_line", input_text('순환 라인 참조 ') + " → ".join(exc.args[1]))
    drivers = {line["id"]: line for line in revenue}
    for row in data["sales_volume"]:
        line = drivers.get(row["line"])
        month = row["month"]
        if line is None or line["driver"] not in ("price_volume", "activity"):
            fail("sales_volume.csv", input_text('{0}은 물량 기반 매출 ID여야 합니다', repr(row['line'])))
        if not spec["first_month"] <= month <= spec["plan_end"]:
            fail("sales_volume.csv", input_text('{0}은 모델 기간 밖입니다', month))
        for key, value in line["params"].get("monthly", {}).get(month, {}).items():
            if row[key] != value:
                fail("sales_volume.csv", input_text('{0} {1} {2}가 params.monthly와 다릅니다', row['line'], month, key))
    item_probabilities = {(r["line"], r["item"]): r["probability"] for r in data["revenue_items"]}
    allowed_controls = {"contracts": {"new_multiplier", "exclude_unconfirmed", "exclude_items", "renewal_probability"},
                        "cohort": {"new_multiplier", "exclude_unconfirmed"},
                        "price_volume": {"price_multiplier"},
                        "activity": {"activity_multiplier", "yield_multiplier", "price_multiplier"},
                        "consumption": {"efficiency_multiplier", "price_multiplier", "subsidy_multiplier"}}
    controls_by_id = {line["id"]: line.get("driver",line.get("method")) for line in lines}
    for scenario, settings in spec["scenarios"].items():
        for key, controls in settings["drivers"].items():
            where = f"scenarios.{scenario}.drivers.{key}"
            if key not in controls_by_id:
                fail(where, input_text('정의된 라인 ID가 필요합니다'))
            driver = controls_by_id[key]
            unsupported = controls.keys() - allowed_controls.get(driver, set())
            if unsupported:
                fail(where, input_text('{0}에서 지원하지 않는 설정 {1}', driver, sorted(unsupported)))
            if "renewal_probability" in controls and "renewal" not in drivers[key]["params"]:
                fail(where, input_text('renewal_probability를 사용하려면 contracts.params.renewal을 지정하세요'))
            for name in controls.get("exclude_items", []):
                if (key, name) not in item_probabilities:
                    fail(where, input_text('revenue_items.csv의 해당 라인에 없는 계약 {0}', repr(name)))
                if item_probabilities[key, name] == 1:
                    fail(where, input_text('확률 1인 확정 계약 {0}은 제외 항목으로 지정할 수 없습니다', repr(name)))
    unassigned = observed - owners.keys()
    if unassigned:
        fail("is_monthly.csv", input_text('미배정 영업 계정 {0}', sorted((display_section(section), account) for section, account in unassigned)))
    contract_ids = {line["id"] for line in revenue if line["driver"] == "contracts"}
    for row in data["revenue_items"]:
        if row["line"] not in contract_ids:
            fail("revenue_items.csv", input_text('{0}의 line {1}은 contracts 매출 ID여야 합니다', repr(row['item']), repr(row['line'])))
    for case in spec["cases"]:
        if case["label"] in spec["scenarios"]:
            fail("cases", input_text('기본 케이스와 이름 중복 {0}', repr(case['label'])))
    indexed(spec["cases"], ("label",), "cases")
    scenarios_and_cases = dict(spec["scenarios"])
    scenarios_and_cases.update((case["label"], case) for case in spec["cases"])
    for name, case in scenarios_and_cases.items():
        for field in ("multipliers", "additions"):
            unknown = case[field].keys() - ids
            if unknown:
                fail(f"{name}.{field}", input_text('정의되지 않은 라인 ID {0}', sorted(unknown)))
            for line in lines:
                case[field].setdefault(line["id"], 1 if field == "multipliers" else 0)
    for i, ext in enumerate(spec["extensions"]):
        if ext["line_id"] not in ids:
            fail(f"extensions[{i}].line_id", input_text('정의되지 않은 라인 {0}', repr(ext['line_id'])))
        check_forecast(spec, ext["monthly"], f"extensions[{i}].monthly")


def check_forecast(spec, monthly, where):
    for month in monthly:
        if not spec["last_actual"] < month <= spec["plan_end"]:
            fail(where, input_text('{0}은 추정 기간 밖입니다', month))


def _account_caption(account):
    return re.sub(r"[\W_]+", "", unicodedata.normalize("NFKC", account).casefold())


def is_interest_account(account):
    return _account_caption(account) in {"이자비용", "지급이자", "interestexpense", "interest"}


def check_depreciation(spec, data):
    """Each designated account belongs to a historical-only, dedicated cost line."""
    location = "investment.depreciation_accounts"
    designated = set(spec["investment"]["depreciation_accounts"])
    accounts = {r["account"] for r in data["is_monthly"] if r["section"] in OPERATING[1:]}
    if designated - accounts:
        fail(location, input_text('비용 실적에 없는 상각 계정 {0}', sorted(designated - accounts)))
    for account in sorted(accounts - designated):
        caption = _account_caption(account)
        if (caption.endswith(("감가상각비", "무형자산상각비"))
                or caption in {"depreciation", "amortization", "depreciationexpense",
                               "amortizationexpense", "depreciationandamortization"}):
            fail(location, input_text('실적 상각 계정 {0}을 지정하세요', repr(account)))
    for line in spec["cost_lines"]:
        owned = set(line["accounts"])
        if not owned & designated:
            continue
        key = line["id"]
        if line["noncash"]:
            fail(key, input_text('지정된 상각 계정은 비현금 비용으로 다시 가산할 수 없습니다'))
        if owned - designated:
            fail(key, input_text('상각 계정과 다른 비용 계정은 별도 라인으로 배정하세요'))
        if line["method"] != "manual" or any(line["params"]["monthly"].values()):
            fail(key, input_text('지정된 상각 라인은 manual 방식으로 두고 월별 계획 금액을 비워 두세요'))
        if any(ext["line_id"] == key for ext in spec["extensions"]):
            fail(key, input_text('지정된 상각 라인에 확장 조정을 적용할 수 없습니다'))
        for case in [*spec["scenarios"].values(), *spec["cases"]]:
            if case["multipliers"][key] != 1 or case["additions"][key] != 0:
                fail(key, input_text('지정된 상각 라인의 케이스 배수는 1, 가산액은 0이어야 합니다'))


def warn_missing_basis(spec):
    assumptions = [(line["id"], line) for line in spec["revenue_lines"] + spec["cost_lines"]]
    assumptions.extend((group, spec[group]) for group in
                       ("wages", "investment", "working_capital", "financing", "tax"))
    assumptions.extend((f"scenarios.{name}", case) for name, case in spec["scenarios"].items())
    assumptions.extend((f"cases.{case['label']}", case) for case in spec["cases"])
    if any(key in spec["non_operating"] for key in ("income_monthly", "other_expense_monthly")):
        assumptions.append(("non_operating", spec["non_operating"]))
    missing = [name for name, obj in assumptions if not obj["basis"].strip()]
    if missing:
        warnings.warn(input_text('추정 근거(basis) 미기재: ') + ", ".join(missing), UserWarning, stacklevel=2)


def check_non_operating(spec, rows):
    """Include every observed month in the denominator, even if its account total is zero."""
    months = {r["month"] for r in rows}
    for field, section in (("income_monthly", "영업외수익"), ("other_expense_monthly", "영업외비용")):
        where = f"non_operating.{field}"
        assumptions = spec["non_operating"]
        if field in assumptions:
            if isinstance(assumptions[field], dict):
                check_forecast(spec, assumptions[field], where)
            continue
        is_expense = field == "other_expense_monthly"
        amount = sum(r["amount"] for r in rows if r["section"] == section
                     and not (is_expense and is_interest_account(r["account"])))
        if amount:
            caption = input_text('이자 외 영업외비용') if is_expense else display_section(section)
            warnings.warn(input_text('{0} 미지정: {1} 실적 월평균 {2}원, 추정은 0원', where, caption, format(amount / len(months), ',.2f')),
                          UserWarning, stacklevel=2)


def reconcile_financing(spec, data):
    financing = spec["financing"]
    currency = spec.get("currency", "KRW")
    configured = indexed(financing["facilities"], ("facility",), "financing.facilities")
    sources = indexed(copy.deepcopy(data["debt"]), ("facility",), "debt.csv")
    additions = set()
    for key, overlay in configured.items():
        if key in sources:
            source = sources[key]
            for field, value in overlay.items():
                if field in source and value != source[field]:
                    fail("financing.facilities", input_text('{0}의 {1} 값이 debt.csv와 다릅니다', repr(key[0]), field))
            source.update(overlay)
        else:
            row = overlay.copy()
            missing = {"lender", "type", "maturity"} - row.keys()
            if missing:
                fail("financing.facilities", input_text('{0}: debt.csv 없이 필요한 항목 {1}', repr(row['facility']), sorted(missing)))
            for field, value in (("balance", 0), ("rate", 0), ("note", "")):
                row.setdefault(field, value)
            if (data["debt"] or "draws" in row) and row["balance"]:
                fail("financing.facilities", input_text('{0}: 신규 약정의 마감 잔액은 0이어야 합니다', repr(row["facility"])))
            sources[(row["facility"],)] = row
            if data["debt"]:
                additions.add(row["facility"])
    financing["facilities"] = list(sources.values())
    keys = ("facility", "month")
    from_json = indexed(financing["schedule"], keys, "financing.schedule")
    from_csv = indexed(data["debt_schedule"], keys, "debt_schedule.csv")
    # Existing CSV schedules remain authoritative. A new spec-only facility
    # may supply its own installments alongside those schedules.
    existing_json = {key: row for key, row in from_json.items() if key[0] not in additions}
    existing_csv = {key: row for key, row in from_csv.items() if key[0] not in additions}
    if existing_json and from_csv and existing_json != existing_csv:
        fail("financing.schedule", input_text('debt_schedule.csv와 항목 또는 값이 다릅니다'))
    if from_csv:
        financing["schedule"] = copy.deepcopy(data["debt_schedule"])
        for key, row in from_json.items():
            if key[0] in additions and key not in from_csv:
                financing["schedule"].append(row.copy())
            elif key in from_csv and row != from_csv[key]:
                fail("financing.schedule", input_text('debt_schedule.csv와 항목 또는 값이 다릅니다'))
    facilities = {row["facility"]: row for row in financing["facilities"]}
    future_principal = {}
    for row in financing["schedule"]:
        name = row["facility"]
        if name not in facilities:
            fail("financing.schedule", input_text('미등록 약정 {0}', repr(name)))
        if row["month"] > facilities[name]["maturity"]:
            fail("financing.schedule", input_text('{0} 만기 이후 상환 {1}', repr(name), row['month']))
        if spec["last_actual"] < row["month"] <= spec["plan_end"]:
            future_principal[name] = future_principal.get(name, 0) + validation_amount(row["principal"], currency)
    for name, facility in facilities.items():
        draws = facility.get("draws", {})
        where = f"financing.facilities[{name!r}].draws"
        check_forecast(spec, draws, where)
        for month in draws:
            if month > facility["maturity"]:
                fail(where, input_text('{0} 만기 이후 인출 {1}', repr(name), month))
        if facility["balance"] and facility["maturity"] < spec["last_actual"]:
            fail("financing.facilities", input_text('{0} 실적 마감 이전 만기 약정에 잔액이 있습니다', repr(name)))
        available = validation_amount(facility["balance"], currency) + sum(
            validation_amount(amount, currency) for amount in draws.values())
        if future_principal.get(name, 0) > available:
            fail("financing.schedule", input_text('{0} 추정 상환원금이 기초잔액과 계획 인출 합계를 초과합니다', repr(name)))


def reconcile_roles(spec, data, has_headcount):
    wages = spec["wages"]
    if has_headcount:
        for role in wages["roles"]:
            policy = {key: role[key] for key in ("raise_from", "annual_raise") if key in role}
            if not policy:
                continue
            fields = [key for key in ("role", "start", "end") if key in role]
            matches = [row for row in data["headcount"] if all(row[key] == role[key] for key in fields)]
            if len(matches) != 1:
                fail("wages.roles", input_text('{0}의 임금 조건을 적용할 headcount.csv 행을 특정하세요', repr(role['role'])))
            source = matches[0]
            for key, value in policy.items():
                if key in source and source[key] != value:
                    fail("wages.roles", input_text('{0}의 {1}가 기존 직군 자료와 다릅니다', repr(role['role']), key))
                source[key] = value
        wages["roles"] = copy.deepcopy(data["headcount"])
    for role in wages["roles"]:
        role.setdefault("start", spec["first_month"])
        role.setdefault("end", spec["plan_end"])
        if role["end"] < role["start"]:
            fail("wages.roles", input_text('{0}의 start가 end보다 늦습니다', repr(role['role'])))
        if role["start"] > spec["last_actual"] and role.get("raise_from", role["start"]) < role["start"]:
            fail("wages.roles.raise_from", input_text('{0}의 최초 인상은 입사 월부터 지정하세요', repr(role['role'])))
        if (not wages.get("retro") and "annual_raise" not in role and role["start"] > spec["last_actual"] and "raise_from" in role
                and role["raise_from"][:4] <= role["start"][:4]):
            fail("wages.roles.raise_from",
                 input_text('{0} 추정 입사 월 {1}의 임금 인상은 입사 다음 연도부터 가능합니다', repr(role['role']), role['start']))
    indexed(wages["roles"], ("role", "start", "end"), "wages.roles")
    role_names = {role["role"] for role in wages["roles"]}
    for line in spec["cost_lines"]:
        if line["method"] == "per_headcount" and "role" in line["params"]:
            if line["params"]["role"] not in role_names:
                fail(line["id"], input_text('인원 계획에 없는 직군 {0}', repr(line['params']['role'])))


def load_inputs(spec_path, data_path):
    """Return the validated spec and normalized rows in the stated source currency."""
    path, directory = Path(spec_path), Path(data_path)
    try:
        raw = read_json(path)
    except ValueError:
        # JSON's duplicate-key and non-finite-number checks precede spec validation.
        # Read the language hint only on failure and rerun those checks in English.
        try:
            hint = json.loads(path.read_text(encoding="utf-8-sig"))
        except (ValueError, OSError):
            hint = None
        if isinstance(hint, dict) and hint.get("language") == "en":
            with reporting("en"):
                read_json(path)
        raise
    language = raw.get("language", "ko") if isinstance(raw, dict) else "ko"
    currency = raw.get("currency", "KRW") if isinstance(raw, dict) else "KRW"
    with reporting(language, currency):
        return _load_validated(path, directory, raw)


def validate_capital_balances(spec, data):
    from cash_items import validate_capital

    currency = spec["currency"]
    if currency == "KRW" or not (spec["equity"].get("contributions") or spec["other_items"]):
        return validate_capital(spec, data)
    # The capital check rolls opening balances and cash schedules forward.
    # Use decimal amounts just for this check. Keep the original values for Excel.
    equity = dict(spec["equity"])
    equity["contributions"] = {
        month: validation_amount(amount, currency)
        for month, amount in equity.get("contributions", {}).items()
    }
    items = [dict(item, amount=validation_amount(item["amount"], currency)) for item in spec["other_items"]]
    balances = [dict(row, amount=validation_amount(row["amount"], currency)) for row in data["bs_monthly"]]
    validate_capital(dict(spec, equity=equity, other_items=items), dict(data, bs_monthly=balances))


def _load_validated(path, directory, raw):
    schema = read_json(SCHEMA_PATH)
    spec = validate(copy.deepcopy(raw), schema, schema["$defs"], str(path))
    canonical_spec_sections(spec)
    # Mirror the schema's KRW-only whole-unit condition in the local validator.
    if spec["currency"] == "KRW":
        whole = {"type": "integer"}
        for field, schedule in spec["equity"].items():
            for month, amount in schedule.items():
                schedule[month] = validate(amount, whole, {}, f"equity.{field}.{month}")
        for index, item in enumerate(spec["other_items"]):
            item["amount"] = validate(item["amount"], whole, {}, f"other_items[{index}].amount")
    if not spec["first_month"] <= spec["last_actual"] < spec["plan_end"]:
        fail(path, input_text('first_month ≤ last_actual < plan_end 순서여야 합니다'))
    if not directory.is_dir():
        fail(directory, input_text('정규화 CSV 폴더가 없습니다'))
    if not (directory / "is_monthly.csv").is_file():
        fail(directory, input_text('필수 is_monthly.csv 누락'))
    data = {stem: [] for stem in HEADERS}
    for table in sorted(directory.glob("*.csv")):
        if table.stem not in HEADERS:
            fail(table, input_text('정의되지 않은 CSV 파일명'))
        data[table.stem] = read_table(table, spec["currency"])
        if table.stem in ("bs_monthly", "is_monthly") and not data[table.stem]:
            fail(table, input_text('실적 데이터 행 누락'))
    spec["statements"]["bs"] = bool(data["bs_monthly"]) and spec["statements"].get("bs", True)
    check_actuals(spec, data)
    with legacy_diagnostics(spec, data):
        flat = spec["tax"].get("regime", "flat" if spec["language"] == "en" else "kr") == "flat"
        if not flat:
            validate_capital_balances(spec, data)
        normalize_tax(spec, raw_tax=raw.get("tax", {}))
        if flat:
            validate_capital_balances(spec, data)
        from tax_cash import opening_accounts
        warn_zero_tax_payable(spec, data, opening_accounts(spec["tax"]))
    check_lines(spec, data)
    for line in spec["revenue_lines"]:
        if line["driver"] == "manual" and line["params"].get("nonnegative"):
            for month, amount in line["params"]["monthly"].items():
                if amount < 0:
                    fail(f"{line['id']}.monthly.{month}", input_text('월 수취 계획에는 0 이상 금액을 지정하세요'))
    from activity_inputs import validate_activity
    validate_activity(spec, data)
    warn_working_capital(spec, data)
    check_depreciation(spec, data)
    check_non_operating(spec, data["is_monthly"])
    warn_missing_basis(spec)
    check_forecast(spec, spec["investment"]["monthly_capex"], "investment.monthly_capex")
    reconcile_roles(spec, data, (directory / "headcount.csv").is_file())
    from investment_assets import validate_asset_classes
    from wage_followup import validate_wages
    with legacy_diagnostics(spec, data):
        validate_asset_classes(spec, data)
        validate_wages(spec)
    reconcile_financing(spec, data)
    return spec, data

