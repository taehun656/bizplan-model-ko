"""Localize the workbook's presentation while retaining source-supplied labels."""
from __future__ import annotations

import json
import re
from functools import lru_cache
from pathlib import Path

HANGUL = re.compile(r"[\u1100-\u11ff\u3130-\u318f\ua960-\ua97f\uac00-\ud7ff\uffa0-\uffdc]")
SHEETS = {
    "목차": "Contents", "전제사항": "Assumptions", "민감도및결과": "Results",
    "금융조건": "Financing terms", "운영수입": "Revenue", "운영비용": "Operating costs",
    "재원조달": "Funding", "투자비": "Capex", "검증": "Checks", "기준값갱신": "Baselines",
    "스타일 가이드": "Style guide", "모델정보": "Model info", "BS명세": "Balance sheet detail",
    "인건비": "Payroll", "영업계획": "Initiatives", "활동지표": "Activity metrics",
    "확장조정": "Adjustments", "실적_IS": "Actual IS", "실적_BS": "Actual BS",
    "실적_차입": "Actual debt", "제거조정": "Eliminations",
}
USER_FIELDS = {
    "company", "name", "label", "account", "accounts", "role", "facility", "lender",
    "counterparty", "customer", "id", "basis", "note", "notes", "description", "source",
    "item", "department", "reason", "contract", "category_name", "metric_label", "asset_class",
    "bs_account", "depreciation_accounts", "base_lines", "cash_revenue_lines", "dio_base_lines",
    "dpo_base_lines", "cost_line", "exclude_items", "initiatives", "line", "line_id", "line_ids",
    "metric", "revenue_ids",
}
SCALES = {1: "", 1000: "thousand", 10000: "10 thousand", 1000000: "million",
          100000000: "100 million", 1000000000: "billion", 1000000000000: "trillion"}


def source_values(spec, data):
    """Yield each source object separately so equal labels retain their own provenance."""
    def collect(obj, field=None):
        if isinstance(obj, dict):
            for key, value in obj.items():
                yield from collect(value, key)
        elif isinstance(obj, (list, tuple)):
            for item in obj:
                yield from collect(item, field)
        elif isinstance(obj, str) and field in USER_FIELDS and obj.strip():
            yield obj
    yield from collect(spec)
    yield from collect(data)


def source_strings(spec, data):
    strings = set(source_values(spec, data))
    return strings | {s.strip() for s in strings}


@lru_cache(maxsize=1)
def catalog():
    exact, patterns, terms = {}, {}, {}
    for file in sorted((Path(__file__).resolve().parents[1] / "assets/i18n").glob("*.json")):
        data = json.loads(file.read_text(encoding="utf-8-sig"))
        exact.update(data["exact"])
        patterns.update(data["patterns"])
        terms.update(data["terms"])
    exact.update(SHEETS)
    slots = re.compile(r"\{(\d+)\}")
    compiled = []
    for source, target in sorted(patterns.items(), key=lambda x: -len(slots.sub("", x[0]))):
        parts, pos, seen = [], 0, set()
        for slot in slots.finditer(source):
            parts.append(re.escape(source[pos:slot.start()]))
            name = "p" + slot[1]
            parts.append("(?P=" + name + ")" if name in seen else "(?P<" + name + ">.*?)")
            seen.add(name)
            pos = slot.end()
        parts.append(re.escape(source[pos:]))
        if seen and slots.sub("", source):
            compiled.append((re.compile("".join(parts), re.S), target))
    return exact, compiled, dict(sorted(terms.items(), key=lambda x: -len(x[0])))


class EnglishLocale:
    def __init__(self, spec, data=None):
        currency = spec.get("currency")
        self.currency = currency if isinstance(currency,str) else "KRW"
        scale = spec.get("unit", 1000000)
        self.scale = scale if isinstance(scale,(float,int)) else 1000000
        self.unit_label = self.denomination(self.scale)
        self.user_text = source_strings(spec, data)
        self.index_source_text()
        self.names = dict(SHEETS)
        self.exact, self.patterns, self.terms = catalog()

    def denomination(self, scale):
        suffix = SCALES.get(scale, f"× {scale:,}")
        return (self.currency + " " + suffix).rstrip()

    def index_source_text(self):
        labels = sorted((s for s in self.user_text if HANGUL.search(s)), key=len, reverse=True)
        self.source_pattern = re.compile("|".join(map(re.escape, labels))) if labels else None

    def sheet_names(self, sheets):
        used, names, stored = set(), {}, 0
        for sheet in sheets:
            if sheet.endswith("_저장") and "전제사항" not in sheets:
                stored += 1
                base = f"Stored {stored:02d} " + sheet[:-3]
            else:
                base = SHEETS.get(sheet, re.sub(r"^매출(\d+)_", r"Rev\1_", sheet))
            name = base[:31]
            index = 1
            while name.casefold() in used:
                index += 1
                suffix = " " + str(index)
                name = base[:31-len(suffix)] + suffix
            used.add(name.casefold())
            names[sheet] = name
        self.names.update(names)
        return names

    def expand(self, value):
        return value.replace("{currency}", self.currency).replace("{unit}", self.unit_label)

    def text(self, value):
        return self._translate(value, False)

    def error(self, exc):
        """Report Office automation failures in English regardless of the host UI."""
        cause = exc
        while cause is not None:
            code = getattr(cause, "hresult", None)
            if code is not None:
                status = code & 0xffffffff
                if status in (0x80010001, 0x8001010A):
                    message = "Excel was busy and rejected the automation call."
                elif HANGUL.search(str(cause)):
                    from ctypes import create_unicode_buffer, windll
                    buffer = create_unicode_buffer(1024)
                    count = windll.kernel32.FormatMessageW(0x1200, None, status, 0x0409,
                                                          buffer, len(buffer), None)
                    message = buffer.value.strip() if count else "Excel reported an automation error."
                else:
                    message = str(cause)
                import traceback
                frames = [f for f in traceback.extract_tb(cause.__traceback__) if
                          Path(f.filename).resolve().parent == Path(__file__).resolve().parent]
                location = f" at {Path(frames[-1].filename).name}:{frames[-1].lineno} ({frames[-1].name})" if frames else ""
                return f"{message} HRESULT 0x{status:08X}{location}"
            cause = cause.__cause__
        return self.text(str(exc))

    @lru_cache(maxsize=24000)
    def _translate(self, value, source_slot):
        if not isinstance(value, str) or not HANGUL.search(value):
            return value
        if source_slot and value in self.user_text:
            return value
        if value in self.names:
            return self.names[value]
        denominations = {"원":1, "천원":1000, "만원":10000, "백만원":1000000,
                         "억원":100000000, "조원":1000000000000}
        if value in denominations:
            return self.denomination(denominations[value])
        if value in self.exact:
            return self.expand(self.exact[value])
        if value in self.user_text:
            return value
        if value.endswith(" (원)") and " / " in value:
            parts = value[:-4].split(" / ", 2)
            if len(parts) == 3 and parts[0] in {"유동자산", "비유동자산", "유동부채", "비유동부채", "자본"}:
                from finance_blocks import GROUPS
                section, group, account = parts
                if any(group == fields[1] for fields in GROUPS.values()):
                    return f"{self.text(section)} / {self.text(group)} / {account} ({self.currency})"
        if "!" in value:
            sh, bang, addr = value.rpartition("!")
            if sh in self.names and re.fullmatch(r"[$A-Z0-9:]+", addr):
                return self.names[sh] + bang + addr
        source_spans = tuple(m.span() for m in self.source_pattern.finditer(value)) if self.source_pattern else ()
        for regex, target in self.patterns:
            match = regex.fullmatch(value)
            if match:
                # A wildcard must never cut a supplied name or note in half.
                if any(a < edge < b for key in match.groupdict()
                       for edge in match.span(key) for a,b in source_spans):
                    continue
                translated = re.sub(r"\{(\d+)\}", lambda m: self._translate(
                    match.group("p"+m[1]), True), target)
                return self.expand(translated)
        # Only translate authored fragments. Unknown text remains visible to the audit.
        result = value
        protected = {}
        for i, label in enumerate(sorted(self.user_text, key=len, reverse=True)):
            if HANGUL.search(label) and label in result:
                token = f"\ue000{i}\ue001"
                result = result.replace(label, token)
                protected[token] = label
        for fragment, target in self.terms.items():
            if fragment in result:
                result = result.replace(fragment, self.expand(target))
        for token, label in protected.items():
            result = result.replace(token, label)
        return result

    def formula(self, value, sheet_names=None):
        if not isinstance(value, str) or not HANGUL.search(value):
            return value
        from assumption_layout import DISPLAY_UNIT
        from dashboard import UNIT_LABEL
        expr = '("' + self.currency + ' × "&TEXT(Unit,"#,##0"))'
        for scale in reversed(SCALES):
            expr = f'IF(Unit={scale},"{self.denomination(scale)}",{expr})'
        for old in (DISPLAY_UNIT, UNIT_LABEL):
            value = value.replace(old.lstrip("="), expr)
        names = sheet_names or self.names
        # Quoted names can contain spaces and doubled apostrophes. String literals
        # may contain embedded HYPERLINK addresses which follow Excel quoting rules.
        def sheet_ref(s):
            quoted = "'" + s.replace("'", "''") + "'"
            return quoted + "!"
        def address(text):
            for old, new in names.items():
                if old != new:
                    text = text.replace(sheet_ref(old), sheet_ref(new))
            return re.sub(r"(?<![\w'])(([\w.]+))!", lambda m:
                          sheet_ref(names[m[1]]) if m[1] in names and m[1]!=names[m[1]] else m[0], text)
        def token_text(match):
            token = match[0]
            if token.startswith('"'):
                s = token[1:-1].replace('""','"')
                if s.startswith("#") and "!" in s:
                    s = address(s)
                else:
                    classification = "LastActual" in value and s in {"실적", "추정"}
                    s = self._translate(s, not classification)
                return '"' + s.replace('"','""') + '"'
            old = token[:-1]
            if old.startswith("'"):
                old = old[1:-1].replace("''","'")
            return sheet_ref(names[old]) if old in names and old != names[old] else token
        return re.sub(r"""'(?:[^']|'')*'!|"(?:[^"]|"")*"|(?<![\w'])(?:[\w.]+)!""", token_text, value)

    def cell_text(self, sheet, row, col, value, model):
        if value in self.user_text and (sheet, row, col) in getattr(model, "source_cells", ()):
            return value
        if value in self.names:
            return self.names[value]
        if value == "계획" and sheet in {"Sensitivity", "민감도및결과"}:
            neighbor = model.grid[sheet].get((row,col+1))
            if neighbor in ("'현재 적용", "'매출 증감"):
                return "Initiative"
        return self.text(value)


def attach_provenance(model, locale):
    from openpyxl.utils import get_column_letter
    locale.user_text.update(getattr(model, "source_user_text", ()))
    locale.sheet_names(model.sheets)
    for old, new in locale.names.items():
        if old in getattr(model, "details", {}).values() and "_" in new:
            locale.user_text.add(new.split("_",1)[1])
        if old in getattr(model, "stores", ()):
            locale.user_text.add(new.split(" ",2)[-1])
    locale.index_source_text()
    labels = sorted(locale.user_text)
    sheet = "모델정보"
    row = max(r for r,c in model.grid[sheet]) + 3
    model.table(sheet, row, 1, [["text"], *[[s] for s in labels]])
    model.named("META_UserText", sheet, f"$A${row}:$A${row+len(labels)}")
    model.source_cells.update((sheet, i, 1) for i in range(row+1, row+1+len(labels)))
    origins = []
    for sh, r, c in sorted(model.source_cells):
        value = model.grid[sh].get((r,c))
        if isinstance(value, str) and HANGUL.search(value):
            origins.append([locale.names[sh], get_column_letter(c)+str(r)])
    row += len(labels)+3
    model.table(sheet, row, 1, [["sheet","cell"], *origins])
    model.named("META_UserCells", sheet, f"$A${row}:$B${row+len(origins)}")
    model.english_locale = locale
