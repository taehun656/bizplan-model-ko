"""Currency presentation for Korean workbooks denominated in a foreign currency."""
import re

_SCALES = {1: "", 1000: "천", 10000: "만", 1000000: "백만", 100000000: "억",
           1000000000: "10억", 1000000000000: "조"}
_WON = re.compile(
    r"(?<![가-힣A-Za-z_])(?P<prefix>백만|천|만|억|조)?원"
    r"(?=$|[^가-힣A-Za-z_]|으로|보다|이나|입니다|이면|이내|까지|만큼|이|을|은|과|에|의)")


def unit_label(currency, scale):
    """Return the currency and multiplier as a Korean reporting-unit caption."""
    prefix = _SCALES.get(scale, f"{scale:,.0f}")
    if currency == "KRW":
        return prefix + "원"
    return f"{prefix} {currency}".strip()


def replace_currency_text(text, currency):
    """Convert explicitly monetary words in an authored label or message template."""
    if currency == "KRW" or "원" not in text:
        return text

    def replace(match):
        prefix = match["prefix"]
        label = (prefix + " " if prefix else "") + currency
        if match.start() and (text[match.start()-1].isdigit() or text[match.start()-1] == "}"):
            return " " + label
        return label

    return _WON.sub(replace, text)


class KoreanCurrency:
    """Adapt presentation after native formulas, input addresses and checks are assembled."""

    def __init__(self, model):
        from assumption_layout import DISPLAY_UNIT
        from dashboard import UNIT_LABEL
        from english_locale import source_strings

        self.model = model
        self.currency = model.spec["currency"]
        self.source = source_strings(model.spec, getattr(model, "data", None))
        self.source.update(getattr(model, "source_user_text", ()))
        self.sheets = set(model.sheets)
        protected = sorted((s for s in self.source | self.sheets if _WON.search(s)), key=len, reverse=True)
        self.protected = re.compile("|".join(map(re.escape, protected))) if protected else None
        expression = f'TEXT(Unit,"#,##0")&" {self.currency}"'
        for size in reversed(_SCALES):
            expression = f'IF(Unit={size},"{unit_label(self.currency, size)}",{expression})'
        self.unit_formulas = (DISPLAY_UNIT.removeprefix("="), UNIT_LABEL.removeprefix("="))
        self.display_formula = expression

    def label(self, text):
        if text in self.sheets or "원" not in text:
            return text
        if self.protected is None:
            return replace_currency_text(text, self.currency)
        # For composite captions, preserve the source label or note and convert
        # only the surrounding generated wording. Standalone source cells are
        # identified separately, including names identical to an authored caption.
        pieces, start = [], 0
        for match in self.protected.finditer(text):
            if match.group() == text:
                continue
            if _WON.fullmatch(match.group()):
                before, after = text[:match.start()], text[match.end():]
                if (before and not before.endswith((" · ", " / ", ": ", "\n"))) or after.startswith(
                        (" 단위", " 금액", " 환산", " 단가", "/")):
                    continue
            pieces.append(replace_currency_text(text[start:match.start()], self.currency))
            pieces.append(match.group())
            start = match.end()
        pieces.append(replace_currency_text(text[start:], self.currency))
        return "".join(pieces)

    def grid(self, sheet):
        display = self.model.grid[sheet].copy()
        for (row, col), value in display.items():
            if not isinstance(value, str) or "원" not in value:
                continue
            if value.startswith("="):
                # Leave customer strings, sheet references, amounts and formulas
                # for financial calculations untouched, including quoted input names.
                for original in self.unit_formulas:
                    value = value.replace(original, self.display_formula)
                display[row, col] = value
            elif value.startswith("'") and (sheet, row, col) not in self.model.source_cells:
                display[row, col] = "'" + self.label(value[1:])
        return display
