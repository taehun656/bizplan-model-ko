"""Language context for intake diagnostics and reports. Input values are never translated."""
from contextlib import contextmanager
from contextvars import ContextVar
from functools import lru_cache
import json
from pathlib import Path
import re

from input_sections import SECTION_LABELS

_language = ContextVar("input_language", default="ko")
_currency = ContextVar("input_currency", default="KRW")


def source_currency():
    return _currency.get()


def english():
    return _language.get() == "en"


@contextmanager
def reporting(language, currency="KRW"):
    if language not in ("en", "ko"):
        raise ValueError(f"language must be 'en' or 'ko', got {language!r}")
    if not isinstance(currency, str) or not re.fullmatch("[A-Z]{3}", currency):
        raise ValueError(f"currency must be a three-letter uppercase code, got {currency!r}")
    language_token = _language.set(language)
    currency_token = _currency.set(currency)
    try:
        yield
    finally:
        _currency.reset(currency_token)
        _language.reset(language_token)


@lru_cache(maxsize=1)
def english_input_messages():
    path = Path(__file__).resolve().parents[1] / "assets" / "input_messages.en.json"
    return json.loads(path.read_text(encoding="utf-8"))


def input_text(template, *values, context=None):
    if english():
        catalog = english_input_messages()
        override = catalog["contexts"].get(context, {})
        template = override.get(template, catalog["messages"][template])
    elif source_currency() != "KRW":
        from korean_currency import replace_currency_text
        template = replace_currency_text(template, source_currency())
    return template.format(*values, currency=source_currency())


def display_section(value):
    return SECTION_LABELS.get(value, value) if english() else value


def add_language_argument(parser, default="ko"):
    parser.add_argument("--language", choices=("ko", "en"), default=default, help="Report language")


@contextmanager
def legacy_diagnostics(spec, data):
    """Localize messages from shared contract and tax checks at their public boundary."""
    if not english():
        yield
        return

    import warnings
    from english_locale import EnglishLocale, HANGUL

    def translated(message):
        value = str(message)
        return EnglishLocale(spec, data).text(value) if HANGUL.search(value) else value

    recorded = []
    try:
        with warnings.catch_warnings(record=True) as recorded:
            yield
    except ValueError as exc:
        message = translated(exc)
        if message == str(exc):
            raise
        raise ValueError(message) from None
    finally:
        for warning in recorded:
            warnings.warn(translated(warning.message), warning.category, stacklevel=3)
