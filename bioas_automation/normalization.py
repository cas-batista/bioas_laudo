from __future__ import annotations

import math
import re
import unicodedata
from datetime import date, datetime
from typing import Any, Iterable

import pandas as pd


def is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    text = str(value).strip()
    return text == "" or text.lower() in {"nan", "none", "null"}


def normalize_text(value: Any) -> str:
    if is_blank(value):
        return ""
    text = str(value).replace("\n", " ").strip()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.upper()
    text = re.sub(r"[^A-Z0-9]+", " ", text)
    return " ".join(text.split())


def clean_text(value: Any) -> str:
    if is_blank(value):
        return ""
    return " ".join(str(value).replace("\n", " ").strip().split())


def column_lookup(columns: Iterable[Any]) -> dict[str, Any]:
    lookup: dict[str, Any] = {}
    for column in columns:
        key = normalize_text(column)
        if key and key not in lookup:
            lookup[key] = column
    return lookup


def pick_value(row: dict[str, Any] | pd.Series, aliases: Iterable[str], default: Any = None) -> Any:
    as_dict = row.to_dict() if isinstance(row, pd.Series) else dict(row)
    lookup = column_lookup(as_dict.keys())
    for alias in aliases:
        key = normalize_text(alias)
        column = lookup.get(key)
        if column is not None and not is_blank(as_dict.get(column)):
            return as_dict.get(column)
    return default


def to_float(value: Any) -> float | None:
    if is_blank(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "")
    if "," in text and "." in text:
        text = text.replace(".", "").replace(",", ".")
    else:
        text = text.replace(",", ".")
    text = re.sub(r"[^0-9.\-]", "", text)
    if text in {"", "-", ".", "-."}:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def format_decimal(value: Any, digits: int = 2) -> str:
    number = to_float(value)
    if number is None:
        return ""
    rounded = round(number, digits)
    if rounded == int(rounded):
        return str(int(rounded))
    return f"{rounded:.{digits}f}".rstrip("0").rstrip(".")


def parse_date(value: Any) -> str:
    if is_blank(value):
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = clean_text(value)
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        return text
    if re.fullmatch(r"\d{4}/\d{2}/\d{2}", text):
        return text.replace("/", "-")
    dayfirst = not bool(re.match(r"^\d{4}[-/]", text))
    parsed = pd.to_datetime(text, dayfirst=dayfirst, errors="coerce")
    if pd.isna(parsed):
        return text
    return parsed.date().isoformat()


def best_choice(raw_value: Any, choices: Iterable[str], default: str = "") -> str:
    raw = normalize_text(raw_value)
    if not raw:
        return default
    normalized_choices = [(choice, normalize_text(choice)) for choice in choices if clean_text(choice)]
    for choice, normalized in normalized_choices:
        if normalized == raw:
            return clean_text(choice)
    for choice, normalized in normalized_choices:
        raw_words = set(raw.split())
        choice_words = set(normalized.split())
        if raw_words and raw_words <= choice_words:
            return clean_text(choice)
        if choice_words and choice_words <= raw_words:
            return clean_text(choice)
    for choice, normalized in normalized_choices:
        if raw in normalized or normalized in raw:
            return clean_text(choice)
    return default or clean_text(raw_value)
