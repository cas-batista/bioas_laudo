from __future__ import annotations

import csv
from pathlib import Path
from typing import Iterable

import pandas as pd

from .normalization import clean_text, is_blank, normalize_text


def read_table(path: str | Path, sheet_name: str | int | None = None) -> pd.DataFrame:
    source = Path(path)
    suffix = source.suffix.lower()
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return pd.read_excel(source, sheet_name=0 if sheet_name is None else sheet_name)
    if suffix == ".csv":
        for encoding in ("utf-8-sig", "utf-8", "latin-1"):
            try:
                return pd.read_csv(source, sep=None, engine="python", encoding=encoding)
            except UnicodeDecodeError:
                continue
        return pd.read_csv(source, sep=None, engine="python", encoding="latin-1")
    raise ValueError(f"Formato não suportado: {source.suffix}")


def read_lab_results(path: str | Path, sheet_name: str | int | None = None) -> tuple[pd.DataFrame, dict[str, str]]:
    source = Path(path)
    if source.suffix.lower() == ".csv":
        text = _read_text_with_fallback(source)
        try:
            dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;|\t")
            delimiter = dialect.delimiter
        except csv.Error:
            delimiter = ";"
        rows = list(csv.reader(text.splitlines(), delimiter=delimiter))
        raw = pd.DataFrame(rows)
        return _table_from_raw_rows(raw)
    if source.suffix.lower() not in {".xlsx", ".xlsm", ".xls"}:
        return read_table(source, sheet_name=sheet_name), {}

    raw = pd.read_excel(source, sheet_name=0 if sheet_name is None else sheet_name, header=None, dtype=object)
    return _table_from_raw_rows(raw)


def _table_from_raw_rows(raw: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, str]]:
    header_idx = _detect_header_row(raw)
    if header_idx is None:
        raw.columns = raw.iloc[0]
        return raw.iloc[1:].dropna(how="all"), {}

    metadata = _extract_metadata(raw.iloc[:header_idx])
    header = [clean_text(value) for value in raw.iloc[header_idx].tolist()]
    unit = [clean_text(value) for value in raw.iloc[header_idx + 1].tolist()] if header_idx + 1 < len(raw) else [""] * len(header)
    columns = _build_lab_columns(header, unit)
    data = raw.iloc[header_idx + 2 :].copy()
    data.columns = columns
    data = data.dropna(how="all")
    data = data.loc[:, [col for col in data.columns if not col.startswith("_blank_")]]
    data = data.replace({"***": pd.NA, "": pd.NA})
    return data, metadata


def _read_text_with_fallback(path: Path) -> str:
    for encoding in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
        try:
            return path.read_text(encoding=encoding)
        except UnicodeDecodeError:
            continue
    return path.read_text(encoding="latin-1", errors="replace")


def write_semicolon_csv(path: str | Path, rows: Iterable[Iterable[object]]) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle, delimiter=";")
        writer.writerows(rows)


def _detect_header_row(raw: pd.DataFrame) -> int | None:
    anchors = {
        "LAB",
        "ID",
        "CODIGO DA AMOSTRA",
        "CODIGO DA AMOSTRA",
        "TALHAO",
        "TALHAO",
        "PH",
        "CA",
        "MG",
        "AL",
        "H AL",
        "K",
        "ARGILA",
        "SILTE",
        "AREIA",
        "CTC",
        "AMOSTRA",
        "ARIL",
        "BETA",
    }
    best_idx = None
    best_score = 0
    for idx in range(min(len(raw), 30)):
        values = [normalize_text(value) for value in raw.iloc[idx].tolist()]
        score = sum(1 for value in values if value in anchors)
        if score > best_score:
            best_score = score
            best_idx = idx
    return best_idx if best_score >= 4 else None


def _extract_metadata(rows: pd.DataFrame) -> dict[str, str]:
    metadata: dict[str, str] = {}
    for _, row in rows.iterrows():
        values = row.tolist()
        for idx, value in enumerate(values[:-1]):
            key = clean_text(value)
            next_value = clean_text(values[idx + 1])
            if key and next_value:
                metadata[normalize_text(key).lower().replace(" ", "_")] = next_value
    return metadata


def _build_lab_columns(header: list[str], unit: list[str]) -> list[str]:
    seen: dict[str, int] = {}
    columns = []
    for idx, raw_name in enumerate(header):
        name = clean_text(raw_name)
        unit_name = clean_text(unit[idx]) if idx < len(unit) else ""
        if not name:
            columns.append(f"_blank_{idx + 1}")
            continue
        normalized = normalize_text(name)
        if normalized == "PH" and unit_name:
            name = f"pH {unit_name}"
        elif normalized == "K" and unit_name:
            name = f"K {unit_name}"
        elif normalized in {"CTC EFETIVA"} and unit_name:
            name = f"{name} {unit_name}"
        key = normalize_text(name)
        seen[key] = seen.get(key, 0) + 1
        if seen[key] > 1:
            name = f"{name}_{seen[key]}"
        columns.append(name)
    return columns
