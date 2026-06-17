from __future__ import annotations

from copy import copy
from typing import Any

from openpyxl.formula.translate import Translator
from openpyxl.styles import PatternFill
from openpyxl.worksheet.worksheet import Worksheet


def clone_row(ws: Worksheet, source_row: int, target_row: int, max_col: int | None = None) -> None:
    max_col = max_col or ws.max_column
    source_height = ws.row_dimensions[source_row].height
    if source_height:
        ws.row_dimensions[target_row].height = source_height
    for col in range(1, max_col + 1):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        if source.has_style:
            target._style = copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        if source.alignment:
            target.alignment = copy(source.alignment)
        if source.protection:
            target.protection = copy(source.protection)
        target.value = translate_formula(source.value, source.coordinate, target.coordinate)


def translate_formula(value: Any, origin: str, target: str) -> Any:
    if isinstance(value, str) and value.startswith("="):
        try:
            return Translator(value, origin=origin).translate_formula(target)
        except Exception:
            return value
    return value


def clear_row_values(ws: Worksheet, row: int, max_col: int | None = None) -> None:
    max_col = max_col or ws.max_column
    for col in range(1, max_col + 1):
        try:
            ws.cell(row, col).value = None
        except AttributeError:
            continue


def fill_cell(cell, color: str) -> None:
    clean = color.replace("#", "").upper()
    cell.fill = PatternFill(fill_type="solid", fgColor=clean)
