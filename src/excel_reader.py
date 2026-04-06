from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


@dataclass(frozen=True)
class ExcelData:
    columns: list[str]
    rows: list[dict[str, Any]]


def load_order_portfolio(file_path: str | Path) -> ExcelData:
    path = Path(file_path)
    workbook = load_workbook(path, read_only=True, data_only=True)

    try:
        sheet = workbook[workbook.sheetnames[0]]
        technical_headers = _clean_row(next(sheet.iter_rows(min_row=1, max_row=1, values_only=True)))
        display_headers = _clean_row(next(sheet.iter_rows(min_row=2, max_row=2, values_only=True)))
        columns = [
            display or technical or f"Kolon {index + 1}"
            for index, (technical, display) in enumerate(zip(technical_headers, display_headers))
        ]

        rows: list[dict[str, Any]] = []
        for raw_row in sheet.iter_rows(min_row=3, values_only=True):
            if _row_is_empty(raw_row):
                continue

            row: dict[str, Any] = {}
            for index, column in enumerate(columns):
                value = raw_row[index] if index < len(raw_row) else None
                row[column] = _normalize_value(value)
            rows.append(row)

        return ExcelData(columns=columns, rows=rows)
    finally:
        workbook.close()


def _clean_row(row: tuple[Any, ...]) -> list[str]:
    return ["" if value is None else str(value).strip() for value in row]


def _row_is_empty(row: tuple[Any, ...]) -> bool:
    return all(value in (None, "") for value in row)


def _normalize_value(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, float):
        text = f"{value:.2f}"
        if text.endswith("00"):
            return str(int(value))
        return text.rstrip("0").rstrip(".")
    return str(value).strip()
