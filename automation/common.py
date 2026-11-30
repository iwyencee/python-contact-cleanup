"""Strict input parsing, provenance, and reusable report structures."""
from __future__ import annotations

import csv
import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any


class InputError(ValueError):
    """An actionable input validation error."""


@dataclass
class Table:
    name: str
    headers: list[str]
    rows: list[list[Any]]
    formats: dict[int, str] = field(default_factory=dict)


@dataclass
class Report:
    title: str
    subtitle: str
    metrics: dict[str, Any]
    tables: list[Table]
    issues: list[list[Any]] = field(default_factory=list)
    accent: str = "2457C5"
    notes: list[str] = field(default_factory=list)


MONEY = '#,##0.00" ₽"'
INTEGER = '#,##0'
PERCENT = '0.0%'


def text(value: Any) -> str:
    return " ".join(str(value if value is not None else "").split())


def required(value: Any, label: str) -> str:
    result = text(value)
    if not result:
        raise InputError(f"Не заполнено поле {label}")
    return result


def money(value: Any, label: str = "сумма") -> Decimal:
    raw = text(value).replace(" ", "").replace(",", ".")
    try:
        number = Decimal(raw)
    except InvalidOperation as exc:
        raise InputError(f"{label}: ожидается число, получено {value!r}") from exc
    if not number.is_finite() or number < 0:
        raise InputError(f"{label}: требуется конечное неотрицательное число")
    if number > Decimal("999999999999.99"):
        raise InputError(f"{label}: превышен предел 999999999999.99")
    if number != number.quantize(Decimal("0.01")):
        raise InputError(f"{label}: допускается не более двух знаков после запятой")
    return number.quantize(Decimal("0.01"))


def integer(value: Any, label: str, minimum: int = 0) -> int:
    try:
        number = Decimal(text(value))
    except InvalidOperation as exc:
        raise InputError(f"{label}: требуется целое число") from exc
    if not number.is_finite() or number != number.to_integral_value() or number < minimum:
        raise InputError(f"{label}: требуется целое число от {minimum}")
    return int(number)


def iso_date(value: Any) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return date.fromisoformat(text(value))
    except ValueError as exc:
        raise InputError("Дата должна быть в формате YYYY-MM-DD") from exc


def read_rows(path: Path, columns: list[str], sheet: str | None = None) -> list[dict[str, Any]]:
    """Read first-row headers. Formulas in XLSX inputs are rejected, never evaluated."""
    if not path.is_file():
        raise InputError(f"Файл не найден: {path}")
    suffix = path.suffix.lower()
    if suffix == ".csv":
        try:
            with path.open(encoding="utf-8-sig", newline="") as stream:
                sample = stream.read(8192)
                stream.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
                except csv.Error:
                    dialect = csv.excel
                matrix = list(csv.reader(stream, dialect))
        except UnicodeError as exc:
            raise InputError(f"{path.name}: сохраните CSV в UTF-8") from exc
    elif suffix == ".xlsx":
        from openpyxl import load_workbook
        with path.open("rb") as stream:
            book = load_workbook(stream, read_only=True, data_only=False)
            try:
                if sheet and sheet not in book.sheetnames:
                    raise InputError(f"Лист {sheet!r} не найден в {path.name}")
                ws = book[sheet] if sheet else book.worksheets[0]
                matrix = []
                for row in ws.iter_rows():
                    if any(cell.data_type == "f" for cell in row):
                        raise InputError(f"{path.name}: входные формулы не поддерживаются. Сохраните значения.")
                    matrix.append([cell.value for cell in row])
            finally:
                book.close()
    else:
        raise InputError(f"Нужен CSV или XLSX, получен {suffix}")
    if not matrix:
        raise InputError(f"{path.name}: пустой файл")
    headers = [text(cell) for cell in matrix[0]]
    while headers and not headers[-1]:
        headers.pop()
    if len(set(headers)) != len(headers) or "" in headers:
        raise InputError(f"{path.name}: пустые или повторяющиеся заголовки")
    missing = set(columns) - set(headers)
    if missing:
        raise InputError(f"{path.name}: отсутствуют столбцы: {', '.join(sorted(missing))}")
    if any(h.startswith("_") for h in headers):
        raise InputError("Заголовки с начальным '_' зарезервированы для источника строки")
    result = []
    for line, row in enumerate(matrix[1:], 2):
        if not any(text(value) for value in row):
            continue
        if any(text(value) for value in row[len(headers):]):
            raise InputError(f"{path.name}, строка {line}: лишние значения без заголовка")
        row = row[:len(headers)] + [None] * max(0, len(headers) - len(row))
        record = dict(zip(headers, row))
        record.update(_source=path.name, _row=line)
        result.append(record)
    return result


def issue(row: dict[str, Any], reason: str) -> list[Any]:
    raw = {k: v for k, v in row.items() if not k.startswith("_")}
    return [row.get("_source", ""), row.get("_row", ""), reason,
            json.dumps(raw, ensure_ascii=False, default=str)]


def rounded(value: Decimal) -> Decimal:
    return value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def key_groups(rows: list[dict[str, Any]], key: str) -> dict[str, list[dict[str, Any]]]:
    groups: dict[str, list[dict[str, Any]]] = {}
    for row in rows:
        groups.setdefault(text(row.get(key)), []).append(row)
    return groups
