"""Export application-generated snapshots with explicit numeric types."""
from __future__ import annotations

import csv
import json
import os
import tempfile
from dataclasses import asdict
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table as ExcelTable, TableStyleInfo

from .common import MONEY, Report, Table


def json_value(value):
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    raise TypeError(type(value).__name__)


def safe_csv(value):
    # Prevent spreadsheet applications from executing untrusted strings on open.
    if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def set_cell(ws, row, column, value, number_format=None):
    cell = ws.cell(row, column)
    if isinstance(value, Decimal):
        value = float(value)
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"  # Literal strings, including strings starting with '='.
        cell.number_format = "@"
    cell.font = Font(name="Arial", size=10, color="213147")
    cell.alignment = Alignment(vertical="center", horizontal="right" if isinstance(value, (int, float, Decimal)) else "left")
    if number_format:
        cell.number_format = number_format
    return cell


def base_sheet(ws, title, accent):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_properties.tabColor = accent
    ws.sheet_properties.outlinePr.summaryRight = False
    ws.sheet_view.zoomScale = 90
    ws.row_dimensions[1].height = 10
    set_cell(ws, 2, 1, title).font = Font(name="Arial", size=16, bold=True, color="213147")
    ws.row_dimensions[2].height = 29
    ws.print_options.horizontalCentered = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def write_xlsx(report: Report, path: Path):
    """The exported workbook is a snapshot; rerun Python to refresh its metrics."""
    book = Workbook()
    summary = book.active
    summary.title = "Обзор"
    base_sheet(summary, report.title, report.accent)
    summary.column_dimensions["A"].width = 35
    summary.column_dimensions["B"].width = 24
    for col in "CDEFGHIJ":
        summary.column_dimensions[col].width = 11
    for col, title in enumerate(["Показатель", "Результат"], 1):
        cell = set_cell(summary, 5, col, title)
        cell.fill = PatternFill("solid", fgColor=report.accent)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    summary.row_dimensions[5].height = 28
    for i, (label, value) in enumerate(report.metrics.items(), 6):
        set_cell(summary, i, 1, label)
        set_cell(summary, i, 2, "нет данных" if value is None else value, MONEY if "₽" in label else '#,##0')
        summary.row_dimensions[i].height = 27
        if i % 2 == 0:
            for cell in summary[i][:2]:
                cell.fill = PatternFill("solid", fgColor="F2F5F8")
    notes = [report.subtitle, "Результаты рассчитаны Python. После изменения исходников запустите скрипт повторно.", *report.notes]
    start = max(23, len(report.metrics) + 9)
    for i, note in enumerate(notes, start):
        summary.merge_cells(start_row=i, start_column=1, end_row=i, end_column=10)
        cell = set_cell(summary, i, 1, note)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.font = Font(name="Arial", size=10, color="56677D")
        summary.row_dimensions[i].height = 33
    all_tables = report.tables + [Table("На проверку", ["Файл", "Строка файла", "Причина", "Исходные данные"], report.issues)]
    for number, table in enumerate(all_tables, 1):
        ws = book.create_sheet(table.name)
        base_sheet(ws, table.name, report.accent)
        for c, label in enumerate(table.headers, 1):
            cell = set_cell(ws, 5, c, label)
            cell.fill = PatternFill("solid", fgColor=report.accent)
            cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = Border(right=Side(style="thin", color="FFFFFF"))
            values = [str(row[c - 1]) for row in table.rows[:100] if row[c - 1] is not None]
            longest = max([len(label)] + [len(v) for v in values])
            width = min(max(longest + 3, 15), 38)
            if c - 1 in table.formats:
                width = max(len(label) + 3, 20)
            if table.name == "На проверку" and c == 4:
                width = 70
            ws.column_dimensions[get_column_letter(c)].width = width
        ws.row_dimensions[5].height = 34
        for r, values in enumerate(table.rows, 6):
            height = 25
            for c, value in enumerate(values, 1):
                cell = set_cell(ws, r, c, value, table.formats.get(c - 1))
                width = ws.column_dimensions[get_column_letter(c)].width
                if isinstance(value, str) and len(value) > width - 2:
                    cell.alignment = Alignment(wrap_text=True, vertical="center")
                    height = max(height, min(130, 17 * (len(value) // max(1, int(width - 3)) + 1)))
                if r % 2 == 0:
                    cell.fill = PatternFill("solid", fgColor="F2F5F8")
            ws.row_dimensions[r].height = height
        end = len(table.rows) + 5
        if table.rows:
            native_table = ExcelTable(displayName=f"ReportTable{number}", ref=f"A5:{get_column_letter(len(table.headers))}{end}")
            native_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=False)
            ws.add_table(native_table)
            ws.freeze_panes = "C6" if len(table.headers) > 8 else "A6"
        else:
            set_cell(ws, 7, 1, "Нет записей")
        ws.print_title_rows = "1:5"
        ws.print_area = f"A1:{get_column_letter(len(table.headers))}{max(end, 7)}"
    # A chart only where an additive, comparable metric tells a useful story.
    first = report.tables[0]
    chart_column = {"По месяцам": 4, "Категории": 4}.get(first.name)
    if chart_column and first.rows:
        ws = book[first.name]
        chart = BarChart()
        chart.title = "Выручка, ₽"
        chart.y_axis.title = "Рубли"
        chart.y_axis.scaling.min = 0
        chart.add_data(Reference(ws, min_col=chart_column, min_row=5, max_row=5 + len(first.rows)), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=6, max_row=5 + len(first.rows)))
        chart.legend = None
        chart.height, chart.width = 9, 16
        chart.style = 10
        chart.series[0].graphicalProperties.solidFill = report.accent
        summary.add_chart(chart, "D5")
    book.properties.title = report.title
    book.properties.creator = "Python Automation Portfolio"
    book.properties.description = "Учебные данные. Результаты работы Python-скрипта."
    book.save(path)
    book.close()


def export_report(report: Report, output: Path):
    output.mkdir(parents=True, exist_ok=True)
    # Build everything first. A validation/export failure leaves existing results intact.
    with tempfile.TemporaryDirectory(prefix=".build-", dir=output.parent) as temp:
        staging = Path(temp)
        write_xlsx(report, staging / "report.xlsx")
        tables = report.tables + [Table("На проверку", ["Файл", "Строка файла", "Причина", "Исходные данные"], report.issues)]
        for table in tables:
            with (staging / f"{table.name}.csv").open("w", encoding="utf-8-sig", newline="") as stream:
                writer = csv.writer(stream, delimiter=";")
                writer.writerow(table.headers)
                writer.writerows([[safe_csv(value) for value in row] for row in table.rows])
        payload = asdict(report)
        (staging / "result.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2, default=json_value) + "\n", encoding="utf-8")
        for file in staging.iterdir():
            os.replace(file, output / file.name)

