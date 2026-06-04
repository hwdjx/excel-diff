from __future__ import annotations

from copy import copy
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

DATA_START_ROW = 5

ADD_FILL = PatternFill("solid", fgColor="C6EFCE")
DELETE_FILL = PatternFill("solid", fgColor="FFC7CE")
MODIFY_FILL = PatternFill("solid", fgColor="FFEB9C")
HEADER_FILL = PatternFill("solid", fgColor="D9EAF7")
TITLE_FONT = Font(bold=True)


class CompareError(Exception):
    """User-facing validation error."""


@dataclass(frozen=True)
class RowRecord:
    row_number: int
    record_id: str
    occurrence: int
    values: list[Any]

    @property
    def display_id(self) -> str:
        return self.record_id if self.occurrence == 1 else f"{self.record_id} #{self.occurrence}"


def compare_workbooks(old_path: Path, new_path: Path) -> dict[str, Any]:
    old_formula_wb = _load_workbook(old_path)
    new_formula_wb = _load_workbook(new_path)
    old_value_wb = _load_workbook(old_path, data_only=True)
    new_value_wb = _load_workbook(new_path, data_only=True)

    sheet_names = list(dict.fromkeys([*old_formula_wb.sheetnames, *new_formula_wb.sheetnames]))
    sheets = []
    totals = {"added": 0, "deleted": 0, "modified": 0, "unchanged": 0}
    warnings = []

    for sheet_name in sheet_names:
        old_ws = old_value_wb[sheet_name] if sheet_name in old_value_wb.sheetnames else None
        new_ws = new_value_wb[sheet_name] if sheet_name in new_value_wb.sheetnames else None
        old_formula_ws = old_formula_wb[sheet_name] if sheet_name in old_formula_wb.sheetnames else None
        new_formula_ws = new_formula_wb[sheet_name] if sheet_name in new_formula_wb.sheetnames else None

        old_rows = _index_rows(old_ws, sheet_name, "旧表", warnings, old_formula_ws) if old_ws else {}
        new_rows = _index_rows(new_ws, sheet_name, "新表", warnings, new_formula_ws) if new_ws else {}
        max_column = max(
            old_ws.max_column if old_ws else 0,
            new_ws.max_column if new_ws else 0,
            old_formula_ws.max_column if old_formula_ws else 0,
            new_formula_ws.max_column if new_formula_ws else 0,
            _max_row_width(old_rows),
            _max_row_width(new_rows),
        )

        added = []
        deleted = []
        modified = []
        unchanged = []
        cell_changes = []

        for record_id in sorted(new_rows.keys() - old_rows.keys(), key=_natural_key):
            record = new_rows[record_id]
            added.append(_row_summary(record, max_column))

        for record_id in sorted(old_rows.keys() - new_rows.keys(), key=_natural_key):
            record = old_rows[record_id]
            deleted.append(_row_summary(record, max_column))

        for record_id in sorted(old_rows.keys() & new_rows.keys(), key=_natural_key):
            old_record = old_rows[record_id]
            new_record = new_rows[record_id]
            changes = _compare_row_values(old_record.values, new_record.values, max_column)
            if changes:
                change_items = []
                for column_index, old_value, new_value in changes:
                    item = {
                        "id": record_id,
                        "display_id": new_record.display_id,
                        "column": get_column_letter(column_index),
                        "column_index": column_index,
                        "old_value": _display_value(old_value),
                        "new_value": _display_value(new_value),
                    }
                    change_items.append(item)
                    cell_changes.append(item)

                modified.append(
                    {
                        "id": record_id,
                        "display_id": new_record.display_id,
                        "old_row": old_record.row_number,
                        "new_row": new_record.row_number,
                        "changes": change_items,
                    }
                )
            else:
                unchanged.append(record_id)

        summary = {
            "added": len(added),
            "deleted": len(deleted),
            "modified": len(modified),
            "unchanged": len(unchanged),
        }
        for key, value in summary.items():
            totals[key] += value

        sheets.append(
            {
                "sheet_name": sheet_name,
                "max_column": max_column,
                "summary_counts": summary,
                "added_rows": added,
                "deleted_rows": deleted,
                "modified_rows": modified,
                "cell_changes": cell_changes,
            }
        )

    return {"sheets": sheets, "totals": totals, "warnings": warnings}


def write_diff_report(old_path: Path, new_path: Path, result: dict[str, Any], report_path: Path) -> None:
    old_formula_wb = _load_workbook(old_path)
    new_formula_wb = _load_workbook(new_path)
    old_value_wb = _load_workbook(old_path, data_only=True)
    new_value_wb = _load_workbook(new_path, data_only=True)
    report_wb = Workbook()
    report_wb.remove(report_wb.active)

    _write_summary_sheet(report_wb, result)
    _write_change_details_sheet(report_wb, result)

    for sheet_result in result["sheets"]:
        sheet_name = sheet_result["sheet_name"]
        source_ws = (
            new_formula_wb[sheet_name]
            if sheet_name in new_formula_wb.sheetnames
            else old_formula_wb[sheet_name]
        )
        old_rows = (
            _index_rows(
                old_value_wb[sheet_name],
                sheet_name,
                "旧表",
                [],
                old_formula_wb[sheet_name],
            )
            if sheet_name in old_value_wb.sheetnames
            else {}
        )
        new_rows = (
            _index_rows(
                new_value_wb[sheet_name],
                sheet_name,
                "新表",
                [],
                new_formula_wb[sheet_name],
            )
            if sheet_name in new_value_wb.sheetnames
            else {}
        )
        report_ws = report_wb.create_sheet(_safe_sheet_title(sheet_name))

        max_column = sheet_result["max_column"]
        report_ws.cell(row=1, column=1, value="ChangeType")
        report_ws.cell(row=1, column=2, value="RecordID")
        for column_index in range(1, max_column + 1):
            report_ws.cell(row=1, column=column_index + 2, value=get_column_letter(column_index))
        _style_header_row(report_ws, 1, max_column + 2)

        template_row = 2
        for source_row in range(1, min(DATA_START_ROW, source_ws.max_row + 1)):
            report_ws.cell(row=template_row, column=1, value="Template")
            report_ws.cell(row=template_row, column=2, value="")
            for column_index in range(1, max_column + 1):
                _copy_cell(source_ws.cell(source_row, column_index), report_ws.cell(template_row, column_index + 2))
            template_row += 1

        current_row = max(template_row, DATA_START_ROW + 1)
        modified_ids = {item["id"]: item for item in sheet_result["modified_rows"]}
        added_ids = {item["id"] for item in sheet_result["added_rows"]}
        deleted_ids = {item["id"] for item in sheet_result["deleted_rows"]}
        ordered_ids = _ordered_report_ids(old_rows, new_rows)

        for record_id in ordered_ids:
            if record_id in deleted_ids:
                record = old_rows[record_id]
                _write_report_row(report_ws, current_row, "Deleted", record, max_column, DELETE_FILL)
            elif record_id in added_ids:
                record = new_rows[record_id]
                _write_report_row(report_ws, current_row, "Added", record, max_column, ADD_FILL)
            elif record_id in modified_ids:
                record = new_rows[record_id]
                _write_report_row(report_ws, current_row, "Modified", record, max_column, None)
                for change in modified_ids[record_id]["changes"]:
                    report_ws.cell(current_row, change["column_index"] + 2).fill = MODIFY_FILL
            else:
                record = new_rows[record_id]
                _write_report_row(report_ws, current_row, "Unchanged", record, max_column, None)
            current_row += 1

        _autosize_columns(report_ws)

    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_wb.save(report_path)


def _load_workbook(path: Path, data_only: bool = False):
    try:
        return load_workbook(path, data_only=data_only)
    except Exception as exc:
        raise CompareError(f"无法读取 Excel 文件：{path.name}") from exc


def _index_rows(
    ws,
    sheet_name: str,
    label: str,
    warnings: list[str],
    formula_ws=None,
) -> dict[str, RowRecord]:
    rows: dict[str, RowRecord] = {}
    id_counts: dict[str, int] = {}
    duplicate_ids: set[str] = set()
    uncached_formulas: list[str] = []
    max_column = max(ws.max_column, formula_ws.max_column if formula_ws else 0)

    max_row = max(ws.max_row, formula_ws.max_row if formula_ws else 0)
    for row_number in range(DATA_START_ROW, max_row + 1):
        row_values = [
            _resolved_cell_value(ws, formula_ws, row_number, column_index, uncached_formulas)
            for column_index in range(1, max_column + 1)
        ]
        record_id = _normalize_id(row_values[0] if row_values else None)
        if not record_id:
            continue
        occurrence = id_counts.get(record_id, 0) + 1
        id_counts[record_id] = occurrence
        if occurrence > 1:
            duplicate_ids.add(record_id)
        key = record_id if occurrence == 1 else f"{record_id}#{occurrence}"
        rows[key] = RowRecord(
            row_number=row_number,
            record_id=record_id,
            occurrence=occurrence,
            values=row_values,
        )

    if duplicate_ids:
        duplicate_text = ", ".join(sorted(duplicate_ids, key=_natural_key)[:10])
        warnings.append(f"{label} sheet「{sheet_name}」存在重复 ID，已按出现顺序匹配：{duplicate_text}")
    if uncached_formulas:
        sample = ", ".join(uncached_formulas[:10])
        warnings.append(
            f"{label} sheet「{sheet_name}」有公式缺少缓存结果，已回退显示公式文本。"
            f"如需显示具体内容，请用 Excel 打开并保存后再上传。位置示例：{sample}"
        )

    return rows


def _resolved_cell_value(ws, formula_ws, row_number: int, column_index: int, uncached_formulas: list[str]) -> Any:
    value = ws.cell(row_number, column_index).value
    formula_value = formula_ws.cell(row_number, column_index).value if formula_ws else None
    if value is not None:
        return value
    if isinstance(formula_value, str) and formula_value.startswith("="):
        uncached_formulas.append(f"{get_column_letter(column_index)}{row_number}")
        return formula_value
    return formula_value


def _normalize_id(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _normalize_value(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _display_value(value: Any) -> str:
    return _normalize_value(value)


def _compare_row_values(old_values: list[Any], new_values: list[Any], max_column: int) -> list[tuple[int, Any, Any]]:
    changes = []
    for index in range(max_column):
        old_value = old_values[index] if index < len(old_values) else None
        new_value = new_values[index] if index < len(new_values) else None
        if _normalize_value(old_value) != _normalize_value(new_value):
            changes.append((index + 1, old_value, new_value))
    return changes


def _row_summary(record: RowRecord, max_column: int) -> dict[str, Any]:
    return {
        "id": record.display_id,
        "row": record.row_number,
        "preview": [_display_value(value) for value in record.values[: min(max_column, 8)]],
    }


def _max_row_width(rows: dict[str, RowRecord]) -> int:
    return max((len(record.values) for record in rows.values()), default=0)


def _natural_key(value: str) -> tuple[int, Any]:
    text = str(value)
    return (0, int(text)) if text.isdigit() else (1, text)


def _safe_sheet_title(title: str) -> str:
    invalid_chars = set("[]:*?/\\")
    cleaned = "".join("_" if char in invalid_chars else char for char in title)
    return cleaned[:31] or "Sheet"


def _style_header_row(ws, row: int, max_column: int) -> None:
    for column_index in range(1, max_column + 1):
        cell = ws.cell(row, column_index)
        cell.fill = HEADER_FILL
        cell.font = TITLE_FONT


def _write_summary_sheet(wb, result: dict[str, Any]) -> None:
    ws = wb.create_sheet("Summary")
    headers = ["Sheet", "Added", "Deleted", "Modified", "Unchanged"]
    ws.append(headers)
    _style_header_row(ws, 1, len(headers))

    for sheet in result["sheets"]:
        counts = sheet["summary_counts"]
        ws.append(
            [
                sheet["sheet_name"],
                counts["added"],
                counts["deleted"],
                counts["modified"],
                counts["unchanged"],
            ]
        )

    ws.append([])
    ws.append(
        [
            "Total",
            result["totals"]["added"],
            result["totals"]["deleted"],
            result["totals"]["modified"],
            result["totals"]["unchanged"],
        ]
    )
    for cell in ws[ws.max_row]:
        cell.font = TITLE_FONT
    _autosize_columns(ws)


def _write_change_details_sheet(wb, result: dict[str, Any]) -> None:
    ws = wb.create_sheet("Change Details")
    headers = ["Sheet", "RecordID", "Column", "OldValue", "NewValue"]
    ws.append(headers)
    _style_header_row(ws, 1, len(headers))

    for sheet in result["sheets"]:
        for change in sheet["cell_changes"]:
            ws.append(
                [
                    sheet["sheet_name"],
                    change["display_id"],
                    change["column"],
                    change["old_value"],
                    change["new_value"],
                ]
            )
    _autosize_columns(ws)


def _ordered_report_ids(old_rows: dict[str, RowRecord], new_rows: dict[str, RowRecord]) -> list[str]:
    ids = []
    seen = set()
    for record_id in sorted(old_rows, key=lambda key: old_rows[key].row_number):
        ids.append(record_id)
        seen.add(record_id)
    for record_id in sorted(new_rows, key=lambda key: new_rows[key].row_number):
        if record_id not in seen:
            ids.append(record_id)
    return ids


def _write_report_row(ws, row: int, change_type: str, record: RowRecord, max_column: int, fill) -> None:
    ws.cell(row, 1, value=change_type)
    ws.cell(row, 2, value=record.display_id)
    for column_index in range(1, max_column + 1):
        value = record.values[column_index - 1] if column_index <= len(record.values) else None
        ws.cell(row, column_index + 2, value=value)
    if fill:
        for column_index in range(1, max_column + 3):
            ws.cell(row, column_index).fill = fill


def _copy_cell(source, target) -> None:
    target.value = source.value
    if source.has_style:
        target.font = copy(source.font)
        target.fill = copy(source.fill)
        target.border = copy(source.border)
        target.alignment = copy(source.alignment)
        target.number_format = source.number_format
        target.protection = copy(source.protection)


def _autosize_columns(ws) -> None:
    for column_cells in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, min(len(value), 60))
        ws.column_dimensions[column_letter].width = max(10, min(max_length + 2, 62))
