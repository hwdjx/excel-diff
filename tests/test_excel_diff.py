from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import pytest
from openpyxl import Workbook, load_workbook

from app.services.excel_diff import compare_workbooks, write_diff_report


def make_workbook(path: Path, rows_by_sheet: dict[str, list[list[object]]]) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    for sheet_name, rows in rows_by_sheet.items():
        ws = wb.create_sheet(sheet_name)
        for row_index in range(1, 5):
            ws.cell(row_index, 1, value=f"template-{row_index}")
        for offset, row in enumerate(rows, start=5):
            for column_index, value in enumerate(row, start=1):
                ws.cell(offset, column_index, value=value)
    wb.save(path)


def add_cached_formula_value(path: Path, cell: str, cached_value: object) -> None:
    with ZipFile(path, "r") as source:
        entries = {name: source.read(name) for name in source.namelist()}

    sheet_xml = entries["xl/worksheets/sheet1.xml"].decode("utf-8")
    sheet_xml = sheet_xml.replace(f'<c r="{cell}"><f>1+2</f><v /></c>', f'<c r="{cell}"><f>1+2</f><v>{cached_value}</v></c>')
    sheet_xml = sheet_xml.replace(f'<c r="{cell}"><f>2+2</f><v /></c>', f'<c r="{cell}"><f>2+2</f><v>{cached_value}</v></c>')
    entries["xl/worksheets/sheet1.xml"] = sheet_xml.encode("utf-8")

    with ZipFile(path, "w", ZIP_DEFLATED) as target:
        for name, content in entries.items():
            target.writestr(name, content)


def test_compare_added_deleted_modified_and_unchanged(tmp_path):
    old_path = tmp_path / "old.xlsx"
    new_path = tmp_path / "new.xlsx"
    make_workbook(
        old_path,
        {
            "ItemConfig": [
                [1001, "A", 1],
                [1002, "B", 2],
                [1003, "C", 3],
            ]
        },
    )
    make_workbook(
        new_path,
        {
            "ItemConfig": [
                [1001, "A", 1],
                [1002, "B+", 2],
                [1004, "D", 4],
            ]
        },
    )

    result = compare_workbooks(old_path, new_path)
    sheet = result["sheets"][0]

    assert result["totals"] == {"added": 1, "deleted": 1, "modified": 1, "unchanged": 1}
    assert sheet["added_rows"][0]["id"] == "1004"
    assert sheet["deleted_rows"][0]["id"] == "1003"
    assert sheet["modified_rows"][0]["id"] == "1002"
    assert sheet["modified_rows"][0]["changes"][0]["column"] == "B"


def test_duplicate_id_uses_occurrence_suffix_and_warns(tmp_path):
    old_path = tmp_path / "old.xlsx"
    new_path = tmp_path / "new.xlsx"
    make_workbook(old_path, {"ItemConfig": [[1001, "A"], [1001, "B"]]})
    make_workbook(new_path, {"ItemConfig": [[1001, "A"], [1001, "B+"]]})

    result = compare_workbooks(old_path, new_path)

    assert "重复 ID" in result["warnings"][0]
    assert result["totals"]["modified"] == 1
    assert result["sheets"][0]["modified_rows"][0]["display_id"] == "1001 #2"


def test_formula_cells_use_cached_values_for_web_changes(tmp_path):
    old_path = tmp_path / "old.xlsx"
    new_path = tmp_path / "new.xlsx"
    make_workbook(old_path, {"ItemConfig": [[1001, "=1+2"]]})
    make_workbook(new_path, {"ItemConfig": [[1001, "=2+2"]]})
    add_cached_formula_value(old_path, "B5", 3)
    add_cached_formula_value(new_path, "B5", 4)

    result = compare_workbooks(old_path, new_path)
    change = result["sheets"][0]["modified_rows"][0]["changes"][0]

    assert change["column"] == "B"
    assert change["old_value"] == "3"
    assert change["new_value"] == "4"
    assert not result["warnings"]


def test_report_marks_changed_cells(tmp_path):
    old_path = tmp_path / "old.xlsx"
    new_path = tmp_path / "new.xlsx"
    report_path = tmp_path / "report.xlsx"
    make_workbook(old_path, {"ItemConfig": [[1001, "A"], [1002, "B"]]})
    make_workbook(new_path, {"ItemConfig": [[1001, "A+"], [1003, "C"]]})

    result = compare_workbooks(old_path, new_path)
    write_diff_report(old_path, new_path, result, report_path)

    wb = load_workbook(report_path)
    assert "Summary" in wb.sheetnames
    assert "Change Details" in wb.sheetnames
    ws = wb["ItemConfig"]
    modified_row = 6
    assert ws.cell(modified_row, 1).value == "Modified"
    assert ws.cell(modified_row, 4).fill.fgColor.rgb == "00FFEB9C"
