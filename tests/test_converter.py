from __future__ import annotations

import codecs
from pathlib import Path

import pytest
from openpyxl import load_workbook

from converter import ConversionError, convert_csv_to_xlsx


def _sheet_rows(workbook_path: Path, sheet_name: str):
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        return [list(row) for row in workbook[sheet_name].iter_rows(values_only=True)]
    finally:
        workbook.close()


def test_long_numbers_become_text_and_safe_numbers_remain_numeric(tmp_path):
    csv_path = tmp_path / "input.csv"
    csv_path.write_text(
        "id,name,amount,code,note\n"
        "123456789012345678901234567890,Alice,12.5,000123,plain\n"
        "98765432109876543210,Bob,0.1234567890123456,+42,=1+1\n"
        "123456789012345,Carol,1e5,123456789012345678901234567890,\n",
        encoding="utf-8",
    )
    output_path = tmp_path / "output.xlsx"

    stats = convert_csv_to_xlsx(csv_path, output_path)

    assert stats.data_rows == 3
    assert stats.sheets == 1
    assert stats.long_numbers_preserved == 4

    workbook = load_workbook(output_path)
    try:
        sheet = workbook["Data"]

        # Longer than 15 digits: stored as text, exactly as supplied.
        assert sheet["A2"].value == "123456789012345678901234567890"
        assert sheet["A2"].data_type == "s"
        assert sheet["A3"].value == "98765432109876543210"
        assert sheet["A3"].data_type == "s"
        assert sheet["C3"].value == "0.1234567890123456"
        assert sheet["C3"].data_type == "s"
        assert sheet["D4"].value == "123456789012345678901234567890"
        assert sheet["D4"].data_type == "s"

        # Exactly 15 digits: still safe as an Excel number.
        assert sheet["A4"].value == 123456789012345
        assert sheet["A4"].data_type == "n"

        # Ordinary numbers stay numeric.
        assert sheet["C2"].value == 12.5
        assert sheet["C2"].data_type == "n"

        # Leading zeros, a leading plus, and exponent notation are preserved.
        assert sheet["D2"].value == "000123"
        assert sheet["D2"].data_type == "s"
        assert sheet["D3"].value == "+42"
        assert sheet["D3"].data_type == "s"
        assert sheet["C4"].value == "1e5"
        assert sheet["C4"].data_type == "s"

        # Formula-looking values are written as literal strings.
        assert sheet["E3"].value == "=1+1"
        assert sheet["E3"].data_type == "s"
    finally:
        workbook.close()


def test_splits_sheets_at_excel_row_limit_and_repeats_header(tmp_path):
    csv_path = tmp_path / "split.csv"
    csv_path.write_text(
        "id,value\n" + "".join(f"{index},row-{index}\n" for index in range(1, 8)),
        encoding="utf-8",
    )
    output_path = tmp_path / "split.xlsx"

    stats = convert_csv_to_xlsx(csv_path, output_path, max_rows_per_sheet=3)

    assert stats.data_rows == 7
    assert stats.sheets == 4

    workbook = load_workbook(output_path, read_only=True, data_only=True)
    try:
        assert workbook.sheetnames == ["Data", "Data 2", "Data 3", "Data 4"]

        rows_by_sheet = [
            [list(row) for row in workbook[name].iter_rows(values_only=True)]
            for name in workbook.sheetnames
        ]
        assert [len(rows) for rows in rows_by_sheet] == [3, 3, 3, 2]

        for rows in rows_by_sheet:
            assert rows[0] == ["id", "value"]

        assert rows_by_sheet[0][1][0] == 1
        assert rows_by_sheet[1][1][0] == 3
        assert rows_by_sheet[2][1][0] == 5
        assert rows_by_sheet[3][1][0] == 7
    finally:
        workbook.close()


def test_without_header_does_not_repeat_first_row(tmp_path):
    csv_path = tmp_path / "no-header.csv"
    csv_path.write_text("a,1\nb,2\nc,3\nd,4\ne,5\n", encoding="utf-8")
    output_path = tmp_path / "no-header.xlsx"

    stats = convert_csv_to_xlsx(
        csv_path,
        output_path,
        max_rows_per_sheet=2,
        first_row_as_header=False,
    )

    assert stats.data_rows == 5
    assert stats.sheets == 3

    workbook = load_workbook(output_path, read_only=True, data_only=True)
    try:
        rows_by_sheet = [
            [list(row) for row in workbook[name].iter_rows(values_only=True)]
            for name in workbook.sheetnames
        ]
        first_column = [
            int(row[0]) if str(row[0]).isdigit() else row[0]
            for rows in rows_by_sheet
            for row in rows
        ]
        assert [str(value) for value in first_column] == ["a", "b", "c", "d", "e"]
        assert [len(rows) for rows in rows_by_sheet] == [2, 2, 1]
    finally:
        workbook.close()


def test_detects_utf8_bom_and_semicolon_delimiter(tmp_path):
    csv_path = tmp_path / "utf8-bom.csv"
    csv_path.write_bytes(
        codecs.BOM_UTF8
        + "id;name\n12345678901234567890;Zoë\n".encode("utf-8")
    )
    output_path = tmp_path / "utf8-bom.xlsx"

    convert_csv_to_xlsx(csv_path, output_path)

    workbook = load_workbook(output_path, read_only=True, data_only=True)
    try:
        rows = [list(row) for row in workbook["Data"].iter_rows(values_only=True)]
    finally:
        workbook.close()

    assert rows == [["id", "name"], ["12345678901234567890", "Zoë"]]


def test_detects_utf16_and_tab_delimiter(tmp_path):
    csv_path = tmp_path / "utf16.csv"
    csv_path.write_bytes(
        "id\tname\n12345678901234567890\tZoë\n".encode("utf-16")
    )
    output_path = tmp_path / "utf16.xlsx"

    convert_csv_to_xlsx(csv_path, output_path)

    rows = _sheet_rows(output_path, "Data")
    assert rows == [["id", "name"], ["12345678901234567890", "Zoë"]]


def test_falls_back_to_cp1252(tmp_path):
    csv_path = tmp_path / "cp1252.csv"
    csv_path.write_bytes("id,name\n1,André\n".encode("cp1252"))
    output_path = tmp_path / "cp1252.xlsx"

    convert_csv_to_xlsx(csv_path, output_path)

    rows = _sheet_rows(output_path, "Data")
    assert rows == [["id", "name"], [1, "André"]]


def test_rejects_cells_longer_than_excel_limit(tmp_path):
    csv_path = tmp_path / "too-long.csv"
    csv_path.write_text("value\n" + ("x" * 32_768) + "\n", encoding="utf-8")
    output_path = tmp_path / "too-long.xlsx"

    with pytest.raises(ConversionError, match="32,767"):
        convert_csv_to_xlsx(csv_path, output_path)


def test_rejects_cells_exceeding_utf16_cell_limit(tmp_path):
    # 20,000 emoji are 20,000 Python characters but 40,000 UTF-16 units,
    # which exceeds Excel's 32,767 unit cell limit.
    csv_path = tmp_path / "too-long-utf16.csv"
    csv_path.write_text("value\n" + ("😀" * 20_000) + "\n", encoding="utf-8")
    output_path = tmp_path / "too-long-utf16.xlsx"

    with pytest.raises(ConversionError, match="32,767"):
        convert_csv_to_xlsx(csv_path, output_path)


def test_empty_csv_creates_an_empty_workbook(tmp_path):
    csv_path = tmp_path / "empty.csv"
    csv_path.write_bytes(b"")
    output_path = tmp_path / "empty.xlsx"

    stats = convert_csv_to_xlsx(csv_path, output_path)

    assert stats.data_rows == 0
    assert stats.sheets == 1
    assert stats.cells_written == 0
