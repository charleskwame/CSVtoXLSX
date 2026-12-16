"""Streaming CSV to XLSX conversion.

The converter is deliberately built around streaming:

* The CSV file is read incrementally with ``csv.reader``.
* XLSX data is written with XlsxWriter in ``constant_memory`` mode.
* Rows are split across worksheets if the CSV exceeds Excel's row limit.

Numeric-looking values with more than 15 digits are written as strings so
Excel stores them as text and never rounds them or shows them in scientific
notation.
"""

from __future__ import annotations

import codecs
import csv
import re
from dataclasses import dataclass
from itertools import chain
from pathlib import Path
from typing import Iterable, Iterator, Sequence

import xlsxwriter

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384
EXCEL_MAX_CELL_CHARS = 32_767
MAX_SAFE_DIGITS = 15

# Only plain integers and decimals are considered for numeric conversion.
# Exponent notation ("1e20") is intentionally left as text so the original
# representation is preserved and Excel does not switch to scientific display.
_NUMBER_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$")

_TEXT = 0
_NUMBER = 1
_LONG_NUMBER = 2


class ConversionError(Exception):
    """Raised when a CSV cannot be converted to XLSX."""


@dataclass(frozen=True)
class ConversionStats:
    """Summary of a completed conversion."""

    data_rows: int
    sheets: int
    cells_written: int
    long_numbers_preserved: int


def convert_csv_to_xlsx(
    source: str | Path,
    destination: str | Path,
    *,
    max_rows_per_sheet: int = EXCEL_MAX_ROWS,
    first_row_as_header: bool = True,
) -> ConversionStats:
    """Convert a CSV file into an XLSX workbook.

    Args:
        source: Path to the input CSV.
        destination: Path where the XLSX file should be written.
        max_rows_per_sheet: Total rows per worksheet, including a repeated
            header row. Must be between 1 and 1,048,576.
        first_row_as_header: Treat the first CSV row as a header. When the
            data is split across worksheets, the header is repeated on each
            worksheet and written as text.
    """

    source_path = Path(source)
    destination_path = Path(destination)

    if not source_path.is_file():
        raise ConversionError(f"Input file not found: {source_path}")
    if max_rows_per_sheet < 1 or max_rows_per_sheet > EXCEL_MAX_ROWS:
        raise ValueError(f"max_rows_per_sheet must be between 1 and {EXCEL_MAX_ROWS}")
    if first_row_as_header and max_rows_per_sheet < 2:
        raise ValueError("max_rows_per_sheet must be at least 2 when a header is used")

    destination_path.parent.mkdir(parents=True, exist_ok=True)

    sample = _read_sample(source_path)
    detected_encoding = _detect_encoding(sample)

    # A UTF-8 file with invalid bytes later on is usually a Windows-1252 file.
    # Retry with cp1252 if and only if we did not see a UTF-8 BOM.
    encodings = [detected_encoding]
    if detected_encoding == "utf-8":
        encodings.append("cp1252")

    last_unicode_error: UnicodeDecodeError | None = None
    for encoding in encodings:
        sample_text = _decode_sample(sample, encoding)
        delimiter = _detect_delimiter(sample_text)
        try:
            return _convert_with_settings(
                source_path,
                destination_path,
                encoding=encoding,
                delimiter=delimiter,
                max_rows_per_sheet=max_rows_per_sheet,
                first_row_as_header=first_row_as_header,
            )
        except UnicodeDecodeError as exc:
            last_unicode_error = exc
            _unlink_quietly(destination_path)
        except Exception:
            _unlink_quietly(destination_path)
            raise

    raise ConversionError(
        "The CSV file could not be decoded. Save it as UTF-8 and try again."
    ) from last_unicode_error


def _unlink_quietly(path: Path) -> None:
    try:
        path.unlink(missing_ok=True)
    except OSError:
        pass


def _read_sample(path: Path, size: int = 64 * 1024) -> bytes:
    with path.open("rb") as file_handle:
        return file_handle.read(size)


def _detect_encoding(sample: bytes) -> str:
    if sample.startswith((codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE)):
        return "utf-32"
    if sample.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        return "utf-16"
    if sample.startswith(codecs.BOM_UTF8):
        return "utf-8-sig"

    try:
        # final=False allows the sample to end part-way through a UTF-8
        # character without raising a false decoding error.
        codecs.getincrementaldecoder("utf-8")().decode(sample, final=False)
        return "utf-8"
    except UnicodeDecodeError:
        return "cp1252"


def _decode_sample(sample: bytes, encoding: str) -> str:
    decoder = codecs.getincrementaldecoder(encoding)(errors="replace")
    return decoder.decode(sample, final=False)


def _detect_delimiter(sample_text: str) -> str:
    if not sample_text.strip():
        return ","
    try:
        return csv.Sniffer().sniff(sample_text, delimiters=",;\t|").delimiter
    except csv.Error:
        return ","


def _convert_with_settings(
    source_path: Path,
    destination_path: Path,
    *,
    encoding: str,
    delimiter: str,
    max_rows_per_sheet: int,
    first_row_as_header: bool,
) -> ConversionStats:
    options: dict[str, object] = {
        "constant_memory": True,
        "strings_to_numbers": False,
        "strings_to_formulas": False,
        "strings_to_urls": False,
        "tmpdir": str(destination_path.parent),
    }

    workbook = xlsxwriter.Workbook(str(destination_path), options)
    try:
        with source_path.open("r", encoding=encoding, newline="") as csv_file:
            reader = csv.reader(csv_file, delimiter=delimiter)
            stats = _populate_workbook(
                workbook,
                reader,
                max_rows_per_sheet=max_rows_per_sheet,
                first_row_as_header=first_row_as_header,
            )
    except UnicodeDecodeError:
        _close_quietly(workbook)
        raise
    except ConversionError:
        _close_quietly(workbook)
        raise
    except csv.Error as exc:
        _close_quietly(workbook)
        raise ConversionError(
            "The CSV could not be parsed. Check for a malformed row or a cell "
            f"larger than Excel's {EXCEL_MAX_CELL_CHARS:,} character limit."
        ) from exc
    except Exception:
        _close_quietly(workbook)
        raise

    try:
        workbook.close()
    except Exception as exc:
        raise ConversionError("The XLSX file could not be finalized.") from exc

    return stats


def _close_quietly(workbook: xlsxwriter.Workbook) -> None:
    try:
        workbook.close()
    except Exception:
        # The original error is more useful than an error raised while
        # closing a partially written workbook.
        pass


def _populate_workbook(
    workbook: xlsxwriter.Workbook,
    reader: Iterator[Sequence[str]],
    *,
    max_rows_per_sheet: int,
    first_row_as_header: bool,
) -> ConversionStats:
    try:
        first_record = list(next(reader))
    except StopIteration:
        workbook.add_worksheet("Data")
        return ConversionStats(
            data_rows=0,
            sheets=1,
            cells_written=0,
            long_numbers_preserved=0,
        )

    if first_row_as_header:
        header_row: list[str] | None = first_record
        rows: Iterable[Sequence[str]] = reader
        first_data_row_number = 2
    else:
        header_row = None
        rows = chain((first_record,), reader)
        first_data_row_number = 1

    sheet_number = 1
    worksheet = workbook.add_worksheet(_sheet_name(sheet_number))
    current_row = 0
    cells_written = 0
    long_numbers_preserved = 0

    if header_row is not None:
        cells_written += _write_text_row(
            worksheet,
            row_index=0,
            fields=header_row,
            csv_row_number=1,
        )
        current_row = 1

    data_rows = 0
    for offset, fields in enumerate(rows):
        csv_row_number = first_data_row_number + offset

        if current_row >= max_rows_per_sheet:
            sheet_number += 1
            worksheet = workbook.add_worksheet(_sheet_name(sheet_number))
            current_row = 0
            if header_row is not None:
                cells_written += _write_text_row(
                    worksheet,
                    row_index=0,
                    fields=header_row,
                    csv_row_number=1,
                )
                current_row = 1

        row_cells, row_long_numbers = _write_data_row(
            worksheet,
            row_index=current_row,
            fields=fields,
            csv_row_number=csv_row_number,
        )
        cells_written += row_cells
        long_numbers_preserved += row_long_numbers
        current_row += 1
        data_rows += 1

    return ConversionStats(
        data_rows=data_rows,
        sheets=sheet_number,
        cells_written=cells_written,
        long_numbers_preserved=long_numbers_preserved,
    )


def _sheet_name(sheet_number: int) -> str:
    return "Data" if sheet_number == 1 else f"Data {sheet_number}"


def _check_row_width(fields: Sequence[str], csv_row_number: int) -> None:
    if len(fields) > EXCEL_MAX_COLUMNS:
        raise ConversionError(
            f"CSV row {csv_row_number:,} has {len(fields):,} columns. "
            f"Excel supports at most {EXCEL_MAX_COLUMNS:,} columns."
        )


def _write_text_row(
    worksheet: xlsxwriter.worksheet.Worksheet,
    *,
    row_index: int,
    fields: Sequence[str],
    csv_row_number: int,
) -> int:
    _check_row_width(fields, csv_row_number)
    write_string = worksheet.write_string
    max_cell_chars = EXCEL_MAX_CELL_CHARS
    half_cell_limit = max_cell_chars // 2
    for column_index, value in enumerate(fields):
        value_length = len(value)
        if value_length > max_cell_chars or (
            value_length > half_cell_limit
            and len(value.encode("utf-16-le")) // 2 > max_cell_chars
        ):
            _raise_cell_too_long(csv_row_number, column_index)
        write_string(row_index, column_index, value)
    return len(fields)


def _write_data_row(
    worksheet: xlsxwriter.worksheet.Worksheet,
    *,
    row_index: int,
    fields: Sequence[str],
    csv_row_number: int,
) -> tuple[int, int]:
    _check_row_width(fields, csv_row_number)
    write_string = worksheet.write_string
    write_number = worksheet.write_number
    classify = _classify_cell
    max_cell_chars = EXCEL_MAX_CELL_CHARS
    half_cell_limit = max_cell_chars // 2
    long_numbers = 0

    for column_index, value in enumerate(fields):
        value_length = len(value)
        if value_length > max_cell_chars or (
            value_length > half_cell_limit
            and len(value.encode("utf-16-le")) // 2 > max_cell_chars
        ):
            _raise_cell_too_long(csv_row_number, column_index)

        kind, converted = classify(value)
        if kind == _NUMBER:
            write_number(row_index, column_index, converted)
        else:
            write_string(row_index, column_index, value)
            if kind == _LONG_NUMBER:
                long_numbers += 1

    return len(fields), long_numbers


def _raise_cell_too_long(csv_row_number: int, column_index: int) -> None:
    raise ConversionError(
        f"CSV row {csv_row_number:,}, column {column_index + 1:,} is longer "
        f"than Excel's {EXCEL_MAX_CELL_CHARS:,} character cell limit."
    )


def _classify_cell(value: str) -> tuple[int, str | int | float | None]:
    """Classify a CSV field as text, a safe number, or a long number.

    Returns ``(kind, converted_value)``. Long numbers are returned as kind
    ``_LONG_NUMBER`` so they can be written as text and counted. Numeric
    strings with leading zeros, a leading plus sign, or exponent notation are
    kept as text to preserve their exact representation.
    """

    if not value or _NUMBER_RE.fullmatch(value) is None:
        return _TEXT, None

    unsigned = value[1:] if value[0] in "+-" else value

    # The regex above guarantees ``unsigned`` contains only digits and at most
    # one decimal point, so the digit count is constant-time to compute.
    dot_index = unsigned.find(".")
    digit_count = len(unsigned) - (1 if dot_index >= 0 else 0)
    if digit_count > MAX_SAFE_DIGITS:
        return _LONG_NUMBER, None

    if value[0] == "+":
        return _TEXT, None

    integer_length = dot_index if dot_index >= 0 else len(unsigned)
    if integer_length > 1 and unsigned[0] == "0":
        return _TEXT, None

    if dot_index >= 0:
        return _NUMBER, float(value)

    return _NUMBER, int(value)
