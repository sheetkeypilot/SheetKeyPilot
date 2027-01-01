"""Bounded local spreadsheet input and new, formula-safe XLSX reports."""

from __future__ import annotations

import csv
import io
import json
import math
import os
import re
import tempfile
from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import Path
from typing import Any, Sequence
from zipfile import BadZipFile, ZipFile

MAX_BYTES = 20 * 1024**2
MAX_EXPANDED = 120 * 1024**2
MAX_ROWS = 50_000
MAX_COLS = 128
MAX_CELLS = 500_000
MAX_TEXT = 32_767
_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


class InputError(ValueError):
    """A validation or file operation failure safe to display to users."""


@dataclass(frozen=True)
class Row:
    source: str
    sheet: str
    row_number: int
    values: dict[str, Any]
    formula_fields: tuple[str, ...] = ()
    number_formats: dict[str, str] = field(default_factory=dict)
    error_fields: tuple[str, ...] = ()


@dataclass(frozen=True)
class Table:
    path: Path
    sheet: str
    headers: tuple[str, ...]
    rows: tuple[Row, ...]


def _checked_file(path: Path | str) -> Path:
    p = Path(path).expanduser()
    if p.suffix.lower() not in {".xlsx", ".csv"}:
        raise InputError("Select an .xlsx or .csv file (macro-enabled workbooks are not supported).")
    try:
        if not p.is_file():
            raise InputError(f"File not found: {p.name}")
        if p.stat().st_size > MAX_BYTES:
            raise InputError(f"File exceeds 20 MiB: {p.name}")
        return p.resolve()
    except OSError:
        raise InputError(f"Cannot access file: {p.name}") from None


def _check_archive(path: Path) -> None:
    """Reject oversized, encrypted, macro-enabled or XML-unsafe archives."""
    try:
        from defusedxml.ElementTree import iterparse
    except ImportError:
        raise InputError("Secure XLSX processing requires defusedxml; install project dependencies.") from None
    try:
        with ZipFile(path) as archive:
            infos = archive.infolist()
            names = [entry.filename for entry in infos]
            if len(infos) > 10_000 or len(set(names)) != len(names):
                raise InputError("Workbook has too many or duplicate archive entries.")
            if sum(entry.file_size for entry in infos) > MAX_EXPANDED:
                raise InputError("Unpacked workbook exceeds 120 MiB.")
            for entry in infos:
                name = entry.filename.lower()
                if entry.flag_bits & 1:
                    raise InputError("Encrypted workbook archives are not supported.")
                if "vbaproject" in name or name.startswith("xl/macrosheets/"):
                    raise InputError("Workbooks containing macros are not supported.")
                if name.endswith((".xml", ".rels")):
                    # Check all XML payloads, regardless of optional XML engines in openpyxl.
                    with archive.open(entry) as stream:
                        from openpyxl.utils.cell import coordinate_to_tuple
                        stack = []
                        count = 0
                        sheet_xml = name.startswith("xl/worksheets/") and name.endswith(".xml")
                        for event, elem in iterparse(stream, events=("start", "end"), forbid_dtd=True,
                                                     forbid_entities=True, forbid_external=True):
                            if event == "start":
                                stack.append(elem)
                                if sheet_xml:
                                    tag = elem.tag.rsplit("}", 1)[-1]
                                    ref = elem.get("r")
                                    if tag == "row" and ref and not 1 <= int(ref) <= MAX_ROWS:
                                        raise InputError("Worksheet contains an out-of-range row.")
                                    if tag == "c":
                                        count += 1
                                        if ref:
                                            row, col = coordinate_to_tuple(ref)
                                            if not (1 <= row <= MAX_ROWS and 1 <= col <= MAX_COLS):
                                                raise InputError("Worksheet contains an out-of-range cell.")
                                        if count > MAX_CELLS:
                                            raise InputError("Worksheet exceeds 500,000 cells.")
                            else:
                                stack.pop()
                                elem.clear()
                                if stack:
                                    stack[-1].remove(elem)
    except InputError:
        raise
    except Exception:
        raise InputError(f"Invalid or unsafe XLSX archive: {path.name}") from None


def _workbook(path: Path):
    _check_archive(path)
    from openpyxl import load_workbook
    try:
        return load_workbook(path, read_only=True, data_only=False, keep_links=False)
    except Exception:
        raise InputError(f"Cannot read workbook: {path.name}") from None


def list_sheets(path: Path | str) -> tuple[str, ...]:
    """Return worksheet names; CSV has a single synthetic worksheet named CSV."""
    p = _checked_file(path)
    if p.suffix.lower() == ".csv":
        return ("CSV",)
    wb = _workbook(p)
    try:
        return tuple(ws.title for ws in wb.worksheets)
    finally:
        wb.close()


def _headers(values: list[Any]) -> tuple[str, ...]:
    while values and values[-1] in (None, ""):
        values.pop()
    if not values:
        raise InputError("Header row is empty.")
    if any(v is None or not str(v).strip() for v in values):
        raise InputError("Header row contains an empty column name.")
    result = tuple(str(v).strip() for v in values)
    if len(set(v.casefold() for v in result)) != len(result):
        raise InputError("Header row contains duplicate column names.")
    return result


def _decode_csv(path: Path) -> str:
    raw = path.read_bytes()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = raw.decode("utf-16")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp1251")
    if "\x00" in text:
        raise InputError("Unsupported CSV encoding or binary file.")
    return text


def _load_csv(path: Path, header_row: int) -> Table:
    text = _decode_csv(path)
    sample = "\n".join(text.splitlines()[header_row - 1:header_row + 20])[:65_536]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        reader = csv.reader(io.StringIO(text, newline=""), dialect, strict=True)
    except csv.Error:
        # A single-column file is also valid CSV; comma is the conservative default.
        reader = csv.reader(io.StringIO(text, newline=""), delimiter=",", strict=True)
    headers: tuple[str, ...] | None = None
    rows = []
    cells = 0
    last_line = 0
    for fields in reader:
        number = last_line + 1
        last_line = reader.line_num
        cells += len(fields)
        if last_line > MAX_ROWS or len(fields) > MAX_COLS or cells > MAX_CELLS:
            raise InputError("CSV exceeds row, column or cell limits (50,000 / 128 / 500,000).")
        if number < header_row:
            if last_line >= header_row:
                raise InputError("Header row points inside a multiline CSV record.")
            continue
        if headers is None:
            headers = _headers(fields[:])
            continue
        if not any(value.strip() for value in fields):
            continue
        if len(fields) != len(headers):
            raise InputError(f"CSV row {number} has {len(fields)} fields; expected {len(headers)}.")
        rows.append(Row(path.name, "CSV", number, dict(zip(headers, fields))))
    if headers is None:
        raise InputError("Header row not found.")
    return Table(path, "CSV", headers, tuple(rows))


def _load_xlsx(path: Path, sheet: str | None, header_row: int) -> Table:
    wb = _workbook(path)
    try:
        names = [ws.title for ws in wb.worksheets]
        sheet = sheet if sheet is not None else (names[0] if names else "")
        if sheet not in names:
            raise InputError("Requested worksheet not found.")
        ws = wb[sheet]
        if (ws.max_row or 0) > MAX_ROWS or (ws.max_column or 0) > MAX_COLS:
            raise InputError("Sheet dimensions exceed limits (50,000 rows / 128 columns).")
        # Untrustworthy worksheet dimensions can conceal data. Read actual XML rows.
        ws.reset_dimensions()
        headers: tuple[str, ...] | None = None
        rows = []
        cells = 0
        for number, cells_in_row in enumerate(ws.iter_rows(), 1):
            values = [cell.value for cell in cells_in_row]
            cells += len(values)
            if number > MAX_ROWS or len(values) > MAX_COLS or cells > MAX_CELLS:
                raise InputError("Sheet exceeds row, column or cell limits (50,000 / 128 / 500,000).")
            if number < header_row:
                continue
            if headers is None:
                if any(getattr(cell, "data_type", None) in ("f", "e") for cell in cells_in_row):
                    raise InputError("Formula and Excel error headers are not supported.")
                headers = _headers(values[:])
                continue
            if not any(value is not None and str(value).strip() for value in values):
                continue
            if any(value not in (None, "") for value in values[len(headers):]):
                raise InputError(f"Worksheet row {number} has data beyond the named columns.")
            values = (values + [None] * len(headers))[:len(headers)]
            formulas = tuple(name for name, cell in zip(headers, cells_in_row)
                             if getattr(cell, "data_type", None) == "f")
            errors = tuple(name for name, cell in zip(headers, cells_in_row)
                           if getattr(cell, "data_type", None) == "e")
            formats = {name: cell.number_format for name, cell in zip(headers, cells_in_row)
                       if getattr(cell, "number_format", None)}
            rows.append(Row(path.name, sheet, number, dict(zip(headers, values)), formulas, formats, errors))
        if headers is None:
            raise InputError("Header row not found.")
        return Table(path, sheet, headers, tuple(rows))
    finally:
        wb.close()


def load_table(path: Path | str, sheet: str | None = None, header_row: int = 1) -> Table:
    """Load named headers, original rows and XLSX formula/format metadata without editing inputs."""
    p = _checked_file(path)
    if isinstance(header_row, bool) or not isinstance(header_row, int) or not 1 <= header_row <= MAX_ROWS:
        raise InputError("Header row must be an integer between 1 and 50,000.")
    try:
        if p.suffix.lower() == ".csv":
            if sheet not in (None, "CSV"):
                raise InputError("CSV worksheet name must be CSV.")
            return _load_csv(p, header_row)
        return _load_xlsx(p, sheet, header_row)
    except InputError:
        raise
    except Exception:
        raise InputError(f"Cannot read data from {p.name}; check encoding, format and file integrity.") from None


def _safe_value(value: Any) -> Any:
    if value is None or isinstance(value, (bool, int)):
        return value
    if isinstance(value, float) and math.isfinite(value):
        return value
    if isinstance(value, (dict, list, tuple)):
        value = json.dumps(value, ensure_ascii=False, default=str)
    elif isinstance(value, (date, datetime, time)):
        value = value.isoformat()
    else:
        value = str(value)
    value = _CONTROL.sub("\ufffd", value)
    suffix = " … [truncated]"
    return value if len(value) <= MAX_TEXT else value[:MAX_TEXT - len(suffix)] + suffix


def _fill_sheet(ws, headings: Sequence[str], records: Sequence[Sequence[Any]]) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    ws.freeze_panes = "A2"
    widths = [min(48, max(12, len(str(h)) + 2)) for h in headings]
    for row_no, values in enumerate((headings, *records), 1):
        for col_no, value in enumerate(values, 1):
            safe = _safe_value(value)
            cell = ws.cell(row_no, col_no, safe)
            if isinstance(safe, str):
                # Never turn arbitrary source text into formulas, DDE or external links.
                cell.data_type = "s"
                widths[col_no - 1] = max(widths[col_no - 1], min(48, len(safe) + 2))
            if row_no == 1:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="245664")
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    if headings:
        ws.auto_filter.ref = ws.dimensions
    for col_no, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col_no)].width = width


def write_report(path: Path | str, records: list[dict[str, Any]], summary: dict[str, Any],
                 forbidden_paths: Sequence[Path | str] = ()) -> Path:
    """Create a new XLSX with Summary and Findings; never overwrite any existing path."""
    from openpyxl import Workbook
    out = Path(path).expanduser()
    if out.suffix.lower() != ".xlsx":
        raise InputError("Report output must have the .xlsx extension.")
    if out.is_symlink() or out.exists():
        raise InputError("Output already exists; choose a different filename.")
    if any(out.resolve() == Path(p).expanduser().resolve() for p in forbidden_paths):
        raise InputError("Report cannot replace an input file.")
    if not out.parent.is_dir():
        raise InputError("Report destination folder does not exist.")
    headers = list(dict.fromkeys(key for entry in records for key in entry)) or ["Status"]
    if len(headers) > MAX_COLS or len(records) * len(headers) > MAX_CELLS or len(records) > MAX_ROWS * 2:
        raise InputError("Report exceeds output limits; split the reconciliation into smaller batches.")
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    _fill_sheet(ws, ("Metric", "Value"), list(summary.items()))
    ws = wb.create_sheet("Findings")
    _fill_sheet(ws, headers, [[entry.get(k) for k in headers] for entry in records])
    temp = None
    try:
        with tempfile.NamedTemporaryFile(dir=out.parent, suffix=".xlsx", delete=False) as handle:
            temp = Path(handle.name)
        wb.save(temp)
        # Atomic publish without replacing an existing destination, including races/symlinks.
        os.link(temp, out)
    except FileExistsError:
        raise InputError("Output already exists; choose a different filename.") from None
    except OSError:
        raise InputError("Unable to create report. Check destination permissions and filesystem support.") from None
    finally:
        wb.close()
        if temp is not None:
            temp.unlink(missing_ok=True)
    return out.resolve()
