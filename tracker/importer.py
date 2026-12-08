"""Read the existing PO tracker workbook into clean dicts. No Django."""
import csv
import io
import re
from pathlib import Path

import openpyxl

SHEET_EXTS = {".xlsx", ".xlsm", ".xls"}
CSV_EXTS = {".csv", ".txt"}
IMPORT_EXTS = SHEET_EXTS | CSV_EXTS


def num(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[\s\xa0,]", "", str(v))
    if s in ("", "-"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return None  # malformed, caller flags it


def parse_date(v):
    """Only day/month/year text is trusted. Real Excel dates are ambiguous in this file -> None."""
    if isinstance(v, str):
        m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", v.strip())
        if m:
            return f"{m[3]}-{int(m[2]):02d}-{int(m[1]):02d}"
    return None


def _cell(row, index):
    try:
        return row[index]
    except IndexError:
        return None


def parse_sheets(sheets):
    """Parse already-loaded sheets (lists of rows). The first row is a header."""
    items, seen, problems = [], {}, []

    def add(d):
        seen[d["number"]] = seen.get(d["number"], 0) + 1
        if seen[d["number"]] > 1:
            d["number"] = f"{d['number']}-DUP{seen[d['number']]}"
            d["note"] = "Duplicate PO number in source sheet"
        items.append(d)

    main = sheets[0] if sheets else []
    for r in main[1:]:
        number = _cell(r, 2)
        if not number:
            continue
        used = 0.0 if str(_cell(r, 5)).strip().lower() == "cancelled" else num(_cell(r, 5))
        if used is None:
            problems.append(f"{number}: unreadable amount used {_cell(r, 5)!r}")
            used = 0.0
        cancelled = str(_cell(r, 5)).strip().lower() == "cancelled"
        add(dict(number=str(number).strip(), project=_cell(r, 1) or "", entity=_cell(r, 4) or "",
                 vendor="", spend_class="", value=num(_cell(r, 3)), opening_used=used,
                 status="cancelled" if cancelled else "pending", date=parse_date(_cell(r, 7)),
                 note="", kaid_figure=None))

    if len(sheets) > 1:
        for r in sheets[1][1:]:
            number = _cell(r, 0)
            if not number:
                continue
            kaid = num(_cell(r, 8)) if _cell(r, 8) not in (None, "") else None
            add(dict(number=str(number).strip(), project="Operations PHC-Enugu", entity=_cell(r, 2) or "",
                     vendor=_cell(r, 1) or "", spend_class=_cell(r, 4) or "", value=num(_cell(r, 5)) or 0.0,
                     opening_used=num(_cell(r, 6)) or 0.0, status="pending", date=parse_date(_cell(r, 11)),
                     note=str(_cell(r, 10)) if _cell(r, 10) else "", kaid_figure=kaid))
    return items, problems


def parse_workbook(source):
    """Read an .xlsx/.xlsm file (path or file-like)."""
    wb = openpyxl.load_workbook(source, data_only=True)
    sheets = [list(ws.iter_rows(values_only=True)) for ws in wb.worksheets]
    return parse_sheets(sheets)


def _xlsx_sheets(data: bytes):
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    return [list(ws.iter_rows(values_only=True)) for ws in wb.worksheets]


def _xls_sheets(data: bytes):
    """Read a legacy .xls workbook (Excel 97-2003) with xlrd."""
    try:
        import xlrd
    except ImportError:  # pragma: no cover
        raise ValueError(
            "Reading .xls files needs the xlrd package (pip install xlrd). "
            "Save the file as .xlsx instead."
        )
    book = xlrd.open_workbook(file_contents=data)
    sheets = []
    for sheet in book.sheets():
        rows = []
        for r in range(sheet.nrows):
            row = []
            for c in range(sheet.ncols):
                cell = sheet.cell(r, c)
                value = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    value = xlrd.xldate_as_datetime(value, book.datemode).strftime("%d/%m/%Y")
                elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    value = None
                row.append(value)
            rows.append(tuple(row))
        sheets.append(rows)
    return sheets


def _csv_sheets(data: bytes):
    """Read a CSV export as a single sheet."""
    text = data.decode("utf-8-sig", errors="replace")
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    return [[tuple(r) for r in csv.reader(io.StringIO(text), dialect)]]


def sheet_rows(name, data: bytes):
    """Return every sheet of an uploaded workbook as a list of rows.

    One dispatcher for .xlsx/.xlsm, legacy .xls and .csv so the importer and
    the document reader always agree on what they can open.
    """
    suffix = Path(str(name)).suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        return _xlsx_sheets(data)
    if suffix == ".xls":
        return _xls_sheets(data)
    if suffix in CSV_EXTS:
        return _csv_sheets(data)
    raise ValueError(f"{suffix or name}: not a workbook this importer can read")


def parse_document(name, data: bytes):
    """Parse an uploaded workbook of any supported type: (items, problems)."""
    return parse_sheets(sheet_rows(name, data))
