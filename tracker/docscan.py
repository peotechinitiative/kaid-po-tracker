"""Read purchase-order and invoice documents into plain dicts. No Django in here.

Supported inputs
----------------
* PDF with a text layer (born-digital) - read directly, exact
* PDF that is a scan (CamScanner, phone photo) - rendered here and OCR'd
* images (jpg / png / webp / bmp / tiff) - OCR'd
* workbooks (.xlsx / .xlsm / .xls) and .csv - either one labelled invoice, or
  a table of invoices

OCR is embedded. ``rapidocr-onnxruntime`` ships its detection and recognition
models inside the wheel, so there is no Tesseract binary, no language pack and
nothing extra to install on a server. It runs offline.

Everything returns strings (dates as ISO, money as "1234.56") so the result can
go straight into a session or a template.
"""
from __future__ import annotations

import calendar
import io
import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

MONEY = Decimal("0.01")
ZERO = Decimal("0")

MAX_PAGES = 6          # never OCR more than this per document
OCR_DPI = 200          # 200 dpi is enough for printed text and ~2x faster than 300
MIN_PAGE_TEXT = 40     # below this a PDF page is treated as an image
OCR_MIN_SCORE = 0.30   # drop OCR boxes the engine itself does not believe

PDF_EXTS = {".pdf"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}
SHEET_EXTS = {".xlsx", ".xlsm", ".xls", ".csv"}
ALLOWED_EXTS = PDF_EXTS | IMAGE_EXTS | SHEET_EXTS


class UnsupportedDocument(ValueError):
    """Raised for a file type the scanner cannot read."""


# --------------------------------------------------------------------------- #
# patterns
# --------------------------------------------------------------------------- #

# PO numbers: PO-NG010035963, PO NG/010035963, and the bare NG010035963.
# The base number is always 9 digits. Capping at 9 matters: OCR glues the next
# table column onto the PO ("PO-NG04003776543850712...") and the old greedy
# pattern swallowed every digit into one impossible PO number.
_PO_RE = re.compile(r"PO[\s\-/]?NG[\s\-/]?(\d{9})", re.I)
_NG_RE = re.compile(r"(?<![A-Z0-9])NG[\s\-/]?(\d{9})", re.I)

# IHS invoice numbers look like KGRNL/26/IHS/250. Text is flattened first, so a
# number split across two OCR lines ("KGRNL/26/IH" + "S/250") is still found.
# No lookbehind on purpose: OCR glues the label to the number ("InvoicenoKGRNL").
_INV_RE = re.compile(r"([A-Z]{2,6}/\d{2}/[A-Z]{2,4}/\d{2,5})")
_INV_LABELLED_RE = re.compile(
    r"\bINV(?:OICE)?\b[^A-Z0-9]{0,4}(?:NO\.?|NUMBER|#)?[^A-Z0-9]{0,4}([A-Z0-9][A-Z0-9/-]{2,24})", re.I)

# Amounts are only trusted when they carry a decimal point or thousands commas,
# otherwise PO digits ("010035963") would be read as money.
_MONEY_RE = re.compile(r"(?<![\d.,])(?:\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d+\.\d{2})(?![\d])")
# Fallback for a bare "TOTAL 55000" with no decimal point anywhere.
_LABELLED_MONEY_RE = re.compile(
    r"\b(?:total|net|vat|amount|sub[\s-]?total)\b[^\d\n]{0,30}(\d[\d,]*(?:\.\d{1,2})?)", re.I)

_MONTHS = {}
for _i in range(1, 13):
    _MONTHS[calendar.month_name[_i].lower()] = _i
    _MONTHS[calendar.month_abbr[_i].lower()] = _i
_MONTHS["sept"] = 9


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #

def normalise_po(raw: str) -> str:
    """Return a PO number in the tracker's canonical form, or '' if none.

    Accepts anything containing a PO/NG pattern; leaves other text alone so a
    hand-typed number still works.
    """
    if not raw:
        return ""
    text = str(raw)
    # Prefer a line where the PO number stands alone (born-digital PDFs and
    # clean OCR put it on its own line); only then flatten, because halving
    # lines can merge the neighbouring column's digits into the number.
    for line in text.splitlines():
        m = _PO_RE.search(re.sub(r"\s+", "", line)) or _NG_RE.search(re.sub(r"\s+", "", line))
        if m:
            return f"PO-NG{m.group(1)}"
    flat = re.sub(r"\s+", "", text)
    m = _PO_RE.search(flat) or _NG_RE.search(flat)
    if m:
        return f"PO-NG{m.group(1)}"
    return text.strip().upper()


def _flat(*parts: str) -> str:
    return re.sub(r"\s+", "", "".join(parts))


def _dec(raw):
    if raw is None or raw == "":
        return None
    if isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float, Decimal)):
        return Decimal(str(raw)).quantize(MONEY)
    s = re.sub(r"[^\d.\-]", "", str(raw))
    if not s or s in ("-", ".", "-."):
        return None
    try:
        return Decimal(s).quantize(MONEY)
    except InvalidOperation:
        return None


def _s(value) -> str:
    """Decimal -> "1234.56" for transport; None stays empty."""
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return str(value.quantize(MONEY))
    return str(value)


def _mk_date(y, m, d):
    try:
        y, m, d = int(y), int(m), int(d)
        if y < 100:
            y += 2000 if y < 70 else 1900
        return date(y, m, d)
    except (TypeError, ValueError):
        return None


def _month(name: str):
    return _MONTHS.get(name.lower()[:4]) or _MONTHS.get(name.lower()[:3])


def _dates_in_line(line: str):
    """Yield every plausible date on one line, in any of the usual formats."""
    # 01 Dec 2026 / 1-Dec-26
    for m in re.finditer(r"(?<!\d)(\d{1,2})[\s\-/.]*([A-Za-z]{3,9})[\s\-/.]*(\d{2,4})(?!\d)", line):
        mon = _month(m.group(2))
        dt = _mk_date(m.group(3), mon, m.group(1)) if mon else None
        if dt:
            yield dt
    # December 1, 2026
    for m in re.finditer(r"([A-Za-z]{3,9})[\s,]*(\d{1,2})[\s,]*(\d{4})", line):
        mon = _month(m.group(1))
        dt = _mk_date(m.group(3), mon, m.group(2)) if mon else None
        if dt:
            yield dt
    # 01/12/2026 (day first) and 2026-12-01
    for m in re.finditer(r"(?<!\d)(\d{1,2})/(\d{1,2})/(\d{2,4})(?!\d)", line):
        a, b, y = int(m.group(1)), int(m.group(2)), m.group(3)
        if a > 12 >= b:
            d, mo = a, b
        elif b > 12 >= a:
            d, mo = b, a          # month/day/year as printed in some exports
        else:
            d, mo = a, b
        dt = _mk_date(y, mo, d)
        if dt:
            yield dt
    for m in re.finditer(r"(?<!\d)(\d{4})-(\d{2})-(\d{2})(?!\d)", line):
        dt = _mk_date(m.group(1), m.group(2), m.group(3))
        if dt:
            yield dt


def _dates_in_flat(flat: str):
    """OCR often glues a month to its day and year: 'December12026'."""
    for m in re.finditer(r"([A-Za-z]{3,9})(\d{1,2})(\d{4})", flat):
        mon = _month(m.group(1))
        dt = _mk_date(m.group(3), mon, m.group(2)) if mon else None
        if dt:
            yield dt


def _pick_date(lines, flat):
    """Invoices are the newest date on the page, so prefer the one nearest today."""
    today = date.today()
    best, best_score = None, None
    for idx, line in enumerate(lines):
        for dt in _dates_in_line(line):
            if dt.year < 2005 or dt > today.replace(year=today.year + 2):
                continue
            score = -abs((today - dt).days)
            if "invoice" in line.lower():
                score += 5000
            if score > (best_score if best_score is not None else -10 ** 9):
                best, best_score = dt, score
    if best is None:
        for dt in _dates_in_flat(flat):
            if 2005 <= dt.year and dt <= today.replace(year=today.year + 2):
                if best is None or dt > best:
                    best = dt
    return best


def _money_tokens(raw: str):
    values = []
    for m in _MONEY_RE.finditer(raw):
        d = _dec(m.group(0))
        if d and d > 0:
            values.append(d)
    if not values:
        for m in _LABELLED_MONEY_RE.finditer(raw):
            d = _dec(m.group(1))
            if d and d > 0:
                values.append(d)
    return values


def _infer_amounts(values):
    """Work out (net, vat, total) from amounts seen on the document.

    The invoice line-up is normally net + 7.5% VAT = total, so look for a pair
    of values whose difference is itself present (the VAT line) and whose ratio
    is about 7.5%. When that fails, trust the largest number as the total.
    """
    distinct = sorted(set(values))
    if not distinct:
        return ZERO, ZERO, ZERO
    total = distinct[-1]
    best = None  # (score, net, vat)
    pool = set(distinct)
    # Sometimes OCR loses the net/subtotal line but keeps the VAT line. A value
    # that is 7.5% of (total - value) is the VAT, so the net is derivable.
    for vat in distinct[:-1]:
        net = total - vat
        if net > 0 and abs(vat / net - Decimal("0.075")) < Decimal("0.0015"):
            return net, vat, total

    for net in distinct[:-1]:
        vat = total - net
        if vat <= 0:
            continue
        score = 10 if vat in pool else 0
        if net and abs(vat / net - Decimal("0.075")) < Decimal("0.0015"):
            score += 20
        if best is None or score > best[0]:
            best = (score, net, vat)
    if best and best[0] >= 10:
        return best[1], best[2], total
    if len(distinct) >= 2:
        prev = distinct[-2]
        if prev and abs(total / prev - Decimal("1.075")) < Decimal("0.0015"):
            return prev, total - prev, total
    return total, ZERO, total


def _invoice_number(raw: str, flat: str) -> str:
    m = _INV_RE.search(flat)
    if m:
        return m.group(1)
    for line in raw.splitlines():
        m = _INV_LABELLED_RE.search(line)
        if not m:
            continue
        candidate = m.group(1).upper()
        if any(ch.isdigit() for ch in candidate) and candidate not in ("INVOICE", "INVOICENO", "INVOICES"):
            return candidate
    return ""


# --------------------------------------------------------------------------- #
# OCR
# --------------------------------------------------------------------------- #

_engine = None


def _get_engine():
    """Load the embedded OCR models once per process (about 1s)."""
    global _engine
    if _engine is None:
        from rapidocr_onnxruntime import RapidOCR

        _engine = RapidOCR()
    return _engine


def ocr_image(data: bytes):
    """OCR one image (bytes) and return its lines, top to bottom."""
    import numpy as np
    from PIL import Image

    image = Image.open(io.BytesIO(data)).convert("RGB")
    array = np.array(image)
    result, _elapse = _get_engine()(array)
    lines = []
    for box, text, score in result or []:
        try:
            score = float(score)
        except (TypeError, ValueError):
            score = 1.0
        if score < OCR_MIN_SCORE:
            continue
        text = str(text).strip()
        if text:
            lines.append(text)
    return lines


# --------------------------------------------------------------------------- #
# readers
# --------------------------------------------------------------------------- #

def read_pdf(data: bytes):
    """Return (lines, method, pages). Uses the text layer when there is one."""
    import pymupdf

    doc = pymupdf.open(stream=data, filetype="pdf")
    if doc.needs_pass:
        raise UnsupportedDocument("That PDF is password protected.")
    lines, text_pages, ocr_pages = [], 0, 0
    pages = 0
    for index, page in enumerate(doc):
        if index >= MAX_PAGES:
            break
        pages = index + 1
        text = page.get_text("text")
        if len(text.strip()) >= MIN_PAGE_TEXT:
            lines.extend([ln.strip() for ln in text.splitlines() if ln.strip()])
            text_pages += 1
        else:
            lines.extend(ocr_image(page.get_pixmap(dpi=OCR_DPI).tobytes("png")))
            ocr_pages += 1
        if _complete(analyse(lines)) and _has_trusted_total(lines):
            break
    if ocr_pages and text_pages:
        method = "pdf+ocr"
    elif ocr_pages:
        method = "ocr"
    else:
        method = "pdf-text"
    return lines, method, pages


def read_workbook(name: str, data: bytes):
    """Return (lines, table_items). Table items win when a header row is found."""
    from .importer import sheet_rows

    lines, tables = [], []
    for sheet in sheet_rows(name, data):
        rows = [list(r) for r in sheet]
        head = _find_header(rows)
        if head:
            index, cols = head
            tables.extend(_rows_to_items(rows, index, cols))
        for row in rows:
            parts = [str(c).strip() for c in row if c not in (None, "")]
            if parts:
                lines.append(" ".join(parts))
    return lines, tables


_COLUMN_HINTS = (
    ("invoice", ("invoice",)),
    ("vat", ("vat",)),
    ("net", ("net", "subtotal", "sub total")),
    ("total", ("total", "amount")),
    ("date", ("date",)),
)


def _column_map(row):
    cols = {}
    for idx, cell in enumerate(row):
        label = re.sub(r"[^a-z0-9 ]+", " ", str(cell or "").lower())
        label = re.sub(r"\s+", " ", label).strip()
        if not label:
            continue
        if ("invoice" in label or label.startswith("inv")) and "po" not in label:
            cols.setdefault("invoice", idx)
        if label.startswith("po") or "purchase order" in label:
            cols.setdefault("po", idx)
        for key, words in _COLUMN_HINTS:
            if any(w in label for w in words):
                cols.setdefault(key, idx)
    return cols


def _find_header(rows):
    for index, row in enumerate(rows[:30]):
        cols = _column_map(row)
        if "invoice" in cols and "po" in cols and ({"net", "total"} & cols.keys()):
            return index, cols
    return None


def _cell_money(row, idx):
    if idx is None or idx >= len(row):
        return None
    value = row[idx]
    if isinstance(value, datetime):
        return None
    return _dec(value)


def _cell_date(row, idx):
    if idx is None or idx >= len(row):
        return None
    value = row[idx]
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    for dt in _dates_in_line(str(value or "")):
        return dt
    return None


def _rows_to_items(rows, header_index, cols):
    items = []
    for row in rows[header_index + 1:]:
        if not any(c not in (None, "") for c in row):
            continue
        raw_inv = row[cols["invoice"]] if cols["invoice"] < len(row) else ""
        invoice = str(raw_inv or "").strip()
        if not invoice:
            continue
        net = _cell_money(row, cols.get("net"))
        vat = _cell_money(row, cols.get("vat"))
        total = _cell_money(row, cols.get("total"))
        warnings = []
        if total is None:
            total = (net or ZERO) + (vat or ZERO)
        if net is None:
            net = total - (vat or ZERO)
            if net < 0:
                net = total
                vat = ZERO
                warnings.append("Net amount inferred from the total.")
        if vat is None:
            vat = total - net
            if vat < 0:
                vat = ZERO
        raw_po = row[cols["po"]] if cols["po"] < len(row) else ""
        po = normalise_po(str(raw_po or "")) if raw_po else ""
        if not po:
            warnings.append("No PO number in this row.")
        dt = _cell_date(row, cols.get("date"))
        items.append({
            "po_number": po,
            "invoice_number": invoice.upper(),
            "date": dt.isoformat() if dt else "",
            "net": _s(net),
            "vat": _s(vat),
            "total": _s(total),
            "warnings": warnings,
        })
    return items


# --------------------------------------------------------------------------- #
# inference
# --------------------------------------------------------------------------- #

def analyse(lines):
    """Turn document lines into one candidate PO/invoice. Pure function."""
    lines = [str(ln).strip() for ln in lines if str(ln).strip()]
    raw = "\n".join(lines)
    flat = _flat(raw)

    po_number = normalise_po(raw) if (_PO_RE.search(flat) or _NG_RE.search(flat)) else ""
    invoice_number = _invoice_number(raw, flat)
    net, vat, total = _infer_amounts(_money_tokens(raw))
    dt = _pick_date(lines, flat)

    warnings = []
    if not po_number:
        warnings.append("No PO number found.")
    if not invoice_number and total > 0:
        warnings.append("No invoice number found - enter it before confirming.")
    if total > 0 and vat == 0 and net == total:
        warnings.append("No VAT line recognised; enter VAT manually if the invoice has it.")
    if not dt:
        warnings.append("No date found.")

    return {
        "po_number": po_number,
        "invoice_number": invoice_number,
        "date": dt.isoformat() if dt else "",
        "net": _s(net),
        "vat": _s(vat),
        "total": _s(total),
        "warnings": warnings,
    }


def _complete(result) -> bool:
    """True once there is enough to log an invoice (lets us stop OCR early)."""
    return bool(result["po_number"] and result["invoice_number"]
                and Decimal(result["total"] or "0") > 0)


# Phrases that introduce the invoice's grand total, as opposed to a column
# header ("Total cost (NET)") repeated on every row.
_TOTAL_LABEL_RE = re.compile(
    r"total\s*invoice|invoice\s*total|grand\s*total|amount\s*due|total\s*amount|total\s*incl",
    re.I)


def _has_trusted_total(lines) -> bool:
    """True when the lines contain a labelled total that is not a row amount.

    A sideways site schedule repeats the per-site amount (80,000.00) dozens of
    times and only prints the real total on the last page, so presence of a
    "total" header is not enough to stop reading. Require the label *and* a
    largest amount that is not also the most frequent amount.
    """
    from collections import Counter

    text = "\n".join(lines)
    if not _TOTAL_LABEL_RE.search(re.sub(r"\s+", " ", text)):
        return False
    values = _money_tokens(text)
    if not values:
        return False
    counts = Counter(values)
    return max(counts) != counts.most_common(1)[0][0]


def scan_document(name: str, data: bytes):
    """Read one uploaded document.

    Returns ``{"items": [...], "problems": [...], "method": str, "pages": int,
    "text": str}``. ``items`` holds one entry per invoice found; an entry with
    no invoice number is a PO-only document.
    """
    ext = Path(str(name)).suffix.lower()
    if ext not in ALLOWED_EXTS:
        raise UnsupportedDocument("Only PDF, image, Excel or CSV files can be read.")
    if not data:
        raise UnsupportedDocument("That file is empty.")

    problems = []
    pages = 1
    if ext in PDF_EXTS:
        lines, method, pages = read_pdf(data)
        items = [analyse(lines)]
    elif ext in IMAGE_EXTS:
        lines, method = ocr_image(data), "ocr"
        items = [analyse(lines)]
    else:
        lines, tables = read_workbook(name, data)
        method = "spreadsheet-table" if tables else "spreadsheet"
        items = tables or [analyse(lines)]

    for index, item in enumerate(items, start=1):
        if not item["po_number"]:
            problems.append(f"Document {index}: no PO number could be read.")
    return {
        "items": items,
        "problems": problems,
        "method": method,
        "pages": pages,
        "text": "\n".join(lines)[:8000],
    }
