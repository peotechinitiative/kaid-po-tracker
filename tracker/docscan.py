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

# PO numbers: PO-NG010035963, PO NG/010035963, the bare NG010035963, and any
# vendor suffix after the base ("PO-NG010035963-1", "PO-NG010035963-DUP2").
# The base number is always 9 digits. Capping at 9 matters: OCR glues the next
# table column onto the PO ("PO-NG04003776543850712...") and the old greedy
# pattern swallowed every digit into one impossible PO number. Group 2 is the
# optional "-xx" suffix and is preserved, so a suffixed PO stays distinct.
_PO_RE = re.compile(r"PO[\s\-/]?NG[\s\-/]?(\d{9})((?:[-/][A-Za-z0-9]+)?)", re.I)
_NG_RE = re.compile(r"(?<![A-Z0-9])NG[\s\-/]?(\d{9})((?:[-/][A-Za-z0-9]+)?)", re.I)

# IHS invoice numbers look like KGRNL/26/IHS/250. Text is flattened first, so a
# number split across two OCR lines ("KGRNL/26/IH" + "S/250") is still found.
# No lookbehind on purpose: OCR glues the label to the number ("InvoicenoKGRNL").
# The third segment may start with a digit (KGRNL/25/1MS/087).
_INV_RE = re.compile(r"([A-Z]{2,6}/\d{2}/[A-Z0-9]{2,4}/\d{2,5})")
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
            return f"PO-NG{m.group(1)}{m.group(2) or ''}"
    flat = re.sub(r"\s+", "", text)
    m = _PO_RE.search(flat) or _NG_RE.search(flat)
    if m:
        return f"PO-NG{m.group(1)}{m.group(2) or ''}"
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
    key = name.lower().replace("0", "o")  # OCR writes 0ct for Oct
    return _MONTHS.get(key[:4]) or _MONTHS.get(key[:3])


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


def _invoice_number(raw: str, flat: str, lines=None) -> str:
    m = _INV_RE.search(flat)
    if m:
        return m.group(1)
    if lines:
        labelled = _labelled_value(lines, "invoice_number", "text")
        if labelled:
            return labelled.upper()
    for line in raw.splitlines():
        m = _INV_LABELLED_RE.search(line)
        if not m:
            continue
        candidate = m.group(1).upper()
        if any(ch.isdigit() for ch in candidate) and candidate not in ("INVOICE", "INVOICENO", "INVOICES"):
            return candidate
    return ""


# --------------------------------------------------------------------------- #
# label-based fields: any vendor layout, every field optional
# --------------------------------------------------------------------------- #
#
# A different supplier prints a different invoice. Rather than expect the IHS
# grid, look for the words that introduce each value ("Invoice No", "PO
# number", "Net", "VAT", "Total") wherever they appear. A field that is not
# found stays blank and is reported to the preview; it never fails the upload.

_FIELD_LABELS = {
    "po_number": (
        "purchase order number", "purchase order no", "purchase order",
        "p.o. number", "po number", "po no", "po#", "po",
    ),
    "invoice_number": (
        "invoice number", "invoice no", "invoice#", "inv number", "inv no", "inv#", "inv",
        "invoke number", "invoicing number", "invoicing",
    ),
    "date": (
        "invoice date", "inv date", "date of invoice", "billing date", "date",
    ),
    "net": (
        "amount before vat", "total cost (net)", "cost (net)", "net amount",
        "net cost", "sub total", "subtotal", "net",
    ),
    "vat": ("vat amount", "vat @ 7.5", "vat 7.5", "vat", "tax"),
    "total": (
        "total invoice", "invoice total", "grand total", "amount due",
        "total amount", "total due", "total incl", "total",
    ),
}


def _label_pattern(label: str) -> str:
    words = [word for word in label.split() if word]
    return (r"(?<![A-Za-z0-9])"
            + r"[\s.:#/@\-]*".join(re.escape(word) for word in words)
            + r"(?![A-Za-z0-9])")


_LABEL_RES = {
    field: tuple((label, re.compile(_label_pattern(label), re.I)) for label in labels)
    for field, labels in _FIELD_LABELS.items()
}

_TEXT_VALUE_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9/_.\-]*")
_RATE_RE = re.compile(r"(?:@\s*)?\d+(?:[.,]\d+)?\s*%|@\s*\d+(?:[.,]\d+)?", re.I)
_PO_BAD_WORDS = {"value", "amount", "date", "number", "no", "total", "balance", "status"}
_INVOICE_BAD_WORDS = {"number", "no", "date", "total", "amount", "invoice", "inv"}


_NET_LINE_WORDS = ("sub", "net", "cost", "subtotal", "amount before vat")


def _is_net_line(line: str) -> bool:
    """True when a line is a net/subtotal line rather than a grand total."""
    words = re.findall(r"[A-Za-z]+", line.lower())
    return any(word in _NET_LINE_WORDS for word in words)


def _line_has_label(line: str) -> bool:
    return any(rx.search(line) for pairs in _LABEL_RES.values() for _label, rx in pairs)


_FOLLOW_ON_VALUE_WORDS = {"total", "subtotal", "sub", "amount"}


def _may_follow_on(field: str, label: str) -> bool:
    if field in ("po_number", "invoice_number"):
        return True
    words = [word for word in re.split(r"[^A-Za-z0-9]+", label.lower()) if word]
    return bool(words) and words[-1] in _FOLLOW_ON_VALUE_WORDS


_TABLE_HEADER_WORDS = {
    "site", "id", "customer", "confirmation", "tech", "allocation", "sbc",
    "rfi", "audit", "po", "entity", "qty", "quantity", "invoice", "currency",
    "access", "tqm", "feedback", "total", "cost", "net", "date",
}


def _looks_like_table_header(line: str) -> bool:
    words = re.findall(r"[A-Za-z]+", line.lower())
    hits = [word for word in words if word in _TABLE_HEADER_WORDS]
    # Two or more known column words means it is a header row or column heading
    # ("COSt(NET)", "Siteid Tech date SBC Outcome", ...) rather than data.
    return len(hits) >= 2


def _tail_text(tail: str):
    tail = tail.strip(" \t:;#.-")
    match = _TEXT_VALUE_RE.search(tail)
    return match.group(0) if match else None


def _text_candidate(field: str, value):
    if not value:
        return None
    cleaned = value.lower().strip(".:#-")
    bad = _PO_BAD_WORDS if field == "po_number" else _INVOICE_BAD_WORDS
    if cleaned in bad:
        return None
    if field in ("po_number", "invoice_number"):
        if not any(ch.isdigit() for ch in value):
            return None
        # Bare numbers are amounts or cell noise, not identifiers.
        if not re.search(r"[A-Za-z]", value):
            return None
    return value


def _tail_date(tail: str):
    for dt in _dates_in_line(tail):
        return dt
    return None


def _tail_money(tail: str, field: str = ""):
    cleaned = _RATE_RE.sub(" ", tail)
    values = []
    for match in _MONEY_RE.finditer(cleaned):
        value = _dec(match.group(0))
        if value and value > 0:
            values.append(value)
    if not values:
        # A label followed by a bare number ("Total 1050") is still a value.
        match = re.search(r"(?<![\d.,])(\d[\d,]*(?:\.\d{1,2})?)(?![\d])", cleaned)
        if match:
            value = _dec(match.group(1))
            if value and value > 0:
                # "VAT 7.5" (no amount, no %) is a rate, not money.
                if field == "vat" and value <= 100 and "." in match.group(1) and "," not in match.group(1):
                    return None
                values.append(value)
    return max(values) if values else None


def _tail_value(tail: str, kind: str, field: str, label: str, match):
    if kind == "money":
        return _tail_money(tail, field)
    if kind == "date":
        return _tail_date(tail)
    value = _tail_text(tail)
    # "INV-123" and "PO-123" put the separator after the matched label.
    if value and match is not None and label.lower() in ("inv", "po", "p.o.") and tail[:1] in "-/":
        value = (match.group(0).strip(" .") + tail[0] + value).upper()
    return _text_candidate(field, value)


def _labelled_value(lines, field: str, kind: str):
    """First value introduced by a label for this field, or None.

    Labels are tried most-specific first across the whole document, so
    "Invoice Date" wins over a generic "Date" elsewhere. Text and dates may sit
    on the line after their label; money must share the label's line, otherwise
    a site-column header would borrow the next row's amount.
    """
    for label, regex in _LABEL_RES[field]:
        for index, line in enumerate(lines):
            match = regex.search(line)
            if not match:
                continue
            tail = line[match.end():]
            if field == "total" and label == "total":
                rest = tail.lstrip(" \t:;#.-")
                if re.match(r"(?i)(cost|qty|quantity|site|sites|value|number|no\b|count|page)", rest):
                    continue
            if field == "net" and label == "net":
                before = line[max(0, match.start() - 16):match.start()].lower()
                if "cost" in before:
                    continue
            if field == "net" and label in ("total cost (net)", "cost (net)") and _looks_like_table_header(line):
                # That phrase is usually the per-site column heading, not the
                # invoice's net total.
                continue
            if field == "date" and label == "date":
                before = line[max(0, match.start() - 18):match.start()].lower()
                if re.search(r"(allocation|rfi|due|delivery|expiry|access|payment|sbc)", before):
                    continue
            if field == "total" and _is_net_line(line):
                # Net/subtotal lines are not totals; the grand total sits lower down.
                continue
            if field in ("po_number", "invoice_number") and label in ("po", "inv"):
                # A bare "PO"/"INV" is only a label when a real value follows
                # it; otherwise "PO value" would become the PO number.
                stripped = tail.lstrip(" \t")
                first = re.match(r"[^\s]+", stripped)
                if first and not (stripped[0] in ":#-" or any(ch.isdigit() for ch in first.group(0))):
                    continue
            value = _tail_value(tail, kind, field, label, match)
            label_has_rate = any(ch.isdigit() for ch in label) or "@" in label
            if value is None and kind in ("text", "date", "money") and not label_has_rate and _may_follow_on(field, label):
                # Amounts sometimes sit on the line after their label:
                # "Sub Total" / "25,000.00", "Total invoice" / "amount" / "26,875.00",
                # and identifiers such as "Invoice No" / "KGRNL/25/IHS/087". Values
                # are validated by the field readers, so a candidate that merely
                # contains a similar word is never mistaken for a value.
                for offset in (1, 2, 3):
                    if index + offset >= len(lines):
                        break
                    candidate = lines[index + offset].strip()
                    if not candidate or _looks_like_table_header(candidate):
                        continue
                    value = _tail_value(candidate, kind, field, label, None)
                    if value is not None:
                        break
            if value is not None:
                return value
    return None


def _merge_amounts(l_net, l_vat, l_total, h_net, h_vat, h_total):
    """Combine labelled amounts with the net/VAT/total glossary heuristic."""
    if l_net is None and l_vat is None and l_total is None:
        return h_net, h_vat, h_total

    if l_total is not None:
        total = l_total
        net, vat = l_net, l_vat
        if net is not None and vat is None:
            vat = total - net
        elif vat is not None and net is None:
            net = total - vat
        elif net is not None and vat is not None and net + vat != total:
            # The printed total is the grand total; make the parts add up to it.
            if net <= total:
                vat = total - net
            elif vat <= total:
                net = total - vat
        elif net is None and vat is None:
            if h_net + h_vat == total:
                net, vat = h_net, h_vat
            else:
                net, vat = total, ZERO
        if net < 0 or vat < 0:
            return h_net, h_vat, h_total
        return net, vat, total

    if l_net is not None and l_vat is not None:
        return l_net, l_vat, l_net + l_vat
    if l_net is not None:
        if h_vat and h_net + h_vat == h_total and l_net + h_vat == h_total:
            return l_net, h_vat, h_total
        return l_net, ZERO, l_net
    if l_vat is not None:
        if h_total > l_vat:
            return h_total - l_vat, l_vat, h_total
        return ZERO, l_vat, l_vat
    return h_net, h_vat, h_total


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


def ocr_boxes(data: bytes):
    """OCR one image (bytes) and return text boxes with positions.

    Coordinates let the sideways site schedule on an IHS invoice be rebuilt
    into rows and columns instead of one jumbled stream of cells.
    """
    import numpy as np
    from PIL import Image

    image = Image.open(io.BytesIO(data)).convert("RGB")
    result, _elapse = _get_engine()(np.array(image))
    boxes = []
    for box, text, score in result or []:
        try:
            score = float(score)
        except (TypeError, ValueError):
            score = 1.0
        if score < OCR_MIN_SCORE:
            continue
        text = str(text).strip()
        if not text:
            continue
        xs = [point[0] for point in box]
        ys = [point[1] for point in box]
        boxes.append({"text": text, "cx": sum(xs) / 4, "cy": sum(ys) / 4,
                      "w": max(xs) - min(xs), "h": max(ys) - min(ys)})
    return boxes


def ocr_image(data: bytes):
    """OCR one image (bytes) and return its lines in the engine's order."""
    return [box["text"] for box in ocr_boxes(data)]


# ---- sideways IHS site schedule ------------------------------------------- #
#
# An IHS invoice lists one row per site: IHS id, customer, confirmation id,
# tech, allocation date, SBC, RFI date, asset class, PO number, entity, PO qty,
# invoice number, currency, total cost, access ref, TQM feedback. CamScanner
# stores the table rotated a quarter turn. Read upright, the cells of a row
# come out in a jumbled order; read sideways, OCR returns 16 cells per row in
# the printed order but with broken line structure. The helpers below rotate
# the page and rebuild the grid from the box positions.

SITE_MIN_ROWS = 2
SITE_MIN_CELLS = 5
SITE_CODE_RE = re.compile(r"^[A-Z]{2,4}_[A-Z]{2,4}_[A-Z0-9]{2,8}$")
# Some invoices print the IHS site id without separators ("IHSEDO1266R") or
# with only one ("IHSNIG_1122R"). They are the same site as "IHS_EDO_1266R".
IHS_CODE_RE = re.compile(r"^IHS[ _]?([A-Z]{2,6})[ _]?([0-9O]{3,6})([A-Z]?)$")

SITE_FIELDS = ("site_code", "customer", "confirmation_id", "tech",
               "allocation_date", "sbc", "rfi_date", "asset_class",
               "po_number", "entity", "po_qty", "invoice_number", "currency",
               "amount", "access_ref", "access_ref_no", "feedback")

# Fallback when the header row was not read: the printed column order.
SITE_FIXED_ORDER = ("site_code", "customer", "confirmation_id", "tech",
                    "allocation_date", "sbc", "rfi_date", "asset_class",
                    "po_number", "entity", "po_qty", "invoice_number",
                    "currency", "amount", "access", "invoiced")


def _median(values):
    import statistics

    values = list(values)
    return statistics.median(values) if values else 0


def _rotate_png(data: bytes, clockwise=True):
    from PIL import Image

    image = Image.open(io.BytesIO(data))
    transpose = getattr(Image, "Transpose", Image)
    image = image.transpose(transpose.ROTATE_270 if clockwise else transpose.ROTATE_90)
    buf = io.BytesIO()
    image.save(buf, format="PNG")
    return buf.getvalue()


def _looks_rotated(boxes) -> bool:
    if len(boxes) < 10:
        return False
    return _median(b["h"] for b in boxes) > 1.4 * _median(b["w"] for b in boxes)


def _boxes_to_rows(boxes):
    """Group boxes into visual rows (y is nearly constant within a row)."""
    tol = max(10.0, min(40.0, 1.1 * _median(b["h"] for b in boxes)))
    rows = []
    for box in sorted(boxes, key=lambda b: b["cy"]):
        for row in rows:
            if abs(row["cy"] - box["cy"]) <= tol:
                row["items"].append(box)
                row["cy"] = sum(b["cy"] for b in row["items"]) / len(row["items"])
                break
        else:
            rows.append({"cy": box["cy"], "items": [box]})
    return sorted(rows, key=lambda r: r["cy"])


def _clean_site_code(text) -> str:
    code = re.sub(r"[\s|]+", "", str(text or "")).upper()
    compact = IHS_CODE_RE.match(code)
    if compact:
        state, digits, suffix = compact.groups()
        # OCR reads the digit 0 as the letter O in site ids surprisingly often.
        digits = digits.replace("O", "0")
        return f"IHS_{state}_{digits}{suffix}"
    return code if SITE_CODE_RE.match(code) else ""


def _is_site_row(row) -> bool:
    if len(row["items"]) < SITE_MIN_CELLS:
        return False
    return any(_clean_site_code(box["text"]) for box in row["items"])


def _column_centers(rows):
    values = sorted(box["cx"] for row in rows for box in row["items"])
    gap = max(18.0, min(45.0, 1.3 * _median(
        box["h"] for row in rows for box in row["items"])))
    groups = []
    for value in values:
        if groups and value - groups[-1][-1] <= gap:
            groups[-1].append(value)
        else:
            groups.append([value])
    return [sum(group) / len(group) for group in groups]


def _field_for_header(text) -> str:
    label = re.sub(r"[^a-z0-9]+", " ", str(text).lower()).strip()
    if "site" in label and "id" in label:
        return "site_code"
    if "customer" in label:
        return "customer"
    if "confirmation" in label:
        return "confirmation_id"
    if re.search(r"\btech\b", label):
        return "tech"
    if "allocation" in label:
        return "allocation_date"
    if "sbc" in label:
        return "sbc"
    if "rfi" in label or label.startswith("bt"):
        return "rfi_date"
    if "asset" in label or "audit" in label or "class" in label:
        return "asset_class"
    if "po number" in label or label.startswith("po no") or label.startswith("ponumber"):
        return "po_number"
    if "entity" in label:
        return "entity"
    if "qty" in label:
        return "po_qty"
    if "invoice" in label:
        return "invoice_number"
    if "currency" in label or "reporting" in label:
        return "currency"
    if "total" in label or "cost" in label:
        return "amount"
    if "access" in label:
        return "access"
    if "tqm" in label or "invoiced" in label or "feedback" in label:
        return "invoiced"
    return ""


def _header_map(rows, columns):
    """Map data columns to fields using the printed header row."""
    for row in rows:
        cells = sorted(row["items"], key=lambda b: b["cx"])
        text = " ".join(cell["text"] for cell in cells).lower()
        if len(cells) < SITE_MIN_CELLS or "customer" not in text:
            continue
        if "confirmation" not in text and "invoice" not in text:
            continue
        mapping = {}
        for index, centre in enumerate(columns):
            best = min(cells, key=lambda c: abs(c["cx"] - centre))
            if abs(best["cx"] - centre) <= 110:
                field = _field_for_header(best["text"])
                if field:
                    mapping[index] = field
        if len(mapping) >= 4:
            return mapping
    return {}


def _fixed_map(columns):
    if len(columns) == len(SITE_FIXED_ORDER):
        return dict(enumerate(SITE_FIXED_ORDER))
    return {}


def _site_date(text):
    for dt in _dates_in_line(str(text or "")):
        return dt
    return None


def _site_amount(text):
    text = str(text or "")
    match = _MONEY_RE.search(text)
    if match:
        return _dec(match.group(0))
    # OCR sometimes prints the thousands separator as a dot, not a comma:
    # 80.000.00 instead of 80,000.00. Read the last dot as the decimal point.
    match = re.search(r"(?<![\d.])(\d{1,3}(?:\.\d{3})+)(?:\.(\d{1,2}))?(?![\d])", text)
    if match:
        whole = match.group(1).replace(".", "")
        return _dec(whole + ("." + match.group(2) if match.group(2) else ""))
    return None


def _norm_access_ref(text):
    flat = re.sub(r"\s+", "", str(text or "").upper())
    match = re.search(r"([A-Z]{0,5}REF)/?(\d{6,})", flat)
    return f"IHSREF/{match.group(2)}" if match else ""


def _norm_feedback(text):
    text = re.sub(r"\s*%\s*", "% ", str(text or "").strip())
    return re.sub(r"\s+", " ", text)


def _norm_site_date(value):
    if isinstance(value, date):
        return value
    if not value:
        return None
    return _site_date(value)


def sites_from_boxes(boxes):
    """Rebuild the site table from OCR boxes. Pure function, testable."""
    rows = _boxes_to_rows(boxes)
    site_rows = [row for row in rows if _is_site_row(row)]
    if len(site_rows) < SITE_MIN_ROWS:
        return []

    columns = _column_centers(site_rows)
    # A short table (IHS id, customer, PO, qty, invoice, amount) does not match
    # the 16-column schedule, so an empty mapping is fine: the distinctive
    # values below (site id, PO, invoice, amount) are found by content.
    mapping = _header_map(rows, columns) or _fixed_map(columns)

    sites = []
    for row in site_rows:
        record = {field: "" for field in SITE_FIELDS}
        for box in row["items"]:
            index = min(range(len(columns)), key=lambda i: abs(columns[i] - box["cx"]))
            field = mapping.get(index, "")
            text = box["text"].strip()
            if not text:
                continue
            if field == "access":
                for part in re.split(r"\s+", text):
                    ref = _norm_access_ref(part)
                    if ref:
                        record["access_ref"] = ref
                    elif re.fullmatch(r"\d{5,}", part):
                        record["access_ref_no"] = part
            elif field == "invoiced":
                record["feedback"] = text
            elif field:
                record[field] = (record[field] + " " + text).strip() if record[field] else text

        # Content overrides: these values are distinctive enough that a column
        # that drifted by one should still not misplace them.
        for box in row["items"]:
            text = box["text"].strip()
            upper = text.upper()
            code = _clean_site_code(text)
            if not record["site_code"] and code:
                record["site_code"] = code
            if not record["po_number"]:
                flat = upper.replace(" ", "")
                if _PO_RE.search(flat) or _NG_RE.search(flat):
                    record["po_number"] = normalise_po(text)
            if not record["invoice_number"]:
                match = _INV_RE.search(upper.replace(" ", ""))
                if match:
                    record["invoice_number"] = match.group(1)
            if not record["access_ref"]:
                record["access_ref"] = _norm_access_ref(text)
            if not record["feedback"] and "INVOICED" in upper:
                record["feedback"] = text

        record["site_code"] = _clean_site_code(record["site_code"])
        if not record["site_code"]:
            continue

        dates = [_site_date(box["text"]) for box in row["items"]]
        dates = [dt for dt in dates if dt]
        if not record["allocation_date"] and dates:
            record["allocation_date"] = dates[0]
        if not record["rfi_date"] and len(dates) >= 2:
            record["rfi_date"] = dates[1]
        record["allocation_date"] = _norm_site_date(record["allocation_date"])
        record["rfi_date"] = _norm_site_date(record["rfi_date"])

        if not record["amount"]:
            money = [_site_amount(box["text"]) for box in row["items"]]
            money = [value for value in money if value and value > 0]
            record["amount"] = max(money) if money else None
        else:
            record["amount"] = _site_amount(record["amount"])
        if not record["amount"]:
            continue

        record["allocation_date"] = record["allocation_date"].isoformat() if record["allocation_date"] else ""
        record["rfi_date"] = record["rfi_date"].isoformat() if record["rfi_date"] else ""
        record["amount"] = _s(record["amount"])
        record["access_ref"] = _norm_access_ref(record["access_ref"]) or ""
        record["feedback"] = _norm_feedback(record["feedback"])
        record["po_number"] = (normalise_po(re.sub(r"\s+", "", record["po_number"]))
                               if record["po_number"] else "")
        sites.append(record)

    _smooth_repeated(sites)
    return _dedupe_sites(sites)


def _one_edit(first, second):
    if first == second:
        return True
    if abs(len(first) - len(second)) > 1:
        return False
    i = 0
    while i < min(len(first), len(second)) and first[i] == second[i]:
        i += 1
    if len(first) == len(second):
        return first[i + 1:] == second[i + 1:]
    if len(first) > len(second):
        return first[i + 1:] == second[i:]
    return first[i:] == second[i + 1:]


def _smooth_repeated(sites):
    """Fix a one-character OCR slip in a column that is otherwise constant.

    INT -> INI happens on crowded scans; correcting it from the majority avoids
    making the user fix 42 rows by hand. Only values seen once are touched.
    """
    from collections import Counter

    for field in ("entity", "currency", "asset_class", "customer", "tech", "sbc",
                  "po_qty", "po_number"):
        values = [site[field] for site in sites if site.get(field)]
        counts = Counter(values)
        if len(counts) < 2:
            continue
        majority, majority_count = counts.most_common(1)[0]
        if majority_count < 3 or len(majority) < 2:
            continue
        for site in sites:
            value = site.get(field, "")
            if value and value != majority and counts[value] == 1 and _one_edit(value, majority):
                site[field] = majority


def _dedupe_sites(sites):
    seen, out = set(), []
    for site in sites:
        key = (site["site_code"], site.get("invoice_number", ""))
        if key in seen:
            continue
        seen.add(key)
        out.append(site)
    return out


def extract_page_sites(png: bytes):
    """Return (site rows, boxes used as page text) for one rendered page."""
    boxes = ocr_boxes(png)
    if _looks_rotated(boxes):
        # The schedule is printed sideways. OCR it again after rotating, at a
        # higher dpi because the table text is small.
        for clockwise in (True, False):
            rotated = ocr_boxes(_rotate_png(png, clockwise))
            sites = sites_from_boxes(rotated)
            if sites:
                return sites, rotated
        return [], boxes
    return sites_from_boxes(boxes), boxes


# --------------------------------------------------------------------------- #
# readers
# --------------------------------------------------------------------------- #

def read_pdf(data: bytes):
    """Return (lines, method, pages, sites). Uses the text layer when there is one."""
    import pymupdf

    doc = pymupdf.open(stream=data, filetype="pdf")
    if doc.needs_pass:
        raise UnsupportedDocument("That PDF is password protected.")
    lines, sites = [], []
    text_pages, ocr_pages = 0, 0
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
            png = page.get_pixmap(dpi=OCR_DPI).tobytes("png")
            page_sites, boxes = extract_page_sites(png)
            lines.extend(box["text"] for box in boxes)
            sites.extend(page_sites)
            ocr_pages += 1
        if _complete(analyse(lines)) and _has_trusted_total(lines):
            break
    if ocr_pages and text_pages:
        method = "pdf+ocr"
    elif ocr_pages:
        method = "ocr"
    else:
        method = "pdf-text"
    return lines, method, pages, sites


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
    ("vat", ("vat", "tax")),
    ("net", ("net", "subtotal", "sub total")),
    ("total", ("total", "amount due", "grand total")),
    ("date", ("date",)),
)


def _column_map(row):
    cols = {}
    for idx, cell in enumerate(row):
        label = re.sub(r"[^a-z0-9 ]+", " ", str(cell or "").lower())
        label = re.sub(r"\s+", " ", label).strip()
        if not label:
            continue
        if (("invoice" in label or label.startswith("inv"))
                and "po" not in label and "date" not in label and "total" not in label):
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
        # A PO column is optional: an invoice table without one still imports,
        # with the PO number blank for the user to fill in on the preview.
        if "invoice" in cols and ({"net", "total"} & cols.keys()):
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
        raw_po = row[cols["po"]] if cols.get("po") is not None and cols["po"] < len(row) else ""
        po = normalise_po(str(raw_po or "")) if raw_po else ""
        if not po:
            warnings.append("No PO number in this row.")
        dt = _cell_date(row, cols.get("date"))
        missing = []
        if not po:
            missing.append("PO number: not found in this row.")
        if not dt:
            missing.append("Invoice date: not found in this row.")
        if net is None or net <= 0:
            missing.append("Net amount: not found in this row.")
        if vat is None or vat <= 0:
            missing.append("VAT: not found in this row (some invoices have no VAT).")
        if total is None or total <= 0:
            missing.append("Total amount: not found in this row.")
        items.append({
            "po_number": po,
            "invoice_number": invoice.upper(),
            "date": dt.isoformat() if dt else "",
            "net": _s(net),
            "vat": _s(vat),
            "total": _s(total),
            "warnings": warnings,
            "missing": missing,
        })
    return items


# --------------------------------------------------------------------------- #
# inference
# --------------------------------------------------------------------------- #

def analyse(lines):
    """Turn document lines into one candidate PO/invoice. Pure function.

    Every field is optional. Values are matched by their printed label first
    (so any vendor's layout works), then by the old invoice-shape heuristics.
    A field that cannot be found stays blank and is added to ``missing``.
    """
    lines = [str(ln).strip() for ln in lines if str(ln).strip()]
    raw = "\n".join(lines)
    flat = _flat(raw)

    labelled_po = _labelled_value(lines, "po_number", "text")
    po_number = normalise_po(labelled_po) if labelled_po else ""
    if not po_number and (_PO_RE.search(flat) or _NG_RE.search(flat)):
        po_number = normalise_po(raw)
    invoice_number = _invoice_number(raw, flat, lines)
    dt = _labelled_value(lines, "date", "date") or _pick_date(lines, flat)

    l_net = _labelled_value(lines, "net", "money")
    l_vat = _labelled_value(lines, "vat", "money")
    l_total = _labelled_value(lines, "total", "money")
    net, vat, total = _merge_amounts(
        l_net, l_vat, l_total, *_infer_amounts(_money_tokens(raw)))

    warnings = []
    missing = []
    if not po_number:
        warnings.append("No PO number found.")
        missing.append("PO number: not found in this document.")
    if not invoice_number:
        if total > 0:
            warnings.append("No invoice number found - enter it before confirming.")
        missing.append("Invoice number: not found in this document.")
    if total > 0 and vat == 0 and net == total:
        warnings.append("No VAT line recognised; enter VAT manually if the invoice has it.")
    if not dt:
        warnings.append("No date found.")
        missing.append("Invoice date: not found in this document.")
    if total <= 0:
        missing.append("Total amount: not found in this document.")
    elif net <= 0:
        missing.append("Net amount: not found in this document.")
    if vat <= 0:
        missing.append("VAT: not found in this document (some invoices have no VAT).")

    return {
        "po_number": po_number,
        "invoice_number": invoice_number,
        "date": dt.isoformat() if dt else "",
        "net": _s(net),
        "vat": _s(vat),
        "total": _s(total),
        "warnings": warnings,
        "missing": missing,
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
    sites = []
    if ext in PDF_EXTS:
        lines, method, pages, sites = read_pdf(data)
        items = [analyse(lines)]
    elif ext in IMAGE_EXTS:
        sites, boxes = extract_page_sites(data)
        lines, method = [box["text"] for box in boxes], "ocr"
        items = [analyse(lines)]
    else:
        lines, tables = read_workbook(name, data)
        method = "spreadsheet-table" if tables else "spreadsheet"
        items = tables or [analyse(lines)]

    for item in items:
        item.setdefault("sites", [])
        item.setdefault("missing", [])
    _attach_sites(items, sites)
    _sites_must_fit_the_invoice(items)

    for item in items:
        if item.get("invoice_number") and not item.get("sites"):
            if any("adds up to more" in note for note in item["missing"]):
                continue
            item["missing"].append(
                "Site rows: no site table detected in this document; add sites on the invoice page.")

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


def _attach_sites(items, sites):
    """Give each invoice the site rows that carry its invoice number."""
    if not sites:
        return
    by_invoice = {}
    for site in sites:
        key = (site.get("invoice_number") or "").upper().replace(" ", "")
        by_invoice.setdefault(key, []).append(site)
    matched = False
    for item in items:
        key = (item.get("invoice_number") or "").upper().replace(" ", "")
        if key in by_invoice:
            item["sites"] = by_invoice[key]
            matched = True
    if not matched and len(items) == 1:
        # A scan often prints the invoice number once, in the table's header
        # block, and OCR may read it slightly differently in the rows.
        items[0]["sites"] = sites


def _sites_must_fit_the_invoice(items):
    """Never attach site rows that add up to more than the invoice itself.

    A multi-page scan can carry a summary table of the same sites as well as
    the invoice lines. Attaching both doubles the allocation, so when the rows
    read higher than the invoice net they are dropped and the user is told.
    """
    for item in items:
        rows = item.get("sites") or []
        if not rows or not item.get("net"):
            continue
        net = _dec(item["net"])
        total = sum((_dec(row.get("amount")) or Decimal("0")) for row in rows)
        if net is not None and total > net + Decimal("0.01"):
            item["sites"] = []
            item["missing"].append(
                "Site rows: the site table adds up to more than the invoice net, "
                "so it was not attached; add sites on the invoice page.")
