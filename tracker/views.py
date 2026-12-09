import hashlib
import io
import re
from decimal import Decimal, InvalidOperation
from pathlib import Path

from django.conf import settings
from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.core.exceptions import PermissionDenied, ValidationError
from django.db import DatabaseError, IntegrityError, connection, transaction
from django.db.models import DecimalField, F, Q, Sum, Value
from django.db.models.functions import Coalesce
from django.http import HttpResponse, JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.templatetags.static import static
from django.urls import reverse
from django.utils import timezone
from django.utils.dateparse import parse_date
from django.views.decorators.http import require_GET
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .docscan import ALLOWED_EXTS, UnsupportedDocument, normalise_po, scan_document
from .forms import POForm
from .importer import IMPORT_EXTS, parse_document
from .models import PO, Expense, Finding, Invoice, InvoiceSite

MAX_IMPORT_BYTES = 20 * 1024 * 1024
MAX_IMPORT_ROWS = 5000
MAX_DOC_BYTES = 40 * 1024 * 1024
MAX_DOC_ROWS = 100

METHOD_LABELS = {
    "pdf-text": "PDF text layer",
    "ocr": "OCR (scanned image)",
    "pdf+ocr": "PDF text layer + OCR",
    "spreadsheet": "spreadsheet",
    "spreadsheet-table": "spreadsheet table",
}


def healthz(request):
    """Liveness/readiness probe for the reverse proxy and uptime checks."""
    try:
        with connection.cursor() as cur:
            cur.execute("SELECT 1")
    except DatabaseError:
        return HttpResponse("database unavailable", status=503, content_type="text/plain")
    return HttpResponse("ok", content_type="text/plain")


@require_GET
def offline(request):
    """Static shell shown by the service worker when the network is gone."""
    return render(request, "tracker/offline.html")


@require_GET
def manifest(request):
    """Web app manifest: lets the tracker install as a standalone app."""
    return JsonResponse(
        {
            "id": "/",
            "name": "PO Tracker — KAID Global Resources",
            "short_name": "PO Tracker",
            "description": "Purchase orders, invoices and approval decisions.",
            "lang": "en",
            "dir": "ltr",
            "start_url": "/",
            "scope": "/",
            "display": "standalone",
            "display_override": ["standalone", "minimal-ui"],
            "orientation": "any",
            "background_color": "#f6f7f9",
            "theme_color": "#1f5fbf",
            "categories": ["business", "productivity"],
            "icons": [
                {"src": static("images/pwa-192.png"), "sizes": "192x192", "type": "image/png", "purpose": "any"},
                {"src": static("images/pwa-512.png"), "sizes": "512x512", "type": "image/png", "purpose": "any"},
                {"src": static("images/pwa-maskable-512.png"), "sizes": "512x512", "type": "image/png", "purpose": "maskable"},
            ],
            "shortcuts": [
                {"name": "Purchase orders", "url": "/"},
                {"name": "Add PO", "url": "/po/add/"},
                {"name": "Capture document", "url": "/capture/"},
                {"name": "Email review", "url": "/review/"},
            ],
        },
        content_type="application/manifest+json",
        json_dumps_params={"indent": 2},
    )


@require_GET
def service_worker(request):
    """Serve sw.js from the site root so its scope covers the whole app."""
    path = Path(settings.BASE_DIR) / "tracker" / "static" / "js" / "sw.js"
    body = path.read_text(encoding="utf-8").replace("__VERSION__", settings.APP_VERSION)
    response = HttpResponse(body, content_type="application/javascript")
    response["Service-Worker-Allowed"] = "/"
    response["Cache-Control"] = "no-cache, must-revalidate"
    return response


def _filtered_rows(request):
    q = request.GET.get("q", "").strip()
    statuses = [s for s in request.GET.getlist("status") if s]
    projects = [p for p in request.GET.getlist("project") if p]
    qs = PO.objects.alive().with_totals()
    if q:
        qs = qs.filter(Q(number__icontains=q) | Q(vendor__icontains=q) | Q(entity__icontains=q))
    if statuses:
        qs = qs.filter(status__in=statuses)
    if projects:
        qs = qs.filter(project__in=projects)
    return list(qs.order_by("project", "number")), q, statuses, projects


@login_required
def po_list(request):
    rows, q, statuses, projects = _filtered_rows(request)
    live = [p for p in rows if p.status != PO.Status.CANCELLED]
    tv, tu = sum(p.value for p in live), sum(p.used for p in live)
    return render(request, "tracker/po_list.html", {
        "rows": rows, "total_value": tv, "total_used": tu, "total_balance": tv - tu,
        "over": [p for p in live if p.balance < 0],
        "projects": PO.objects.alive().order_by("project").values_list("project", flat=True).distinct(),
        "statuses": PO.Status.choices, "f": {"q": q, "statuses": statuses, "projects": projects},
    })


@login_required
def po_archive(request):
    """Archived POs: restore them, or permanently delete them (staff only)."""
    if request.method == "POST":
        po = get_object_or_404(PO.objects.archived(), pk=request.POST.get("po"))
        action = request.POST.get("action")
        if action == "restore":
            po.restore()
            messages.success(request, f"{po.number} restored.")
        elif action == "delete":
            if not request.user.is_staff:
                raise PermissionDenied("Only staff can permanently delete a purchase order.")
            typed = (request.POST.get("confirm") or "").strip()
            if typed.upper() != po.number.upper():
                messages.error(request, "Type the PO number exactly to delete it for good.")
                return redirect("po_archive")
            number = po.number
            with transaction.atomic():
                # Invoice is PROTECTed by default; remove its sites/expenses first,
                # then the invoices, then the PO itself.
                po.invoices.all().delete()
                po.delete()
            messages.success(request, f"{number} permanently deleted.")
        else:
            messages.error(request, "That action is not allowed.")
        return redirect("po_archive")

    rows = (PO.objects.archived().with_totals().select_related("archived_by")
            .order_by("-archived_at"))
    return render(request, "tracker/po_archive.html", {"rows": rows})


def _money(raw, label, required=True):
    raw = (raw or "").replace(",", "").strip()
    if not raw:
        if required:
            raise ValidationError(f"{label} is required.")
        return Decimal("0")
    try:
        v = Decimal(raw)
    except InvalidOperation:
        raise ValidationError(f"{label} is not a number.")
    if v < 0:
        raise ValidationError(f"{label} cannot be negative.")
    return v.quantize(Decimal("0.01"))


@login_required
def po_add(request):
    form = POForm(request.POST or None)
    if request.method == "POST" and form.is_valid():
        po = form.save()
        messages.success(request, f"{po.number} added.")
        return redirect("po_detail", pk=po.pk)
    return render(request, "tracker/po_add.html", {"form": form})


@login_required
def po_edit(request, pk):
    """Edit a PO's fields, including its number, from the dashboard."""
    po = get_object_or_404(PO, pk=pk)
    form = POForm(request.POST or None, instance=po)
    if request.method == "POST" and form.is_valid():
        po = form.save()
        messages.success(request, f"{po.number} updated.")
        return redirect("po_detail", pk=po.pk)
    return render(request, "tracker/po_add.html", {
        "form": form, "po": po,
        "heading": f"Edit {po.number}",
        "submit_label": "Save changes",
        "cancel_url": reverse("po_detail", args=[po.pk]),
    })


@login_required
def po_bulk(request):
    """Apply one action to the POs ticked on the dashboard."""
    if request.method != "POST":
        return redirect("po_list")
    pks = request.POST.getlist("selected")
    if not pks:
        messages.error(request, "Tick at least one purchase order first.")
        return redirect("po_list")
    action = request.POST.get("action")
    selected = PO.objects.alive().filter(pk__in=pks)
    if action == "archive":
        count = 0
        for po in selected:
            po.archive(request.user)
            count += 1
        messages.success(
            request, f"{count} purchase order{'s' if count != 1 else ''} archived.")
    elif action == "set_status":
        new = request.POST.get("status")
        if new not in {c.value for c in PO.Status}:
            messages.error(request, "Pick a valid status.")
            return redirect("po_list")
        count = 0
        for po in selected:
            po.apply_decision(new, "manual", "", user=request.user)
            count += 1
        label = PO.Status(new).label
        messages.success(
            request, f"{count} purchase order{'s' if count != 1 else ''} marked {label}.")
    else:
        messages.error(request, "Unknown bulk action.")
    return redirect("po_list")


@login_required
def export_xlsx(request):
    rows, *_ = _filtered_rows(request)

    wb = Workbook()
    ws = wb.active
    ws.title = "Purchase orders"
    headers = ["PO number", "Project", "Entity", "Vendor", "Spend class", "PO value (NGN)",
               "Opening used", "Invoiced", "Used", "Balance", "Used %", "Status", "Date", "Note"]
    ws.append(headers)

    money_cols = {6, 7, 8, 9, 10}  # 1-based columns with amounts
    for p in rows:
        ws.append([
            p.number, p.project, p.entity, p.vendor, p.spend_class,
            float(p.value), float(p.opening_used), float(p.invoiced_total),
            float(p.used), float(p.balance), float(p.pct), p.get_status_display(),
            p.date.isoformat() if p.date else "", p.note,
        ])

    money_fmt = "#,##0.00"
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            if cell.column in money_cols:
                cell.number_format = money_fmt

    live = [p for p in rows if p.status != PO.Status.CANCELLED]
    tv, tu = sum(p.value for p in live), sum(p.used for p in live)
    ws.append(["Total (live POs)", "", "", "", "", float(tv), "", "", float(tu), float(tv - tu), "", "", "", ""])
    total_row = ws.max_row
    for cell in ws[total_row]:
        cell.font = Font(bold=True)
        if cell.column in money_cols:
            cell.number_format = money_fmt

    header_fill = PatternFill("solid", fgColor="1F5FBF")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"

    widths = [18, 22, 8, 24, 16, 16, 14, 14, 14, 14, 9, 12, 12, 34]
    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width

    buf = io.BytesIO()
    wb.save(buf)
    resp = HttpResponse(
        buf.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    resp["Content-Disposition"] = f'attachment; filename="po_tracker_{timezone.localdate():%Y-%m-%d}.xlsx"'
    return resp


def _to_decimal(value):
    return Decimal(str(value)) if value not in (None, "") else Decimal("0")


def _po_from_item(item):
    kaid = item.get("kaid_figure")
    return PO(
        number=item["number"], project=item.get("project", "") or "",
        entity=item.get("entity", "") or "", vendor=item.get("vendor", "") or "",
        spend_class=item.get("spend_class", "") or "", value=_to_decimal(item.get("value")),
        opening_used=_to_decimal(item.get("opening_used")),
        status=item.get("status", "pending"), date=item.get("date") or None,
        note=item.get("note", "") or "", kaid_figure=None if kaid is None else Decimal(str(kaid)),
    )


@login_required
def import_xlsx(request):
    if not request.user.is_staff:
        raise PermissionDenied("Only staff can import a workbook.")

    if request.method == "POST" and request.POST.get("action") == "cancel":
        request.session.pop("import_preview", None)
        return redirect("po_list")

    if request.method == "POST" and request.POST.get("action") == "confirm":
        saved = request.session.get("import_preview")
        if not saved:
            messages.error(request, "That import preview expired. Upload the file again.")
            return redirect("import_xlsx")
        made = skipped = failed = 0
        for item in saved["items"]:
            if PO.objects.filter(number__iexact=item["number"]).exists():
                skipped += 1
                continue
            if item.get("value") is None:
                failed += 1
                continue
            try:
                with transaction.atomic():
                    _po_from_item(item).save()
                made += 1
            except (IntegrityError, InvalidOperation, ValueError):
                failed += 1
        request.session.pop("import_preview", None)
        msg = f"Import finished: {made} added, {skipped} already in the tracker, {failed} skipped as invalid."
        messages.success(request, msg)
        return redirect("po_list")

    if request.method == "POST":
        upload = request.FILES.get("file")
        if not upload:
            messages.error(request, "Choose a workbook or CSV to upload.")
            return redirect("import_xlsx")
        if Path(upload.name).suffix.lower() not in IMPORT_EXTS:
            messages.error(request, "Use an .xlsx, .xlsm, .xls or .csv file.")
            return redirect("import_xlsx")
        if upload.size > MAX_IMPORT_BYTES:
            messages.error(request, "That file is larger than 20 MB.")
            return redirect("import_xlsx")
        try:
            items, problems = parse_document(upload.name, upload.read())
        except Exception as exc:  # broken workbook, missing xlrd, bad CSV
            messages.error(request, f"That file could not be read: {exc}")
            return redirect("import_xlsx")
        if len(items) > MAX_IMPORT_ROWS:
            messages.error(request, f"That file has {len(items)} rows; the limit is {MAX_IMPORT_ROWS}.")
            return redirect("import_xlsx")

        existing = {n.lower() for n in PO.objects.filter(
            number__in=[i["number"] for i in items]).values_list("number", flat=True)}
        preview = [dict(i, exists=i["number"].lower() in existing) for i in items]
        request.session["import_preview"] = {
            "name": upload.name, "items": items, "problems": problems,
            "at": timezone.now().isoformat(),
        }
        return render(request, "tracker/import.html", {
            "stage": "preview", "source_name": upload.name, "items": preview,
            "problems": problems, "new_count": sum(1 for i in preview if not i["exists"]),
            "skip_count": sum(1 for i in preview if i["exists"]),
        })

    return render(request, "tracker/import.html", {"stage": "upload"})


def _po_for(number):
    # Deliberately includes archived POs: duplicate detection must still find
    # an invoice that was already recorded before the PO was archived.
    return PO.objects.filter(number__iexact=number).first() if number else None


def _po_digits(number):
    """The digits and letters after NG, with separators and suffix dropped.

    Used only to look for a near-match: OCR and spreadsheets add or drop a
    zero ("PO-NG0800003283" vs "PO-NG080003283") and read 0/G or 1/l wrong.
    """
    core = re.sub(r"[^A-Z0-9]", "", str(number).upper())
    core = re.sub(r"^(PO)?NG", "", core)
    return core.split("-")[0].split("DUP")[0]


def _levenshtein(a, b):
    if a == b:
        return 0
    if not a or not b:
        return max(len(a), len(b))
    previous = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        current = [i]
        for j, cb in enumerate(b, 1):
            current.append(min(previous[j] + 1, current[j - 1] + 1,
                               previous[j - 1] + (ca != cb)))
        previous = current
    return previous[-1]


# OCR/typing often confuses these; treat them as the same when close.
_HOMOGLYPHS = str.maketrans({"O": "0", "Q": "0", "G": "0", "I": "1", "L": "1", "S": "5", "B": "8", "Z": "2"})


def _po_canon(number):
    """Digits only, homoglyphs folded to digits, zeros dropped.

    Two numbers that differ only by a stray "0" or by a 0/G or 1/l misread
    canon to the same string, so they are almost certainly the same PO.
    """
    core = _po_digits(number).translate(_HOMOGLYPHS)
    return core.replace("0", "")


def _po_near_matches(number, limit=3, max_distance=1):
    """Existing POs whose number is one slip away from this one.

    Returns a list of ``{"number", "strong"}``. A *strong* match differs only
    by zero-padding or a 0/G-style misread (very likely the same PO, so the
    preview preselects it to stop a duplicate). A *weak* match just differs by
    one digit (could be a genuinely different PO), so it is only offered and
    the default stays "create new".
    """
    core = _po_digits(number)
    if not core:
        return []
    wanted = core.translate(_HOMOGLYPHS)
    wanted_canon = _po_canon(number)
    scored = []
    for po in PO.objects.all().only("id", "number", "archived_at"):
        other = _po_digits(po.number)
        if not other:
            continue
        if abs(len(core) - len(other)) > 1:
            continue
        distance = _levenshtein(wanted, other.translate(_HOMOGLYPHS))
        if distance > max_distance:
            continue
        strong = bool(wanted_canon) and wanted_canon == _po_canon(po.number)
        scored.append((0 if strong else 1, distance, po.number,
                       {"number": po.number, "strong": strong,
                        "archived": po.archived_at is not None}))
    scored.sort(key=lambda row: (row[0], row[1], row[2]))
    return [entry for _rank, _distance, _number, entry in scored[:limit]]


def _site_set(rows):
    """Normalise the site codes read from a document so they can be compared."""
    return frozenset(
        code for code in ((row.get("site_code") or "").strip().upper()[:60] for row in rows or [])
        if code
    )


def _invoice_site_set(invoice):
    return frozenset(
        site.site_code.strip().upper() for site in invoice.sites.all() if site.site_code
    )


def _matching_site_invoice(po, sites):
    """An existing invoice on this PO that covers exactly the same sites, if any."""
    codes = _site_set(sites)
    if not po or not codes:
        return None
    for invoice in po.invoices.prefetch_related("sites"):
        if _invoice_site_set(invoice) == codes:
            return invoice
    return None


def _summary(rows):
    def strong_near(r):
        return any(n["strong"] for n in (r.get("near") or []))

    return {
        "invoice_count": sum(1 for r in rows if r["invoice_number"]),
        "new_po_count": sum(1 for r in rows
                            if r["po_number"] and not r["po"] and not strong_near(r)),
        "existing_count": sum(1 for r in rows if r["po"] or strong_near(r)),
        "warning_count": sum(len(r.get("warnings") or []) for r in rows),
    }


def _render_capture_preview(request, rows, problems, saved, previous=None):
    return render(request, "tracker/capture.html", {
        "stage": "preview", "rows": rows, "problems": problems,
        "source_name": saved["name"], "method": saved["method"],
        "method_label": METHOD_LABELS.get(saved["method"], saved["method"]),
        "pages": saved["pages"], "text": saved["text"], "previous": previous,
        **_summary(rows),
    })


@login_required
def capture(request):
    """Read an invoice/PO document, preview what was found, then commit."""
    if request.method == "POST" and request.POST.get("action") == "cancel":
        request.session.pop("capture_preview", None)
        return redirect("po_list")

    if request.method == "POST" and request.POST.get("action") == "confirm":
        return _capture_confirm(request)

    if request.method == "POST":
        upload = request.FILES.get("file")
        if not upload:
            messages.error(request, "Choose a PDF, image, Excel or CSV file to read.")
            return redirect("capture")
        if Path(upload.name).suffix.lower() not in ALLOWED_EXTS:
            messages.error(request, "Unsupported file type. Use PDF, JPG, PNG, XLSX/XLS or CSV.")
            return redirect("capture")
        if upload.size > MAX_DOC_BYTES:
            messages.error(request, "That file is larger than 40 MB.")
            return redirect("capture")
        data = upload.read()
        try:
            result = scan_document(upload.name, data)
        except UnsupportedDocument as exc:
            messages.error(request, str(exc))
            return redirect("capture")
        except Exception as exc:  # a corrupt PDF, a broken workbook, OCR failure
            messages.error(request, f"That document could not be read: {exc}")
            return redirect("capture")
        if not result["items"]:
            messages.error(request, "No PO or invoice could be found in that document.")
            return redirect("capture")

        digest = hashlib.sha256(data).hexdigest()
        previous = (Invoice.objects.filter(document_sha256=digest).select_related("po")
                    .order_by("created_at").first())
        saved = {
            "name": upload.name[:200], "sha256": digest, "method": result["method"],
            "pages": result["pages"], "text": result["text"],
        }
        request.session["capture_preview"] = {**saved, "items": result["items"],
                                              "problems": result["problems"]}
        rows = []
        for item in result["items"]:
            po = _po_for(item["po_number"])
            warnings = list(item.get("warnings") or [])
            missing = list(item.get("missing") or [])
            invoice_number = (item.get("invoice_number") or "").strip()
            if po and po.is_archived:
                warnings.append(
                    f"{po.number} is archived. Restore it on the Archive page first; "
                    "otherwise this invoice will be skipped.")
            if po and invoice_number:
                if po.invoices.filter(number__iexact=invoice_number).exists():
                    warnings.append(
                        f"Invoice {invoice_number} is already on {po.number}; it will be skipped.")
                else:
                    same_sites = _matching_site_invoice(po, item.get("sites"))
                    if same_sites:
                        warnings.append(
                            f"The same site set ({len(_site_set(item.get('sites')))}) is already on "
                            f"invoice {same_sites.number} for {po.number}; it will be skipped.")
            rows.append({
                "po_number": item["po_number"], "invoice_number": item["invoice_number"],
                "date": item["date"], "net": item["net"], "vat": item["vat"],
                "value": item["total"] if item["total"] != "0" else "",
                "warnings": warnings, "missing": missing, "po": po,
                "near": _po_near_matches(item["po_number"]) if not po else [],
                "sites": item.get("sites", []),
            })
        return _render_capture_preview(request, rows, result["problems"], saved, previous)

    return render(request, "tracker/capture.html", {"stage": "upload"})


def _capture_confirm(request):
    saved = request.session.get("capture_preview")
    if not saved:
        messages.error(request, "That preview expired. Upload the document again.")
        return redirect("capture")
    try:
        count = max(0, min(int(request.POST.get("count") or 0), MAX_DOC_ROWS))
    except ValueError:
        count = 0

    rows, ops, errors = [], [], []
    preview_items = saved.get("items") or []
    for i in range(count):
        po_no = normalise_po(request.POST.get(f"po_{i}", ""))
        # The preview lets the user attach to a near-match existing PO instead
        # of creating a duplicate; that choice wins over the typed number.
        chosen = (request.POST.get(f"match_{i}") or "").strip()
        if chosen:
            po_no = chosen
        inv_no = (request.POST.get(f"invoice_{i}") or "").strip().upper()
        raw_date = (request.POST.get(f"date_{i}") or "").strip()
        po = _po_for(po_no)
        preview = preview_items[i] if i < len(preview_items) else {}
        row = {
            "po_number": po_no, "invoice_number": inv_no, "date": raw_date,
            "net": (request.POST.get(f"net_{i}") or "").strip(),
            "vat": (request.POST.get(f"vat_{i}") or "").strip(),
            "value": (request.POST.get(f"value_{i}") or "").strip(),
            "warnings": [], "missing": list(preview.get("missing") or []), "po": po,
        }
        rows.append(row)
        if not po_no:
            if inv_no:
                errors.append(f"Row {i + 1}: enter the PO number.")
            continue
        if po and po.is_archived:
            errors.append(
                f"Row {i + 1}: {po.number} is archived. Restore it on the Archive page first.")
            continue
        try:
            net = _money(row["net"], "Net amount", required=False)
            vat = _money(row["vat"], "VAT", required=False)
            value = _money(row["value"], "PO value", required=False)
        except ValidationError as exc:
            errors.append(f"Row {i + 1}: {' '.join(exc.messages)}")
            continue
        if inv_no and net + vat == 0:
            errors.append(f"Row {i + 1}: enter the invoice amount.")
            continue
        if po is None and value == 0:
            errors.append(f"Row {i + 1}: enter the PO value for the new {po_no}.")
            continue
        ops.append({"po_no": po_no, "po": po, "inv_no": inv_no,
                    "date": parse_date(raw_date), "net": net, "vat": vat, "value": value,
                    "sites": preview_items[i].get("sites", []) if i < len(preview_items) else []})

    if errors:
        for message in errors:
            messages.error(request, message)
        return _render_capture_preview(request, rows, saved.get("problems", []), saved)

    name, digest = saved["name"], saved["sha256"]
    added = created = skipped = failed = 0
    for op in ops:
        try:
            with transaction.atomic():
                po = op["po"]
                if po is None:
                    po = PO(number=op["po_no"], value=op["value"], date=op["date"],
                            status=PO.Status.PENDING,
                            note=f"Created from {name}"[:300])
                    po.save()
                    created += 1
                if not op["inv_no"]:
                    continue
                if Invoice.objects.filter(po=po, number__iexact=op["inv_no"]).exists():
                    skipped += 1
                    messages.info(request, f"{op['inv_no']} is already on {po.number}; skipped.")
                    continue
                same_sites = _matching_site_invoice(po, op["sites"])
                if same_sites:
                    skipped += 1
                    messages.warning(
                        request,
                        f"{op['inv_no']}: the same sites are already on invoice "
                        f"{same_sites.number} for {po.number}; skipped.")
                    continue
                invoice = Invoice(po=po, number=op["inv_no"], date=op["date"],
                                  net=op["net"], vat=op["vat"], created_by=request.user,
                                  source_document=name, document_sha256=digest)
                total = invoice.total
                used_after = po.invoiced_total + total
                over = used_after > po.value
                if over and not request.user.is_staff:
                    raise ValidationError(
                        f"{po.number}: this invoice puts the PO over its value by "
                        f"{used_after - po.value:,.2f}. Ask an admin.")
                invoice.over_limit = over
                invoice.clean()
                invoice.save()
                if op["sites"]:
                    _save_scanned_sites(invoice, op["sites"])
                added += 1
        except ValidationError as exc:
            failed += 1
            messages.error(request, " ".join(exc.messages))
        except IntegrityError:
            failed += 1
            messages.error(request, f"{op['po_no']}: that invoice number already exists on it.")

    request.session.pop("capture_preview", None)
    parts = [f"{added} invoice{'s' if added != 1 else ''} added"]
    if created:
        parts.append(f"{created} PO{'s' if created != 1 else ''} created")
    if skipped:
        parts.append(f"{skipped} already logged")
    if failed:
        parts.append(f"{failed} not saved")
    level = messages.error if failed and not added else messages.success
    level(request, "Document captured: " + ", ".join(parts) + ".")
    return redirect("po_list")


def _save_scanned_sites(invoice, rows):
    """Copy the site rows read from a document onto a newly saved invoice."""
    fields = {
        "customer": 60, "confirmation_id": 60, "tech": 60, "sbc": 80,
        "asset_class": 40, "po_number": 60, "entity": 20, "po_qty": 20,
        "invoice_number": 60, "currency": 10, "access_ref": 80,
        "access_ref_no": 40, "feedback": 40,
    }
    seen = set()
    for row in rows:
        code = (row.get("site_code") or "").strip().upper()[:60]
        if not code or code in seen:
            continue
        seen.add(code)
        try:
            amount = _money(row.get("amount"), "Site amount", required=False)
        except ValidationError:
            amount = Decimal("0")
        InvoiceSite.objects.create(
            invoice=invoice, site_code=code, amount=amount or Decimal("0"),
            allocation_date=parse_date(row.get("allocation_date") or "") or None,
            rfi_date=parse_date(row.get("rfi_date") or "") or None,
            **{name: (row.get(name) or "").strip()[:length]
               for name, length in fields.items()},
        )


@login_required
def invoice_detail(request, pk):
    invoice = get_object_or_404(Invoice.objects.select_related("po"), pk=pk)
    if request.method == "POST":
        act = request.POST.get("action")
        try:
            if act == "add_site":
                code = (request.POST.get("site_code") or "").strip().upper()
                if not code:
                    raise ValidationError("Enter the IHS site id.")
                if invoice.sites.filter(site_code__iexact=code).exists():
                    raise ValidationError(f"{code} is already on this invoice.")
                InvoiceSite.objects.create(
                    invoice=invoice, site_code=code,
                    amount=_money(request.POST.get("amount"), "Site amount"),
                    narration=request.POST.get("narration", "").strip())
                messages.success(request, f"{code} added to {invoice.number}.")
            elif act == "delete_site" and request.user.is_staff:
                site = get_object_or_404(InvoiceSite, pk=request.POST.get("site"), invoice=invoice)
                site.delete()
                messages.success(request, f"{site.site_code} removed.")
            elif act == "delete_invoice" and request.user.is_staff:
                number, po_pk = invoice.number, invoice.po_id
                invoice.delete()
                messages.success(request, f"Invoice {number} deleted.")
                return redirect("po_detail", pk=po_pk)
            else:
                raise ValidationError("That action is not allowed.")
        except ValidationError as exc:
            messages.error(request, " ".join(exc.messages))
        return redirect("invoice_detail", pk=pk)

    sites = invoice.sites.annotate(spent=Coalesce(
        Sum("expenses__amount", output_field=DecimalField(max_digits=16, decimal_places=2)),
        Value(Decimal("0")), output_field=DecimalField(max_digits=16, decimal_places=2))
    ).annotate(profit=F("amount") - F("spent"))
    return render(request, "tracker/invoice_detail.html", {
        "invoice": invoice, "po": invoice.po, "sites": sites,
        "site_total": invoice.site_total, "unallocated": invoice.unallocated,
        "expense_total": invoice.expense_total, "margin": invoice.margin,
    })


@login_required
def site_detail(request, pk):
    site = get_object_or_404(
        InvoiceSite.objects.select_related("invoice", "invoice__po"), pk=pk)
    if request.method == "POST":
        act = request.POST.get("action")
        try:
            if act == "update":
                site.amount = _money(request.POST.get("amount"), "Site amount")
                site.allocation_date = parse_date(request.POST.get("allocation_date", "")) or None
                site.rfi_date = parse_date(request.POST.get("rfi_date", "")) or None
                site.narration = request.POST.get("narration", "").strip()
                site.save()
                messages.success(request, f"{site.site_code} updated.")
            elif act == "expense":
                Expense.objects.create(
                    site=site,
                    date=parse_date(request.POST.get("date", "")) or None,
                    description=(request.POST.get("description") or "").strip()[:120],
                    amount=_money(request.POST.get("amount"), "Expense amount"),
                    narration=request.POST.get("narration", "").strip(),
                    created_by=request.user)
                messages.success(request, "Expense added.")
            elif act == "delete_expense" and request.user.is_staff:
                expense = get_object_or_404(Expense, pk=request.POST.get("expense"), site=site)
                expense.delete()
                messages.success(request, "Expense deleted.")
            else:
                raise ValidationError("That action is not allowed.")
        except ValidationError as exc:
            messages.error(request, " ".join(exc.messages))
        return redirect("site_detail", pk=pk)

    return render(request, "tracker/site_detail.html", {
        "site": site, "invoice": site.invoice, "po": site.invoice.po,
        "expenses": site.expenses.select_related("created_by").all(),
        "expense_total": site.expense_total, "margin": site.margin,
    })


@login_required
def po_detail(request, pk):
    po = get_object_or_404(PO.objects.with_totals(), pk=pk)
    if request.method == "POST":
        act = request.POST.get("action")
        try:
            if act == "status":
                new = request.POST.get("status")
                if new not in {c.value for c in PO.Status}:
                    raise ValidationError("Unknown status.")
                po.apply_decision(new, "manual", request.POST.get("note", ""), user=request.user)
                messages.success(request, f"Marked {po.number} as {new}.")
            elif act == "invoice":
                if po.is_archived:
                    raise ValidationError(
                        f"{po.number} is archived. Restore it on the Archive page before adding invoices.")
                inv = Invoice(po=po, number=request.POST.get("number", "").strip(),
                              date=parse_date(request.POST.get("date", "")) or None,
                              net=_money(request.POST.get("net"), "Net amount"),
                              vat=_money(request.POST.get("vat"), "VAT", required=False), created_by=request.user)
                if not inv.number:
                    raise ValidationError("Invoice number is required.")
                used_after = po.invoiced_total + inv.total
                over = used_after > po.value
                if over and not request.user.is_staff:
                    raise ValidationError(f"This invoice would put the PO over its value by {used_after - po.value:,.2f}. Ask an admin.")
                inv.over_limit = over
                inv.clean()
                with transaction.atomic():
                    inv.save()
                messages.success(request, "Invoice added." + (" Note: PO is now over its value." if over else ""))
            elif act == "archive":
                po.archive(request.user)
                messages.success(request, f"{po.number} archived. It is hidden from the dashboard and totals.")
                return redirect("po_list")
            elif act == "restore":
                po.restore()
                messages.success(request, f"{po.number} restored.")
                return redirect("po_detail", pk=pk)
            elif act == "delete_invoice" and request.user.is_staff:
                get_object_or_404(Invoice, pk=request.POST.get("invoice"), po=po).delete()
                messages.success(request, "Invoice deleted.")
        except ValidationError as e:
            messages.error(request, " ".join(e.messages))
        except IntegrityError:
            messages.error(request, "That invoice number already exists on this PO.")
        return redirect("po_detail", pk=pk)
    return render(request, "tracker/po_detail.html", {
        "po": po, "invoices": po.invoices.all(), "decisions": po.decisions.select_related("by", "email")[:20],
        "statuses": PO.Status.choices, "archived": po.is_archived,
        "warn_declined": po.status in (PO.Status.DECLINED, PO.Status.CANCELLED) and po.invoices.exists()})


@login_required
def review(request):
    if request.method == "POST":
        f = get_object_or_404(Finding, pk=request.POST.get("finding"), state=Finding.State.PENDING)
        if request.POST.get("action") == "apply" and f.po and f.decision in ("approved", "declined"):
            f.po.apply_decision(f.decision, "email", f.evidence, user=request.user, email=f.email)
            f.state = Finding.State.APPLIED
            messages.success(request, f"{f.po.number} marked {f.decision}.")
        else:
            f.state = Finding.State.IGNORED
        f.save()
        return redirect("review")
    pending = Finding.objects.filter(state=Finding.State.PENDING).select_related("email", "po")
    recent = Finding.objects.exclude(state=Finding.State.PENDING).exclude(decision="unclear").select_related("email", "po")[:15]
    return render(request, "tracker/review.html", {"pending": pending, "recent": recent})
