import io
from datetime import date
from decimal import Decimal

from django.conf import settings
from django.contrib.auth import get_user_model
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase
from django.urls import reverse
from openpyxl import Workbook, load_workbook

from .models import PO, Expense, Invoice, InvoiceSite


def workbook_bytes(number="PO-9001", value=1000):
    wb = Workbook()
    ws = wb.active
    ws.append(["", "Project", "PO", "Value", "Entity", "Used", "X", "Date"])
    ws.append(["", "GEM ATP", number, value, "NG", 0, "", "01/02/2026"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def invoice_table_bytes():
    """A spreadsheet in the shape the capture page expects: one row per invoice."""
    wb = Workbook()
    ws = wb.active
    ws.append(["PO Number", "Invoice No", "Date", "Net", "VAT", "Total"])
    ws.append(["PO-NG010035963", "KGRNL/26/IHS/250", date(2026, 12, 1), 55000, 4125, 59125])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def csv_workbook_bytes():
    """The same tracker layout as workbook_bytes(), exported as CSV."""
    return (
        ",Project,PO,Value,Entity,Used,X,Date\r\n"
        ",GEM ATP,PO-9001,1000,NG,0,,01/02/2026\r\n"
    ).encode("utf-8")


def csv_invoice_bytes():
    return (
        "PO Number,Invoice No,Date,Net,VAT,Total\r\n"
        "PO-NG010035963,KGRNL/26/IHS/250,2026-12-01,55000,4125,59125\r\n"
    ).encode("utf-8")


class TrackerViewTests(TestCase):
    def setUp(self):
        self.staff = get_user_model().objects.create_user("tester", password="pw", is_staff=True)

    def test_pages_require_login(self):
        for name in ("po_list", "po_add", "export_xlsx", "import_xlsx"):
            self.assertEqual(self.client.get(reverse(name)).status_code, 302, name)

    def test_healthz_is_public_and_checks_database(self):
        resp = self.client.get(reverse("healthz"))
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.content, b"ok")

    def test_manifest_is_public_and_installable(self):
        resp = self.client.get(reverse("manifest"))
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp["Content-Type"], "application/manifest+json")
        data = resp.json()
        self.assertEqual(data["start_url"], "/")
        self.assertEqual(data["display"], "standalone")
        sizes = {icon["sizes"] for icon in data["icons"]}
        self.assertIn("192x192", sizes)
        self.assertIn("512x512", sizes)
        self.assertTrue(any(icon.get("purpose") == "maskable" for icon in data["icons"]))

    def test_service_worker_is_served_from_root_with_version(self):
        resp = self.client.get(reverse("service_worker"))
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp["Content-Type"], "application/javascript")
        self.assertEqual(resp["Service-Worker-Allowed"], "/")
        body = resp.content.decode()
        self.assertNotIn("__VERSION__", body)
        self.assertIn(f'const VERSION = "{settings.APP_VERSION}"', body)

    def test_offline_page_is_public(self):
        resp = self.client.get(reverse("offline"))
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "You're offline")

    def test_base_page_links_the_manifest(self):
        self.client.force_login(self.staff)
        resp = self.client.get(reverse("po_list"))
        self.assertContains(resp, 'rel="manifest"')
        self.assertContains(resp, "/static/images/pwa-192.png")

    def test_add_po_creates_and_redirects(self):
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("po_add"), {
            "number": "PO-1001", "project": "GEM ATP", "entity": "NG", "vendor": "Acme",
            "spend_class": "Operations", "value": "5000.50", "opening_used": "100.25",
            "status": "pending", "date": "2026-02-01", "note": "New PO",
        })
        po = PO.objects.get(number="PO-1001")
        self.assertRedirects(resp, reverse("po_detail", args=[po.pk]))
        self.assertEqual(str(po.value), "5000.50")
        self.assertEqual(str(po.opening_used), "100.25")

    def test_add_po_defaults_opening_used_to_zero(self):
        self.client.force_login(self.staff)
        self.client.post(reverse("po_add"), {"number": "PO-1002", "value": "10", "status": "pending"})
        self.assertEqual(str(PO.objects.get(number="PO-1002").opening_used), "0.00")

    def test_add_po_rejects_duplicate_number(self):
        PO.objects.create(number="PO-1001", value=10)
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("po_add"), {"number": "po-1001", "value": "5", "status": "pending"})
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "already exists")
        self.assertEqual(PO.objects.count(), 1)

    def test_dashboard_has_checkbox_and_edit_button_per_po(self):
        po = PO.objects.create(number="PO-3001", value=10)
        self.client.force_login(self.staff)
        resp = self.client.get(reverse("po_list"))
        self.assertContains(resp, 'name="selected"')
        self.assertContains(resp, 'id="check-all"')
        self.assertContains(resp, reverse("po_edit", args=[po.pk]))

    def test_edit_po_requires_login(self):
        po = PO.objects.create(number="PO-3002", value=10)
        resp = self.client.get(reverse("po_edit", args=[po.pk]))
        self.assertEqual(resp.status_code, 302)

    def test_edit_po_changes_the_number(self):
        po = PO.objects.create(number="PO-NG0800003283", value=10)
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("po_edit", args=[po.pk]), {
            "number": "PO-NG080003283", "project": "GEM ATP", "entity": "NG",
            "vendor": "", "spend_class": "", "value": "10.00", "opening_used": "0",
            "status": "pending", "date": "", "note": "", "kaid_figure": "",
        })
        self.assertRedirects(resp, reverse("po_detail", args=[po.pk]))
        po.refresh_from_db()
        self.assertEqual(po.number, "PO-NG080003283")

    def test_edit_po_keeps_its_own_number(self):
        po = PO.objects.create(number="PO-3003", value=10)
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("po_edit", args=[po.pk]), {
            "number": "PO-3003", "value": "12", "status": "pending",
        })
        self.assertRedirects(resp, reverse("po_detail", args=[po.pk]))
        self.assertEqual(PO.objects.get(pk=po.pk).value, Decimal("12.00"))

    def test_edit_po_rejects_another_pos_number(self):
        PO.objects.create(number="PO-A", value=10)
        other = PO.objects.create(number="PO-B", value=10)
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("po_edit", args=[other.pk]), {
            "number": "PO-A", "value": "10", "status": "pending",
        })
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "already exists")
        self.assertEqual(PO.objects.get(pk=other.pk).number, "PO-B")

    def test_bulk_archive_archives_selected_pos(self):
        a = PO.objects.create(number="PO-B1", value=10)
        b = PO.objects.create(number="PO-B2", value=10)
        keep = PO.objects.create(number="PO-B3", value=10)
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("po_bulk"), {
            "action": "archive", "selected": [a.pk, b.pk],
        })
        self.assertRedirects(resp, reverse("po_list"))
        self.assertTrue(PO.objects.get(pk=a.pk).is_archived)
        self.assertTrue(PO.objects.get(pk=b.pk).is_archived)
        self.assertFalse(PO.objects.get(pk=keep.pk).is_archived)

    def test_bulk_set_status_updates_selected_pos(self):
        a = PO.objects.create(number="PO-S1", value=10)
        b = PO.objects.create(number="PO-S2", value=10)
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("po_bulk"), {
            "action": "set_status", "status": "approved", "selected": [a.pk, b.pk],
        })
        self.assertRedirects(resp, reverse("po_list"))
        self.assertEqual(PO.objects.get(pk=a.pk).status, "approved")
        self.assertEqual(PO.objects.get(pk=b.pk).status, "approved")

    def test_bulk_without_selection_is_a_no_op(self):
        po = PO.objects.create(number="PO-N1", value=10)
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("po_bulk"), {"action": "archive"})
        self.assertRedirects(resp, reverse("po_list"))
        self.assertFalse(PO.objects.get(pk=po.pk).is_archived)

    def test_export_xlsx_matches_filters(self):
        PO.objects.create(number="PO-2001", project="GEM ATP", value=1000, opening_used=250)
        PO.objects.create(number="PO-2002", project="Other", value=800)
        self.client.force_login(self.staff)
        resp = self.client.get(reverse("export_xlsx"), {"project": "GEM ATP"})
        self.assertEqual(resp.status_code, 200)
        self.assertIn("spreadsheetml", resp["Content-Type"])
        ws = load_workbook(io.BytesIO(resp.content)).active
        numbers = [row[0] for row in ws.iter_rows(min_row=2, values_only=True)]
        self.assertIn("PO-2001", numbers)
        self.assertNotIn("PO-2002", numbers)
        self.assertIn("Total (live POs)", numbers)

    def test_multiple_project_and_status_filters(self):
        PO.objects.create(number="PO-A1", project="GEM ATP", value=100, status="approved")
        PO.objects.create(number="PO-B1", project="RFH", value=200, status="approved")
        PO.objects.create(number="PO-C1", project="Other", value=300, status="pending")
        self.client.force_login(self.staff)

        params = {"project": ["GEM ATP", "RFH"], "status": ["approved"]}
        resp = self.client.get(reverse("po_list"), params)
        self.assertContains(resp, "PO-A1")
        self.assertContains(resp, "PO-B1")
        self.assertNotContains(resp, "PO-C1")

        export = self.client.get(reverse("export_xlsx"), params)
        ws = load_workbook(io.BytesIO(export.content)).active
        numbers = [row[0] for row in ws.iter_rows(min_row=2, values_only=True)]
        self.assertIn("PO-A1", numbers)
        self.assertIn("PO-B1", numbers)
        self.assertNotIn("PO-C1", numbers)

    def test_import_requires_staff(self):
        user = get_user_model().objects.create_user("viewer", password="pw")
        self.client.force_login(user)
        self.assertEqual(self.client.get(reverse("import_xlsx")).status_code, 403)

    def test_import_preview_then_confirm(self):
        self.client.force_login(self.staff)
        upload = SimpleUploadedFile("sheet.xlsx", workbook_bytes(), content_type="application/vnd.ms-excel")
        resp = self.client.post(reverse("import_xlsx"), {"file": upload})
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "PO-9001")
        self.assertFalse(PO.objects.filter(number="PO-9001").exists())

        resp = self.client.post(reverse("import_xlsx"), {"action": "confirm"})
        self.assertRedirects(resp, reverse("po_list"))
        po = PO.objects.get(number="PO-9001")
        self.assertEqual(str(po.value), "1000.00")
        self.assertEqual(str(po.opening_used), "0.00")

    def test_import_skips_existing(self):
        PO.objects.create(number="PO-9001", value=10)
        self.client.force_login(self.staff)
        upload = SimpleUploadedFile("sheet.xlsx", workbook_bytes())
        resp = self.client.post(reverse("import_xlsx"), {"file": upload})
        self.assertContains(resp, "already in tracker")
        self.client.post(reverse("import_xlsx"), {"action": "confirm"})
        self.assertEqual(PO.objects.filter(number="PO-9001").count(), 1)

    def test_import_accepts_csv(self):
        self.client.force_login(self.staff)
        upload = SimpleUploadedFile("tracker.csv", csv_workbook_bytes(), content_type="text/csv")
        resp = self.client.post(reverse("import_xlsx"), {"file": upload})
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "PO-9001")
        self.client.post(reverse("import_xlsx"), {"action": "confirm"})
        self.assertTrue(PO.objects.filter(number="PO-9001").exists())

    def test_import_refuses_other_files(self):
        self.client.force_login(self.staff)
        upload = SimpleUploadedFile("notes.docx", b"not a sheet")
        resp = self.client.post(reverse("import_xlsx"), {"file": upload})
        self.assertRedirects(resp, reverse("import_xlsx"))

    # ---- invoice sites and expenses -----------------------------------------

    def _invoice_with_site(self):
        po = PO.objects.create(number="PO-NG040037765", value=Decimal("9632000"))
        invoice = Invoice.objects.create(po=po, number="KGRNL/26/INT/236",
                                          net=Decimal("3360000"), vat=Decimal("252000"))
        site = InvoiceSite.objects.create(invoice=invoice, site_code="IHS_KAD_0935A",
                                          customer="PTMA", amount=Decimal("80000"),
                                          allocation_date=date(2026, 10, 8))
        return po, invoice, site

    def test_invoice_detail_lists_sites_and_totals(self):
        _, invoice, site = self._invoice_with_site()
        self.client.force_login(self.staff)
        resp = self.client.get(reverse("invoice_detail", args=[invoice.pk]))
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "IHS_KAD_0935A")
        self.assertContains(resp, "PTMA")
        self.assertContains(resp, "80000.00")
        self.assertContains(resp, "3280000.00")  # left to allocate

    def test_site_page_records_expenses_and_narration(self):
        _, invoice, site = self._invoice_with_site()
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("site_detail", args=[site.pk]), {
            "action": "update", "amount": "80000.00",
            "allocation_date": "2026-10-08", "rfi_date": "2026-10-12",
            "narration": "Replaced faulty rectifier",
        })
        self.assertRedirects(resp, reverse("site_detail", args=[site.pk]))
        site.refresh_from_db()
        self.assertEqual(site.narration, "Replaced faulty rectifier")
        self.assertEqual(site.rfi_date, date(2026, 10, 12))

        resp = self.client.post(reverse("site_detail", args=[site.pk]), {
            "action": "expense", "date": "2026-10-09",
            "description": "Transport", "amount": "15000.00",
            "narration": "Two trips",
        })
        self.assertRedirects(resp, reverse("site_detail", args=[site.pk]))
        self.assertEqual(site.expenses.count(), 1)
        self.assertEqual(site.expense_total, Decimal("15000.00"))
        self.assertEqual(site.margin, Decimal("65000.00"))
        resp = self.client.get(reverse("site_detail", args=[site.pk]))
        self.assertContains(resp, "Transport")

    def test_invoice_page_adds_a_site_manually(self):
        _, invoice, _ = self._invoice_with_site()
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("invoice_detail", args=[invoice.pk]), {
            "action": "add_site", "site_code": "ihs_lag_0934",
            "amount": "80000.00", "narration": "",
        })
        self.assertRedirects(resp, reverse("invoice_detail", args=[invoice.pk]))
        self.assertTrue(invoice.sites.filter(site_code="IHS_LAG_0934").exists())

    def test_capture_saves_scanned_sites_with_the_invoice(self):
        from unittest import mock

        po = PO.objects.create(number="PO-NG040037765", value=Decimal("9632000"))
        scanned = {"items": [{
            "po_number": "PO-NG040037765", "invoice_number": "KGRNL/26/INT/236",
            "date": "2026-11-23", "net": "3360000.00", "vat": "252000.00",
            "total": "3612000.00", "warnings": [],
            "sites": [{"site_code": "IHS_KAD_0935A", "customer": "PTMA",
                       "confirmation_id": "IHS_KAD_0935A",
                       "allocation_date": "2026-10-08", "rfi_date": "2026-10-12",
                       "asset_class": "Closed", "po_number": "PO-NG040037765",
                       "entity": "INT", "po_qty": "112",
                       "invoice_number": "KGRNL/26/INT/236", "currency": "NGN",
                       "amount": "80000.00", "access_ref": "IHSREF/261012075801",
                       "access_ref_no": "", "feedback": "100% invoiced"}],
        }], "problems": [], "method": "ocr", "pages": 2, "text": ""}
        upload = SimpleUploadedFile("scan.pdf", b"%PDF-1.4 fake", content_type="application/pdf")
        self.client.force_login(self.staff)
        with mock.patch("tracker.views.scan_document", return_value=scanned):
            self.client.post(reverse("capture"), {"file": upload})
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG040037765", "invoice_0": "KGRNL/26/INT/236",
            "date_0": "2026-11-23", "net_0": "3360000.00",
            "vat_0": "252000.00", "value_0": "",
        })
        self.assertRedirects(resp, reverse("po_list"))
        invoice = Invoice.objects.get(number="KGRNL/26/INT/236")
        site = invoice.sites.get()
        self.assertEqual(site.site_code, "IHS_KAD_0935A")
        self.assertEqual(site.amount, Decimal("80000.00"))
        self.assertEqual(site.allocation_date, date(2026, 10, 8))
        self.assertEqual(site.access_ref, "IHSREF/261012075801")

    # ---- capture a PDF / scan / spreadsheet ---------------------------------

    def test_capture_requires_login(self):
        self.assertEqual(self.client.get(reverse("capture")).status_code, 302)

    def test_capture_reads_a_csv_invoice(self):
        self.client.force_login(self.staff)
        upload = SimpleUploadedFile("invoices.csv", csv_invoice_bytes(), content_type="text/csv")
        resp = self.client.post(reverse("capture"), {"file": upload})
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "KGRNL/26/IHS/250")
        self.assertContains(resp, "59125.00")

    def _upload_invoice(self):
        upload = SimpleUploadedFile(
            "invoices.xlsx", invoice_table_bytes(),
            content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        return self.client.post(reverse("capture"), {"file": upload})

    def test_capture_preview_shows_extracted_invoice(self):
        self.client.force_login(self.staff)
        resp = self._upload_invoice()
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "KGRNL/26/IHS/250")
        self.assertContains(resp, "PO-NG010035963")
        self.assertContains(resp, "will create PO")
        self.assertEqual(PO.objects.count(), 0)

    def test_capture_adds_invoice_to_existing_po(self):
        po = PO.objects.create(number="PO-NG010035963", value=Decimal("1000000"))
        self.client.force_login(self.staff)
        self._upload_invoice()
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG010035963", "invoice_0": "KGRNL/26/IHS/250",
            "date_0": "2026-12-01", "net_0": "55000.00", "vat_0": "4125.00", "value_0": "",
        })
        self.assertRedirects(resp, reverse("po_list"))
        invoice = Invoice.objects.get(number="KGRNL/26/IHS/250")
        self.assertEqual(invoice.po, po)
        self.assertEqual(invoice.total, Decimal("59125.00"))
        self.assertTrue(invoice.document_sha256)
        self.assertEqual(PO.objects.count(), 1)

    def test_capture_creates_missing_po_then_attaches_invoice(self):
        self.client.force_login(self.staff)
        self._upload_invoice()
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG010035963", "invoice_0": "KGRNL/26/IHS/250",
            "date_0": "2026-12-01", "net_0": "55000.00", "vat_0": "4125.00",
            "value_0": "59125.00",
        })
        self.assertRedirects(resp, reverse("po_list"))
        po = PO.objects.get(number="PO-NG010035963")
        self.assertEqual(po.value, Decimal("59125.00"))
        self.assertEqual(po.invoices.count(), 1)
        self.assertEqual(po.balance, Decimal("0.00"))

    def test_capture_skips_invoice_already_logged(self):
        po = PO.objects.create(number="PO-NG010035963", value=Decimal("1000000"))
        Invoice.objects.create(po=po, number="KGRNL/26/IHS/250", net=Decimal("1"))
        self.client.force_login(self.staff)
        self._upload_invoice()
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG010035963", "invoice_0": "KGRNL/26/IHS/250",
            "date_0": "", "net_0": "55000.00", "vat_0": "4125.00", "value_0": "",
        })
        self.assertRedirects(resp, reverse("po_list"))
        self.assertEqual(po.invoices.count(), 1)

    def test_capture_skips_invoice_with_the_same_site_set(self):
        from unittest import mock

        po = PO.objects.create(number="PO-NG040037765", value=Decimal("9632000"))
        existing = Invoice.objects.create(
            po=po, number="KGRNL/26/INT/236",
            net=Decimal("3360000"), vat=Decimal("252000"))
        InvoiceSite.objects.create(
            invoice=existing, site_code="IHS_KAD_0935A", amount=Decimal("80000"))
        scanned = {"items": [{
            "po_number": "PO-NG040037765", "invoice_number": "KGRNL/26/INT/999",
            "date": "2026-11-24", "net": "80000.00", "vat": "6000.00",
            "total": "86000.00", "warnings": [],
            "sites": [{"site_code": "IHS_KAD_0935A", "amount": "80000.00"}],
        }], "problems": [], "method": "ocr", "pages": 1, "text": ""}
        upload = SimpleUploadedFile("scan.pdf", b"%PDF-1.4 fake", content_type="application/pdf")
        self.client.force_login(self.staff)
        with mock.patch("tracker.views.scan_document", return_value=scanned):
            preview = self.client.post(reverse("capture"), {"file": upload})
        self.assertContains(preview, "same site set")
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG040037765", "invoice_0": "KGRNL/26/INT/999",
            "date_0": "2026-11-24", "net_0": "80000.00",
            "vat_0": "6000.00", "value_0": "",
        })
        self.assertRedirects(resp, reverse("po_list"))
        self.assertEqual(po.invoices.count(), 1)
        self.assertFalse(Invoice.objects.filter(number="KGRNL/26/INT/999").exists())

    def test_near_match_flags_extra_zero_typo_as_strong(self):
        from .views import _po_near_matches

        PO.objects.create(number="PO-NG0800003283", value=Decimal("677250"))
        matches = _po_near_matches("PO-NG080003283")
        self.assertTrue(any(m["number"] == "PO-NG0800003283" and m["strong"] for m in matches))

    def test_near_match_flags_letter_digit_typo_as_strong(self):
        from .views import _po_near_matches

        PO.objects.create(number="PO-NG040027365-1", value=Decimal("264750"))
        matches = _po_near_matches("PO-NGG40027365-1")
        self.assertTrue(any(m["number"] == "PO-NG040027365-1" and m["strong"] for m in matches))

    def test_near_match_does_not_mark_a_different_po_as_strong(self):
        from .views import _po_near_matches

        # PO-NG040035963 and PO-NG010035963 are genuinely different POs that
        # differ by one digit; the other must only ever be a weak suggestion.
        PO.objects.create(number="PO-NG040035963", value=Decimal("1000"))
        matches = _po_near_matches("PO-NG010035963")
        self.assertTrue(matches)
        self.assertFalse(any(m["strong"] for m in matches))

    def test_capture_preview_offers_existing_po_for_a_typo(self):
        from unittest import mock

        po = PO.objects.create(number="PO-NG0800003283", value=Decimal("677250"))
        scanned = {"items": [{
            "po_number": "PO-NG080003283", "invoice_number": "KGRNL/26/GICL/233",
            "date": "2026-11-25", "net": "630000.00", "vat": "47250.00",
            "total": "677250.00", "warnings": [], "sites": [],
        }], "problems": [], "method": "ocr", "pages": 1, "text": ""}
        upload = SimpleUploadedFile("scan.pdf", b"%PDF-1.4 fake", content_type="application/pdf")
        self.client.force_login(self.staff)
        with mock.patch("tracker.views.scan_document", return_value=scanned):
            preview = self.client.post(reverse("capture"), {"file": upload})
        self.assertContains(preview, "Use existing PO-NG0800003283")
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG080003283", "match_0": "PO-NG0800003283",
            "invoice_0": "KGRNL/26/GICL/233",
            "date_0": "2026-11-25", "net_0": "630000.00",
            "vat_0": "47250.00", "value_0": "",
        })
        self.assertRedirects(resp, reverse("po_list"))
        self.assertEqual(PO.objects.count(), 1)
        self.assertEqual(po.invoices.count(), 1)
        self.assertEqual(Invoice.objects.get().po, po)

    def test_capture_creates_the_po_when_no_match_is_chosen(self):
        from unittest import mock

        po = PO.objects.create(number="PO-NG0800003283", value=Decimal("677250"))
        scanned = {"items": [{
            "po_number": "PO-NG080003283", "invoice_number": "KGRNL/26/GICL/233",
            "date": "2026-11-25", "net": "630000.00", "vat": "47250.00",
            "total": "677250.00", "warnings": [], "sites": [],
        }], "problems": [], "method": "ocr", "pages": 1, "text": ""}
        upload = SimpleUploadedFile("scan.pdf", b"%PDF-1.4 fake", content_type="application/pdf")
        self.client.force_login(self.staff)
        with mock.patch("tracker.views.scan_document", return_value=scanned):
            self.client.post(reverse("capture"), {"file": upload})
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG080003283", "match_0": "",
            "invoice_0": "KGRNL/26/GICL/233",
            "date_0": "2026-11-25", "net_0": "630000.00",
            "vat_0": "47250.00", "value_0": "677250.00",
        })
        self.assertRedirects(resp, reverse("po_list"))
        # Explicit "create new" leaves the original untouched and makes a new PO.
        self.assertEqual(PO.objects.count(), 2)
        self.assertTrue(PO.objects.filter(number="PO-NG080003283").exists())
        self.assertEqual(po.invoices.count(), 0)

    def test_used_comes_only_from_uploaded_invoices(self):
        po = PO.objects.create(
            number="PO-OLD", value=Decimal("1000"), opening_used=Decimal("900"))
        self.assertEqual(po.used, Decimal("0.00"))
        self.assertEqual(po.balance, Decimal("1000.00"))

        Invoice.objects.create(po=po, number="INV-1", net=Decimal("400"), vat=Decimal("30"))
        po = PO.objects.with_totals().get(pk=po.pk)
        self.assertEqual(po.used, Decimal("430.00"))
        self.assertEqual(po.balance, Decimal("570.00"))

        Invoice.objects.create(po=po, number="INV-2", net=Decimal("500"), vat=Decimal("20"))
        po = PO.objects.with_totals().get(pk=po.pk)
        self.assertEqual(po.used, Decimal("950.00"))
        self.assertEqual(po.balance, Decimal("50.00"))

    def test_capture_counts_only_the_uploaded_invoice_even_with_old_sheet_used(self):
        po = PO.objects.create(
            number="PO-NG010035963", value=Decimal("1000000"),
            opening_used=Decimal("1000000"))
        self.client.force_login(self.staff)
        self._upload_invoice()
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG010035963", "invoice_0": "KGRNL/26/IHS/250",
            "date_0": "2026-12-01", "net_0": "55000.00", "vat_0": "4125.00", "value_0": "",
        })
        self.assertRedirects(resp, reverse("po_list"))
        invoice = Invoice.objects.get(number="KGRNL/26/IHS/250")
        self.assertFalse(invoice.over_limit)
        po = PO.objects.with_totals().get(pk=po.pk)
        self.assertEqual(po.used, Decimal("59125.00"))
        self.assertEqual(po.balance, Decimal("940875.00"))

    def test_capture_needs_po_value_for_a_new_po(self):
        self.client.force_login(self.staff)
        self._upload_invoice()
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG010035963", "invoice_0": "KGRNL/26/IHS/250",
            "date_0": "2026-12-01", "net_0": "55000.00", "vat_0": "4125.00", "value_0": "",
        })
        self.assertEqual(resp.status_code, 200)  # stays on the preview
        self.assertContains(resp, "enter the PO value")
        self.assertEqual(PO.objects.count(), 0)

    def test_capture_rejects_unsupported_file(self):
        self.client.force_login(self.staff)
        upload = SimpleUploadedFile("note.docx", b"not a document")
        resp = self.client.post(reverse("capture"), {"file": upload})
        self.assertRedirects(resp, reverse("capture"))

    def test_capture_blocks_non_staff_over_limit(self):
        viewer = get_user_model().objects.create_user("viewer", password="pw")
        po = PO.objects.create(number="PO-NG010035963", value=Decimal("1000"))
        self.client.force_login(viewer)
        self._upload_invoice()
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG010035963", "invoice_0": "KGRNL/26/IHS/250",
            "date_0": "", "net_0": "55000.00", "vat_0": "4125.00", "value_0": "",
        })
        self.assertRedirects(resp, reverse("po_list"))
        self.assertFalse(po.invoices.exists())

    # ---- archive / soft delete ---------------------------------------------

    def test_archive_hides_po_from_dashboard_and_totals(self):
        po = PO.objects.create(number="PO-ARC1", project="GEM ATP", value=Decimal("1000"))
        Invoice.objects.create(po=po, number="INV-A", net=Decimal("400"))
        self.client.force_login(self.staff)
        resp = self.client.post(reverse("po_detail", args=[po.pk]), {"action": "archive"})
        self.assertRedirects(resp, reverse("po_list"))
        po.refresh_from_db()
        self.assertIsNotNone(po.archived_at)
        self.assertEqual(po.archived_by, self.staff)
        resp = self.client.get(reverse("po_list"))
        self.assertNotContains(resp, "PO-ARC1")
        self.assertEqual(resp.context["total_value"], 0)
        self.assertEqual(resp.context["total_used"], 0)
        export = self.client.get(reverse("export_xlsx"))
        ws = load_workbook(io.BytesIO(export.content)).active
        numbers = [row[0] for row in ws.iter_rows(min_row=2, values_only=True)]
        self.assertNotIn("PO-ARC1", numbers)

    def test_archive_page_lists_and_restores(self):
        po = PO.objects.create(number="PO-ARC2", project="RFH", value=Decimal("500"))
        po.archive(self.staff)
        self.client.force_login(self.staff)
        resp = self.client.get(reverse("po_archive"))
        self.assertContains(resp, "PO-ARC2")
        self.assertContains(resp, "tester")
        resp = self.client.post(reverse("po_archive"), {"action": "restore", "po": po.pk})
        self.assertRedirects(resp, reverse("po_archive"))
        po.refresh_from_db()
        self.assertIsNone(po.archived_at)
        self.assertContains(self.client.get(reverse("po_list")), "PO-ARC2")

    def test_permanent_delete_needs_staff_and_the_exact_number(self):
        po = PO.objects.create(number="PO-DEL", value=Decimal("100"))
        invoice = Invoice.objects.create(po=po, number="INV-DEL", net=Decimal("50"))
        site = InvoiceSite.objects.create(invoice=invoice, site_code="IHS_X_1", amount=Decimal("50"))
        expense = Expense.objects.create(site=site, description="Labour", amount=Decimal("10"))
        po.archive(self.staff)
        viewer = get_user_model().objects.create_user("viewer2", password="pw")
        self.client.force_login(viewer)
        resp = self.client.post(reverse("po_archive"), {
            "action": "delete", "po": po.pk, "confirm": "PO-DEL"})
        self.assertEqual(resp.status_code, 403)
        self.assertTrue(PO.objects.filter(pk=po.pk).exists())
        self.client.force_login(self.staff)
        self.client.post(reverse("po_archive"), {
            "action": "delete", "po": po.pk, "confirm": "wrong"})
        self.assertTrue(PO.objects.filter(pk=po.pk).exists())
        self.client.post(reverse("po_archive"), {
            "action": "delete", "po": po.pk, "confirm": "PO-DEL"})
        self.assertFalse(PO.objects.filter(pk=po.pk).exists())
        self.assertFalse(Invoice.objects.filter(pk=invoice.pk).exists())
        self.assertFalse(InvoiceSite.objects.filter(pk=site.pk).exists())
        self.assertFalse(Expense.objects.filter(pk=expense.pk).exists())

    def test_capture_still_detects_an_invoice_on_an_archived_po(self):
        po = PO.objects.create(number="PO-NG010035963", value=Decimal("1000000"))
        Invoice.objects.create(po=po, number="KGRNL/26/IHS/250", net=Decimal("59125"))
        po.archive(self.staff)
        self.client.force_login(self.staff)
        preview = self._upload_invoice()
        self.assertContains(preview, "already on")
        self.assertContains(preview, "archived")
        resp = self.client.post(reverse("capture"), {
            "action": "confirm", "count": "1",
            "po_0": "PO-NG010035963", "invoice_0": "KGRNL/26/IHS/250",
            "date_0": "2026-12-01", "net_0": "55000.00", "vat_0": "4125.00", "value_0": "",
        })
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, "archived")
        self.assertEqual(po.invoices.count(), 1)


class ImporterRegressionTests(TestCase):
    def test_workbook_helper_is_parseable(self):
        from .importer import parse_workbook
        items, problems = parse_workbook(io.BytesIO(workbook_bytes(number="PO-9002")))
        self.assertEqual(items[0]["number"], "PO-9002")
        self.assertEqual(items[0]["date"], "2026-02-01")
        self.assertEqual(problems, [])
