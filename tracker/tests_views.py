import io

from django.contrib.auth import get_user_model
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase
from django.urls import reverse
from openpyxl import Workbook, load_workbook

from .models import PO


def workbook_bytes(number="PO-9001", value=1000):
    wb = Workbook()
    ws = wb.active
    ws.append(["", "Project", "PO", "Value", "Entity", "Used", "X", "Date"])
    ws.append(["", "GEM ATP", number, value, "NG", 0, "", "01/02/2026"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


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
        self.assertIn('const VERSION = "1.1.0"', body)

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


class ImporterRegressionTests(TestCase):
    def test_workbook_helper_is_parseable(self):
        from .importer import parse_workbook
        items, problems = parse_workbook(io.BytesIO(workbook_bytes(number="PO-9002")))
        self.assertEqual(items[0]["number"], "PO-9002")
        self.assertEqual(items[0]["date"], "2026-02-01")
        self.assertEqual(problems, [])
