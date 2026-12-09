"""Tests for the document reader: text parsing, spreadsheets, PDFs, OCR routing."""
import io
from datetime import date
from decimal import Decimal

from django.test import SimpleTestCase
from openpyxl import Workbook

from . import docscan

# The fields this app cares about, as OCR actually returned them from a real
# CamScanner IHS invoice (lines split mid-number, month glued to the day).
INVOICE_LINES = [
    "Invoiceno KGRNL/26/IH S/250",
    "PO-NG010035963",
    "December12026",
    "55,000.00",
    "55,000.00",
    "55,000.00",
    "COSt(NET)",
    "4,125.00",
    "59,125.00",
    "VAT @7.5",
    "Total invoice",
    "SubTotal",
]


class InvoiceTextTests(SimpleTestCase):
    def test_reads_po_invoice_amounts_and_date(self):
        item = docscan.analyse(INVOICE_LINES)
        self.assertEqual(item["po_number"], "PO-NG010035963")
        self.assertEqual(item["invoice_number"], "KGRNL/26/IHS/250")
        self.assertEqual(item["net"], "55000.00")
        self.assertEqual(item["vat"], "4125.00")
        self.assertEqual(item["total"], "59125.00")
        self.assertEqual(item["date"], "2026-12-01")
        self.assertEqual(item["warnings"], [])

    def test_po_number_forms_are_normalised(self):
        for raw in ("PO-NG010035963", "po ng 010035963", "PO/NG/010035963", "NG010035963"):
            self.assertEqual(docscan.normalise_po(raw), "PO-NG010035963")

    def test_po_number_keeps_an_optional_suffix(self):
        # A suffixed PO ("PO-NG010032717-1", "PO-NG010032717-DUP2") is a distinct
        # PO, so the suffix must survive normalisation.
        self.assertEqual(docscan.normalise_po("PO-NG010032717-1"), "PO-NG010032717-1")
        self.assertEqual(docscan.normalise_po("PO-NG010032717-DUP2"), "PO-NG010032717-DUP2")
        self.assertEqual(docscan.normalise_po("NG010032717-1"), "PO-NG010032717-1")

    def test_po_number_does_not_swallow_the_next_table_column(self):
        # Real OCR from a sideways IHS invoice: the PO number ran straight into
        # the access-reference digits of the column beside it.
        glued = "PO-NG04003776543850712059330025873348361649803"
        self.assertEqual(docscan.normalise_po(glued), "PO-NG040037765")
        item = docscan.analyse(["IHS Purchase Order Number", "PO-NG040037765",
                                "IHSREF/261012075801", "80,000.00"])
        self.assertEqual(item["po_number"], "PO-NG040037765")

    def test_missing_po_is_a_warning_not_a_crash(self):
        item = docscan.analyse(["Invoice 123", "1,000.00"])
        self.assertEqual(item["po_number"], "")
        self.assertIn("No PO number found.", item["warnings"])

    def test_vat_is_derived_when_only_net_and_total_are_printed(self):
        item = docscan.analyse(["PO-NG010035963", "INV-1", "Net 100,000.00", "Total 107,500.00"])
        self.assertEqual(item["net"], "100000.00")
        self.assertEqual(item["vat"], "7500.00")
        self.assertEqual(item["total"], "107500.00")

    def test_net_is_derived_when_ocr_loses_the_subtotal_but_keeps_vat(self):
        # Real OCR from a sideways site schedule: the 3,360,000.00 subtotal line
        # was missed entirely, leaving only the VAT and the grand total.
        item = docscan.analyse(["PO-NG040037765", "KGRNL/26/INT/236",
                                "80,000.00", "252,000.00", "VAT @7.5",
                                "Total invoice", "3,612,000.00"])
        self.assertEqual(item["net"], "3360000.00")
        self.assertEqual(item["vat"], "252000.00")
        self.assertEqual(item["total"], "3612000.00")

    def test_invoice_without_vat(self):
        item = docscan.analyse(["PO-NG010035963", "KGRNL/26/INT/239", "165,000.00"])
        self.assertEqual(item["net"], "165000.00")
        self.assertEqual(item["vat"], "0.00")
        self.assertEqual(item["total"], "165000.00")

    def test_plain_spaced_dates(self):
        for line in ("01 Dec 2026", "1-Dec-26", "December 1, 2026", "01/12/2026", "2026-12-01"):
            item = docscan.analyse(["PO-NG010035963", "KGRNL/26/IHS/250", "1,000.00", line])
            self.assertEqual(item["date"], "2026-12-01", line)

    def test_month_first_numeric_date(self):
        item = docscan.analyse(["PO-NG010035963", "KGRNL/26/IHS/250", "1,000.00", "1/17/2026"])
        self.assertEqual(item["date"], "2026-01-17")

    def test_money_without_decimal_point_is_not_read_from_po_digits(self):
        item = docscan.analyse(["PO-NG010035963", "KGRNL/26/IHS/250", "No amount here"])
        self.assertEqual(item["total"], "0.00")

    def test_money_tokens_ignore_po_number_digits(self):
        values = docscan._money_tokens("PO-NG010035963 value 16,125,000.00")
        self.assertEqual(values, [Decimal("16125000.00")])


def table_bytes(rows):
    wb = Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class SpreadsheetTests(SimpleTestCase):
    def test_table_of_invoices_is_read_row_by_row(self):
        data = table_bytes([
            ["PO Number", "Invoice No", "Date", "Net", "VAT", "Total"],
            ["PO-NG010035963", "KGRNL/26/IHS/250", date(2026, 12, 1), 55000, 4125, 59125],
            ["PO-NG040034668", "KGRNL/26/INT/239", date(2026, 12, 3), 165000, 0, 165000],
        ])
        result = docscan.scan_document("invoices.xlsx", data)
        self.assertEqual(result["method"], "spreadsheet-table")
        self.assertEqual(len(result["items"]), 2)
        first, second = result["items"]
        self.assertEqual(first["po_number"], "PO-NG010035963")
        self.assertEqual(first["invoice_number"], "KGRNL/26/IHS/250")
        self.assertEqual(first["total"], "59125.00")
        self.assertEqual(second["po_number"], "PO-NG040034668")
        self.assertEqual(second["vat"], "0.00")

    def test_labelled_single_invoice_sheet(self):
        data = table_bytes([
            ["Field", "Value"],
            ["PO number", "PO-NG010035963"],
            ["Invoice number", "KGRNL/26/IHS/250"],
            ["Invoice date", "01/12/2026"],
            ["Net", 55000],
            ["VAT", 4125],
            ["Total", 59125],
        ])
        result = docscan.scan_document("one.xlsx", data)
        self.assertEqual(result["method"], "spreadsheet")
        item = result["items"][0]
        self.assertEqual(item["po_number"], "PO-NG010035963")
        self.assertEqual(item["invoice_number"], "KGRNL/26/IHS/250")
        self.assertEqual(item["total"], "59125.00")

    def test_csv_table_of_invoices(self):
        data = (
            "PO Number,Invoice No,Date,Net,VAT,Total\r\n"
            "PO-NG010035963,KGRNL/26/IHS/250,2026-12-01,55000,4125,59125\r\n"
        ).encode("utf-8")
        result = docscan.scan_document("invoices.csv", data)
        self.assertEqual(result["method"], "spreadsheet-table")
        item = result["items"][0]
        self.assertEqual(item["po_number"], "PO-NG010035963")
        self.assertEqual(item["date"], "2026-12-01")
        self.assertEqual(item["total"], "59125.00")

    def test_unsupported_extension_is_refused(self):
        with self.assertRaises(docscan.UnsupportedDocument):
            docscan.scan_document("notes.docx", b"hello")


class PdfTests(SimpleTestCase):
    def test_text_layer_pdf_is_read_without_ocr(self):
        try:
            import pymupdf
        except ImportError:  # pragma: no cover
            self.skipTest("pymupdf not installed")
        doc = pymupdf.open()
        page = doc.new_page()
        for index, line in enumerate([
            "IHS invoice", "PO-NG010035963", "KGRNL/26/IHS/250",
            "01 Dec 2026", "Net 55,000.00", "VAT 4,125.00", "Total 59,125.00",
        ]):
            page.insert_text((72, 72 + index * 16), line)
        result = docscan.scan_document("invoice.pdf", doc.tobytes())
        self.assertEqual(result["method"], "pdf-text")
        item = result["items"][0]
        self.assertEqual(item["po_number"], "PO-NG010035963")
        self.assertEqual(item["total"], "59125.00")

    def test_multipage_site_schedule_is_read_to_its_total(self):
        try:
            import pymupdf
        except ImportError:  # pragma: no cover
            self.skipTest("pymupdf not installed")
        # Page 1 is a site schedule: every row is 80,000, no grand total yet.
        # The real total is only printed on page 2, so stopping after page 1
        # would record 80,000 as the invoice total (the bug this guards).
        doc = pymupdf.open()
        first = doc.new_page()
        for i, line in enumerate([
            "IHS Purchase Order Number PO-NG040037765",
            "Kaid Invoice Number KGRNL/26/INT/236",
            "Invoice Date 23 Nov 2026",
            "IHS_LAG_0934 IHSREF/261012075801 80,000.00",
            "IHS_LAG_084A IHSREF/261013074350 80,000.00",
            "IHS_LAG_102A IHSREF/261014063358 80,000.00",
        ]):
            first.insert_text((60, 72 + i * 16), line)
        second = doc.new_page()
        for i, line in enumerate([
            "IHS_LAG_1017A IHSREF/261021064302 80,000.00",
            "Sub Total 3,360,000.00",
            "VAT @ 7.5 252,000.00",
            "Total invoice 3,612,000.00",
        ]):
            second.insert_text((60, 72 + i * 16), line)

        result = docscan.scan_document("schedule.pdf", doc.tobytes())
        self.assertEqual(result["pages"], 2)
        item = result["items"][0]
        self.assertEqual(item["po_number"], "PO-NG040037765")
        self.assertEqual(item["net"], "3360000.00")
        self.assertEqual(item["vat"], "252000.00")
        self.assertEqual(item["total"], "3612000.00")

    def test_site_schedule_is_rebuilt_from_ocr_boxes(self):
        headers = ["IHS Updated Site id", "Customer", "Confirmation ID", "Tech",
                   "Allocation", "SBC", "RFI date", "Audit", "PO Number",
                   "Entity", "PO Qty", "Invoice no", "Currency",
                   "Total cost (NET)", "Access ref", "TQM Feedback"]
        rows = [[
            "IHS_KAD_0935A", "PTMA", "IHS_KAD_0935A", "PTMA", "8-Oct-26",
            "Kaid Global", "12-Oct-26", "Closed", "PO-NG040037765", "INT",
            "112", "KGRNL/26/INT/236", "NGN", "80,000.00",
            "IHSREF/261012075801", "100% invoiced",
        ], [
            "IHS_KAD_0848A", "PTMA", "IHS_KAD_0848A", "PTMA", "8-Oct-26",
            "Kaid Global", "13-Oct-26", "Closed", "PO-NG040037765", "INI",
            "112", "KGRNL/26/INT/236", "NGN", "80,000.00",
            "IHSREF/261013074350", "100% Invoiced",
        ], [
            "IHS_KAD_1023A", "PTMA", "IHS_KAD_1023A", "PTMA", "8-Oct-26",
            "Kaid Global", "13-Oct-26", "Closed", "PO-NG040037765", "INT",
            "112", "KGRNL/26/INT/236", "NGN", "80,000.00",
            "IHSREF/261013074351", "100% invoiced",
        ], [
            "IHS_KAD_1070A", "PTMA", "IHS_KAD_1070A", "PTMA", "8-Oct-26",
            "Kaid Global", "13-Oct-26", "Closed", "PO-NG040037765", "INT",
            "112", "KGRNL/26/INT/236", "NGN", "80.000.00",
            "IHSREF/261013074352", "100% invoiced",
        ]]
        boxes = []
        for row_index, values in enumerate([headers] + rows):
            for column, text in enumerate(values):
                boxes.append({"text": text, "cx": 100 + column * 130,
                              "cy": 100 + row_index * 30, "w": 90, "h": 10})

        sites = docscan.sites_from_boxes(boxes)
        self.assertEqual(len(sites), 4)
        first = sites[0]
        self.assertEqual(first["site_code"], "IHS_KAD_0935A")
        self.assertEqual(first["customer"], "PTMA")
        self.assertEqual(first["confirmation_id"], "IHS_KAD_0935A")
        self.assertEqual(first["allocation_date"], "2026-10-08")
        self.assertEqual(first["rfi_date"], "2026-10-12")
        self.assertEqual(first["po_number"], "PO-NG040037765")
        self.assertEqual(first["invoice_number"], "KGRNL/26/INT/236")
        self.assertEqual(first["amount"], "80000.00")
        self.assertEqual(first["access_ref"], "IHSREF/261012075801")
        self.assertEqual(first["feedback"], "100% invoiced")
        # One-character OCR slips in an otherwise constant column are corrected.
        self.assertEqual(sites[1]["entity"], "INT")
        # A row whose amount OCR'd as 80.000.00 (dots for thousands) is kept.
        self.assertEqual(sites[3]["amount"], "80000.00")

    def test_compact_site_ids_are_given_underscores(self):
        # The id must always come out as IHS_<state>_<number>[suffix].
        self.assertEqual(docscan._clean_site_code("IHSEDO1266R"), "IHS_EDO_1266R")
        self.assertEqual(docscan._clean_site_code("IHS EDO127OR"), "IHS_EDO_1270R")
        self.assertEqual(docscan._clean_site_code("IHSEDO_1285R"), "IHS_EDO_1285R")
        self.assertEqual(docscan._clean_site_code("IHSNIG_1122R"), "IHS_NIG_1122R")
        self.assertEqual(docscan._clean_site_code("IHS_KWA_1038R"), "IHS_KWA_1038R")
        self.assertEqual(docscan._clean_site_code("IHS_IMO_13038"), "IHS_IMO_13038")

    def test_short_site_table_is_rebuilt(self):
        # A GICL invoice prints a compact table, not the 16-column IHS
        # schedule: site id, customer, PO, qty, invoice, total.
        header = ["Site id", "Customer", "PONumber", "POQty", "Invoice no", "COSt(NET)"]
        rows = [
            ["IHSEDO1266R", "GICL", "NG080003283", "61", "KGRNL/26/GICL/233", "90,000.00"],
            ["IHS EDO127OR", "GICL", "NG080003283", "61", "KGRNL/26/GICL/233", "90,000.00"],
            ["IHSEDO1282R", "GICL", "NG080003283", "61", "KGRNL/26/GICL/233", "90,000.00"],
        ]
        boxes = []
        for row_index, values in enumerate([header] + rows):
            for column, text in enumerate(values):
                boxes.append({"text": text, "cx": 100 + column * 130,
                              "cy": 100 + row_index * 30, "w": 90, "h": 10})

        sites = docscan.sites_from_boxes(boxes)
        self.assertEqual([s["site_code"] for s in sites],
                         ["IHS_EDO_1266R", "IHS_EDO_1270R", "IHS_EDO_1282R"])
        self.assertEqual(sites[0]["amount"], "90000.00")
        self.assertEqual(sites[0]["po_number"], "PO-NG080003283")
        self.assertEqual(sites[0]["invoice_number"], "KGRNL/26/GICL/233")

    def test_site_rows_above_the_invoice_net_are_not_attached(self):
        items = [{
            "net": "140000.00",
            "sites": [{"site_code": "IHS_IMO_0988A", "amount": "140000.00"},
                      {"site_code": "IHS_IMO_1303B", "amount": "140000.00"}],
            "missing": [],
        }]
        docscan._sites_must_fit_the_invoice(items)
        self.assertEqual(items[0]["sites"], [])
        self.assertTrue(any("adds up to more" in note for note in items[0]["missing"]))

    def test_site_rows_equal_to_the_invoice_net_are_kept(self):
        items = [{
            "net": "140000.00",
            "sites": [{"site_code": "IHS_IMO_0988A", "amount": "120000.00"},
                      {"site_code": "IHS_IMO_1303B", "amount": "20000.00"}],
            "missing": [],
        }]
        docscan._sites_must_fit_the_invoice(items)
        self.assertEqual(len(items[0]["sites"]), 2)
        self.assertEqual(items[0]["missing"], [])

    def test_scanned_pdf_goes_through_ocr(self):
        try:
            import pymupdf
        except ImportError:  # pragma: no cover
            self.skipTest("pymupdf not installed")
        # A page with no text layer at all must be routed to OCR. Patch the OCR
        # call so the test does not depend on model files or take 10 seconds.
        doc = pymupdf.open()
        doc.new_page()
        data = doc.tobytes()
        seen = {}

        def fake_boxes(image_bytes):
            seen["called"] = True
            texts = ["PO-NG010035963", "KGRNL/26/IHS/250", "1,000.00", "Total 1,075.00"]
            return [{"text": text, "cx": 100, "cy": 20 + i * 20, "w": 120, "h": 10}
                    for i, text in enumerate(texts)]

        original = docscan.ocr_boxes
        docscan.ocr_boxes = fake_boxes
        try:
            result = docscan.scan_document("scan.pdf", data)
        finally:
            docscan.ocr_boxes = original
        self.assertTrue(seen.get("called"))
        self.assertEqual(result["method"], "ocr")
        self.assertEqual(result["items"][0]["po_number"], "PO-NG010035963")


class OtherVendorLayoutTests(SimpleTestCase):
    """A non-IHS invoice must import field by field, blanks included."""

    def test_fields_are_read_by_label_in_any_order(self):
        item = docscan.analyse([
            "Vendor: Acme Ltd",
            "Total: 1,050.00",
            "Invoice Date: 05/03/2026",
            "PO Number: GEM-2026-001",
            "Tax: 50.00",
            "Invoice No: ABC-123",
            "Subtotal: 1,000.00",
        ])
        self.assertEqual(item["po_number"], "GEM-2026-001")
        self.assertEqual(item["invoice_number"], "ABC-123")
        self.assertEqual(item["date"], "2026-03-05")
        self.assertEqual(item["net"], "1000.00")
        self.assertEqual(item["vat"], "50.00")
        self.assertEqual(item["total"], "1050.00")
        self.assertEqual(item["missing"], [])

    def test_missing_fields_are_left_blank_and_reported(self):
        item = docscan.analyse(["Invoice No: INV-77", "Date: 2026-04-02", "Total: 1,050.00"])
        self.assertEqual(item["po_number"], "")
        self.assertEqual(item["invoice_number"], "INV-77")
        self.assertEqual(item["date"], "2026-04-02")
        self.assertEqual(item["total"], "1050.00")
        self.assertTrue(any("PO number" in note for note in item["missing"]))

    def test_spreadsheet_without_a_po_column_still_imports(self):
        data = table_bytes([
            ["Invoice No", "Invoice Date", "Subtotal", "Tax", "Total"],
            ["ABC-9", "05/03/2026", 1000, 50, 1050],
            ["ABC-10", "06/03/2026", 2000, 100, 2100],
        ])
        result = docscan.scan_document("other.xlsx", data)
        self.assertEqual(result["method"], "spreadsheet-table")
        self.assertEqual([i["invoice_number"] for i in result["items"]], ["ABC-9", "ABC-10"])
        self.assertEqual(result["items"][0]["po_number"], "")
        self.assertTrue(all(any("PO number" in note for note in i["missing"])
                            for i in result["items"]))

    def test_no_site_table_is_a_note_not_a_failure(self):
        data = b"Invoice No,PO Number,Total\nABC-1,PO-123,1050\n"
        result = docscan.scan_document("other.csv", data)
        item = result["items"][0]
        self.assertEqual(item["invoice_number"], "ABC-1")
        self.assertTrue(any("Site rows" in note for note in item["missing"]))
