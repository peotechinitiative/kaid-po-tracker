from decimal import Decimal

from django.core.management.base import BaseCommand
from django.db import transaction

from tracker.importer import parse_workbook
from tracker.models import PO


class Command(BaseCommand):
    help = "One-time import of the PO tracker workbook. Existing PO numbers are skipped."

    def add_arguments(self, p):
        p.add_argument("path")

    def handle(self, *a, path, **o):
        items, problems = parse_workbook(path)
        made = skipped = 0
        with transaction.atomic():
            for i in items:
                if PO.objects.filter(number=i["number"]).exists():
                    skipped += 1
                    continue
                kaid = i.pop("kaid_figure")
                PO.objects.create(kaid_figure=None if kaid is None else Decimal(str(kaid)),
                                  value=Decimal(str(i.pop("value"))), opening_used=Decimal(str(i.pop("opening_used"))),
                                  **i)
                made += 1
        self.stdout.write(self.style.SUCCESS(f"Imported {made}, skipped {skipped} existing."))
        for p in problems:
            self.stdout.write(self.style.WARNING(p))
