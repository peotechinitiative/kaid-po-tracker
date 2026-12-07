from datetime import timedelta

from django.core.management.base import BaseCommand
from django.db import transaction
from django.utils import timezone
from django.utils.dateparse import parse_datetime

from tracker import graph
from tracker.mailparse import PO_RE
from tracker.models import Email, SyncState
from tracker.services import process_email


class Command(BaseCommand):
    help = "Fetch new Outlook mail and read PO approvals/declines. Run every few minutes (cron)."

    def add_arguments(self, p):
        p.add_argument("--days", type=int, default=14, help="How far back on the very first run")

    def handle(self, *a, days, **o):
        state, _ = SyncState.objects.get_or_create(pk=1)
        started = timezone.now()
        since = (state.last_sync - timedelta(minutes=10)) if state.last_sync else started - timedelta(days=days)
        seen = kept = 0
        for m in graph.fetch_since(since):
            seen += 1
            if Email.objects.filter(message_id=m["message_id"]).exists():
                continue
            if not PO_RE.search(m["subject"] + "\n" + m["body"]):
                continue  # only keep mail that mentions a PO
            m["received_at"] = parse_datetime(m["received_at"])
            with transaction.atomic():
                process_email(Email.objects.create(**m))
            kept += 1
        state.last_sync = started
        state.save()
        self.stdout.write(f"Checked {seen} messages, stored {kept} that mention a PO.")
