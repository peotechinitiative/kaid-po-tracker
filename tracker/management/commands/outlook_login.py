from django.core.management.base import BaseCommand

from tracker import graph


class Command(BaseCommand):
    help = "Sign in to Outlook once (device code). Stores a refresh token for sync_outlook."

    def handle(self, *a, **o):
        graph.login_device_flow()
        self.stdout.write(self.style.SUCCESS("Signed in. Token saved."))
