from django.conf import settings

from .mailparse import analyse
from .models import PO, Email, Finding


def process_email(email: Email):
    """Create findings for an email; auto-apply only when it is clearly safe."""
    sender_ok = email.sender.lower() in settings.APPROVER_EMAILS
    for f in analyse(email.subject, email.body):
        po = PO.objects.alive().filter(number__iexact=f["po"]).first()
        if f["decision"] == "unclear":
            state, auto = Finding.State.IGNORED, False
        elif po and sender_ok and f["confidence"] == "high" and po.status == PO.Status.PENDING:
            po.apply_decision(f["decision"], "email", f["evidence"], email=email)
            state, auto = Finding.State.APPLIED, True
        else:
            state, auto = Finding.State.PENDING, False
        Finding.objects.create(email=email, po_number=f["po"], po=po, decision=f["decision"],
                               evidence=f["evidence"], confidence=f["confidence"], state=state, auto_applied=auto)
