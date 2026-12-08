from decimal import Decimal

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import models
from django.db.models import DecimalField, F, Sum, Value
from django.db.models.functions import Coalesce

ZERO = Decimal("0")
MONEY = dict(max_digits=16, decimal_places=2)


class POQuerySet(models.QuerySet):
    def with_totals(self):
        return self.annotate(invoiced_sum=Coalesce(
            Sum(F("invoices__net") + F("invoices__vat"), output_field=DecimalField(**MONEY)),
            Value(ZERO), output_field=DecimalField(**MONEY)))


class PO(models.Model):
    class Status(models.TextChoices):
        PENDING = "pending", "Pending"
        APPROVED = "approved", "Approved"
        DECLINED = "declined", "Declined"
        CANCELLED = "cancelled", "Cancelled"

    number = models.CharField(max_length=60, unique=True)
    project = models.CharField(max_length=120, blank=True)
    entity = models.CharField(max_length=20, blank=True)
    vendor = models.CharField(max_length=120, blank=True)
    spend_class = models.CharField(max_length=60, blank=True)
    value = models.DecimalField(**MONEY)
    opening_used = models.DecimalField(default=ZERO, help_text="Amount already used before invoices were tracked here", **MONEY)
    status = models.CharField(max_length=10, choices=Status.choices, default=Status.PENDING)
    date = models.DateField(null=True, blank=True)
    note = models.CharField(max_length=300, blank=True)
    kaid_figure = models.DecimalField(null=True, blank=True, help_text="Vendor's own invoiced figure, for reconciliation", **MONEY)
    created_at = models.DateTimeField(auto_now_add=True)

    objects = POQuerySet.as_manager()

    class Meta:
        ordering = ["project", "number"]
        verbose_name = "purchase order"

    def __str__(self):
        return self.number

    @property
    def invoiced_total(self):
        v = getattr(self, "invoiced_sum", None)
        if v is None:
            v = self.invoices.aggregate(t=Coalesce(Sum(F("net") + F("vat"), output_field=DecimalField(**MONEY)),
                                                   Value(ZERO), output_field=DecimalField(**MONEY)))["t"]
        return v

    @property
    def used(self):
        return self.opening_used + self.invoiced_total

    @property
    def balance(self):
        return self.value - self.used

    @property
    def pct(self):
        return (self.used / self.value * 100) if self.value else ZERO

    def apply_decision(self, decision, source, evidence="", user=None, email=None):
        """Record a decision event and update the PO's status. Never overwrites history."""
        valid = {c.value for c in self.Status}
        if decision not in valid:
            raise ValueError(f"Unknown decision {decision!r}")
        Decision.objects.create(po=self, decision=decision, source=source, evidence=evidence[:300],
                                by=user, email=email)
        self.status = decision
        self.save(update_fields=["status"])


class Invoice(models.Model):
    po = models.ForeignKey(PO, on_delete=models.PROTECT, related_name="invoices")
    number = models.CharField(max_length=60)
    date = models.DateField(null=True, blank=True)
    net = models.DecimalField(**MONEY)
    vat = models.DecimalField(default=ZERO, help_text="VAT exactly as calculated by IHS", **MONEY)
    over_limit = models.BooleanField(default=False, help_text="Added with an admin override")
    source_document = models.CharField(max_length=200, blank=True, help_text="File this invoice was read from")
    document_sha256 = models.CharField(max_length=64, blank=True, db_index=True, help_text="Fingerprint of that file")
    created_by = models.ForeignKey(settings.AUTH_USER_MODEL, null=True, on_delete=models.SET_NULL)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["date", "created_at"]
        constraints = [models.UniqueConstraint(fields=["po", "number"], name="uniq_invoice_per_po")]

    def __str__(self):
        return f"{self.po.number} / {self.number}"

    @property
    def total(self):
        return self.net + self.vat

    def clean(self):
        if self.net is not None and self.net < 0 or self.vat is not None and self.vat < 0:
            raise ValidationError("Amounts cannot be negative.")
        if self.po_id and self.po.status in (PO.Status.DECLINED, PO.Status.CANCELLED) and not self.pk:
            raise ValidationError(f"{self.po.number} is {self.po.get_status_display().lower()}; invoices cannot be added.")


class Email(models.Model):
    message_id = models.CharField(max_length=300, unique=True)
    sender = models.CharField(max_length=254)
    subject = models.CharField(max_length=500, blank=True)
    received_at = models.DateTimeField()
    body = models.TextField(blank=True)
    web_link = models.URLField(max_length=1000, blank=True)

    class Meta:
        ordering = ["-received_at"]

    def __str__(self):
        return f"{self.sender}: {self.subject}"


class Finding(models.Model):
    class State(models.TextChoices):
        PENDING = "pending", "Waiting for review"
        APPLIED = "applied", "Applied"
        IGNORED = "ignored", "Ignored"

    email = models.ForeignKey(Email, on_delete=models.CASCADE, related_name="findings")
    po_number = models.CharField(max_length=60)
    po = models.ForeignKey(PO, null=True, blank=True, on_delete=models.SET_NULL, related_name="findings")
    decision = models.CharField(max_length=10)  # approved | declined | unclear
    evidence = models.CharField(max_length=300, blank=True)
    confidence = models.CharField(max_length=5)  # high | low
    state = models.CharField(max_length=10, choices=State.choices, default=State.PENDING)
    auto_applied = models.BooleanField(default=False)

    class Meta:
        ordering = ["-email__received_at", "po_number"]


class Decision(models.Model):
    po = models.ForeignKey(PO, on_delete=models.CASCADE, related_name="decisions")
    decision = models.CharField(max_length=10)
    source = models.CharField(max_length=10)  # manual | email | import
    evidence = models.CharField(max_length=300, blank=True)
    by = models.ForeignKey(settings.AUTH_USER_MODEL, null=True, blank=True, on_delete=models.SET_NULL)
    email = models.ForeignKey(Email, null=True, blank=True, on_delete=models.SET_NULL)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["-created_at"]


class SyncState(models.Model):
    last_sync = models.DateTimeField(null=True)
