from decimal import Decimal

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import models
from django.db.models import DecimalField, F, Sum, Value
from django.db.models.functions import Coalesce
from django.utils import timezone

ZERO = Decimal("0")
MONEY = dict(max_digits=16, decimal_places=2)


class POQuerySet(models.QuerySet):
    def with_totals(self):
        return self.annotate(invoiced_sum=Coalesce(
            Sum(F("invoices__net") + F("invoices__vat"), output_field=DecimalField(**MONEY)),
            Value(ZERO), output_field=DecimalField(**MONEY)))

    def alive(self):
        return self.filter(archived_at__isnull=True)

    def archived(self):
        return self.filter(archived_at__isnull=False)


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
    opening_used = models.DecimalField(
        default=ZERO,
        help_text="Amount used on the old tracker sheet. Reference only: it is not used in the balance.",
        **MONEY)
    status = models.CharField(max_length=10, choices=Status.choices, default=Status.PENDING)
    date = models.DateField(null=True, blank=True)
    note = models.CharField(max_length=300, blank=True)
    kaid_figure = models.DecimalField(null=True, blank=True, help_text="Vendor's own invoiced figure, for reconciliation", **MONEY)
    created_at = models.DateTimeField(auto_now_add=True)
    archived_at = models.DateTimeField(null=True, blank=True, db_index=True)
    archived_by = models.ForeignKey(settings.AUTH_USER_MODEL, null=True, blank=True,
                                    on_delete=models.SET_NULL, related_name="archived_purchase_orders")

    objects = POQuerySet.as_manager()

    class Meta:
        ordering = ["project", "number"]
        verbose_name = "purchase order"

    def __str__(self):
        return self.number

    @property
    def is_archived(self):
        return self.archived_at is not None

    def archive(self, user=None):
        """Soft-delete: keep every invoice and site, but hide the PO from the tracker."""
        self.archived_at = timezone.now()
        self.archived_by = user if getattr(user, "is_authenticated", False) else None
        self.save(update_fields=["archived_at", "archived_by"])

    def restore(self):
        """Undo archive(); the PO returns exactly as it was."""
        self.archived_at = None
        self.archived_by = None
        self.save(update_fields=["archived_at", "archived_by"])

    @property
    def invoiced_total(self):
        v = getattr(self, "invoiced_sum", None)
        if v is None:
            v = self.invoices.aggregate(t=Coalesce(Sum(F("net") + F("vat"), output_field=DecimalField(**MONEY)),
                                                   Value(ZERO), output_field=DecimalField(**MONEY)))["t"]
        return v

    @property
    def used(self):
        # Only invoices uploaded to the app count. The old sheet's amount used is
        # kept for reference but never added, so uploading all the invoices gives
        # the real used and balance.
        return self.invoiced_total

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

    @property
    def site_total(self):
        return self.sites.aggregate(t=Coalesce(
            Sum("amount", output_field=DecimalField(**MONEY)),
            Value(ZERO), output_field=DecimalField(**MONEY)))["t"]

    @property
    def expense_total(self):
        return Expense.objects.filter(site__invoice=self).aggregate(t=Coalesce(
            Sum("amount", output_field=DecimalField(**MONEY)),
            Value(ZERO), output_field=DecimalField(**MONEY)))["t"]

    @property
    def unallocated(self):
        return self.net - self.site_total

    @property
    def margin(self):
        return self.site_total - self.expense_total

    def clean(self):
        if self.net is not None and self.net < 0 or self.vat is not None and self.vat < 0:
            raise ValidationError("Amounts cannot be negative.")
        if self.po_id and self.po.status in (PO.Status.DECLINED, PO.Status.CANCELLED) and not self.pk:
            raise ValidationError(f"{self.po.number} is {self.po.get_status_display().lower()}; invoices cannot be added.")


class InvoiceSite(models.Model):
    """One site row of an invoice, exactly as printed on the IHS invoice."""
    invoice = models.ForeignKey(Invoice, on_delete=models.CASCADE, related_name="sites")
    site_code = models.CharField(max_length=60, help_text="IHS uploaded site id")
    customer = models.CharField(max_length=60, blank=True)
    confirmation_id = models.CharField(max_length=60, blank=True)
    tech = models.CharField(max_length=60, blank=True)
    allocation_date = models.DateField(null=True, blank=True)
    sbc = models.CharField(max_length=80, blank=True)
    rfi_date = models.DateField(null=True, blank=True)
    asset_class = models.CharField(max_length=40, blank=True)
    po_number = models.CharField(max_length=60, blank=True, help_text="As printed on the row")
    entity = models.CharField(max_length=20, blank=True)
    po_qty = models.CharField(max_length=20, blank=True)
    invoice_number = models.CharField(max_length=60, blank=True, help_text="As printed on the row")
    currency = models.CharField(max_length=10, blank=True)
    amount = models.DecimalField(help_text="Total cost (net) for this site", **MONEY)
    access_ref = models.CharField(max_length=80, blank=True)
    access_ref_no = models.CharField(max_length=40, blank=True)
    feedback = models.CharField(max_length=40, blank=True, help_text="e.g. 100% invoiced")
    narration = models.TextField(blank=True, help_text="What was done on this site")
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["site_code"]
        constraints = [models.UniqueConstraint(fields=["invoice", "site_code"], name="uniq_site_per_invoice")]
        verbose_name = "invoice site"

    def __str__(self):
        return f"{self.invoice.number} / {self.site_code}"

    @property
    def expense_total(self):
        return self.expenses.aggregate(t=Coalesce(
            Sum("amount", output_field=DecimalField(**MONEY)),
            Value(ZERO), output_field=DecimalField(**MONEY)))["t"]

    @property
    def margin(self):
        return self.amount - self.expense_total


class Expense(models.Model):
    site = models.ForeignKey(InvoiceSite, on_delete=models.CASCADE, related_name="expenses")
    date = models.DateField(null=True, blank=True)
    description = models.CharField(max_length=120, help_text="e.g. labour, transport, access")
    amount = models.DecimalField(**MONEY)
    narration = models.TextField(blank=True)
    created_by = models.ForeignKey(settings.AUTH_USER_MODEL, null=True, blank=True, on_delete=models.SET_NULL)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["date", "created_at"]

    def __str__(self):
        return f"{self.site.site_code}: {self.description} {self.amount}"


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
