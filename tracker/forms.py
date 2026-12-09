from decimal import Decimal

from django import forms

from .models import PO


class POForm(forms.ModelForm):
    class Meta:
        model = PO
        fields = ["number", "project", "entity", "vendor", "spend_class", "value",
                  "opening_used", "status", "date", "note", "kaid_figure"]
        widgets = {
            "number": forms.TextInput(attrs={"placeholder": "e.g. GEM-2026-001", "autofocus": True}),
            "project": forms.TextInput(attrs={"placeholder": "e.g. GEM ATP"}),
            "entity": forms.TextInput(attrs={"placeholder": "e.g. NG"}),
            "vendor": forms.TextInput(attrs={"placeholder": "Vendor name"}),
            "spend_class": forms.TextInput(attrs={"placeholder": "e.g. Operations"}),
            "value": forms.NumberInput(attrs={"step": "0.01", "inputmode": "decimal", "placeholder": "0.00"}),
            "opening_used": forms.NumberInput(attrs={"step": "0.01", "inputmode": "decimal", "placeholder": "0.00"}),
            "date": forms.DateInput(attrs={"type": "date"}),
            "note": forms.TextInput(attrs={"placeholder": "Optional note"}),
            "kaid_figure": forms.NumberInput(attrs={"step": "0.01", "inputmode": "decimal", "placeholder": "Optional"}),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        # A new PO usually has nothing used yet, so make the field optional and default it to zero.
        self.fields["opening_used"].required = False
        if not self.is_bound:
            self.initial.setdefault("opening_used", Decimal("0"))

    def clean_opening_used(self):
        return self.cleaned_data.get("opening_used") or Decimal("0")

    def clean_number(self):
        number = self.cleaned_data["number"].strip()
        if not number:
            raise forms.ValidationError("Enter the PO number.")
        existing = PO.objects.filter(number__iexact=number).exclude(pk=self.instance.pk).first()
        if existing:
            if existing.is_archived:
                raise forms.ValidationError(
                    "A purchase order with this number is archived. Restore it from the Archive page.")
            raise forms.ValidationError("A purchase order with this number already exists.")
        return number
