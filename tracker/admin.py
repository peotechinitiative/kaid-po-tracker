from django.contrib import admin
from .models import PO, Decision, Email, Finding, Invoice

admin.site.site_header = "KAID Global Resources ADMINISTRATION"
admin.site.site_title = "KAID Global Resources ADMINISTRATION"
admin.site.index_title = "KAID Global Resources ADMINISTRATION"


@admin.register(PO)
class POAdmin(admin.ModelAdmin):
    list_display = ("number", "project", "entity", "value", "status")
    list_filter = ("status", "project", "entity")
    search_fields = ("number", "vendor")


@admin.register(Invoice)
class InvoiceAdmin(admin.ModelAdmin):
    list_display = ("po", "number", "date", "net", "vat", "over_limit")
    search_fields = ("po__number", "number")


admin.site.register([Decision, Email, Finding])
