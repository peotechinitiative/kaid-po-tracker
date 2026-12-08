from django.contrib import admin
from .models import PO, Decision, Email, Expense, Finding, Invoice, InvoiceSite

admin.site.site_header = "KAID Global Resources ADMINISTRATION"
admin.site.site_title = "KAID Global Resources ADMINISTRATION"
admin.site.index_title = "KAID Global Resources ADMINISTRATION"


@admin.register(PO)
class POAdmin(admin.ModelAdmin):
    list_display = ("number", "project", "entity", "value", "status", "archived_at")
    list_filter = ("status", "project", "entity", "archived_at")
    search_fields = ("number", "vendor")


class ExpenseInline(admin.TabularInline):
    model = Expense
    extra = 0


class InvoiceSiteInline(admin.TabularInline):
    model = InvoiceSite
    extra = 0
    fields = ("site_code", "confirmation_id", "allocation_date", "rfi_date",
              "asset_class", "amount", "access_ref", "feedback", "narration")


@admin.register(Invoice)
class InvoiceAdmin(admin.ModelAdmin):
    list_display = ("po", "number", "date", "net", "vat", "over_limit")
    search_fields = ("po__number", "number")
    inlines = [InvoiceSiteInline]


@admin.register(InvoiceSite)
class InvoiceSiteAdmin(admin.ModelAdmin):
    list_display = ("site_code", "invoice", "confirmation_id", "allocation_date", "amount")
    list_filter = ("asset_class", "currency")
    search_fields = ("site_code", "confirmation_id", "invoice__number", "invoice__po__number")
    inlines = [ExpenseInline]


@admin.register(Expense)
class ExpenseAdmin(admin.ModelAdmin):
    list_display = ("site", "date", "description", "amount")
    list_filter = ("description",)
    search_fields = ("site__site_code", "site__invoice__number", "narration")


admin.site.register([Decision, Email, Finding])
