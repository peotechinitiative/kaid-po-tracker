from django.urls import path

from . import views

urlpatterns = [
    path("healthz/", views.healthz, name="healthz"),
    path("health", views.healthz),
    path("manifest.webmanifest", views.manifest, name="manifest"),
    path("sw.js", views.service_worker, name="service_worker"),
    path("offline/", views.offline, name="offline"),
    path("", views.po_list, name="po_list"),
    path("po/add/", views.po_add, name="po_add"),
    path("po/bulk/", views.po_bulk, name="po_bulk"),
    path("po/<int:pk>/edit/", views.po_edit, name="po_edit"),
    path("archive/", views.po_archive, name="po_archive"),
    path("capture/", views.capture, name="capture"),
    path("po/<int:pk>/", views.po_detail, name="po_detail"),
    path("invoice/<int:pk>/", views.invoice_detail, name="invoice_detail"),
    path("site/<int:pk>/", views.site_detail, name="site_detail"),
    path("export/", views.export_xlsx, name="export_xlsx"),
    path("import/", views.import_xlsx, name="import_xlsx"),
    path("review/", views.review, name="review"),
]
