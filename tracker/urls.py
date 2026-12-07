from django.urls import path

from . import views

urlpatterns = [
    path("healthz/", views.healthz, name="healthz"),
    path("", views.po_list, name="po_list"),
    path("po/add/", views.po_add, name="po_add"),
    path("po/<int:pk>/", views.po_detail, name="po_detail"),
    path("export/", views.export_xlsx, name="export_xlsx"),
    path("import/", views.import_xlsx, name="import_xlsx"),
    path("review/", views.review, name="review"),
]
