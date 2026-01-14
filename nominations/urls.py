from django.urls import path
from . import views

app_name = "nominations"

urlpatterns = [
    # =========================
    # غرفة العمليات
    # =========================
    path("", views.applications_list, name="applications_list"),
    path("app/<int:pk>/", views.application_detail, name="application_detail"),
    path("scores/bulk/", views.bulk_scores, name="bulk_scores"),
    path("auto-pick/", views.auto_pick_top_per_opportunity, name="auto_pick"),

    # ✅ إلغاء الترشيحات (حسب الفلاتر الحالية)
    path("clear-nominations/", views.clear_nominations, name="clear_nominations"),

    # =========================
    # Export (نفس فلاتر غرفة العمليات + يدعم top=1)
    # =========================
    path("export/excel/", views.export_excel, name="export_excel"),
    path("export/pdf/", views.export_pdf, name="export_pdf"),

    # =========================
    # Saved Views
    # =========================
    path("views/save/", views.save_saved_view, name="save_view"),
    path("views/apply/<int:pk>/", views.apply_saved_view, name="apply_view"),
    path("views/delete/<int:pk>/", views.delete_saved_view, name="delete_view"),

    # =========================
    # Admin Screens
    # =========================
    path("lookup/", views.admin_lookup, name="admin_lookup"),
    path(
        "lookup/<str:national_id>/",
        views.admin_lookup_result,
        name="admin_lookup_result",
    ),

    # =========================
    # Finalists per Opportunity
    # =========================
    path(
        "finalists/",
        views.finalists_per_opportunity,
        name="finalists_per_opportunity",
    ),

    # =========================
    # ✅ Top 3 per Opportunity + Approve/Unapprove
    # =========================
    path(
        "top3/",
        views.top3_per_opportunity,
        name="top3_per_opportunity",
    ),
    path(
        "top3/toggle/<int:app_id>/",
        views.toggle_nomination,
        name="toggle_nomination",
    ),
]
