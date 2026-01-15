# nominations/urls.py
from django.urls import path
from . import views

app_name = "nominations"

urlpatterns = [
    # ==================================================
    # ✅ Auth (دخول/خروج الإدارة - بدون /admin)
    # ==================================================
    path("login/", views.admin_login, name="admin_login"),
    path("logout/", views.admin_logout, name="admin_logout"),

    # ==================================================
    # 0) بوابة الأقسام (Shortcuts)
    # ==================================================
    # تفتح نفس شاشة غرفة العمليات لكن بتحديد القسم تلقائيًا
    path("principal/", views.applications_list, {"track": "principal"}, name="principal_home"),
    path("deputy/", views.applications_list, {"track": "deputy"}, name="deputy_home"),

    # ==================================================
    # ✅ Excel Template (Dynamic)
    # ==================================================
    # عام (يقرأ ?track= إن وجد)
    path("excel/template/", views.download_excel_template, name="download_excel_template"),
    # مختصرات حسب القسم
    path(
        "principal/excel/template/",
        views.download_excel_template,
        {"track": "principal"},
        name="template_principal",
    ),
    path(
        "deputy/excel/template/",
        views.download_excel_template,
        {"track": "deputy"},
        name="template_deputy",
    ),

    # ==================================================
    # ✅ Recompute Eligibility (NEW)
    # ==================================================
    path("eligibility/recompute/", views.recompute_all_eligibility, name="recompute_all_eligibility"),
    path(
        "principal/eligibility/recompute/",
        views.recompute_all_eligibility,
        {"track": "principal"},
        name="recompute_all_eligibility_principal",
    ),
    path(
        "deputy/eligibility/recompute/",
        views.recompute_all_eligibility,
        {"track": "deputy"},
        name="recompute_all_eligibility_deputy",
    ),

    # ==================================================
    # 1) غرفة العمليات (General)
    # ==================================================
    path("", views.applications_list, name="applications_list"),
    path("app/<int:pk>/", views.application_detail, name="application_detail"),

    # Bulk scores
    path("scores/bulk/", views.bulk_scores, name="bulk_scores"),
    path("principal/scores/bulk/", views.bulk_scores, {"track": "principal"}, name="bulk_scores_principal"),
    path("deputy/scores/bulk/", views.bulk_scores, {"track": "deputy"}, name="bulk_scores_deputy"),

    # Auto Pick
    path("auto-pick/", views.auto_pick_top_per_opportunity, name="auto_pick"),
    path("principal/auto-pick/", views.auto_pick_top_per_opportunity, {"track": "principal"}, name="auto_pick_principal"),
    path("deputy/auto-pick/", views.auto_pick_top_per_opportunity, {"track": "deputy"}, name="auto_pick_deputy"),

    # ✅ إلغاء الترشيحات (حسب الفلاتر الحالية)
    path("clear-nominations/", views.clear_nominations, name="clear_nominations"),
    path(
        "principal/clear-nominations/",
        views.clear_nominations,
        {"track": "principal"},
        name="clear_nominations_principal",
    ),
    path(
        "deputy/clear-nominations/",
        views.clear_nominations,
        {"track": "deputy"},
        name="clear_nominations_deputy",
    ),

    # ==================================================
    # 2) Export (نفس فلاتر غرفة العمليات + يدعم top=1)
    # ==================================================
    path("export/excel/", views.export_excel, name="export_excel"),
    path("export/pdf/", views.export_pdf, name="export_pdf"),
    path("principal/export/excel/", views.export_excel, {"track": "principal"}, name="export_excel_principal"),
    path("principal/export/pdf/", views.export_pdf, {"track": "principal"}, name="export_pdf_principal"),
    path("deputy/export/excel/", views.export_excel, {"track": "deputy"}, name="export_excel_deputy"),
    path("deputy/export/pdf/", views.export_pdf, {"track": "deputy"}, name="export_pdf_deputy"),

    # ==================================================
    # 3) Saved Views
    # ==================================================
    path("views/save/", views.save_saved_view, name="save_view"),
    path("views/apply/<int:pk>/", views.apply_saved_view, name="apply_view"),
    path("views/delete/<int:pk>/", views.delete_saved_view, name="delete_view"),

    # ==================================================
    # 4) Admin Screens
    # ==================================================
    path("lookup/", views.admin_lookup, name="admin_lookup"),
    path("lookup/<str:national_id>/", views.admin_lookup_result, name="admin_lookup_result"),

    # ==================================================
    # 5) Finalists per Opportunity
    # ==================================================
    path("finalists/", views.finalists_per_opportunity, name="finalists_per_opportunity"),
    path(
        "principal/finalists/",
        views.finalists_per_opportunity,
        {"track": "principal"},
        name="finalists_per_opportunity_principal",
    ),
    path(
        "deputy/finalists/",
        views.finalists_per_opportunity,
        {"track": "deputy"},
        name="finalists_per_opportunity_deputy",
    ),

    # ==================================================
    # 6) ✅ Top 3 per Opportunity + Approve/Unapprove
    # ==================================================
    path("top3/", views.top3_per_opportunity, name="top3_per_opportunity"),
    path("top3/toggle/<int:app_id>/", views.toggle_nomination, name="toggle_nomination"),

    # ✅ Top3 مختصرات حسب القسم
    path(
        "principal/top3/",
        views.top3_per_opportunity,
        {"track": "principal"},
        name="top3_per_opportunity_principal",
    ),
    path(
        "deputy/top3/",
        views.top3_per_opportunity,
        {"track": "deputy"},
        name="top3_per_opportunity_deputy",
    ),
]
