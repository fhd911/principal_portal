from django.contrib import admin

from .models import Candidate, Opportunity, Reason, Application, ApplicationReason, AuditLog, SavedView


@admin.register(Candidate)
class CandidateAdmin(admin.ModelAdmin):
    list_display = ("national_id", "full_name", "current_job", "rank_title", "candidate_school")
    search_fields = ("national_id", "full_name", "candidate_school")
    list_filter = ("rank_title",)


@admin.register(Opportunity)
class OpportunityAdmin(admin.ModelAdmin):
    list_display = ("name", "sector", "job_title", "is_open")
    search_fields = ("name", "sector", "job_title")
    list_filter = ("is_open",)


@admin.register(Reason)
class ReasonAdmin(admin.ModelAdmin):
    list_display = ("title", "type", "is_active")
    search_fields = ("title",)
    list_filter = ("type", "is_active")


@admin.register(Application)
class ApplicationAdmin(admin.ModelAdmin):
    list_display = ("candidate", "opportunity", "status", "eligible_auto", "override_enabled", "total_score", "updated_at")
    search_fields = (
        "candidate__national_id",
        "candidate__full_name",
        "candidate__candidate_school",
        "opportunity__name",
    )
    list_filter = ("status", "eligible_auto", "override_enabled")
    autocomplete_fields = ("candidate", "opportunity")
    raw_id_fields = ()
    readonly_fields = ("created_at", "updated_at")


@admin.register(ApplicationReason)
class ApplicationReasonAdmin(admin.ModelAdmin):
    list_display = ("application", "reason", "created_at")
    search_fields = ("application__candidate__full_name", "reason__title")
    list_filter = ("created_at",)


@admin.register(AuditLog)
class AuditLogAdmin(admin.ModelAdmin):
    list_display = ("application", "action", "by", "at")
    search_fields = ("application__candidate__full_name", "action", "before", "after")
    list_filter = ("action", "at")
    readonly_fields = ("application", "action", "before", "after", "by", "at")


@admin.action(description="اجعل العروض محددة: مشتركة")
def make_shared(modeladmin, request, queryset):
    queryset.update(is_shared=True)


@admin.action(description="اجعل العروض محددة: خاصة (غير مشتركة)")
def make_private(modeladmin, request, queryset):
    queryset.update(is_shared=False)


@admin.register(SavedView)
class SavedViewAdmin(admin.ModelAdmin):
    list_display = ("name", "is_shared", "created_by", "created_at")
    list_filter = ("is_shared", "created_at")
    search_fields = ("name", "created_by__username", "created_by__first_name", "created_by__last_name")
    actions = (make_shared, make_private)
    readonly_fields = ("created_at",)

    fieldsets = (
        (None, {"fields": ("name", "is_shared", "created_by")}),
        ("المعلمات (Params)", {"fields": ("params",)}),
        ("التواريخ", {"fields": ("created_at",)}),
    )
