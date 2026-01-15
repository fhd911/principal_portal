# nominations/views.py
from __future__ import annotations

from io import BytesIO
from typing import Any
from urllib.parse import parse_qsl, urlencode

from django.contrib import messages
from django.contrib.auth import authenticate, login, logout
from django.contrib.auth.decorators import login_required
from django.core.paginator import Paginator
from django.db import transaction
from django.db.models import (
    Case,
    F,
    FloatField,
    IntegerField,
    Prefetch,
    Q,
    Value,
    When,
    Window,
)
from django.db.models.functions import Cast, Coalesce, NullIf, Replace
from django.db.models.functions.window import RowNumber
from django.http import HttpRequest, HttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.utils import timezone
from django.views.decorators.http import require_POST

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .forms import ApplicationUpdateForm, BulkScoresForm
from .models import Application, AuditLog, Candidate, Opportunity, SavedView


# ==========================================================
# ✅ Admin Auth (بدون /admin)
# ==========================================================
def _safe_next_url(request: HttpRequest) -> str:
    """
    يرجّع next إن كان آمنًا (نفس الدومين) وإلا يرجع لصفحة القائمة.
    """
    nxt = (request.GET.get("next") or request.POST.get("next") or "").strip()
    if not nxt:
        return reverse("nominations:applications_list")
    if "://" in nxt or nxt.startswith("//"):
        return reverse("nominations:applications_list")
    return nxt


def _require_staff_or_redirect(request: HttpRequest) -> HttpResponse | None:
    """
    توحيد سلوك صلاحيات الإدارة:
    - لو مو staff: يرجع Redirect مع رسالة بدل Forbidden.
    """
    if not request.user.is_staff:
        messages.error(request, "لا تملك صلاحية الإدارة.")
        return redirect("nominations:applications_list")
    return None


def admin_login(request: HttpRequest) -> HttpResponse:
    """
    شاشة دخول خاصة للإدارة/المشرفين (staff).
    الرابط: /login/
    """
    if request.user.is_authenticated:
        return redirect(_safe_next_url(request))

    if request.method == "POST":
        username = (request.POST.get("username") or "").strip()
        password = request.POST.get("password") or ""
        next_url = _safe_next_url(request)

        user = authenticate(request, username=username, password=password)
        if user is None:
            messages.error(request, "بيانات الدخول غير صحيحة.")
            return render(
                request,
                "nominations/admin_login.html",
                {"username": username, "next": next_url},
            )

        if not user.is_active:
            messages.error(request, "الحساب غير مفعل.")
            return render(
                request,
                "nominations/admin_login.html",
                {"username": username, "next": next_url},
            )

        if not user.is_staff:
            messages.error(request, "هذا الحساب لا يملك صلاحية الإدارة.")
            return render(
                request,
                "nominations/admin_login.html",
                {"username": username, "next": next_url},
            )

        login(request, user)
        messages.success(request, "تم تسجيل الدخول ✅")
        return redirect(next_url)

    return render(
        request,
        "nominations/admin_login.html",
        {"username": "", "next": _safe_next_url(request)},
    )


@require_POST
def admin_logout(request: HttpRequest) -> HttpResponse:
    """
    خروج الإدارة.
    الرابط: /logout/
    """
    logout(request)
    messages.success(request, "تم تسجيل الخروج ✅")
    return redirect("nominations:admin_login")


# =========================
# Track / Section helpers
# =========================
_TRACK_SLUG_TO_VALUE = {
    "principal": getattr(Opportunity, "TRACK_PRINCIPAL", "principal"),
    "deputy": getattr(Opportunity, "TRACK_DEPUTY", "deputy"),
}
_TRACK_VALUE_TO_SLUG = {v: k for k, v in _TRACK_SLUG_TO_VALUE.items()}


def _get_track_slug_from_request(
    request: HttpRequest, view_kwargs: dict[str, Any] | None = None
) -> str:
    """
    يرجّع slug: principal/deputy أو "" إذا بدون.
    يقبل من:
      - kwargs (من urls.py)
      - GET ?track=
    """
    view_kwargs = view_kwargs or {}
    raw = (view_kwargs.get("track") or request.GET.get("track") or "").strip().lower()
    return raw if raw in _TRACK_SLUG_TO_VALUE else ""


def _track_value_from_slug(track_slug: str) -> str:
    return _TRACK_SLUG_TO_VALUE.get(track_slug, "")


def _inject_track_into_qs(current_qs: str, track_slug: str) -> str:
    """
    يضمن أن track=principal/deputy موجود في querystring.
    """
    if not track_slug:
        return current_qs or ""
    if not current_qs:
        return urlencode({"track": track_slug})
    if "track=" in current_qs:
        return current_qs
    return f"{current_qs}&{urlencode({'track': track_slug})}"


# =========================
# Logging
# =========================
def _log(app: Application, action: str, before: str, after: str, user):
    AuditLog.objects.create(
        application=app,
        action=action,
        before=before,
        after=after,
        by=user if user.is_authenticated else None,
    )


# =========================
# ✅ Eligibility fallback (مهم)
# =========================
def _recompute_eligibility_safely(app: Application) -> None:
    """
    ✅ يحسب الأهلية بالطريقة الصحيحة حتى لو الموديل لم يُحدّث
    المنطق:
    - مدير حالي OR سنوات مدير > 0 OR admin_experience_text == "نعم"
    - OR سنوات وكيل >= 3
    """
    if hasattr(app, "recompute_eligibility"):
        try:
            app.recompute_eligibility()
        except Exception:
            pass

    c = app.candidate

    current = (getattr(c, "current_job", "") or "").strip()
    admin_exp = (getattr(c, "admin_experience_text", "") or "").strip()

    def _yes(v: str) -> bool:
        v = (v or "").strip()
        return v in ("نعم", "نعم.", "1", "true", "True", "YES", "Yes", "yes")

    is_current_manager = "مدير" in current
    was_manager = float(getattr(c, "years_manager") or 0) > 0
    admin_yes = _yes(admin_exp)
    years_deputy_ok = float(getattr(c, "years_deputy") or 0) >= 3

    app.rule1_manager_or_was = bool(is_current_manager or was_manager or admin_yes)
    app.rule2_deputy_years = bool(years_deputy_ok)
    app.eligible_auto = bool(app.rule1_manager_or_was or app.rule2_deputy_years)


# =========================
# Ranking & Sorting helpers
# =========================
def _rank_annotation_qs(qs):
    return qs.annotate(
        rank_order=Case(
            When(candidate__rank_title__icontains="خبير", then=Value(4)),
            When(candidate__rank_title__icontains="متقدم", then=Value(3)),
            When(candidate__rank_title__icontains="ممارس", then=Value(2)),
            When(candidate__rank_title__icontains="مساعد", then=Value(1)),
            default=Value(0),
            output_field=IntegerField(),
        )
    )


def _order_exprs_for_sort(sort: str):
    sort = (sort or "recent").strip()

    if sort == "total_desc":
        return [
            Coalesce("total_score", Value(0)).desc(),
            F("rank_order").desc(),
            F("updated_at").desc(),
        ]
    if sort == "rank_desc":
        return [
            F("rank_order").desc(),
            Coalesce("total_score", Value(0)).desc(),
            F("updated_at").desc(),
        ]
    if sort == "file_desc":
        return [
            Coalesce("file_score", Value(0)).desc(),
            Coalesce("total_score", Value(0)).desc(),
            F("updated_at").desc(),
        ]
    if sort == "interview_desc":
        return [
            Coalesce("interview_score", Value(0)).desc(),
            Coalesce("total_score", Value(0)).desc(),
            F("updated_at").desc(),
        ]

    return [F("updated_at").desc()]


# =========================
# Filters
# =========================
def _apply_filters_from_get(base, getdict, track_slug: str = ""):
    """
    يرجع:
    - qs: QuerySet بعد الفلاتر
    - order_exprs: ترتيب جاهز للاستعمال في window + list
    """
    q = (getdict.get("q") or "").strip()
    status = (getdict.get("status") or "").strip()
    eligible = (getdict.get("eligible") or "").strip()
    override = (getdict.get("override") or "").strip()
    opp = (getdict.get("opp") or "").strip()
    quick = (getdict.get("quick") or "").strip()
    sort = (getdict.get("sort") or "recent").strip()

    qs = base

    track_value = _track_value_from_slug(track_slug)
    if track_value:
        qs = qs.filter(opportunity__track=track_value)

    if q:
        qs = qs.filter(
            Q(candidate__national_id__icontains=q)
            | Q(candidate__full_name__icontains=q)
            | Q(candidate__candidate_school__icontains=q)
            | Q(opportunity__name__icontains=q)
        )

    if status:
        qs = qs.filter(status=status)

    if eligible in ("0", "1"):
        qs = qs.filter(eligible_auto=(eligible == "1"))

    if override == "1":
        qs = qs.filter(override_enabled=True)

    if opp:
        qs = qs.filter(opportunity__name__icontains=opp)

    if quick == "nominated":
        qs = qs.filter(status=Application.NOMINATED)
    elif quick == "eligible":
        qs = qs.filter(eligible_auto=True)
    elif quick == "override":
        qs = qs.filter(override_enabled=True)
    elif quick == "no_interview":
        # ✅ FIX: لا تقارن DecimalField بـ "" لأنها تسبب ValidationError
        # إذا عندك "0" يعتبر لا توجد مقابلة، فعّل السطر الثاني.
        qs = qs.filter(interview_score__isnull=True)
        # qs = qs.filter(Q(interview_score__isnull=True) | Q(interview_score=0))

    qs = _rank_annotation_qs(qs)
    order_exprs = _order_exprs_for_sort(sort)
    qs = qs.order_by(*order_exprs)

    return qs, order_exprs


def _get_saved_views_for_user(user):
    return SavedView.objects.filter(Q(is_shared=True) | Q(created_by=user)).order_by(
        "-created_at"
    )


def _redirect_back_to_list_with_same_qs(request: HttpRequest):
    qs = request.META.get("QUERY_STRING", "")
    url = reverse("nominations:applications_list")
    return redirect(f"{url}?{qs}" if qs else url)


def _apply_top_per_opportunity(qs, order_exprs):
    return (
        qs.annotate(
            rn=Window(
                expression=RowNumber(),
                partition_by=[F("opportunity_id")],
                order_by=order_exprs,
            )
        )
        .filter(rn=1)
        .order_by(*order_exprs)
    )


# ==========================================
# List (غرفة العمليات)
# ==========================================
@login_required
def applications_list(request: HttpRequest, **kwargs):
    track_slug = _get_track_slug_from_request(request, kwargs)

    base = Application.objects.select_related("candidate", "opportunity").all()
    filtered_qs, order_exprs = _apply_filters_from_get(
        base, request.GET, track_slug=track_slug
    )

    kpi_total = filtered_qs.count()
    kpi_eligible = filtered_qs.filter(eligible_auto=True).count()
    kpi_nominated = filtered_qs.filter(status=Application.NOMINATED).count()
    kpi_override = filtered_qs.filter(override_enabled=True).count()

    top = (request.GET.get("top") or "").strip()
    qs_for_list = filtered_qs
    if top == "1":
        qs_for_list = _apply_top_per_opportunity(qs_for_list, order_exprs)

    paginator = Paginator(qs_for_list, 25)
    page = paginator.get_page(request.GET.get("page") or 1)

    current_params = dict(request.GET.items())
    current_params.pop("page", None)
    current_qs = urlencode(current_params, doseq=False)
    current_qs = _inject_track_into_qs(current_qs, track_slug)

    ctx = {
        "page": page,
        "track": track_slug,
        "q": (request.GET.get("q") or "").strip(),
        "status": (request.GET.get("status") or "").strip(),
        "eligible": (request.GET.get("eligible") or "").strip(),
        "override": (request.GET.get("override") or "").strip(),
        "opp": (request.GET.get("opp") or "").strip(),
        "quick": (request.GET.get("quick") or "").strip(),
        "sort": (request.GET.get("sort") or "recent").strip(),
        "top": top,
        "status_choices": Application.STATUS_CHOICES,
        "sort_choices": [
            ("recent", "أحدث تحديث"),
            ("total_desc", "أعلى مجموع"),
            ("rank_desc", "أعلى رتبة"),
            ("file_desc", "أعلى ملف"),
            ("interview_desc", "أعلى مقابلة"),
        ],
        "kpi_total": kpi_total,
        "kpi_eligible": kpi_eligible,
        "kpi_nominated": kpi_nominated,
        "kpi_override": kpi_override,
        "saved_views": _get_saved_views_for_user(request.user),
        "current_qs": current_qs,
    }
    return render(request, "nominations/applications_list.html", ctx)


# ==========================================
# Saved Views
# ==========================================
@login_required
@require_POST
def save_saved_view(request: HttpRequest):
    name = (request.POST.get("name") or "").strip()
    qs_str = (request.POST.get("qs") or "").strip()

    if not name:
        messages.error(request, "اكتب اسم للعرض.")
        return redirect("nominations:applications_list")

    params: dict[str, str] = {}
    for k, v in parse_qsl(qs_str, keep_blank_values=True):
        if k == "page":
            continue
        params[k] = v

    SavedView.objects.create(
        name=name,
        params=params,
        created_by=request.user,
        is_shared=False,
    )
    messages.success(request, "تم حفظ العرض ✅")
    return redirect("nominations:applications_list")


@login_required
def apply_saved_view(request: HttpRequest, pk: int):
    sv = get_object_or_404(SavedView, pk=pk)

    if not (sv.is_shared or sv.created_by_id == request.user.id or request.user.is_staff):
        messages.error(request, "لا تملك صلاحية هذا العرض.")
        return redirect("nominations:applications_list")

    params = dict(sv.params or {})
    params.pop("page", None)
    q = urlencode(params, doseq=False)

    url = reverse("nominations:applications_list")
    return redirect(f"{url}?{q}" if q else url)


@login_required
@require_POST
def delete_saved_view(request: HttpRequest, pk: int):
    sv = get_object_or_404(SavedView, pk=pk)

    if sv.created_by_id != request.user.id and not request.user.is_staff:
        messages.error(request, "لا تملك صلاحية حذف هذا العرض.")
        return redirect("nominations:applications_list")

    sv.delete()
    messages.success(request, "تم حذف العرض ✅")
    return redirect("nominations:applications_list")


# ==========================================
# ✅ Excel Template (Dynamic)
# ==========================================
@login_required
def download_excel_template(request: HttpRequest, **kwargs) -> HttpResponse:
    """
    يولّد Excel Template ديناميكيًا (بدون ملف ثابت).
    """
    track_slug = _get_track_slug_from_request(request, kwargs)
    track_value = _track_value_from_slug(track_slug)

    wb = Workbook()

    # Styles
    header_fill = PatternFill("solid", fgColor="0EA5A4")
    header_font = Font(color="FFFFFF", bold=True)
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def _apply_header_style(ws, row=1):
        ws.row_dimensions[row].height = 24
        for cell in ws[row]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_align

    def _set_widths(ws, widths: list[int]):
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

    # Sheet 1
    ws1 = wb.active
    ws1.title = "Candidates"
    cand_headers = [
        "national_id",
        "full_name",
        "current_job",
        "rank_title",
        "candidate_school",
        "admin_experience_text",  # ✅ مهم
        "years_manager",
        "years_deputy",
        "mobile",
    ]
    ws1.append(cand_headers)
    _apply_header_style(ws1, 1)
    ws1.append(
        ["1012345678", "مثال: محمد أحمد", "معلم", "ممارس", "ابتدائية...", "نعم", 0, 3, "05xxxxxxxx"]
    )
    _set_widths(ws1, [16, 26, 16, 14, 24, 22, 14, 14, 16])

    dv_num = DataValidation(
        type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True
    )
    ws1.add_data_validation(dv_num)
    dv_num.add("G2:G5000")
    dv_num.add("H2:H5000")

    dv_yesno = DataValidation(type="list", formula1='"نعم,لا"', allow_blank=True)
    ws1.add_data_validation(dv_yesno)
    dv_yesno.add("F2:F5000")

    # Sheet 2
    ws2 = wb.create_sheet("Applications")
    app_headers = [
        "candidate_national_id",
        "opportunity_name",
        "sector",
        "job_title",
        "track",
        "status",
        "file_score",
        "interview_score",
        "override_enabled",
        "override_reason",
    ]
    ws2.append(app_headers)
    _apply_header_style(ws2, 1)
    ws2.append(
        ["1012345678", "ابتدائية الملك...", "شمال", "مدير مدرسة", track_value or "", "", "", "", "لا", ""]
    )
    _set_widths(ws2, [20, 26, 16, 18, 14, 14, 12, 14, 14, 28])

    dv_yesno2 = DataValidation(type="list", formula1='"نعم,لا"', allow_blank=True)
    ws2.add_data_validation(dv_yesno2)
    dv_yesno2.add("I2:I5000")

    # Sheet 3
    ws3 = wb.create_sheet("README")
    ws3.append(["Excel Template — تعليمات"])
    ws3["A1"].font = Font(bold=True, size=14)
    ws3["A1"].alignment = Alignment(horizontal="right")

    lines = [
        "1) Candidates: أدخل المرشحين.",
        "2) admin_experience_text: اختر نعم/لا (مهم للأهلية).",
        "3) Applications: أدخل الطلبات واربطها عبر candidate_national_id.",
        "4) سنوات الخبرة يمكن كتابتها: 15,00 أو 15٫00 أو 15.00",
    ]
    for i, s in enumerate(lines, start=3):
        ws3[f"A{i}"] = s
        ws3[f"A{i}"].alignment = Alignment(horizontal="right", wrap_text=True)
    ws3.column_dimensions["A"].width = 90

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)

    filename = f"nominations_template_{timezone.now().strftime('%Y%m%d_%H%M')}.xlsx"
    resp = HttpResponse(
        bio.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    resp["Content-Disposition"] = f'attachment; filename="{filename}"'
    return resp


# ==========================================
# Export Excel
# ==========================================
@login_required
def export_excel(request: HttpRequest, **kwargs) -> HttpResponse:
    track_slug = _get_track_slug_from_request(request, kwargs)

    base = Application.objects.select_related("candidate", "opportunity").all()
    qs, order_exprs = _apply_filters_from_get(base, request.GET, track_slug=track_slug)

    top = (request.GET.get("top") or "").strip()
    if top == "1":
        qs = _apply_top_per_opportunity(qs, order_exprs)

    wb = Workbook()
    ws = wb.active
    ws.title = "Applicants"

    headers = [
        "السجل المدني",
        "اسم المرشح",
        "الوظيفة الحالية",
        "الرتبة",
        "مدرسة المتقدم",
        "سبق العمل بالإدارة",
        "الفرصة (المدرسة)",
        "القطاع",
        "المسمى",
        "القسم",
        "الحالة",
        "الأهلية الآلية",
        "Override",
        "درجة الملف",
        "درجة المقابلة",
        "المجموع",
        "آخر تحديث",
    ]
    ws.append(headers)

    for a in qs.iterator(chunk_size=500):
        c = a.candidate
        o = a.opportunity

        track_label = (
            o.get_track_display()
            if hasattr(o, "get_track_display")
            else (getattr(o, "track", "") or "")
        )

        ws.append(
            [
                c.national_id,
                c.full_name,
                getattr(c, "current_job", "") or "",
                getattr(c, "rank_title", "") or "",
                getattr(c, "candidate_school", "") or "",
                getattr(c, "admin_experience_text", "") or "",
                getattr(o, "name", "") or "",
                getattr(o, "sector", "") or "",
                getattr(o, "job_title", "") or "",
                track_label,
                a.get_status_display() if hasattr(a, "get_status_display") else (a.status or ""),
                "مؤهل" if a.eligible_auto else "غير مؤهل",
                "نعم" if a.override_enabled else "لا",
                float(a.file_score) if a.file_score is not None else "",
                float(a.interview_score) if a.interview_score is not None else "",
                float(a.total_score) if a.total_score is not None else "",
                timezone.localtime(a.updated_at).strftime("%Y-%m-%d %H:%M") if a.updated_at else "",
            ]
        )

    for col in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 22

    resp = HttpResponse(
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    filename = f"nominations_export_{timezone.now().strftime('%Y%m%d_%H%M')}.xlsx"
    resp["Content-Disposition"] = f'attachment; filename="{filename}"'
    wb.save(resp)
    return resp


# ==========================================
# Export PDF
# ==========================================
@login_required
def export_pdf(request: HttpRequest, **kwargs):
    track_slug = _get_track_slug_from_request(request, kwargs)

    base = Application.objects.select_related("candidate", "opportunity").all()
    qs, order_exprs = _apply_filters_from_get(base, request.GET, track_slug=track_slug)

    top = (request.GET.get("top") or "").strip()
    if top == "1":
        qs = _apply_top_per_opportunity(qs, order_exprs)

    qs = qs[:1500]
    ctx = {
        "rows": qs,
        "generated_at": timezone.localtime(timezone.now()),
        "track": track_slug,
    }
    return render(request, "nominations/export_pdf.html", ctx)


# ==========================================
# Detail
# ==========================================
@login_required
@transaction.atomic
def application_detail(request: HttpRequest, pk: int):
    app = get_object_or_404(
        Application.objects.select_related("candidate", "opportunity"), pk=pk
    )

    if request.method == "POST":
        before = (
            f"status={app.status}, override={app.override_enabled}, "
            f"file={app.file_score}, interview={app.interview_score}, total={app.total_score}"
        )
        form = ApplicationUpdateForm(request.POST, instance=app)
        if form.is_valid():
            obj: Application = form.save(commit=False)

            if obj.override_enabled and not app.override_enabled:
                obj.override_by = request.user
                obj.override_at = timezone.now()

            if not obj.override_enabled:
                obj.override_by = None
                obj.override_at = None
                obj.override_reason = obj.override_reason or ""

            _recompute_eligibility_safely(obj)

            obj.recompute_total()
            obj.save()

            reasons_pos = form.cleaned_data.get("reasons_pos")
            reasons_neg = form.cleaned_data.get("reasons_neg")
            obj.reasons.set(list(reasons_pos) + list(reasons_neg))

            after = (
                f"status={obj.status}, override={obj.override_enabled}, "
                f"file={obj.file_score}, interview={obj.interview_score}, total={obj.total_score}"
            )
            _log(obj, "Update Application", before, after, request.user)

            messages.success(request, "تم حفظ التعديلات ✅")
            return redirect("nominations:application_detail", pk=obj.pk)

        messages.error(request, "تحقق من المدخلات.")
    else:
        form = ApplicationUpdateForm(instance=app)

    return render(
        request,
        "nominations/application_detail.html",
        {"app": app, "form": form, "logs": app.audit_logs.all()[:30]},
    )


# ==========================================
# Bulk scores
# ==========================================
@login_required
@transaction.atomic
def bulk_scores(request: HttpRequest, **kwargs):
    track_slug = _get_track_slug_from_request(request, kwargs)
    track_value = _track_value_from_slug(track_slug)

    qs = Application.objects.select_related("candidate", "opportunity").order_by("-updated_at")
    if track_value:
        qs = qs.filter(opportunity__track=track_value)

    only = (request.GET.get("only") or "").strip()
    if only == "eligible":
        qs = qs.filter(eligible_auto=True)
    if only == "interview":
        qs = qs.filter(status=Application.INTERVIEW)

    apps = list(qs[:200])

    if request.method == "POST":
        ok = 0
        now = timezone.now()

        for app in apps:
            file_val = request.POST.get(f"file_{app.id}") or ""
            interview_val = request.POST.get(f"interview_{app.id}") or ""

            form = BulkScoresForm(
                {"application_id": app.id, "file_score": file_val, "interview_score": interview_val}
            )
            if not form.is_valid():
                continue

            cd = form.cleaned_data
            before = f"file={app.file_score}, interview={app.interview_score}, total={app.total_score}"

            app.file_score = cd["file_score"]
            app.interview_score = cd["interview_score"]
            app.recompute_total()
            app.updated_at = now

            app.save(update_fields=["file_score", "interview_score", "total_score", "updated_at"])

            after = f"file={app.file_score}, interview={app.interview_score}, total={app.total_score}"
            _log(app, "Bulk Scores Update", before, after, request.user)
            ok += 1

        messages.success(request, f"تم حفظ درجات {ok} طلب ✅")
        url = reverse("nominations:bulk_scores")
        if track_slug:
            return redirect(f"{url}?{urlencode({'track': track_slug})}")
        return redirect(url)

    return render(
        request,
        "nominations/bulk_scores.html",
        {"apps": apps, "only": only, "status_choices": Application.STATUS_CHOICES, "track": track_slug},
    )


# ==========================================
# ✅ helper: clean cast years safely داخل DB
# ==========================================
def _years_float_expr(field_path: str):
    """
    يحوّل:
      - 15,00 => 15.00
      - 15٫00 => 15.00
    ثم Cast إلى Float
    """
    return Coalesce(
        Cast(
            Replace(
                Replace(NullIf(F(field_path), Value("")), Value("٫"), Value(".")),
                Value(","),
                Value("."),
            ),
            FloatField(),
        ),
        Value(0.0),
        output_field=FloatField(),
    )


# ==========================================
# Auto Pick
# ==========================================
@login_required
@require_POST
@transaction.atomic
def auto_pick_top_per_opportunity(request: HttpRequest, **kwargs):
    staff_check = _require_staff_or_redirect(request)
    if staff_check:
        return staff_check

    track_slug = _get_track_slug_from_request(request, kwargs)
    track_value = _track_value_from_slug(track_slug)

    base = Application.objects.select_related("candidate", "opportunity").all()
    if track_value:
        base = base.filter(opportunity__track=track_value)

    qs = _rank_annotation_qs(base)

    years_manager_f = _years_float_expr("candidate__years_manager")
    years_deputy_f = _years_float_expr("candidate__years_deputy")

    admin_yes_flag = Case(
        When(candidate__admin_experience_text__icontains="نعم", then=Value(1)),
        default=Value(0),
        output_field=IntegerField(),
    )

    qs = qs.annotate(
        years_manager_f=years_manager_f,
        years_deputy_f=years_deputy_f,
        admin_yes_flag=admin_yes_flag,
    ).annotate(
        priority_flag=Case(
            When(candidate__current_job__icontains="مدير", then=Value(1)),
            When(years_manager_f__gt=0, then=Value(1)),
            When(admin_yes_flag=1, then=Value(1)),
            When(years_deputy_f__gte=3, then=Value(1)),
            default=Value(0),
            output_field=IntegerField(),
        )
    )

    total_opps_with_apps = qs.values("opportunity_id").distinct().count()

    pool = qs.filter(Q(override_enabled=True) | Q(eligible_auto=True) | Q(priority_flag=1))
    pool_opps = pool.values("opportunity_id").distinct().count()
    skipped = max(total_opps_with_apps - pool_opps, 0)

    order_exprs = [
        F("priority_flag").desc(),
        Coalesce("total_score", Value(0)).desc(),
        F("rank_order").desc(),
        F("years_manager_f").desc(),
        F("years_deputy_f").desc(),
        Coalesce("file_score", Value(0)).desc(),
        Coalesce("interview_score", Value(0)).desc(),
        F("updated_at").desc(),
    ]

    best_qs = (
        pool.annotate(
            rn=Window(
                expression=RowNumber(),
                partition_by=[F("opportunity_id")],
                order_by=order_exprs,
            )
        )
        .filter(rn=1)
        .order_by(*order_exprs)
    )

    picked = 0
    now = timezone.now()

    for best in best_qs.iterator(chunk_size=300):
        if best.status == Application.NOMINATED:
            continue

        before = f"status={best.status}"
        best.status = Application.NOMINATED
        best.updated_at = now
        best.save(update_fields=["status", "updated_at"])
        _log(best, "Auto Pick Top", before, f"status={best.status}", request.user)
        picked += 1

    messages.success(
        request,
        f"تم ترشيح الأعلى لكل فرصة ✅ (تم ترشيح: {picked} — فرص بدون مرشحين: {skipped})",
    )
    return redirect("nominations:applications_list")


# ==========================================
# Clear Nominations
# ==========================================
@login_required
@require_POST
@transaction.atomic
def clear_nominations(request: HttpRequest, **kwargs):
    staff_check = _require_staff_or_redirect(request)
    if staff_check:
        return staff_check

    track_slug = _get_track_slug_from_request(request, kwargs)

    base = Application.objects.select_related("candidate", "opportunity").all()
    filtered, _ = _apply_filters_from_get(base, request.GET, track_slug=track_slug)

    to_clear_qs = filtered.filter(status=Application.NOMINATED).order_by("-updated_at")
    ids = list(to_clear_qs.values_list("id", flat=True)[:5000])
    if not ids:
        messages.info(request, "لا يوجد ترشيحات لإلغائها ضمن الفلاتر الحالية.")
        return _redirect_back_to_list_with_same_qs(request)

    changed = 0
    now = timezone.now()

    for app in (
        Application.objects.select_related("candidate", "opportunity")
        .filter(id__in=ids)
        .order_by("-updated_at")
        .iterator(chunk_size=500)
    ):
        before = f"status={app.status}"
        app.status = Application.INTERVIEW
        app.updated_at = now
        app.save(update_fields=["status", "updated_at"])
        _log(app, "Clear Nomination", before, f"status={app.status}", request.user)
        changed += 1

    messages.success(request, f"تم إلغاء ترشيح {changed} طلب ✅")
    return _redirect_back_to_list_with_same_qs(request)


# ==========================================
# Admin Screens
# ==========================================
@login_required
def admin_lookup(request: HttpRequest, **kwargs):
    staff_check = _require_staff_or_redirect(request)
    if staff_check:
        return staff_check

    track_slug = _get_track_slug_from_request(request, kwargs)
    q = (request.GET.get("q") or "").strip()

    if q:
        cand = Candidate.objects.filter(national_id=q).first()
        if cand:
            return redirect("nominations:admin_lookup_result", national_id=cand.national_id)
        messages.warning(request, f"لا توجد نتائج مطابقة لـ {q}.")

    return render(request, "nominations/admin_lookup.html", {"q": q, "track": track_slug})


@login_required
def admin_lookup_result(request: HttpRequest, national_id: str, **kwargs):
    staff_check = _require_staff_or_redirect(request)
    if staff_check:
        return staff_check

    track_slug = _get_track_slug_from_request(request, kwargs)
    track_value = _track_value_from_slug(track_slug)

    candidate = get_object_or_404(Candidate, national_id=national_id)

    apps_qs = Application.objects.select_related("opportunity", "candidate").filter(candidate=candidate)
    if track_value:
        apps_qs = apps_qs.filter(opportunity__track=track_value)
    apps_qs = apps_qs.order_by("-updated_at")

    apps_count = apps_qs.count()
    eligible_count = apps_qs.filter(eligible_auto=True).count()
    nominated_count = apps_qs.filter(status=Application.NOMINATED).count()
    last_update = apps_qs.first().updated_at if apps_count else None

    override_count = apps_qs.filter(override_enabled=True).count()
    effective_eligible = (eligible_count > 0) or (override_count > 0)

    if nominated_count > 0:
        overall_label = "مرشح نهائيًا"
        overall_style = "ok"
    elif effective_eligible:
        overall_label = "مؤهل ولم يُرشّح"
        overall_style = "warn"
    else:
        overall_label = "غير مؤهل"
        overall_style = "bad"

    return render(
        request,
        "nominations/admin_lookup_result.html",
        {
            "candidate": candidate,
            "apps": list(apps_qs),
            "apps_count": apps_count,
            "eligible_count": eligible_count,
            "nominated_count": nominated_count,
            "last_update": last_update,
            "overall_label": overall_label,
            "overall_style": overall_style,
            "track": track_slug,
        },
    )


@login_required
def finalists_per_opportunity(request: HttpRequest, **kwargs):
    staff_check = _require_staff_or_redirect(request)
    if staff_check:
        return staff_check

    track_slug = _get_track_slug_from_request(request, kwargs)
    track_value = _track_value_from_slug(track_slug)

    q = (request.GET.get("q") or "").strip()
    sector = (request.GET.get("sector") or "").strip()

    opps_qs = Opportunity.objects.all().order_by("name")
    if track_value:
        opps_qs = opps_qs.filter(track=track_value)

    sector_choices = list(
        opps_qs.exclude(sector__isnull=True)
        .exclude(sector__exact="")
        .values_list("sector", flat=True)
        .distinct()
        .order_by("sector")
    )

    if q:
        opps_qs = opps_qs.filter(Q(name__icontains=q) | Q(job_title__icontains=q))

    if sector:
        if sector in sector_choices:
            opps_qs = opps_qs.filter(sector=sector)
        else:
            opps_qs = opps_qs.filter(sector__icontains=sector)

    nominated_qs = (
        Application.objects.select_related("candidate", "opportunity")
        .filter(status=Application.NOMINATED)
        .order_by("-updated_at")
    )
    if track_value:
        nominated_qs = nominated_qs.filter(opportunity__track=track_value)

    opps_qs = opps_qs.prefetch_related(
        Prefetch("applications", queryset=nominated_qs, to_attr="nominated_apps")
    )

    rows: list[tuple[Opportunity, Application | None]] = []
    for o in opps_qs:
        app = o.nominated_apps[0] if getattr(o, "nominated_apps", []) else None
        rows.append((o, app))

    total_opps = len(rows)
    nominated_count = sum(1 for _, app in rows if app is not None)
    empty_count = total_opps - nominated_count
    progress_pct = int(round((nominated_count / total_opps) * 100)) if total_opps else 0

    last_update = None
    for _, app in rows:
        if app and (last_update is None or app.updated_at > last_update):
            last_update = app.updated_at

    return render(
        request,
        "nominations/finalists_per_opportunity.html",
        {
            "rows": rows,
            "q": q,
            "sector": sector,
            "sector_choices": sector_choices,
            "total_opps": total_opps,
            "nominated_count": nominated_count,
            "empty_count": empty_count,
            "last_update": last_update,
            "progress_pct": progress_pct,
            "track": track_slug,
        },
    )


# ==========================================================
# Top 3 helpers
# ==========================================================
def _to_float_safe(v: Any) -> float:
    """
    تحويل آمن يدعم:
      - 15,00
      - 15٫00
      - 15.00
    """
    try:
        if v is None:
            return 0.0
        if isinstance(v, (int, float)):
            return float(v)
        s = str(v).strip()
        if not s:
            return 0.0
        s = s.replace("٫", ".").replace(",", ".")
        return float(s)
    except Exception:
        return 0.0


def _priority_reason(app: Application) -> str:
    c = app.candidate
    job = (getattr(c, "current_job", "") or "").strip()
    admin_exp = (getattr(c, "admin_experience_text", "") or "").strip()
    ym = _to_float_safe(getattr(c, "years_manager", 0))
    yd = _to_float_safe(getattr(c, "years_deputy", 0))

    if "مدير" in job:
        return "أولوية: مدير حالي"
    if admin_exp == "نعم":
        return "أولوية: سبق العمل في الإدارة المدرسية"
    if ym > 0:
        return "أولوية: سبق له إدارة (سنوات مدير)"
    if yd >= 3:
        return "أولوية: خبرة وكيل ≥ 3 سنوات"
    return ""


def _explain_compare(best: Application, second: Application | None) -> tuple[str, dict[str, Any]]:
    pr = _priority_reason(best)
    if pr:
        return pr, {"delta_total": None, "tie": False}

    b_total = _to_float_safe(getattr(best, "total_score", 0))
    b_rank = int(getattr(best, "rank_order", 0) or 0)
    b_file = _to_float_safe(getattr(best, "file_score", 0))
    b_int = _to_float_safe(getattr(best, "interview_score", 0))
    b_upd = getattr(best, "updated_at", None)

    if not second:
        return "الأعلى وفق الفرز الحالي", {"delta_total": None, "tie": False}

    s_total = _to_float_safe(getattr(second, "total_score", 0))
    s_rank = int(getattr(second, "rank_order", 0) or 0)
    s_file = _to_float_safe(getattr(second, "file_score", 0))
    s_int = _to_float_safe(getattr(second, "interview_score", 0))
    s_upd = getattr(second, "updated_at", None)

    delta = round(b_total - s_total, 2)
    tie_total = abs(b_total - s_total) < 1e-9

    if not tie_total:
        return "أعلى مجموع", {"delta_total": delta, "tie": False}

    if b_rank != s_rank:
        return "تعادل بالمجموع → حُسم بالرتبة", {"delta_total": 0, "tie": True}

    if abs(b_int - s_int) > 1e-9:
        return "تعادل → حُسم بالمقابلة", {"delta_total": 0, "tie": True}

    if abs(b_file - s_file) > 1e-9:
        return "تعادل → حُسم بالملف", {"delta_total": 0, "tie": True}

    if b_upd and s_upd and b_upd != s_upd:
        return "تعادل → حُسم بالأحدث تحديثًا", {"delta_total": 0, "tie": True}

    return "تعادل كامل", {"delta_total": 0, "tie": True}


def _order_exprs_for_top3_sort(sort: str):
    sort = (sort or "total_desc").strip()

    if sort == "rank_desc":
        return [
            F("priority_flag").desc(),
            F("rank_order").desc(),
            Coalesce("total_score", Value(0)).desc(),
            F("updated_at").desc(),
        ]
    if sort == "file_desc":
        return [
            F("priority_flag").desc(),
            Coalesce("file_score", Value(0)).desc(),
            Coalesce("total_score", Value(0)).desc(),
            F("updated_at").desc(),
        ]
    if sort == "interview_desc":
        return [
            F("priority_flag").desc(),
            Coalesce("interview_score", Value(0)).desc(),
            Coalesce("total_score", Value(0)).desc(),
            F("updated_at").desc(),
        ]

    return [
        F("priority_flag").desc(),
        Coalesce("total_score", Value(0)).desc(),
        F("rank_order").desc(),
        F("updated_at").desc(),
    ]


# ==========================================
# Top 3
# ==========================================
@login_required
def top3_per_opportunity(request: HttpRequest, **kwargs) -> HttpResponse:
    staff_check = _require_staff_or_redirect(request)
    if staff_check:
        return staff_check

    track_slug = _get_track_slug_from_request(request, kwargs)
    track_value = _track_value_from_slug(track_slug)

    q = (request.GET.get("q") or "").strip()
    sector = (request.GET.get("sector") or "").strip()
    sort = (request.GET.get("sort") or "total_desc").strip()

    opps_qs = Opportunity.objects.all().order_by("name")
    if track_value:
        opps_qs = opps_qs.filter(track=track_value)

    sector_choices = list(
        opps_qs.exclude(sector__isnull=True)
        .exclude(sector__exact="")
        .values_list("sector", flat=True)
        .distinct()
        .order_by("sector")
    )

    if q:
        opps_qs = opps_qs.filter(Q(name__icontains=q) | Q(job_title__icontains=q))

    if sector:
        if sector in sector_choices:
            opps_qs = opps_qs.filter(sector=sector)
        else:
            opps_qs = opps_qs.filter(sector__icontains=sector)

    opps = list(opps_qs)
    opp_ids = [o.id for o in opps]
    total_opps = len(opp_ids)

    next_url = request.get_full_path()

    if not opp_ids:
        return render(
            request,
            "nominations/top3_per_opportunity.html",
            {
                "q": q,
                "sector": sector,
                "sort": sort,
                "sort_choices": [
                    ("total_desc", "أعلى مجموع"),
                    ("rank_desc", "أعلى رتبة"),
                    ("file_desc", "أعلى ملف"),
                    ("interview_desc", "أعلى مقابلة"),
                ],
                "sector_choices": sector_choices,
                "total_opps": 0,
                "with_any": 0,
                "empty_count": 0,
                "progress_pct": 0,
                "last_update": None,
                "rows": [],
                "next": next_url,
                "track": track_slug,
            },
        )

    base = (
        Application.objects.select_related("candidate", "opportunity")
        .filter(opportunity_id__in=opp_ids)
        .all()
    )

    base = _rank_annotation_qs(base)

    years_manager_f = _years_float_expr("candidate__years_manager")
    years_deputy_f = _years_float_expr("candidate__years_deputy")

    admin_yes_flag = Case(
        When(candidate__admin_experience_text__icontains="نعم", then=Value(1)),
        default=Value(0),
        output_field=IntegerField(),
    )

    base = base.annotate(
        years_manager_f=years_manager_f,
        years_deputy_f=years_deputy_f,
        admin_yes_flag=admin_yes_flag,
    ).annotate(
        priority_flag=Case(
            When(candidate__current_job__icontains="مدير", then=Value(1)),
            When(years_manager_f__gt=0, then=Value(1)),
            When(admin_yes_flag=1, then=Value(1)),
            When(years_deputy_f__gte=3, then=Value(1)),
            default=Value(0),
            output_field=IntegerField(),
        )
    )

    order_exprs = _order_exprs_for_top3_sort(sort)

    top3_qs = (
        base.annotate(
            rn=Window(
                expression=RowNumber(),
                partition_by=[F("opportunity_id")],
                order_by=order_exprs,
            )
        )
        .filter(rn__lte=3)
        .order_by("opportunity_id", "rn")
    )

    by_opp: dict[int, list[Application]] = {}
    last_update = None
    for a in top3_qs.iterator(chunk_size=600):
        by_opp.setdefault(a.opportunity_id, []).append(a)
        if last_update is None or a.updated_at > last_update:
            last_update = a.updated_at

    rows: list[dict[str, Any]] = []
    with_any = 0

    for o in opps:
        apps = by_opp.get(o.id, [])
        if apps:
            with_any += 1

        best = apps[0] if len(apps) >= 1 else None
        second = apps[1] if len(apps) >= 2 else None

        reason = ""
        comp = {"delta_total": None, "tie": False}
        if best:
            reason, comp = _explain_compare(best, second)

        decorated = []
        best_total = _to_float_safe(getattr(best, "total_score", 0)) if best else 0.0
        for idx, a in enumerate(apps):
            t = _to_float_safe(getattr(a, "total_score", 0))
            decorated.append(
                {
                    "app": a,
                    "pos": idx + 1,
                    "is_best": idx == 0,
                    "delta_from_best": round(best_total - t, 2) if best else None,
                    "prio_reason": _priority_reason(a),
                }
            )

        rows.append(
            {
                "opp": o,
                "apps": decorated,
                "best": best,
                "reason": reason,
                "delta_total_12": comp.get("delta_total"),
                "tie_12": bool(comp.get("tie")),
            }
        )

    empty_count = total_opps - with_any
    progress_pct = int(round((with_any / total_opps) * 100)) if total_opps else 0

    return render(
        request,
        "nominations/top3_per_opportunity.html",
        {
            "q": q,
            "sector": sector,
            "sort": sort,
            "sort_choices": [
                ("total_desc", "أعلى مجموع"),
                ("rank_desc", "أعلى رتبة"),
                ("file_desc", "أعلى ملف"),
                ("interview_desc", "أعلى مقابلة"),
            ],
            "sector_choices": sector_choices,
            "total_opps": total_opps,
            "with_any": with_any,
            "empty_count": empty_count,
            "progress_pct": progress_pct,
            "last_update": last_update,
            "rows": rows,
            "next": next_url,
            "track": track_slug,
        },
    )


@login_required
@require_POST
@transaction.atomic
def toggle_nomination(request: HttpRequest, app_id: int, **kwargs) -> HttpResponse:
    """
    اعتماد/إلغاء اعتماد من شاشة Top3 مع ضمان مرشح واحد لكل فرصة
    + حماية track
    """
    staff_check = _require_staff_or_redirect(request)
    if staff_check:
        return staff_check

    track_slug = _get_track_slug_from_request(request, kwargs)
    track_value = _track_value_from_slug(track_slug)

    action = (request.POST.get("action") or "").strip()
    next_url = (request.POST.get("next") or "").strip() or reverse("nominations:top3_per_opportunity")

    app = get_object_or_404(
        Application.objects.select_related("candidate", "opportunity"), pk=app_id
    )

    if track_value and getattr(app.opportunity, "track", "") != track_value:
        messages.error(request, "لا يمكن اعتماد هذا الطلب لأنه خارج القسم الحالي.")
        return redirect(next_url)

    now = timezone.now()

    if action == "nominate":
        others = (
            Application.objects.select_related("candidate", "opportunity")
            .filter(opportunity_id=app.opportunity_id, status=Application.NOMINATED)
            .exclude(pk=app.pk)
        )
        for other in others.iterator(chunk_size=200):
            before_other = f"status={other.status}"
            other.status = Application.INTERVIEW
            other.updated_at = now
            other.save(update_fields=["status", "updated_at"])
            _log(other, "Auto Un-Nominate", before_other, f"status={other.status}", request.user)

        if app.status != Application.NOMINATED:
            before = f"status={app.status}"
            app.status = Application.NOMINATED
            app.updated_at = now
            app.save(update_fields=["status", "updated_at"])
            _log(app, "Nominate (Top3)", before, f"status={app.status}", request.user)
            messages.success(request, "تم اعتماد المرشح ✅")
        else:
            messages.info(request, "الطلب معتمد مسبقًا.")

        return redirect(next_url)

    if action == "un_nominate":
        if app.status == Application.NOMINATED:
            before = f"status={app.status}"
            app.status = Application.INTERVIEW
            app.updated_at = now
            app.save(update_fields=["status", "updated_at"])
            _log(app, "Un-Nominate (Top3)", before, f"status={app.status}", request.user)
            messages.success(request, "تم إلغاء الاعتماد ↩️")
        else:
            messages.info(request, "الطلب غير معتمد أساسًا.")
        return redirect(next_url)

    messages.error(request, "أمر غير معروف.")
    return redirect(next_url)


# ==========================================================
# ✅ Recompute eligibility for ALL (endpoint)
# ==========================================================
@login_required
@require_POST
@transaction.atomic
def recompute_all_eligibility(request: HttpRequest, **kwargs) -> HttpResponse:
    """
    ✅ يعيد احتساب الأهلية لكل الطلبات (مفيد بعد استيراد Excel)
    """
    staff_check = _require_staff_or_redirect(request)
    if staff_check:
        return staff_check

    track_slug = _get_track_slug_from_request(request, kwargs)
    track_value = _track_value_from_slug(track_slug)

    qs = Application.objects.select_related("candidate", "opportunity").all()
    if track_value:
        qs = qs.filter(opportunity__track=track_value)

    changed = 0
    now = timezone.now()

    for app in qs.iterator(chunk_size=500):
        old = app.eligible_auto
        _recompute_eligibility_safely(app)
        app.updated_at = now
        app.save(update_fields=["rule1_manager_or_was", "rule2_deputy_years", "eligible_auto", "updated_at"])
        if old != app.eligible_auto:
            changed += 1

    messages.success(request, f"تم إعادة احتساب الأهلية ✅ (تغيّر: {changed})")
    return redirect("nominations:applications_list")
