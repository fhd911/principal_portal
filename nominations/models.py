from __future__ import annotations

from decimal import Decimal, InvalidOperation

from django.conf import settings
from django.db import models
from django.utils import timezone


# ==========================================================
# Base
# ==========================================================
class TimeStampedModel(models.Model):
    created_at = models.DateTimeField(default=timezone.now, editable=False)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        abstract = True


# ==========================================================
# Candidate
# ==========================================================
class Candidate(TimeStampedModel):
    national_id = models.CharField("السجل المدني", max_length=20, unique=True)
    full_name = models.CharField("اسم المتقدم", max_length=255)
    phone = models.CharField("الجوال", max_length=30, blank=True, default="")

    current_job = models.CharField("العمل الحالي", max_length=100, blank=True, default="")
    rank_title = models.CharField("الرتبة", max_length=100, blank=True, default="")
    specialization = models.CharField("التخصص", max_length=120, blank=True, default="")
    start_date_text = models.CharField("تاريخ المباشرة", max_length=30, blank=True, default="")

    candidate_school = models.CharField("مدرسة المتقدم", max_length=255, blank=True, default="")
    candidate_sector = models.CharField("قطاع المتقدم", max_length=255, blank=True, default="")

    admin_experience_text = models.CharField(
        "سبق العمل في الإدارة المدرسية", max_length=255, blank=True, default=""
    )

    years_manager = models.DecimalField(
        "سنوات عمل مدير", max_digits=6, decimal_places=2, null=True, blank=True
    )
    years_deputy = models.DecimalField(
        "سنوات عمل وكيل", max_digits=6, decimal_places=2, null=True, blank=True
    )

    class Meta:
        verbose_name = "مرشح"
        verbose_name_plural = "المرشحون"
        indexes = [
            models.Index(fields=["national_id"]),
            models.Index(fields=["full_name"]),
        ]

    def __str__(self) -> str:
        return f"{self.full_name} ({self.national_id})"

    # ✅ Helpers (آمنة) للسنوات حتى لو جاك نص "15,00"
    @staticmethod
    def _to_decimal_safe(v: object) -> Decimal:
        if v is None:
            return Decimal("0")
        if isinstance(v, Decimal):
            return v
        if isinstance(v, (int, float)):
            try:
                return Decimal(str(v))
            except Exception:
                return Decimal("0")

        s = str(v).strip()
        if not s:
            return Decimal("0")

        # يدعم 15,00 و 15٫00
        s = s.replace("٫", ".").replace(",", ".")
        try:
            return Decimal(s)
        except (InvalidOperation, ValueError):
            return Decimal("0")

    @property
    def years_manager_val(self) -> Decimal:
        return self._to_decimal_safe(self.years_manager)

    @property
    def years_deputy_val(self) -> Decimal:
        return self._to_decimal_safe(self.years_deputy)


# ==========================================================
# Opportunity
# ==========================================================
class Opportunity(TimeStampedModel):
    TRACK_PRINCIPAL = "principal"
    TRACK_DEPUTY = "deputy"

    TRACK_CHOICES = [
        (TRACK_PRINCIPAL, "فرصة مدير"),
        (TRACK_DEPUTY, "فرصة وكيل"),
    ]

    name = models.CharField("الفرصة (المدرسة)", max_length=255, unique=True)
    sector = models.CharField("قطاع الفرصة", max_length=255, blank=True, default="")
    job_title = models.CharField("الوظيفة المتقدم عليها", max_length=120, blank=True, default="")

    track = models.CharField(
        "قسم الفرصة",
        max_length=20,
        choices=TRACK_CHOICES,
        default=TRACK_PRINCIPAL,
        db_index=True,
    )

    is_open = models.BooleanField("مفتوحة", default=True)

    class Meta:
        verbose_name = "فرصة"
        verbose_name_plural = "الفرص"
        indexes = [
            models.Index(fields=["track"]),
            models.Index(fields=["sector"]),
            models.Index(fields=["job_title"]),
        ]

    def __str__(self) -> str:
        return self.name


# ==========================================================
# Reasons
# ==========================================================
class Reason(models.Model):
    POS = "POS"
    NEG = "NEG"
    TYPE_CHOICES = [(POS, "ترشيح"), (NEG, "عدم ترشيح")]

    title = models.CharField("السبب", max_length=255, unique=True)
    type = models.CharField("النوع", max_length=3, choices=TYPE_CHOICES, default=POS)
    is_active = models.BooleanField("نشط", default=True)

    class Meta:
        verbose_name = "سبب"
        verbose_name_plural = "الأسباب"
        indexes = [
            models.Index(fields=["type"]),
            models.Index(fields=["is_active"]),
        ]

    def __str__(self) -> str:
        return self.title


# ==========================================================
# Application
# ==========================================================
class Application(TimeStampedModel):
    DRAFT = "DRAFT"
    REVIEW = "REVIEW"
    ELIGIBLE = "ELIGIBLE"
    NOT_ELIGIBLE = "NOT_ELIGIBLE"
    INTERVIEW = "INTERVIEW"
    NOMINATED = "NOMINATED"
    REJECTED = "REJECTED"
    APPROVED = "APPROVED"

    STATUS_CHOICES = [
        (DRAFT, "مسودة"),
        (REVIEW, "تحت المراجعة"),
        (ELIGIBLE, "مؤهل"),
        (NOT_ELIGIBLE, "غير مؤهل"),
        (INTERVIEW, "مرحلة المقابلة"),
        (NOMINATED, "مرشح"),
        (REJECTED, "مستبعد"),
        (APPROVED, "معتمد نهائيًا"),
    ]

    candidate = models.ForeignKey(
        Candidate, on_delete=models.CASCADE, related_name="applications"
    )
    opportunity = models.ForeignKey(
        Opportunity, on_delete=models.CASCADE, related_name="applications"
    )

    status = models.CharField("الحالة", max_length=20, choices=STATUS_CHOICES, default=REVIEW)

    # Eligibility flags
    rule1_manager_or_was = models.BooleanField("شرط: مدير أو سبق له إدارة", default=False)
    rule2_deputy_years = models.BooleanField("شرط: وكيل ≥ 3 سنوات", default=False)
    eligible_auto = models.BooleanField("أهلية آلية", default=False)

    # Override by senior management
    override_enabled = models.BooleanField("تجاوز الإدارة العليا", default=False)
    override_reason = models.TextField("سبب التجاوز", blank=True, default="")
    override_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        null=True,
        blank=True,
        on_delete=models.SET_NULL,
        related_name="overridden_apps",
    )
    override_at = models.DateTimeField(null=True, blank=True)

    # Scores
    file_score = models.DecimalField("درجة الملف", max_digits=6, decimal_places=2, null=True, blank=True)
    interview_score = models.DecimalField("درجة المقابلة", max_digits=6, decimal_places=2, null=True, blank=True)
    total_score = models.DecimalField("المجموع الكلي", max_digits=6, decimal_places=2, null=True, blank=True)

    # Notes
    notes = models.TextField("ملاحظات", blank=True, default="")

    reasons = models.ManyToManyField(Reason, through="ApplicationReason", blank=True)

    class Meta:
        verbose_name = "طلب ترشيح"
        verbose_name_plural = "طلبات الترشيح"
        unique_together = [("candidate", "opportunity")]
        indexes = [
            models.Index(fields=["status"]),
            models.Index(fields=["eligible_auto"]),
            models.Index(fields=["override_enabled"]),
            models.Index(fields=["updated_at"]),
            models.Index(fields=["opportunity", "status"]),
        ]

    def __str__(self) -> str:
        return f"{self.candidate} -> {self.opportunity}"

    # ✅ helper نصوص موحدة
    @staticmethod
    def _norm_text(s: str) -> str:
        return (s or "").strip()

    def recompute_eligibility(self):
        """
        ✅ المطلوب (OR):
        - إذا كان المرشح مدير (حالي) => مؤهل
        - أو إذا سبق له إدارة (سنوات مدير > 0) => مؤهل
        - أو إذا سنوات الوكالة >= 3 => مؤهل  ✅ (حتى لو مسماه الحالي ليس وكيل)
        """

        c = self.candidate

        current = self._norm_text(getattr(c, "current_job", ""))
        admin_exp = self._norm_text(getattr(c, "admin_experience_text", ""))

        years_manager = c.years_manager_val
        years_deputy = c.years_deputy_val

        # Rule 1: مدير حالي OR سبق له إدارة
        is_current_manager = ("مدير" in current) or ("مدير" in admin_exp)
        was_manager = years_manager > Decimal("0")
        self.rule1_manager_or_was = bool(is_current_manager or was_manager)

        # ✅ Rule 2: سنوات وكيل >= 3 (بدون ربط بالمسمى الحالي)
        self.rule2_deputy_years = bool(years_deputy >= Decimal("3"))

        # ✅ الأهلية: Rule1 OR Rule2
        self.eligible_auto = bool(self.rule1_manager_or_was or self.rule2_deputy_years)

    def recompute_total(self):
        """
        ✅ استخدام Decimal بدل float لتفادي كسور عشوائية
        """
        if self.file_score is None and self.interview_score is None:
            self.total_score = None
            return

        fs = self.file_score or Decimal("0")
        ins = self.interview_score or Decimal("0")
        self.total_score = fs + ins


# ==========================================================
# Through
# ==========================================================
class ApplicationReason(models.Model):
    application = models.ForeignKey(Application, on_delete=models.CASCADE)
    reason = models.ForeignKey(Reason, on_delete=models.CASCADE)
    created_at = models.DateTimeField(default=timezone.now)

    class Meta:
        verbose_name = "سبب للطلب"
        verbose_name_plural = "أسباب الطلب"
        unique_together = [("application", "reason")]
        indexes = [
            models.Index(fields=["application"]),
            models.Index(fields=["reason"]),
        ]


# ==========================================================
# Audit
# ==========================================================
class AuditLog(models.Model):
    application = models.ForeignKey(
        Application, on_delete=models.CASCADE, related_name="audit_logs"
    )
    action = models.CharField("الإجراء", max_length=120)
    before = models.TextField("قبل", blank=True, default="")
    after = models.TextField("بعد", blank=True, default="")
    by = models.ForeignKey(settings.AUTH_USER_MODEL, null=True, blank=True, on_delete=models.SET_NULL)
    at = models.DateTimeField(default=timezone.now)

    class Meta:
        verbose_name = "سجل تغييرات"
        verbose_name_plural = "سجل التغييرات"
        ordering = ["-at"]
        indexes = [
            models.Index(fields=["at"]),
            models.Index(fields=["application"]),
        ]


# ==========================================================
# Saved Views
# ==========================================================
class SavedView(models.Model):
    name = models.CharField("اسم العرض", max_length=120)
    params = models.JSONField("المعلمات", default=dict, blank=True)  # GET params
    created_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="saved_views",
        verbose_name="أنشأ بواسطة",
    )
    created_at = models.DateTimeField(default=timezone.now, editable=False)
    is_shared = models.BooleanField("مشترك للجميع", default=False)

    class Meta:
        verbose_name = "عرض محفوظ"
        verbose_name_plural = "العروض المحفوظة"
        ordering = ["-created_at"]
        indexes = [
            models.Index(fields=["created_at"]),
            models.Index(fields=["is_shared"]),
        ]

    def __str__(self) -> str:
        return self.name
