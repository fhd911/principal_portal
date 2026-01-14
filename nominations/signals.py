# nominations/signals.py
from __future__ import annotations

from django.db.models.signals import pre_save, post_save
from django.dispatch import receiver

from .models import Candidate, Application


@receiver(pre_save, sender=Candidate)
def candidate_capture_old(sender, instance: Candidate, **kwargs):
    """
    نخزن القيم القديمة قبل الحفظ عشان نعرف هل فعلاً تغيرت الحقول المؤثرة.
    """
    if not instance.pk:
        instance._old_current_job = None
        instance._old_years_manager = None
        instance._old_years_deputy = None
        return

    old = Candidate.objects.filter(pk=instance.pk).values(
        "current_job", "years_manager", "years_deputy"
    ).first()

    instance._old_current_job = (old or {}).get("current_job")
    instance._old_years_manager = (old or {}).get("years_manager")
    instance._old_years_deputy = (old or {}).get("years_deputy")


@receiver(post_save, sender=Candidate)
def sync_candidate_applications(sender, instance: Candidate, **kwargs):
    """
    يحدث طلبات المرشح فقط إذا تغيرت الحقول المؤثرة.
    """
    old_job = getattr(instance, "_old_current_job", None)
    old_m = getattr(instance, "_old_years_manager", None)
    old_d = getattr(instance, "_old_years_deputy", None)

    changed = (
        (old_job is None and instance.pk is not None)  # أول حفظ/غير متاح القديم
        or (old_job != instance.current_job)
        or (old_m != instance.years_manager)
        or (old_d != instance.years_deputy)
    )
    if not changed:
        return

    for app in Application.objects.filter(candidate=instance):
        app.recompute_eligibility()
        app.save(update_fields=[
            "rule1_manager_or_was",
            "rule2_deputy_years",
            "eligible_auto",
            "updated_at",
        ])
