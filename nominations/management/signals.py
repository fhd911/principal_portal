# nominations/signals.py
from __future__ import annotations

from django.db.models.signals import post_save
from django.dispatch import receiver

from .models import Candidate, Application


@receiver(post_save, sender=Candidate)
def sync_candidate_applications(sender, instance: Candidate, **kwargs):
    """
    أي تعديل على Candidate (سنوات مدير/وكيل/الوظيفة...) يحدّث أهلية كل طلباته تلقائيًا.
    """
    for app in Application.objects.filter(candidate=instance):
        app.recompute_eligibility()
        app.save(update_fields=[
            "rule1_manager_or_was",
            "rule2_deputy_years",
            "eligible_auto",
            "updated_at",
        ])
