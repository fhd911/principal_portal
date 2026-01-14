from __future__ import annotations

from django import forms
from .models import Application, Reason


class ApplicationUpdateForm(forms.ModelForm):
    reasons_pos = forms.ModelMultipleChoiceField(
        queryset=Reason.objects.filter(type=Reason.POS, is_active=True),
        required=False,
        widget=forms.CheckboxSelectMultiple,
        label="أسباب الترشيح",
    )
    reasons_neg = forms.ModelMultipleChoiceField(
        queryset=Reason.objects.filter(type=Reason.NEG, is_active=True),
        required=False,
        widget=forms.CheckboxSelectMultiple,
        label="أسباب عدم الترشيح",
    )

    class Meta:
        model = Application
        fields = [
            "status",
            "override_enabled",
            "override_reason",
            "file_score",
            "interview_score",
            "notes",
        ]
        widgets = {
            "override_reason": forms.Textarea(attrs={"rows": 3}),
            "notes": forms.Textarea(attrs={"rows": 3}),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        if self.instance.pk:
            current = self.instance.reasons.all()
            self.fields["reasons_pos"].initial = current.filter(type=Reason.POS)
            self.fields["reasons_neg"].initial = current.filter(type=Reason.NEG)


class BulkScoresForm(forms.Form):
    """
    إدخال سريع: file_score / interview_score على مستوى قائمة.
    """
    application_id = forms.IntegerField(widget=forms.HiddenInput)
    file_score = forms.DecimalField(required=False, min_value=0, max_value=100, decimal_places=2)
    interview_score = forms.DecimalField(required=False, min_value=0, max_value=100, decimal_places=2)
