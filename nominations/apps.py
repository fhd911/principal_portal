# nominations/apps.py
from __future__ import annotations

from django.apps import AppConfig


class NominationsConfig(AppConfig):
    default_auto_field = "django.db.models.BigAutoField"
    name = "nominations"

    def ready(self) -> None:
        from . import signals  # noqa: F401
