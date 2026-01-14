from __future__ import annotations

from decimal import Decimal, InvalidOperation
import re

from django.core.management.base import BaseCommand
from django.db import transaction

import openpyxl

from nominations.models import Candidate, Opportunity, Application


_ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")


def to_str(v) -> str:
    if v is None:
        return ""
    s = str(v).strip()
    s = s.translate(_ARABIC_DIGITS)
    s = re.sub(r"\s+", " ", s)
    return s


def to_dec(v):
    if v is None or str(v).strip() == "":
        return None
    try:
        s = to_str(v)
        return Decimal(s)
    except (InvalidOperation, ValueError):
        return None


def pick_col(idx: dict[str, int], *candidates: str) -> str | None:
    """Return first existing column name from candidates."""
    for name in candidates:
        if name in idx:
            return name
    return None


class Command(BaseCommand):
    help = "Import nominations data from Excel (upsert by national_id and opportunity)."

    def add_arguments(self, parser):
        parser.add_argument("xlsx_path", type=str)

    @transaction.atomic
    def handle(self, *args, **options):
        path = options["xlsx_path"]
        wb = openpyxl.load_workbook(path)
        ws = wb.active

        headers = [to_str(c.value) for c in next(ws.iter_rows(min_row=1, max_row=1))]
        idx = {h: i for i, h in enumerate(headers)}

        # ===== Core columns (must exist) =====
        required_core = [
            "اسم المتقدم",
            "السجل المدني",
            "العمل الحالي",
            "الرتبة",
            "التخصص",
            "مدرسة المتقدم",
            "قطاع المتقدم",
            "الفرصة",
            "قطاع الفرصة",
            "الوظيفة المتقدم عليها",
            "سبق العمل في الإدارة المدرسية",
            "سنوات عمل مدير",
            "سنوات عمل وكيل",
            "درجة الملف",
            "درجة المقابلة",
            "المجموع الكلي",
        ]
        missing_core = [c for c in required_core if c not in idx]
        if missing_core:
            self.stderr.write(self.style.ERROR(f"Missing core columns: {missing_core}"))
            self.stderr.write(self.style.WARNING(f"Found headers: {headers}"))
            return

        # ===== Optional columns (names may vary) =====
        col_phone = pick_col(idx, "الجوال", "رقم الجوال", "جوال", "الهاتف", "رقم الهاتف")

        # ✅ دعم اسم عمودك: تاريخ المباشرة (هجري)
        col_start = pick_col(
            idx,
            "تاريخ المباشرة",
            "تاريخ المباشرة (هجري)",
            "المباشرة",
            "تاريخ مباشرة",
            "تاريخ التعيين",
            "تاريخ بدء العمل",
        )

        def get(row, col_name: str):
            return row[idx[col_name]].value

        added_c = updated_c = 0
        added_o = updated_o = 0
        added_a = updated_a = 0

        for row in ws.iter_rows(min_row=2):
            national_id = to_str(get(row, "السجل المدني"))
            if not national_id:
                continue

            phone = to_str(row[idx[col_phone]].value) if col_phone else ""
            start_date_text = to_str(row[idx[col_start]].value) if col_start else ""

            cand_defaults = dict(
                full_name=to_str(get(row, "اسم المتقدم")),
                phone=phone,
                current_job=to_str(get(row, "العمل الحالي")),
                rank_title=to_str(get(row, "الرتبة")),
                specialization=to_str(get(row, "التخصص")),
                start_date_text=start_date_text,
                candidate_school=to_str(get(row, "مدرسة المتقدم")),
                candidate_sector=to_str(get(row, "قطاع المتقدم")),
                admin_experience_text=to_str(get(row, "سبق العمل في الإدارة المدرسية")),
                years_manager=to_dec(get(row, "سنوات عمل مدير")),
                years_deputy=to_dec(get(row, "سنوات عمل وكيل")),
            )

            cand, created = Candidate.objects.update_or_create(
                national_id=national_id,
                defaults=cand_defaults,
            )
            added_c += int(created)
            updated_c += int(not created)

            opp_name = to_str(get(row, "الفرصة"))
            if not opp_name:
                continue

            opp_defaults = dict(
                sector=to_str(get(row, "قطاع الفرصة")),
                job_title=to_str(get(row, "الوظيفة المتقدم عليها")),
            )
            opp, created = Opportunity.objects.update_or_create(
                name=opp_name,
                defaults=opp_defaults,
            )
            added_o += int(created)
            updated_o += int(not created)

            app_defaults = dict(
                file_score=to_dec(get(row, "درجة الملف")),
                interview_score=to_dec(get(row, "درجة المقابلة")),
                total_score=to_dec(get(row, "المجموع الكلي")),
                status=Application.REVIEW,
            )

            app, created = Application.objects.update_or_create(
                candidate=cand,
                opportunity=opp,
                defaults=app_defaults,
            )

            # recompute eligibility & total (if total not provided)
            app.recompute_eligibility()
            if app_defaults["total_score"] is None:
                app.recompute_total()
            app.save()

            added_a += int(created)
            updated_a += int(not created)

        self.stdout.write(self.style.SUCCESS(
            f"Done ✅ Candidates: +{added_c}/~{updated_c} | "
            f"Opportunities: +{added_o}/~{updated_o} | "
            f"Applications: +{added_a}/~{updated_a}"
        ))

        if not col_phone:
            self.stdout.write(self.style.WARNING("Note: لم يتم العثور على عمود للجوال — تم تركه فارغًا."))
        if not col_start:
            self.stdout.write(self.style.WARNING("Note: لم يتم العثور على عمود لتاريخ المباشرة — تم تركه فارغًا."))
        else:
            self.stdout.write(self.style.SUCCESS(f"✅ تم التقاط عمود تاريخ المباشرة: {col_start}"))
