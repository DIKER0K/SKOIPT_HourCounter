from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from schedule_parser import (
    format_date,
    load_manual_occurrences,
    normalize_teacher_name,
    parse_documents,
    summarize_hours,
)

DEFAULT_REPORTS_DIR = Path("reports").resolve()
GROUP_FILL_COLORS = [
    "FDE68A",
    "BFDBFE",
    "C7F9CC",
    "FBCFE8",
    "DDD6FE",
    "FECACA",
    "A7F3D0",
    "FED7AA",
]
HOURS_FILL_COLORS = {
    2.0: "86EFAC",
    1.0: "FDE68A",
}


def build_xlsx_path(report_path: str | Path) -> Path:
    return resolve_report_path(report_path).with_suffix(".xlsx")


def write_teacher_xlsx(xlsx_path: str | Path, teacher: str, lessons: list[dict], total_hours: float) -> Path:
    path = Path(xlsx_path).expanduser().resolve()
    path.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Отчет"

    group_totals: dict[str, float] = {}
    lessons_by_group: dict[str, list[dict]] = {}
    group_subject_totals: dict[str, dict[str, float]] = {}
    for lesson in lessons:
        group_totals.setdefault(lesson["group"], 0.0)
        group_totals[lesson["group"]] += lesson["hours"]
        lessons_by_group.setdefault(lesson["group"], []).append(lesson)
        subject = lesson["subject"] or "Без предмета"
        group_subject_totals.setdefault(lesson["group"], {}).setdefault(subject, 0.0)
        group_subject_totals[lesson["group"]][subject] += lesson["hours"]

    bold = Font(bold=True)
    sheet["A1"] = "Преподаватель"
    sheet["B1"] = teacher
    sheet["A2"] = "Всего часов"
    sheet["B2"] = total_hours
    sheet["A1"].font = bold
    sheet["A2"].font = bold

    row = 4
    sheet.cell(row=row, column=1, value="Группа").font = bold
    sheet.cell(row=row, column=2, value="Предмет").font = bold
    sheet.cell(row=row, column=3, value="Часы").font = bold
    row += 1
    for index, group_name in enumerate(sorted(group_subject_totals)):
        fill = PatternFill("solid", fgColor=GROUP_FILL_COLORS[index % len(GROUP_FILL_COLORS)])
        subject_totals = group_subject_totals[group_name]
        for subject in sorted(subject_totals):
            sheet.cell(row=row, column=1, value=group_name).fill = fill
            sheet.cell(row=row, column=2, value=subject)
            sheet.cell(row=row, column=3, value=subject_totals[subject])
            row += 1

    row += 1
    sheet.cell(row=row, column=1, value="Группа").font = bold
    sheet.cell(row=row, column=2, value="Часы").font = bold
    row += 1
    for index, group_name in enumerate(sorted(group_totals)):
        fill = PatternFill("solid", fgColor=GROUP_FILL_COLORS[index % len(GROUP_FILL_COLORS)])
        sheet.cell(row=row, column=1, value=group_name).fill = fill
        sheet.cell(row=row, column=2, value=group_totals[group_name]).fill = fill
        row += 1

    row += 1
    headers = [
        "Дата",
        "Дата в расписании",
        "День",
        "Группа",
        "Пара",
        "Предмет",
        "Часы",
        "Файл",
        "Желтым",
        "Примечание",
    ]
    for column, header in enumerate(headers, start=1):
        sheet.cell(row=row, column=column, value=header).font = bold
    row += 1

    for index, group_name in enumerate(sorted(lessons_by_group)):
        group_fill = PatternFill("solid", fgColor=GROUP_FILL_COLORS[index % len(GROUP_FILL_COLORS)])
        for lesson in lessons_by_group[group_name]:
            values = [
                format_date(lesson["actual_date"]),
                format_date(lesson["displayed_date"]),
                lesson["day"],
                lesson["group"],
                lesson["lesson_key"],
                lesson["subject"] or "",
                lesson["hours"],
                lesson["file"],
                "да" if lesson["highlighted"] else "нет",
                lesson["reschedule_note"] or "",
            ]
            for column, value in enumerate(values, start=1):
                sheet.cell(row=row, column=column, value=value)
            sheet.cell(row=row, column=4).fill = group_fill
            hours_fill = PatternFill("solid", fgColor=HOURS_FILL_COLORS.get(float(lesson["hours"]), "E5E7EB"))
            sheet.cell(row=row, column=7).fill = hours_fill
            row += 1

    adjust_sheet_widths(sheet)
    workbook.save(path)
    return path


def write_totals_xlsx(xlsx_path: str | Path, totals: dict[str, float]) -> Path:
    path = Path(xlsx_path).expanduser().resolve()
    path.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Сводка"
    bold = Font(bold=True)

    sheet["A1"] = "Преподаватель"
    sheet["B1"] = "Часы"
    sheet["A1"].font = bold
    sheet["B1"].font = bold

    row = 2
    for teacher, total_hours in totals.items():
        sheet.cell(row=row, column=1, value=teacher)
        sheet.cell(row=row, column=2, value=total_hours)
        sheet.cell(row=row, column=2).fill = PatternFill(
            "solid",
            fgColor=HOURS_FILL_COLORS.get(float(total_hours), "E5E7EB"),
        )
        row += 1

    adjust_sheet_widths(sheet)
    workbook.save(path)
    return path


def adjust_sheet_widths(sheet) -> None:
    widths: dict[int, int] = {}
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            widths[cell.column] = max(widths.get(cell.column, 0), len(str(cell.value)) + 2)
    for column_index, width in widths.items():
        sheet.column_dimensions[get_column_letter(column_index)].width = min(width, 60)


def build_default_teacher_report_path(teacher: str) -> Path:
    normalized = normalize_teacher_name(teacher) or teacher.strip()
    parts = normalized.split()
    surname = parts[0] if parts else "teacher"
    initials = ""
    if len(parts) > 1:
        initials = "".join(char for char in parts[1] if char.isalpha())
    filename = f"{surname}_{initials}.xlsx" if initials else f"{surname}.xlsx"
    return DEFAULT_REPORTS_DIR / filename


def resolve_report_path(report_path: str | Path) -> Path:
    candidate = Path(report_path).expanduser()
    if candidate.is_absolute():
        return candidate.resolve()
    if candidate.parent == Path("."):
        return (DEFAULT_REPORTS_DIR / candidate.name).resolve()
    return candidate.resolve()


def collect_report_data(file_paths: list[str], extras_path: str = "extras") -> dict[str, Any]:
    parsed = parse_documents(file_paths)
    manual_entries, manual_warnings = load_manual_occurrences(extras_path)
    manual_occurrences = [entry for entry in manual_entries if entry.get("action") == "add"]
    removal_rules = [entry for entry in manual_entries if entry.get("action") == "remove"]

    parsed["occurrences"] = apply_removal_rules(parsed["occurrences"], removal_rules)
    resolve_manual_subjects(manual_occurrences, parsed["occurrences"])
    parsed["occurrences"].extend(manual_occurrences)
    parsed["warnings"].extend(manual_warnings)
    parsed["manual_occurrences"] = manual_occurrences
    parsed["manual_removals"] = removal_rules
    parsed["extras_path"] = Path(extras_path).expanduser().resolve()
    return parsed


SUBJECT_CODE_RE = re.compile(r"^(УП|МДК|ПП)\.?\s*(\d{2})\.(\d{2})", re.IGNORECASE)


def subject_code(subject: str | None) -> str | None:
    """Возвращает нормализованный код предмета (например 'УП.05.01') или None."""
    if not subject:
        return None
    match = SUBJECT_CODE_RE.match(subject.strip())
    if not match:
        return None
    return f"{match.group(1).upper()}.{match.group(2)}.{match.group(3)}"


def resolve_manual_subjects(manual_occurrences: list[dict[str, Any]], schedule_occurrences: list[dict[str, Any]]) -> None:
    """Подставляет полное название предмета из расписания, если в extras указан только код."""
    subjects_by_group: dict[str, list[str]] = {}
    for occurrence in schedule_occurrences:
        group = occurrence.get("group")
        subject = occurrence.get("subject")
        if group and subject:
            subjects_by_group.setdefault(group, []).append(subject)

    for entry in manual_occurrences:
        raw_subject = entry.get("subject")
        code = subject_code(raw_subject)
        if not code:
            continue
        candidates = subjects_by_group.get(entry.get("group"), [])
        for candidate in candidates:
            if subject_code(candidate) == code:
                entry["subject"] = candidate
                break


def apply_removal_rules(occurrences: list[dict[str, Any]], removal_rules: list[dict[str, Any]]) -> list[dict[str, Any]]:
    if not removal_rules:
        return occurrences

    filtered_occurrences = []
    for occurrence in occurrences:
        if any(matches_removal_rule(occurrence, rule) for rule in removal_rules):
            continue
        filtered_occurrences.append(occurrence)
    return filtered_occurrences


def matches_removal_rule(occurrence: dict[str, Any], rule: dict[str, Any]) -> bool:
    if occurrence.get("teacher") != rule.get("teacher"):
        return False
    if occurrence.get("actual_date") != rule.get("actual_date"):
        return False
    if rule.get("group") and occurrence.get("group") != rule.get("group"):
        return False
    if rule.get("lesson_key") and occurrence.get("lesson_key") != rule.get("lesson_key"):
        return False
    if rule.get("subject") and occurrence.get("subject") != rule.get("subject"):
        return False
    return True


def list_teachers(file_paths: list[str], extras_path: str = "extras") -> list[str]:
    parsed = collect_report_data(file_paths, extras_path)
    summary = summarize_hours(parsed["occurrences"])
    return list(summary["totals"].keys())


def render_teacher_report(teacher: str, summary: dict[str, Any]) -> str:
    total_hours = summary["totals"][teacher]
    teacher_lessons = summary["lessons"][teacher]
    lines = [f"Преподаватель: {teacher}", f"Всего часов: {total_hours:g}", "", "Занятия по группам:"]

    lessons_by_group: dict[str, list[dict]] = {}
    for lesson in teacher_lessons:
        lessons_by_group.setdefault(lesson["group"], []).append(lesson)

    for group_name, group_lessons in sorted(lessons_by_group.items()):
        group_total = sum(lesson["hours"] for lesson in group_lessons)
        lines.append("")
        lines.append(f"{group_name} — {group_total:g} ч.")
        for lesson in group_lessons:
            actual_date = format_date(lesson["actual_date"])
            displayed_date = format_date(lesson["displayed_date"])
            note = " [желтым]" if lesson["highlighted"] else ""
            if lesson["reschedule_note"]:
                note += f" [{lesson['reschedule_note']}]"
            lines.append(
                f"- {actual_date} | {lesson['day']} | "
                f"пара {lesson['lesson_key']} | {lesson['subject'] or 'Без предмета'} | "
                f"{lesson['hours']:g} ч. | файл: {lesson['file']} | "
                f"в расписании: {displayed_date}{note}"
            )

    return "\n".join(lines)


def render_totals_report(summary: dict[str, Any]) -> str:
    lines = ["Сводка по преподавателям:"]
    for teacher, total_hours in summary["totals"].items():
        lines.append(f"- {teacher}: {total_hours:g} ч.")
    return "\n".join(lines)


def build_report(
    file_paths: list[str],
    teacher: str | None = None,
    csv_path: str | None = None,
    extras_path: str = "extras",
) -> dict[str, Any]:
    parsed = collect_report_data(file_paths, extras_path)
    summary = summarize_hours(parsed["occurrences"], teacher_name=teacher)

    result: dict[str, Any] = {
        "warnings": parsed["warnings"],
        "summary": summary,
        "manual_occurrences": parsed["manual_occurrences"],
        "manual_removals": parsed["manual_removals"],
        "extras_path": parsed["extras_path"],
        "xlsx_path": None,
        "generated_files": [],
        "text": "",
    }

    if teacher:
        normalized_teacher = summary["teacher"]
        if not summary["totals"]:
            result["text"] = "Занятия для указанного преподавателя не найдены."
            return result
        teacher_lessons = summary["lessons"][normalized_teacher]
        total_hours = summary["totals"][normalized_teacher]
        export_path = resolve_report_path(csv_path) if csv_path else build_default_teacher_report_path(normalized_teacher)
        result["xlsx_path"] = write_teacher_xlsx(export_path, normalized_teacher, teacher_lessons, total_hours)
        result["generated_files"] = [result["xlsx_path"]]
        result["text"] = render_teacher_report(normalized_teacher, summary)
        return result

    if not summary["totals"]:
        result["text"] = "Не удалось найти занятия с распознанными преподавателями."
        return result

    summary_export_path = resolve_report_path(csv_path) if csv_path else resolve_report_path("summary.xlsx")
    result["xlsx_path"] = write_totals_xlsx(summary_export_path, summary["totals"])

    generated_files: list[Path] = [result["xlsx_path"]]
    for teacher_name, teacher_lessons in summary["lessons"].items():
        total_hours = summary["totals"][teacher_name]
        teacher_export_path = build_default_teacher_report_path(teacher_name)
        teacher_xlsx = write_teacher_xlsx(teacher_export_path, teacher_name, teacher_lessons, total_hours)
        generated_files.append(teacher_xlsx)

    result["generated_files"] = generated_files
    result["text"] = render_totals_report(summary)
    return result
