from __future__ import annotations

import csv
import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_COLOR_INDEX

days_ru = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"]
weekday_ru = {
    0: "Понедельник",
    1: "Вторник",
    2: "Среда",
    3: "Четверг",
    4: "Пятница",
    5: "Суббота",
    6: "Воскресенье",
}
days_ru_lower = {day.lower(): day for day in days_ru}
months_ru = {
    "января": 1,
    "февраля": 2,
    "марта": 3,
    "апреля": 4,
    "мая": 5,
    "июня": 6,
    "июля": 7,
    "августа": 8,
    "сентября": 9,
    "октября": 10,
    "ноября": 11,
    "декабря": 12,
}
YELLOW_FILL_VALUES = {"ffff00", "fff200", "ff0", "yellow"}


@dataclass
class RescheduleRule:
    source_date: date
    mode: str
    display_date: date | None = None
    note: str = ""


@dataclass
class DocumentContext:
    path: str
    title: str
    text: str
    week_dates: dict[str, date | None]
    reschedule_rules: list[RescheduleRule] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def normalize_teacher_name(name: str | None) -> str | None:
    """Нормализует имя преподавателя в формат 'Фамилия И.О.'."""
    if not name:
        return None
    name = re.sub(r"\s+", " ", name.strip())
    match = re.search(r"([А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?\s+[А-ЯЁ]\.[А-ЯЁ]\.?)", name)
    if match:
        name = match.group(1)
    name = re.sub(r"\s*\d{2,4}[А-Яа-я]?$", "", name)
    name = re.sub(r"([А-ЯЁ])\.([А-ЯЁ])$", r"\1.\2.", name)
    name = re.sub(r"\.\.", ".", name)
    name = re.sub(r"[^А-Яа-яЁё.\s-]", "", name).strip()
    if not re.match(r"^[А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.[А-ЯЁ]\.?$", name):
        return None
    surname, initials = name.split(maxsplit=1)
    surname = "-".join(part[:1].upper() + part[1:].lower() for part in surname.split("-"))
    return f"{surname} {initials}"


def parse_lesson_info(cell_text: str) -> dict[str, str | None] | None:
    """Парсит предмет, преподавателя и кабинет из ячейки DOCX."""
    if not cell_text:
        return None

    lines = [line.strip() for line in cell_text.split("\n") if line.strip()]
    text = " ".join(lines)
    if not text or text == "##":
        return None

    explicit_date = None
    explicit_date_note = None
    explicit_date_match = re.search(
        r"\(\s*(?:(понедельник|вторник|среда|четверг|пятница|суббота|воскресенье)\s+)?"
        r"(\d{1,2}[./]\d{1,2}[./]\d{2,4})\s*\)",
        text,
        flags=re.IGNORECASE,
    )
    if explicit_date_match:
        explicit_date = parse_numeric_date(explicit_date_match.group(2))
        day_label = explicit_date_match.group(1)
        explicit_date_note = (
            f"Дата записи указана в ячейке: {day_label or ''} {explicit_date_match.group(2)}"
        ).strip()
        text = re.sub(
            r"\(\s*(?:(?:понедельник|вторник|среда|четверг|пятница|суббота|воскресенье)\s+)?"
            r"\d{1,2}[./]\d{1,2}[./]\d{2,4}\s*\)",
            "",
            text,
            flags=re.IGNORECASE,
        ).strip()

    teacher = None
    classroom = None
    teacher_match = re.search(
        r"([А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?\s+[А-ЯЁ]\.[А-ЯЁ]\.?)",
        text,
    )

    if teacher_match:
        teacher = teacher_match.group(1)
        after_teacher = text[teacher_match.end() :]
        room_match = re.search(r"\b\d{2,3}\b", after_teacher)
        if room_match:
            classroom = room_match.group(0)

    subject = text
    if teacher:
        subject = subject.replace(teacher, "")
    if classroom:
        subject = subject.replace(classroom, "")
    subject = re.sub(r"\s+", " ", subject).strip()
    if subject and classroom:
        subject = re.sub(rf"\b{re.escape(classroom)}\b", "", subject).strip()

    return {
        "subject": subject or None,
        "teacher": normalize_teacher_name(teacher),
        "classroom": classroom,
        "explicit_date": explicit_date,
        "explicit_date_note": explicit_date_note,
    }


def parse_numeric_date(fragment: str, default_year: int | None = None) -> date | None:
    match = re.search(r"(\d{1,2})[./](\d{1,2})(?:[./](\d{2,4}))?", fragment)
    if not match:
        return None

    day_num = int(match.group(1))
    month_num = int(match.group(2))
    year_num = match.group(3)
    if year_num is None:
        if default_year is None:
            return None
        year = default_year
    else:
        year = int(year_num)
        if year < 100:
            year += 2000

    try:
        return date(year, month_num, day_num)
    except ValueError:
        return None


def parse_russian_date(fragment: str, default_year: int | None = None) -> date | None:
    numeric = parse_numeric_date(fragment, default_year=default_year)
    if numeric:
        return numeric

    lowered = fragment.lower()
    match = re.search(r"(\d{1,2})\s+([а-яё]+)(?:\s+(\d{4}))?", lowered)
    if not match:
        return None

    day_num = int(match.group(1))
    month_name = match.group(2)
    month_num = months_ru.get(month_name)
    if not month_num:
        return None

    year = int(match.group(3)) if match.group(3) else default_year
    if year is None:
        return None

    try:
        return date(year, month_num, day_num)
    except ValueError:
        return None


def extract_year_candidates(text: str, path: str) -> list[int]:
    years = {int(year) for year in re.findall(r"\b(20\d{2})\b", text)}
    years.update(int(year) for year in re.findall(r"\b(20\d{2})\b", path))
    return sorted(years)


def detect_cell_highlight(cell) -> bool:
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            if run.font.highlight_color == WD_COLOR_INDEX.YELLOW:
                return True

    tc_pr = cell._tc.tcPr
    if tc_pr is None:
        return False

    namespace = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    for shading in tc_pr.findall(f"{namespace}shd"):
        fill = (shading.get(f"{namespace}fill") or shading.get("fill") or "").lower()
        color = (shading.get(f"{namespace}color") or shading.get("color") or "").lower()
        if fill in YELLOW_FILL_VALUES or color in YELLOW_FILL_VALUES:
            return True
    return False


def extract_week_dates(doc: Document, text: str, default_year: int | None) -> dict[str, date | None]:
    week_dates = {day: None for day in days_ru}

    for table in doc.tables:
        if not table.rows:
            continue
        header = [cell.text.strip() for cell in table.rows[0].cells]
        for cell_text in header:
            lowered = cell_text.lower()
            for day_lower, day_name in days_ru_lower.items():
                if day_lower not in lowered:
                    continue
                parsed_date = parse_russian_date(cell_text, default_year)
                if parsed_date:
                    week_dates[day_name] = parsed_date

    if all(week_dates.values()):
        return week_dates

    start_date_match = re.search(
        r"Расписание\s+уроков.+?\sс\s+(\d{1,2}[./]\d{1,2}[./]\d{2,4})",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if start_date_match:
        start_date = parse_numeric_date(start_date_match.group(1), default_year)
        if start_date:
            for offset, day_name in enumerate(days_ru):
                week_dates[day_name] = start_date + timedelta(days=offset)
            return week_dates

    range_match = re.search(
        r"с\s+(\d{1,2}[./]\d{1,2}(?:[./]\d{2,4})?)\s+по\s+(\d{1,2}[./]\d{1,2}(?:[./]\d{2,4})?)",
        text,
        re.IGNORECASE,
    )
    if range_match:
        start_date = parse_numeric_date(range_match.group(1), default_year)
        end_date = parse_numeric_date(range_match.group(2), default_year)
        if start_date and end_date and start_date <= end_date:
            current = start_date
            for day_name in days_ru:
                if current > end_date:
                    break
                week_dates[day_name] = current
                current += timedelta(days=1)

    return week_dates


def extract_reschedule_rules(text: str, default_year: int | None) -> tuple[list[RescheduleRule], list[str]]:
    rules: list[RescheduleRule] = []
    warnings: list[str] = []
    normalized_text = re.sub(r"\s+", " ", text)
    sentences = re.split(r"(?<=[.!?])\s+", normalized_text)

    for sentence in sentences:
        lowered = sentence.lower()
        if "желт" not in lowered and "выделен" not in lowered:
            continue

        date_matches = re.findall(
            r"\d{1,2}[./]\d{1,2}(?:[./]\d{2,4})?|\d{1,2}\s+[а-яё]+(?:\s+\d{4})?",
            sentence,
            flags=re.IGNORECASE,
        )
        parsed_dates = [parse_russian_date(item, default_year) for item in date_matches]
        parsed_dates = [item for item in parsed_dates if item is not None]

        if "так как они стоят в расписании" in lowered:
            if parsed_dates:
                rules.append(
                    RescheduleRule(
                        source_date=parsed_dates[0],
                        mode="keep_displayed",
                        note=sentence.strip(),
                    )
                )
            continue

        if ("запиш" in lowered or "записыва" in lowered) and len(parsed_dates) >= 2:
            rules.append(
                RescheduleRule(
                    source_date=parsed_dates[0],
                    display_date=parsed_dates[1],
                    mode="source_date",
                    note=sentence.strip(),
                )
            )
            continue

        if "за" in lowered and parsed_dates and "желт" in lowered:
            warnings.append(
                "Не удалось однозначно понять правило переноса для желтых занятий: "
                f"{sentence.strip()}"
            )

    return rules, warnings


def build_document_context(file_path: str) -> tuple[Document, DocumentContext]:
    doc = Document(file_path)
    full_text = "\n".join(
        [paragraph.text for paragraph in doc.paragraphs]
        + [cell.text for table in doc.tables for row in table.rows for cell in row.cells]
    )
    year_candidates = extract_year_candidates(full_text, file_path)
    default_year = year_candidates[-1] if year_candidates else None
    week_dates = extract_week_dates(doc, full_text, default_year)
    rules, warnings = extract_reschedule_rules(full_text, default_year)
    context = DocumentContext(
        path=file_path,
        title=Path(file_path).name,
        text=full_text,
        week_dates=week_dates,
        reschedule_rules=rules,
        warnings=warnings,
    )
    return doc, context


def parse_schedule_table(table, group_name: str, schedules: dict[str, Any]) -> None:
    rows = table.rows
    if not rows:
        return

    header = [cell.text.strip() for cell in rows[0].cells]
    if len(header) < 2:
        return

    day_columns: dict[int, str] = {}
    for idx, cell_text in enumerate(header[1:], 1):
        lowered = cell_text.lower()
        for day_lower, day_name in days_ru_lower.items():
            if day_lower in lowered:
                day_columns[idx] = day_name
                break

    pairs_rows: defaultdict[str, list[list[Any]]] = defaultdict(list)
    current_lesson = None

    for row in rows[1:]:
        cells = row.cells
        texts = [cell.text.strip() for cell in cells]
        if not texts:
            continue

        first_cell = texts[0].strip()
        if re.match(r"^\d+$", first_cell):
            current_lesson = first_cell
        elif not current_lesson:
            continue

        pairs_rows[current_lesson].append(cells)

    for lesson_num, row_cells in pairs_rows.items():
        num_subrows = len(row_cells)
        day_entries: defaultdict[str, list[dict[str, Any]]] = defaultdict(list)

        for subrow_idx, cells in enumerate(row_cells):
            for idx, cell in enumerate(cells[1:], 1):
                if idx not in day_columns:
                    continue

                lesson_info = parse_lesson_info(cell.text)
                if not lesson_info:
                    continue

                day_name = day_columns[idx]
                signature = (
                    lesson_info.get("subject"),
                    lesson_info.get("teacher"),
                    lesson_info.get("classroom"),
                )
                duplicate = any(
                    entry["subrow_idx"] == subrow_idx and entry["signature"] == signature
                    for entry in day_entries[day_name]
                )
                if duplicate:
                    continue

                day_entries[day_name].append(
                    {
                        "subrow_idx": subrow_idx,
                        "signature": signature,
                        "info": {
                            **lesson_info,
                            "highlighted": detect_cell_highlight(cell),
                        },
                    }
                )

        for day_name, entries in day_entries.items():
            if lesson_num == "0":
                if entries:
                    schedules[group_name]["zero_lesson"][day_name] = entries[0]["info"]
                continue

            if num_subrows == 1:
                if len(entries) == 1:
                    schedules[group_name]["days"][day_name][lesson_num] = entries[0]["info"]
                else:
                    for index, entry in enumerate(entries, 1):
                        lesson_key = f"{lesson_num}.{index}"
                        schedules[group_name]["days"][day_name][lesson_key] = entry["info"]
                continue

            entries_by_subrow: defaultdict[int, list[dict[str, Any]]] = defaultdict(list)
            for entry in entries:
                entries_by_subrow[entry["subrow_idx"]].append(entry)

            signature_counts: defaultdict[tuple[Any, ...], int] = defaultdict(int)
            for entry in entries:
                signature_counts[entry["signature"]] += 1

            full_lesson_info = None
            for signature, count in signature_counts.items():
                if count == num_subrows:
                    full_lesson_info = next(
                        entry["info"] for entry in entries if entry["signature"] == signature
                    )
                    break

            if full_lesson_info:
                schedules[group_name]["days"][day_name][lesson_num] = full_lesson_info
                continue

            for sub_idx in range(num_subrows):
                row_entries = entries_by_subrow.get(sub_idx, [])
                if not row_entries:
                    continue

                base_key = f"{lesson_num}.{sub_idx + 1}"
                if len(row_entries) == 1:
                    schedules[group_name]["days"][day_name][base_key] = row_entries[0]["info"]
                    continue

                for subgroup_idx, entry in enumerate(row_entries, 1):
                    key = f"{base_key}.{subgroup_idx}"
                    schedules[group_name]["days"][day_name][key] = entry["info"]


def parse_schedule_from_docx(file_path: str) -> dict[str, Any]:
    doc, context = build_document_context(file_path)
    schedules: dict[str, Any] = {}
    current_group = None

    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue

        group_match = re.search(r"Расписание уроков\s+для\s+(.+?)\s+группы", text)
        if group_match:
            current_group = group_match.group(1).strip()
            schedules[current_group] = {
                "days": {day: {} for day in days_ru},
                "zero_lesson": {day: None for day in days_ru},
            }

    tables = []
    for table in doc.tables:
        table_text = "\n".join(cell.text for row in table.rows for cell in row.cells)
        if any(day in table_text for day in days_ru):
            tables.append(table)

    group_names = list(schedules.keys())
    for table_idx, table in enumerate(tables):
        if table_idx >= len(group_names):
            break
        parse_schedule_table(table, group_names[table_idx], schedules)

    return {
        "document": context,
        "groups": schedules,
    }


def get_lesson_duration(lesson_key: str) -> float:
    return 2.0 if re.fullmatch(r"\d+", lesson_key) else 1.0


def resolve_actual_date(
    displayed_date: date | None,
    explicit_date: date | None,
    explicit_date_note: str | None,
    highlighted: bool,
    rules: list[RescheduleRule],
) -> tuple[date | None, str | None]:
    if explicit_date:
        return explicit_date, explicit_date_note

    if not highlighted or not rules:
        return displayed_date, None

    for rule in rules:
        if rule.mode == "keep_displayed":
            return displayed_date, rule.note
        if rule.mode == "source_date":
            if rule.display_date and displayed_date and displayed_date != rule.display_date:
                continue
            return rule.source_date, rule.note

    return displayed_date, None


def flatten_schedule(parsed_schedule: dict[str, Any]) -> list[dict[str, Any]]:
    document: DocumentContext = parsed_schedule["document"]
    occurrences: list[dict[str, Any]] = []

    for group_name, schedule in parsed_schedule["groups"].items():
        zero_lesson = schedule["zero_lesson"]
        for day_name, lesson in zero_lesson.items():
            if not lesson:
                continue
            displayed_date = document.week_dates.get(day_name)
            actual_date, note = resolve_actual_date(
                displayed_date,
                lesson.get("explicit_date"),
                lesson.get("explicit_date_note"),
                bool(lesson.get("highlighted")),
                document.reschedule_rules,
            )
            occurrences.append(
                build_occurrence(
                    document=document,
                    group_name=group_name,
                    day_name=day_name,
                    lesson_key="0",
                    lesson=lesson,
                    displayed_date=displayed_date,
                    actual_date=actual_date,
                    reschedule_note=note,
                )
            )

        for day_name, lessons in schedule["days"].items():
            for lesson_key, lesson in sorted(lessons.items(), key=lesson_sort_key):
                displayed_date = document.week_dates.get(day_name)
                actual_date, note = resolve_actual_date(
                    displayed_date,
                    lesson.get("explicit_date"),
                    lesson.get("explicit_date_note"),
                    bool(lesson.get("highlighted")),
                    document.reschedule_rules,
                )
                occurrences.append(
                    build_occurrence(
                        document=document,
                        group_name=group_name,
                        day_name=day_name,
                        lesson_key=lesson_key,
                        lesson=lesson,
                        displayed_date=displayed_date,
                        actual_date=actual_date,
                        reschedule_note=note,
                    )
                )

    return occurrences


def build_occurrence(
    document: DocumentContext,
    group_name: str,
    day_name: str,
    lesson_key: str,
    lesson: dict[str, Any],
    displayed_date: date | None,
    actual_date: date | None,
    reschedule_note: str | None,
) -> dict[str, Any]:
    return {
        "file": document.title,
        "file_path": document.path,
        "group": group_name,
        "day": day_name,
        "lesson_key": lesson_key,
        "subject": lesson.get("subject"),
        "teacher": normalize_teacher_name(lesson.get("teacher")),
        "classroom": lesson.get("classroom"),
        "highlighted": bool(lesson.get("highlighted")),
        "displayed_date": displayed_date,
        "actual_date": actual_date,
        "hours": get_lesson_duration(lesson_key),
        "reschedule_note": reschedule_note,
    }


def lesson_sort_key(item: tuple[str, Any]) -> tuple[int, ...]:
    key = item[0]
    return tuple(int(part) for part in key.split("."))


def parse_documents(file_paths: list[str]) -> dict[str, Any]:
    parsed_documents = []
    all_occurrences = []
    warnings: list[str] = []

    for file_path in file_paths:
        parsed_document = parse_schedule_from_docx(file_path)
        parsed_documents.append(parsed_document)
        all_occurrences.extend(flatten_schedule(parsed_document))
        warnings.extend(parsed_document["document"].warnings)

        missing_dates = [
            day_name
            for day_name, day_date in parsed_document["document"].week_dates.items()
            if day_date is None
        ]
        if missing_dates:
            warnings.append(
                f"{Path(file_path).name}: не удалось определить даты для дней: "
                + ", ".join(missing_dates)
            )

    warnings.extend(find_missing_weeks(parsed_documents))

    return {
        "documents": parsed_documents,
        "occurrences": all_occurrences,
        "warnings": warnings,
    }


def find_missing_weeks(parsed_documents: list[dict[str, Any]]) -> list[str]:
    """Находит пропущенные недели между самой ранней и самой поздней.

    Неделя определяется по дате понедельника из каждого документа.
    """
    week_mondays: dict[date, str] = {}
    for parsed_document in parsed_documents:
        document: DocumentContext = parsed_document["document"]
        monday = document_week_monday(document.week_dates)
        if monday is None:
            continue
        week_mondays.setdefault(monday, document.title)

    return missing_weeks_from_mondays(week_mondays)


def document_week_monday(week_dates: dict[str, date | None]) -> date | None:
    monday = next(
        (week_dates.get(day) for day in days_ru if week_dates.get(day)),
        None,
    )
    if monday is None:
        return None
    return monday - timedelta(days=monday.weekday())


def missing_weeks_from_mondays(week_mondays: dict[date, str]) -> list[str]:
    if len(week_mondays) < 2:
        return []

    first_monday = min(week_mondays)
    last_monday = max(week_mondays)

    warnings: list[str] = []
    current = first_monday
    while current <= last_monday:
        if current not in week_mondays:
            week_end = current + timedelta(days=len(days_ru) - 1)
            warnings.append(
                "Не хватает расписания за неделю "
                f"{format_date(current)} – {format_date(week_end)} "
                f"(нет файла с датой {format_date(current)})."
            )
        current += timedelta(days=7)

    return warnings


def check_missing_weeks(file_paths: list[str]) -> list[str]:
    """Быстрая проверка пропущенных недель без полного разбора занятий."""
    week_mondays: dict[date, str] = {}
    for file_path in file_paths:
        _, context = build_document_context(file_path)
        monday = document_week_monday(context.week_dates)
        if monday is None:
            continue
        week_mondays.setdefault(monday, context.title)

    return missing_weeks_from_mondays(week_mondays)



def resolve_extras_sources(extras_path: str) -> list[Path]:
    """Возвращает CSV-файлы ручных корректировок.

    Основной режим: пользователь выбирает папку extras, и программа читает
    все CSV-файлы внутри нее. Имя каждого файла используется как ФИО
    преподавателя, если колонка teacher в строке не заполнена.

    Для совместимости старый одиночный extras.csv тоже можно прочитать,
    если явно передать путь к этому файлу.
    """
    path = Path(extras_path or "extras").expanduser().resolve()

    if path.exists() and path.is_dir():
        return sorted(
            item for item in path.glob("*.csv")
            if item.is_file() and not item.name.startswith("~$")
        )

    if path.exists() and path.is_file():
        return [path]

    # Если выбран новый путь по умолчанию "extras", но папка еще не создана,
    # старый extras.csv читаем как временный fallback.
    if path.name == "extras":
        legacy_path = path.with_suffix(".csv")
        if legacy_path.exists() and legacy_path.is_file():
            return [legacy_path]

    return []


def load_manual_occurrences(extras_path: str) -> tuple[list[dict[str, Any]], list[str]]:
    sources = resolve_extras_sources(extras_path)
    if not sources:
        return [], []

    manual_entries: list[dict[str, Any]] = []
    warnings: list[str] = []

    for source_path in sources:
        file_entries, file_warnings = load_manual_occurrences_file(source_path)
        manual_entries.extend(file_entries)
        warnings.extend(file_warnings)

    return manual_entries, warnings


def load_manual_occurrences_file(path: Path) -> tuple[list[dict[str, Any]], list[str]]:
    manual_entries: list[dict[str, Any]] = []
    warnings: list[str] = []
    default_teacher = normalize_teacher_name(path.stem)

    with path.open("r", encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file, delimiter=";")
        required_columns = {"date"}
        if reader.fieldnames is None:
            return [], [f"{path.name}: пустой CSV с доп. занятиями."]

        # В папке extras преподаватель берется из имени файла.
        # В старом общем файле, если имя файла не является ФИО, колонка teacher обязательна.
        if not default_teacher:
            required_columns.add("teacher")

        missing_columns = required_columns - set(reader.fieldnames)
        if missing_columns:
            return [], [
                f"{path.name}: не хватает колонок: {', '.join(sorted(missing_columns))}"
            ]

        for row_index, row in enumerate(reader, start=2):
            raw_date = (row.get("date") or "").strip()
            actual_date = parse_numeric_date(raw_date)
            if not actual_date:
                warnings.append(
                    f"{path.name}:{row_index}: не удалось разобрать дату '{raw_date}'."
                )
                continue

            teacher_raw = (row.get("teacher") or "").strip()
            teacher = normalize_teacher_name(teacher_raw) or default_teacher
            if not teacher:
                warnings.append(
                    f"{path.name}:{row_index}: не удалось разобрать преподавателя. "
                    "Заполните колонку teacher или назовите файл как 'Фамилия И.О..csv'."
                )
                continue

            action = (row.get("action") or "add").strip().lower()
            if action not in {"add", "remove"}:
                warnings.append(
                    f"{path.name}:{row_index}: неизвестное action '{action}'. Используйте add или remove."
                )
                continue

            lesson_key = (row.get("lesson_key") or "").strip()
            subject = (row.get("subject") or "").strip()
            group_name = (row.get("group") or "").strip()
            classroom = (row.get("classroom") or "").strip() or None
            note = (row.get("note") or "").strip()

            if action == "remove":
                manual_entries.append(
                    {
                        "action": "remove",
                        "file": path.name,
                        "file_path": str(path),
                        "group": group_name or None,
                        "day": weekday_ru.get(actual_date.weekday(), ""),
                        "lesson_key": lesson_key or None,
                        "subject": subject or None,
                        "teacher": teacher,
                        "classroom": classroom,
                        "highlighted": False,
                        "displayed_date": actual_date,
                        "actual_date": actual_date,
                        "hours": 0.0,
                        "reschedule_note": note or "Удалено вручную",
                    }
                )
                continue

            if not lesson_key:
                warnings.append(f"{path.name}:{row_index}: пустое значение lesson_key.")
                continue

            if not subject:
                warnings.append(f"{path.name}:{row_index}: пустое значение subject.")
                continue

            hours_raw = (row.get("hours") or "").strip()
            if hours_raw:
                try:
                    hours = float(hours_raw.replace(",", "."))
                except ValueError:
                    warnings.append(
                        f"{path.name}:{row_index}: не удалось разобрать часы '{hours_raw}'."
                    )
                    continue
            else:
                hours = get_lesson_duration(lesson_key)

            manual_entries.append(
                {
                    "action": "add",
                    "file": path.name,
                    "file_path": str(path),
                    "group": group_name,
                    "day": weekday_ru.get(actual_date.weekday(), ""),
                    "lesson_key": lesson_key,
                    "subject": subject,
                    "teacher": teacher,
                    "classroom": classroom,
                    "highlighted": False,
                    "displayed_date": actual_date,
                    "actual_date": actual_date,
                    "hours": hours,
                    "reschedule_note": note or "Добавлено вручную",
                }
            )

    return manual_entries, warnings

def summarize_hours(
    occurrences: list[dict[str, Any]],
    teacher_name: str | None = None,
) -> dict[str, Any]:
    normalized_teacher = normalize_teacher_name(teacher_name) if teacher_name else None
    if normalized_teacher:
        filtered = [
            occurrence
            for occurrence in occurrences
            if occurrence.get("teacher") == normalized_teacher
        ]
    else:
        filtered = [occurrence for occurrence in occurrences if occurrence.get("teacher")]

    teacher_totals: defaultdict[str, float] = defaultdict(float)
    teacher_lessons: defaultdict[str, list[dict[str, Any]]] = defaultdict(list)
    unique_slots: set[tuple[Any, ...]] = set()

    for occurrence in filtered:
        teacher = occurrence["teacher"]
        actual_date = occurrence.get("actual_date")
        slot_identity = (
            teacher,
            actual_date,
            occurrence["group"],
            occurrence["lesson_key"],
            occurrence["subject"],
            occurrence["file"],
        )
        if slot_identity in unique_slots:
            continue
        unique_slots.add(slot_identity)

        teacher_totals[teacher] += occurrence["hours"]
        teacher_lessons[teacher].append(occurrence)

    result_totals = dict(sorted(teacher_totals.items(), key=lambda item: (-item[1], item[0])))
    result_lessons = {
        teacher: sorted(lessons, key=occurrence_sort_key)
        for teacher, lessons in teacher_lessons.items()
    }
    return {
        "teacher": normalized_teacher,
        "totals": result_totals,
        "lessons": result_lessons,
    }


def occurrence_sort_key(occurrence: dict[str, Any]) -> tuple[Any, ...]:
    actual_date = occurrence.get("actual_date") or date.max
    return (
        actual_date,
        days_ru.index(occurrence["day"]) if occurrence["day"] in days_ru else 99,
        lesson_sort_key((occurrence["lesson_key"], None)),
        occurrence["group"],
    )


def format_date(value: date | None) -> str:
    return value.strftime("%d.%m.%Y") if value else "?"
