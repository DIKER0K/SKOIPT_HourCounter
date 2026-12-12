from __future__ import annotations

import csv
import json
import threading
from pathlib import Path
import tkinter as tk
import tkinter.filedialog as fd
import tkinter.messagebox as mb
import tkinter.simpledialog as sd
from tkinter import ttk

import customtkinter as ctk

from reporting import build_report, list_teachers
from schedule_parser import check_missing_weeks, normalize_teacher_name


ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


EXTRAS_COLUMNS = [
    "action",
    "date",
    "teacher",
    "group",
    "lesson_key",
    "subject",
    "hours",
    "classroom",
    "note",
]

EXTRAS_TABLE_COLUMNS = [
    "action",
    "date",
    "group",
    "lesson_key",
    "subject",
    "hours",
    "classroom",
    "note",
]

EXTRAS_HEADERS = {
    "action": "Действие",
    "date": "Дата",
    "group": "Группа",
    "lesson_key": "Пара",
    "subject": "Предмет",
    "hours": "Часы",
    "classroom": "Кабинет",
    "note": "Примечание",
}

TEACHERS_CACHE_PATH = Path("teachers_cache.json")


class ExtrasEditorWindow(ctk.CTkToplevel):
    """Редактор extras в виде таблицы, а не набора отдельных полей."""

    def __init__(self, master: "HourCounterApp", extras_path: str, teacher: str) -> None:
        super().__init__(master)
        self.master_app = master
        self.title("Настройка ручных корректировок")
        self.geometry("1280x1480")
        self.minsize(1050, 1250)
        self.transient(master)
        self.grab_set()

        self.extras_path = Path(extras_path or "extras").expanduser()
        self._editor: tk.Widget | None = None
        self._editing_item: str | None = None
        self._editing_column: str | None = None

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self._build_header(teacher)
        self._build_toolbar()
        self._build_table()
        self._build_hints()
        self.load_rows()

    def _build_header(self, teacher: str) -> None:
        header = ctk.CTkFrame(self, corner_radius=16)
        header.grid(row=0, column=0, padx=16, pady=(16, 10), sticky="ew")
        header.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(header, text="Преподаватель").grid(row=0, column=0, padx=(14, 8), pady=12, sticky="w")
        self.teacher_combobox = ctk.CTkComboBox(header, values=self.master_app.cached_teachers)
        self.teacher_combobox.grid(row=0, column=1, padx=(0, 12), pady=12, sticky="ew")
        self.teacher_combobox.set(normalize_teacher_name(teacher) or teacher)

        ctk.CTkLabel(header, text="Папка extras").grid(row=1, column=0, padx=(14, 8), pady=(0, 12), sticky="w")
        self.folder_entry = ctk.CTkEntry(header)
        self.folder_entry.grid(row=1, column=1, padx=(0, 8), pady=(0, 12), sticky="ew")
        self.folder_entry.insert(0, str(self._folder_path()))
        ctk.CTkButton(header, text="...", width=42, command=self.choose_folder).grid(row=1, column=2, padx=(0, 14), pady=(0, 12))

    def _build_toolbar(self) -> None:
        toolbar = ctk.CTkFrame(self, fg_color="transparent")
        toolbar.grid(row=1, column=0, padx=16, pady=(0, 8), sticky="ew")
        toolbar.grid_columnconfigure(10, weight=1)

        ctk.CTkButton(toolbar, text="Загрузить", command=self.load_rows).grid(row=0, column=0, padx=(0, 8))
        ctk.CTkButton(toolbar, text="Добавить строку", command=self.add_empty_row).grid(row=0, column=1, padx=(0, 8))
        ctk.CTkButton(toolbar, text="Дублировать", command=self.duplicate_selected_row).grid(row=0, column=2, padx=(0, 8))
        ctk.CTkButton(toolbar, text="Удалить строку", command=self.delete_selected_rows).grid(row=0, column=3, padx=(0, 8))
        ctk.CTkButton(toolbar, text="Сохранить", command=self.save_rows).grid(row=0, column=4, padx=(0, 8))
        ctk.CTkLabel(toolbar, text="Двойной клик по ячейке — редактировать").grid(row=0, column=10, sticky="e")

    def _build_table(self) -> None:
        table_frame = ctk.CTkFrame(self, corner_radius=16)
        table_frame.grid(row=2, column=0, padx=16, pady=(0, 10), sticky="nsew")
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_rowconfigure(0, weight=1)

        style = ttk.Style(self)
        style.theme_use("default")
        style.configure("Treeview", rowheight=30, font=("Segoe UI", 11))
        style.configure("Treeview.Heading", font=("Segoe UI", 11, "bold"))

        self.table = ttk.Treeview(
            table_frame,
            columns=EXTRAS_TABLE_COLUMNS,
            show="headings",
            selectmode="extended",
        )
        widths = {
            "action": 120,
            "date": 130,
            "group": 150,
            "lesson_key": 95,
            "subject": 270,
            "hours": 90,
            "classroom": 105,
            "note": 330,
        }
        for column in EXTRAS_TABLE_COLUMNS:
            self.table.heading(column, text=EXTRAS_HEADERS[column])
            self.table.column(column, width=widths[column], minwidth=70, stretch=column in {"subject", "note"})

        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.table.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.table.xview)
        self.table.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.table.grid(row=0, column=0, sticky="nsew", padx=(12, 0), pady=(12, 0))
        y_scroll.grid(row=0, column=1, sticky="ns", pady=(12, 0), padx=(0, 12))
        x_scroll.grid(row=1, column=0, sticky="ew", padx=(12, 0), pady=(0, 12))

        self.table.bind("<Double-1>", self.start_cell_edit)
        self.table.bind("<Return>", self.start_cell_edit)
        self.table.bind("<Delete>", lambda _event: self.delete_selected_rows())

    def _build_hints(self) -> None:
        hints = ctk.CTkFrame(self, corner_radius=16)
        hints.grid(row=3, column=0, padx=16, pady=(0, 16), sticky="ew")
        hints.grid_columnconfigure((0, 1, 2, 3), weight=1)

        ctk.CTkLabel(hints, text="Подсказки", font=ctk.CTkFont(size=15, weight="bold")).grid(
            row=0, column=0, padx=14, pady=(10, 2), sticky="w"
        )
        hint_texts = [
            "Действие: add добавляет занятие, remove удаляет найденное занятие из расписания.",
            "Дата: пишите в формате 12.02.2026.",
            "Пара: 1 = 2 часа, 1.1 или 1.2 = 1 час. Поле Часы можно оставить пустым.",
            "Для remove достаточно даты и преподавателя; группа, пара и предмет уточняют, что именно удалить.",
        ]
        for index, text in enumerate(hint_texts):
            ctk.CTkLabel(hints, text=text, wraplength=300, justify="left").grid(
                row=1, column=index, padx=14, pady=(0, 12), sticky="nw"
            )

    def _folder_path(self) -> Path:
        path = self.extras_path
        if path.suffix.lower() == ".csv":
            return path.parent / "extras"
        return path

    def _teacher_name(self) -> str | None:
        return normalize_teacher_name(self.teacher_combobox.get().strip())

    def _file_path(self) -> Path | None:
        teacher = self._teacher_name()
        if not teacher:
            return None
        return Path(self.folder_entry.get().strip() or "extras").expanduser().resolve() / f"{teacher}.csv"

    def choose_folder(self) -> None:
        selected = fd.askdirectory(title="Выберите папку extras")
        if selected:
            self.folder_entry.delete(0, "end")
            self.folder_entry.insert(0, selected)

    def add_empty_row(self) -> None:
        self.add_row({"action": "add"})

    def add_row(self, data: dict[str, str]) -> None:
        values = [
            data.get("action") or "add",
            data.get("date") or "",
            data.get("group") or "",
            data.get("lesson_key") or "",
            data.get("subject") or "",
            data.get("hours") or "",
            data.get("classroom") or "",
            data.get("note") or "",
        ]
        self.table.insert("", "end", values=values)

    def clear_rows(self) -> None:
        for item in self.table.get_children():
            self.table.delete(item)

    def load_rows(self) -> None:
        self.finish_cell_edit(save=True)
        self.clear_rows()
        path = self._file_path()
        if path is None:
            mb.showwarning("ФИО не распознано", "Введите преподавателя в формате 'Фамилия И.О.'.")
            return
        if not path.exists():
            self.add_empty_row()
            return
        with path.open("r", encoding="utf-8-sig", newline="") as file:
            reader = csv.DictReader(file, delimiter=";")
            for row in reader:
                self.add_row(row)
        if not self.table.get_children():
            self.add_empty_row()

    def duplicate_selected_row(self) -> None:
        selected = self.table.selection()
        if not selected:
            return
        values = self.table.item(selected[0], "values")
        self.table.insert("", "end", values=values)

    def delete_selected_rows(self) -> None:
        selected = self.table.selection()
        if not selected:
            return
        for item in selected:
            self.table.delete(item)
        if not self.table.get_children():
            self.add_empty_row()

    def start_cell_edit(self, event: tk.Event | None = None) -> None:
        if self._editor is not None:
            self.finish_cell_edit(save=True)

        if event is not None and hasattr(event, "x"):
            item = self.table.identify_row(event.y)
            column_id = self.table.identify_column(event.x)
        else:
            selected = self.table.selection()
            item = selected[0] if selected else ""
            column_id = "#1"

        if not item or not column_id:
            return

        column_index = int(column_id.replace("#", "")) - 1
        if column_index < 0 or column_index >= len(EXTRAS_TABLE_COLUMNS):
            return

        column_name = EXTRAS_TABLE_COLUMNS[column_index]
        bbox = self.table.bbox(item, column_id)
        if not bbox:
            return

        x, y, width, height = bbox
        current_values = list(self.table.item(item, "values"))
        current_value = current_values[column_index] if column_index < len(current_values) else ""

        self._editing_item = item
        self._editing_column = column_name

        if column_name == "action":
            editor = ttk.Combobox(self.table, values=["add", "remove"], state="readonly")
            editor.set(current_value or "add")
            editor.bind("<<ComboboxSelected>>", lambda _event: self.finish_cell_edit(save=True))
        else:
            editor = ttk.Entry(self.table)
            editor.insert(0, current_value)
            editor.selection_range(0, "end")

        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()
        editor.bind("<Return>", lambda _event: self.finish_cell_edit(save=True))
        editor.bind("<Escape>", lambda _event: self.finish_cell_edit(save=False))
        editor.bind("<FocusOut>", lambda _event: self.finish_cell_edit(save=True))
        self._editor = editor

    def finish_cell_edit(self, save: bool) -> None:
        editor = self._editor
        item = self._editing_item
        column_name = self._editing_column
        if editor is None or item is None or column_name is None:
            return

        if save and item in self.table.get_children():
            values = list(self.table.item(item, "values"))
            column_index = EXTRAS_TABLE_COLUMNS.index(column_name)
            while len(values) < len(EXTRAS_TABLE_COLUMNS):
                values.append("")
            values[column_index] = editor.get().strip()
            self.table.item(item, values=values)

        editor.destroy()
        self._editor = None
        self._editing_item = None
        self._editing_column = None

    def save_rows(self) -> None:
        self.finish_cell_edit(save=True)
        teacher = self._teacher_name()
        path = self._file_path()
        if not teacher or path is None:
            mb.showwarning("ФИО не распознано", "Введите преподавателя в формате 'Фамилия И.О.'.")
            return

        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("w", encoding="utf-8-sig", newline="") as file:
            writer = csv.DictWriter(file, fieldnames=EXTRAS_COLUMNS, delimiter=";")
            writer.writeheader()
            for item in self.table.get_children():
                row_values = list(self.table.item(item, "values"))
                while len(row_values) < len(EXTRAS_TABLE_COLUMNS):
                    row_values.append("")
                values = dict(zip(EXTRAS_TABLE_COLUMNS, row_values))
                values["action"] = (values.get("action") or "add").strip() or "add"
                values["teacher"] = teacher
                if any((values.get(column) or "").strip() for column in EXTRAS_COLUMNS if column != "teacher"):
                    writer.writerow({column: values.get(column, "") for column in EXTRAS_COLUMNS})

        self.master_app.add_cached_teacher(teacher)
        mb.showinfo("Сохранено", f"Файл ручных корректировок сохранен:\n{path}")


class HourCounterApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()
        self.title("HourCounter")
        self.geometry("1120x760")
        self.minsize(980, 700)

        self.selected_files: list[str] = []
        self.last_csv_path: Path | None = None
        self.cached_teachers: list[str] = self.load_cached_teachers()

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_header()
        self._build_content()
        self._autofill_defaults()

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, corner_radius=18)
        header.grid(row=0, column=0, padx=20, pady=(20, 12), sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        title = ctk.CTkLabel(header, text="HourCounter", font=ctk.CTkFont(size=28, weight="bold"))
        title.grid(row=0, column=0, padx=20, pady=(16, 4), sticky="w")

        subtitle = ctk.CTkLabel(
            header,
            text="Подсчет часов по преподавательским расписаниям и ручным корректировкам.",
            font=ctk.CTkFont(size=14),
        )
        subtitle.grid(row=1, column=0, padx=20, pady=(0, 16), sticky="w")

    def _build_content(self) -> None:
        content = ctk.CTkFrame(self, fg_color="transparent")
        content.grid(row=1, column=0, padx=20, pady=(0, 20), sticky="nsew")
        content.grid_columnconfigure(0, weight=0)
        content.grid_columnconfigure(1, weight=1)
        content.grid_rowconfigure(0, weight=1)

        sidebar = ctk.CTkFrame(content, corner_radius=18, width=340)
        sidebar.grid(row=0, column=0, padx=(0, 12), sticky="ns")
        sidebar.grid_propagate(False)
        sidebar.grid_columnconfigure(0, weight=1)

        result_panel = ctk.CTkFrame(content, corner_radius=18)
        result_panel.grid(row=0, column=1, sticky="nsew")
        result_panel.grid_columnconfigure(0, weight=1)
        result_panel.grid_rowconfigure(1, weight=1)

        self._build_sidebar(sidebar)
        self._build_result_panel(result_panel)

    def _build_sidebar(self, parent: ctk.CTkFrame) -> None:
        row = 0
        ctk.CTkLabel(parent, text="Источники", font=ctk.CTkFont(size=18, weight="bold")).grid(row=row, column=0, padx=16, pady=(16, 8), sticky="w")
        row += 1

        self.folder_entry = ctk.CTkEntry(parent, placeholder_text="Папка с расписаниями")
        self.folder_entry.grid(row=row, column=0, padx=16, pady=(0, 8), sticky="ew")
        row += 1

        folder_buttons = ctk.CTkFrame(parent, fg_color="transparent")
        folder_buttons.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="ew")
        folder_buttons.grid_columnconfigure((0, 1), weight=1)
        ctk.CTkButton(folder_buttons, text="Выбрать папку", command=self.choose_folder).grid(row=0, column=0, padx=(0, 6), sticky="ew")
        ctk.CTkButton(folder_buttons, text="Сканировать", command=self.scan_folder).grid(row=0, column=1, padx=(6, 0), sticky="ew")
        row += 1

        ctk.CTkButton(parent, text="Добавить файлы", command=self.choose_files).grid(row=row, column=0, padx=16, pady=(0, 8), sticky="ew")
        row += 1

        ctk.CTkLabel(parent, text="Выбранные DOCX").grid(row=row, column=0, padx=16, pady=(0, 6), sticky="w")
        row += 1
        self.files_box = ctk.CTkTextbox(parent, height=150, wrap="none")
        self.files_box.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="ew")
        self.files_box.configure(state="disabled")
        row += 1

        ctk.CTkLabel(parent, text="Папка ручных корректировок extras").grid(row=row, column=0, padx=16, pady=(0, 6), sticky="w")
        row += 1
        extras_frame = ctk.CTkFrame(parent, fg_color="transparent")
        extras_frame.grid(row=row, column=0, padx=16, pady=(0, 8), sticky="ew")
        extras_frame.grid_columnconfigure(0, weight=1)
        self.extras_entry = ctk.CTkEntry(extras_frame, placeholder_text="Папка extras")
        self.extras_entry.grid(row=0, column=0, padx=(0, 8), sticky="ew")
        ctk.CTkButton(extras_frame, text="...", width=42, command=self.choose_extras).grid(row=0, column=1)
        row += 1
        ctk.CTkButton(parent, text="Настроить extras", command=self.open_extras_editor).grid(row=row, column=0, padx=16, pady=(0, 12), sticky="ew")
        row += 1

        ctk.CTkLabel(parent, text="Преподаватель").grid(row=row, column=0, padx=16, pady=(0, 6), sticky="w")
        row += 1
        self.teacher_combobox = ctk.CTkComboBox(parent, values=self.cached_teachers, variable=ctk.StringVar(value=""))
        self.teacher_combobox.grid(row=row, column=0, padx=16, pady=(0, 8), sticky="ew")
        if self.cached_teachers:
            self.teacher_combobox.set(self.cached_teachers[0])
        row += 1

        teachers_buttons = ctk.CTkFrame(parent, fg_color="transparent")
        teachers_buttons.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="ew")
        teachers_buttons.grid_columnconfigure((0, 1), weight=1)
        ctk.CTkButton(teachers_buttons, text="Обновить список", command=self.load_teachers).grid(row=0, column=0, padx=(0, 6), sticky="ew")
        ctk.CTkButton(teachers_buttons, text="Все преподаватели", command=self.clear_teacher).grid(row=0, column=1, padx=(6, 0), sticky="ew")
        row += 1

        self.run_button = ctk.CTkButton(parent, text="Посчитать часы", height=42, command=self.run_report)
        self.run_button.grid(row=row, column=0, padx=16, pady=(6, 16), sticky="ew")

    def _build_result_panel(self, parent: ctk.CTkFrame) -> None:
        top = ctk.CTkFrame(parent, fg_color="transparent")
        top.grid(row=0, column=0, padx=16, pady=(16, 8), sticky="ew")
        top.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(top, text="Результат", font=ctk.CTkFont(size=18, weight="bold")).grid(row=0, column=0, sticky="w")
        self.status_label = ctk.CTkLabel(top, text="Выберите файлы или папку с расписаниями.")
        self.status_label.grid(row=1, column=0, pady=(6, 0), sticky="w")

        self.result_box = ctk.CTkTextbox(parent, wrap="word")
        self.result_box.grid(row=1, column=0, padx=16, pady=(0, 16), sticky="nsew")
        self.result_box.insert("1.0", "Здесь появится отчет.\n")
        self.result_box.configure(state="disabled")

    def load_cached_teachers(self) -> list[str]:
        if not TEACHERS_CACHE_PATH.exists():
            return []
        try:
            data = json.loads(TEACHERS_CACHE_PATH.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return []
        teachers = data.get("teachers", []) if isinstance(data, dict) else []
        return sorted({teacher for teacher in teachers if normalize_teacher_name(teacher)})

    def save_cached_teachers(self) -> None:
        TEACHERS_CACHE_PATH.write_text(
            json.dumps({"teachers": self.cached_teachers}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def add_cached_teacher(self, teacher: str) -> None:
        normalized = normalize_teacher_name(teacher)
        if not normalized:
            return
        if normalized not in self.cached_teachers:
            self.cached_teachers.append(normalized)
            self.cached_teachers.sort()
            self.save_cached_teachers()
        self.teacher_combobox.configure(values=self.cached_teachers)

    def set_cached_teachers(self, teachers: list[str]) -> None:
        normalized_teachers = sorted({teacher for teacher in (normalize_teacher_name(item) for item in teachers) if teacher})
        if not normalized_teachers:
            return
        self.cached_teachers = normalized_teachers
        self.teacher_combobox.configure(values=self.cached_teachers)
        self.save_cached_teachers()

    def _autofill_defaults(self) -> None:
        schedules_dir = Path.cwd() / "Расписания"
        if schedules_dir.exists():
            self.folder_entry.insert(0, str(schedules_dir))
            self.scan_folder(load_teachers_after_scan=False)

        extras_dir = Path.cwd() / "extras"
        if extras_dir.exists():
            self.extras_entry.insert(0, str(extras_dir))
        else:
            self.extras_entry.insert(0, "extras")

    def choose_folder(self) -> None:
        selected = fd.askdirectory(title="Выберите папку с расписаниями")
        if selected:
            self.folder_entry.delete(0, "end")
            self.folder_entry.insert(0, selected)
            self.scan_folder(load_teachers_after_scan=False)

    def scan_folder(self, load_teachers_after_scan: bool = False) -> None:
        folder = Path(self.folder_entry.get().strip()).expanduser()
        if not folder.exists() or not folder.is_dir():
            mb.showwarning("Папка не найдена", "Укажите существующую папку с файлами DOCX.")
            return
        files = sorted(str(path.resolve()) for path in folder.glob("*.docx"))
        self.set_files(files)
        if load_teachers_after_scan:
            self.load_teachers()

    def choose_files(self) -> None:
        selected = fd.askopenfilenames(title="Выберите файлы расписания", filetypes=[("DOCX files", "*.docx")])
        if selected:
            self.set_files([str(Path(item).resolve()) for item in selected])

    def choose_extras(self) -> None:
        selected = fd.askdirectory(title="Выберите папку extras")
        if selected:
            self.extras_entry.delete(0, "end")
            self.extras_entry.insert(0, str(Path(selected).resolve()))

    def open_extras_editor(self) -> None:
        teacher = self._get_teacher()
        if not teacher:
            teacher = sd.askstring("Преподаватель", "Введите ФИО в формате 'Фамилия И.О.':")
        if not teacher:
            return
        ExtrasEditorWindow(self, self._get_extras_path(), teacher)

    def set_files(self, files: list[str]) -> None:
        self.selected_files = files
        self.files_box.configure(state="normal")
        self.files_box.delete("1.0", "end")
        self.files_box.insert("1.0", "\n".join(files) if files else "Файлы не выбраны.")
        self.files_box.configure(state="disabled")
        self.check_weeks()

    def check_weeks(self) -> None:
        if not self.selected_files:
            self._set_result_text("Здесь появится отчет.\n")
            return
        self.status_label.configure(text="Проверяю недели...")
        files = list(self.selected_files)

        def worker() -> None:
            try:
                missing = check_missing_weeks(files)
            except Exception as exc:
                self.after(0, lambda: self._handle_error(exc))
                return
            self.after(0, lambda: self._finish_check_weeks(missing))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_check_weeks(self, missing: list[str]) -> None:
        if missing:
            lines = ["Пропущены недели:"]
            lines.extend(f"- {warning}" for warning in missing)
            lines.append("")
            lines.append("Нажмите «Посчитать часы» — расчет будет выполнен по имеющимся файлам.")
            self._set_result_text("\n".join(lines) + "\n")
            self.status_label.configure(text=f"Пропущено недель: {len(missing)}")
        else:
            self._set_result_text("Все недели на месте. Нажмите «Посчитать часы».\n")
            self.status_label.configure(text="Все недели на месте.")

    def clear_teacher(self) -> None:
        self.teacher_combobox.set("")

    def load_teachers(self) -> None:
        if not self.selected_files:
            mb.showwarning("Нет файлов", "Сначала выберите хотя бы один файл расписания.")
            return
        self._set_busy(True, "Загружаю список преподавателей...")

        def worker() -> None:
            try:
                teachers = list_teachers(self.selected_files, self._get_extras_path())
                self.after(0, lambda: self._finish_load_teachers(teachers))
            except Exception as exc:
                self.after(0, lambda: self._handle_error(exc))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_load_teachers(self, teachers: list[str]) -> None:
        if teachers:
            self.set_cached_teachers(teachers)
            self.teacher_combobox.set(self.cached_teachers[0])
            self.status_label.configure(text=f"Загружено и сохранено преподавателей: {len(self.cached_teachers)}")
        else:
            self.status_label.configure(text="Преподаватели не найдены. Старый сохраненный список оставлен без изменений.")
        self._set_busy(False)

    def run_report(self) -> None:
        if not self.selected_files:
            mb.showwarning("Нет файлов", "Сначала выберите файлы расписания.")
            return
        self._set_busy(True, "Считаю часы...")

        def worker() -> None:
            try:
                result = build_report(
                    file_paths=self.selected_files,
                    teacher=self._get_teacher(),
                    extras_path=self._get_extras_path(),
                )
                self.after(0, lambda: self._finish_report(result))
            except Exception as exc:
                self.after(0, lambda: self._handle_error(exc))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_report(self, result: dict) -> None:
        self.last_csv_path = result.get("xlsx_path")
        lines = []
        if result["warnings"]:
            lines.append("Предупреждения:")
            lines.extend(f"- {warning}" for warning in result["warnings"])
            lines.append("")
        lines.append(result["text"])
        if result.get("xlsx_path"):
            lines.append("")
            lines.append(f"XLSX: {result['xlsx_path']}")
        generated_files = result.get("generated_files") or []
        if not self._get_teacher() and generated_files:
            lines.append(f"Сгенерировано файлов: {len(generated_files)}")
            lines.append(f"Папка отчетов: {generated_files[0].parent}")
        if result["manual_occurrences"] or result.get("manual_removals"):
            lines.append(f"Папка ручных корректировок: {result['extras_path']}")
        self._set_result_text("\n".join(lines).strip() + "\n")
        status = "Готово."
        if not self._get_teacher() and generated_files:
            status = f"Готово. Файлов: {len(generated_files)}"
        elif result.get("xlsx_path"):
            status = f"Готово. XLSX: {result['xlsx_path'].name}"
        self.status_label.configure(text=status)
        self._set_busy(False)

    def _handle_error(self, exc: Exception) -> None:
        self._set_busy(False)
        self.status_label.configure(text="Ошибка во время расчета.")
        mb.showerror("Ошибка", str(exc))

    def _set_result_text(self, text: str) -> None:
        self.result_box.configure(state="normal")
        self.result_box.delete("1.0", "end")
        self.result_box.insert("1.0", text)
        self.result_box.configure(state="disabled")

    def _set_busy(self, busy: bool, status_text: str | None = None) -> None:
        self.run_button.configure(state="disabled" if busy else "normal")
        if status_text:
            self.status_label.configure(text=status_text)

    def _get_teacher(self) -> str | None:
        value = self.teacher_combobox.get().strip()
        return value or None

    def _get_extras_path(self) -> str:
        value = self.extras_entry.get().strip()
        return value or "extras"


def main() -> None:
    app = HourCounterApp()
    app.mainloop()


if __name__ == "__main__":
    main()
