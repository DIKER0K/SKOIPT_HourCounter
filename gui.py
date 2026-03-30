from __future__ import annotations

import threading
from pathlib import Path
import tkinter.filedialog as fd
import tkinter.messagebox as mb

import customtkinter as ctk

from reporting import build_report, list_teachers


ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


class HourCounterApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()
        self.title("HourCounter")
        self.geometry("1120x760")
        self.minsize(980, 700)

        self.selected_files: list[str] = []
        self.last_csv_path: Path | None = None

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_header()
        self._build_content()
        self._autofill_defaults()

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, corner_radius=18)
        header.grid(row=0, column=0, padx=20, pady=(20, 12), sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        title = ctk.CTkLabel(
            header,
            text="HourCounter",
            font=ctk.CTkFont(size=28, weight="bold"),
        )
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

        ctk.CTkLabel(parent, text="Источники", font=ctk.CTkFont(size=18, weight="bold")).grid(
            row=row, column=0, padx=16, pady=(16, 8), sticky="w"
        )
        row += 1

        self.folder_entry = ctk.CTkEntry(parent, placeholder_text="Папка с расписаниями")
        self.folder_entry.grid(row=row, column=0, padx=16, pady=(0, 8), sticky="ew")
        row += 1

        folder_buttons = ctk.CTkFrame(parent, fg_color="transparent")
        folder_buttons.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="ew")
        folder_buttons.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkButton(folder_buttons, text="Выбрать папку", command=self.choose_folder).grid(
            row=0, column=0, padx=(0, 6), sticky="ew"
        )
        ctk.CTkButton(folder_buttons, text="Сканировать", command=self.scan_folder).grid(
            row=0, column=1, padx=(6, 0), sticky="ew"
        )
        row += 1

        ctk.CTkButton(parent, text="Добавить файлы", command=self.choose_files).grid(
            row=row, column=0, padx=16, pady=(0, 8), sticky="ew"
        )
        row += 1

        ctk.CTkLabel(parent, text="Выбранные DOCX").grid(
            row=row, column=0, padx=16, pady=(0, 6), sticky="w"
        )
        row += 1

        self.files_box = ctk.CTkTextbox(parent, height=170, wrap="none")
        self.files_box.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="ew")
        self.files_box.configure(state="disabled")
        row += 1

        ctk.CTkLabel(parent, text="Ручные корректировки").grid(
            row=row, column=0, padx=16, pady=(0, 6), sticky="w"
        )
        row += 1

        extras_frame = ctk.CTkFrame(parent, fg_color="transparent")
        extras_frame.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="ew")
        extras_frame.grid_columnconfigure(0, weight=1)

        self.extras_entry = ctk.CTkEntry(extras_frame, placeholder_text="extras.csv")
        self.extras_entry.grid(row=0, column=0, padx=(0, 8), sticky="ew")
        ctk.CTkButton(extras_frame, text="...", width=42, command=self.choose_extras).grid(
            row=0, column=1
        )
        row += 1

        ctk.CTkLabel(parent, text="Преподаватель").grid(
            row=row, column=0, padx=16, pady=(0, 6), sticky="w"
        )
        row += 1

        self.teacher_combobox = ctk.CTkComboBox(parent, values=[], variable=ctk.StringVar(value=""))
        self.teacher_combobox.grid(row=row, column=0, padx=16, pady=(0, 8), sticky="ew")
        row += 1

        teachers_buttons = ctk.CTkFrame(parent, fg_color="transparent")
        teachers_buttons.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="ew")
        teachers_buttons.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkButton(
            teachers_buttons,
            text="Обновить список",
            command=self.load_teachers,
        ).grid(row=0, column=0, padx=(0, 6), sticky="ew")
        ctk.CTkButton(
            teachers_buttons,
            text="Все преподаватели",
            command=self.clear_teacher,
        ).grid(row=0, column=1, padx=(6, 0), sticky="ew")
        row += 1

        ctk.CTkLabel(parent, text="XLSX").grid(
            row=row, column=0, padx=16, pady=(0, 6), sticky="w"
        )
        row += 1

        csv_frame = ctk.CTkFrame(parent, fg_color="transparent")
        csv_frame.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="ew")
        csv_frame.grid_columnconfigure(0, weight=1)

        self.csv_entry = ctk.CTkEntry(
            csv_frame,
            placeholder_text="Необязательно. По умолчанию файл уйдет в папку reports/",
        )
        self.csv_entry.grid(row=0, column=0, padx=(0, 8), sticky="ew")
        ctk.CTkButton(csv_frame, text="...", width=42, command=self.choose_csv).grid(
            row=0, column=1
        )
        row += 1

        self.run_button = ctk.CTkButton(
            parent,
            text="Посчитать часы",
            height=42,
            command=self.run_report,
        )
        self.run_button.grid(row=row, column=0, padx=16, pady=(6, 16), sticky="ew")

    def _build_result_panel(self, parent: ctk.CTkFrame) -> None:
        top = ctk.CTkFrame(parent, fg_color="transparent")
        top.grid(row=0, column=0, padx=16, pady=(16, 8), sticky="ew")
        top.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(top, text="Результат", font=ctk.CTkFont(size=18, weight="bold")).grid(
            row=0, column=0, sticky="w"
        )
        self.status_label = ctk.CTkLabel(top, text="Выберите файлы или папку с расписаниями.")
        self.status_label.grid(row=1, column=0, pady=(6, 0), sticky="w")

        self.result_box = ctk.CTkTextbox(parent, wrap="word")
        self.result_box.grid(row=1, column=0, padx=16, pady=(0, 16), sticky="nsew")
        self.result_box.insert("1.0", "Здесь появится отчет.\n")
        self.result_box.configure(state="disabled")

    def _autofill_defaults(self) -> None:
        schedules_dir = Path.cwd() / "Расписания"
        if schedules_dir.exists():
            self.folder_entry.insert(0, str(schedules_dir))
            self.scan_folder()

        extras_path = Path.cwd() / "extras.csv"
        if extras_path.exists():
            self.extras_entry.insert(0, str(extras_path))

    def choose_folder(self) -> None:
        selected = fd.askdirectory(title="Выберите папку с расписаниями")
        if selected:
            self.folder_entry.delete(0, "end")
            self.folder_entry.insert(0, selected)
            self.scan_folder()

    def scan_folder(self) -> None:
        folder = Path(self.folder_entry.get().strip()).expanduser()
        if not folder.exists() or not folder.is_dir():
            mb.showwarning("Папка не найдена", "Укажите существующую папку с файлами DOCX.")
            return
        files = sorted(str(path.resolve()) for path in folder.glob("*.docx"))
        self.set_files(files)
        self.status_label.configure(text=f"Найдено файлов: {len(files)}")

    def choose_files(self) -> None:
        selected = fd.askopenfilenames(
            title="Выберите файлы расписания",
            filetypes=[("DOCX files", "*.docx")],
        )
        if selected:
            self.set_files([str(Path(item).resolve()) for item in selected])
            self.status_label.configure(text=f"Выбрано файлов: {len(self.selected_files)}")

    def choose_extras(self) -> None:
        selected = fd.askopenfilename(
            title="Выберите CSV с ручными корректировками",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        )
        if selected:
            self.extras_entry.delete(0, "end")
            self.extras_entry.insert(0, str(Path(selected).resolve()))

    def choose_csv(self) -> None:
        selected = fd.asksaveasfilename(
            title="Сохранить XLSX",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
        )
        if selected:
            self.csv_entry.delete(0, "end")
            self.csv_entry.insert(0, selected)

    def set_files(self, files: list[str]) -> None:
        self.selected_files = files
        self.files_box.configure(state="normal")
        self.files_box.delete("1.0", "end")
        if files:
            self.files_box.insert("1.0", "\n".join(files))
        else:
            self.files_box.insert("1.0", "Файлы не выбраны.")
        self.files_box.configure(state="disabled")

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
        self.teacher_combobox.configure(values=teachers)
        if teachers:
            self.teacher_combobox.set(teachers[0])
            self.status_label.configure(text=f"Загружено преподавателей: {len(teachers)}")
        else:
            self.teacher_combobox.set("")
            self.status_label.configure(text="Преподаватели не найдены.")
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
                    csv_path=self._get_csv_path(),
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
            lines.append(f"Ручные корректировки: {result['extras_path']}")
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

    def _get_csv_path(self) -> str | None:
        value = self.csv_entry.get().strip()
        return value or None

    def _get_extras_path(self) -> str:
        value = self.extras_entry.get().strip()
        return value or "extras.csv"


def main() -> None:
    app = HourCounterApp()
    app.mainloop()


if __name__ == "__main__":
    main()
