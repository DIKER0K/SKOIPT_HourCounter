import argparse
from pathlib import Path

from reporting import build_report


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Подсчет часов по преподавательским расписаниям DOCX."
    )
    parser.add_argument("files", nargs="+", help="Пути к DOCX-файлам расписания")
    parser.add_argument(
        "--teacher",
        help="ФИО преподавателя в формате 'Фамилия И.О.'",
    )
    parser.add_argument(
        "--csv",
        help="Путь для сохранения XLSX-отчета",
    )
    parser.add_argument(
        "--extras",
        default="extras",
        help="Папка extras с CSV-файлами по преподавателям. По умолчанию: extras",
    )
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    file_paths = [str(Path(file_path).expanduser().resolve()) for file_path in args.files]
    result = build_report(
        file_paths=file_paths,
        teacher=args.teacher,
        csv_path=args.csv,
        extras_path=args.extras,
    )

    if result["warnings"]:
        print("Предупреждения:")
        for warning in result["warnings"]:
            print(f"- {warning}")
        print()

    print(result["text"])

    if result.get("xlsx_path"):
        print(f"\nXLSX: {result['xlsx_path']}")
    generated_files = result.get("generated_files") or []
    if not args.teacher and generated_files:
        print(f"Сгенерировано файлов: {len(generated_files)}")
        print(f"Папка отчетов: {generated_files[0].parent}")
    if result["manual_occurrences"] or result.get("manual_removals"):
        print(f"Ручные корректировки: {result['extras_path']}")


if __name__ == "__main__":
    main()
