from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Sequence

from openpyxl import Workbook

from . import __version__
from .core import PIE_WINDS, Task14Result, format_ru_number
from .ods_handler import read_ods_rows, solve_ods, write_rows_as_solved_ods
from .xls_handler import read_xls_rows
from .xlsx_handler import read_xlsx_rows, solve_xlsx

SUPPORTED_EXTS = (".ods", ".xlsx", ".xls")


def find_libreoffice_calc() -> list[str] | None:
    """Locate LibreOffice Calc executable if installed."""
    for exe in ("scalc", "soffice", "libreoffice"):
        found = shutil.which(exe)
        if found:
            return [found] if "scalc" in Path(found).name.lower() else [found, "--calc"]

    win_candidates = [
        Path(r"C:\Program Files\LibreOffice\program\scalc.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\scalc.exe"),
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
    ]
    for cand in win_candidates:
        if cand.is_file():
            if cand.name.lower() == "scalc.exe":
                return [str(cand)]
            return [str(cand), "--calc"]
    return None


def open_in_libreoffice(path: Path) -> bool:
    """Open spreadsheet file in LibreOffice Calc (or OS default app)."""
    cmd = find_libreoffice_calc()
    try:
        if cmd:
            subprocess.Popen([*cmd, str(path)])
            return True
        if os.name == "nt":
            os.startfile(str(path))  # type: ignore[attr-defined]
            return True
    except OSError:
        return False
    return False


def _write_rows_as_solved_xlsx(
    sheet_name: str,
    rows: Sequence[Sequence[Any]],
    output_path: Path,
) -> Task14Result:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name[:31] or "Лист1"
    for row in rows:
        ws.append(list(row))
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp_path = Path(tmp.name)
    try:
        wb.save(tmp_path)
        wb.close()
        return solve_xlsx(tmp_path, output_path)
    finally:
        tmp_path.unlink(missing_ok=True)


def solve_spreadsheet(
    input_path: Path,
    output_path: Path | None = None,
    out_format: str | None = None,
) -> tuple[Path, Task14Result]:
    """Solve Task 14 on .ods, .xlsx, or .xls and return (output_path, result)."""
    input_path = input_path.expanduser().resolve()
    if not input_path.is_file():
        raise FileNotFoundError(f"Файл не найден: {input_path}")

    in_ext = input_path.suffix.lower()
    if in_ext not in SUPPORTED_EXTS:
        raise ValueError(
            f"Неподдерживаемый формат '{in_ext}'. Поддерживаются: {', '.join(SUPPORTED_EXTS)}"
        )

    if output_path is not None:
        output_path = output_path.expanduser().resolve()
        target_ext = output_path.suffix.lower()
        if target_ext not in (".ods", ".xlsx"):
            target_ext = f".{out_format.lower()}" if out_format else (".ods" if in_ext != ".xlsx" else ".xlsx")
            output_path = output_path.with_suffix(target_ext)
    else:
        if out_format:
            target_ext = f".{out_format.lower().lstrip('.')}"
        elif in_ext == ".xlsx":
            target_ext = ".xlsx"
        else:
            # .ods stays .ods; legacy .xls defaults to native LibreOffice Calc .ods
            target_ext = ".ods"
        output_path = input_path.with_name(f"{input_path.stem}_solved{target_ext}")

    if target_ext == ".ods":
        if in_ext == ".ods":
            result = solve_ods(input_path, output_path)
        elif in_ext == ".xlsx":
            sheet_name, rows = read_xlsx_rows(input_path)
            result = write_rows_as_solved_ods(sheet_name, rows, output_path)
        else:
            sheet_name, rows = read_xls_rows(input_path)
            result = write_rows_as_solved_ods(sheet_name, rows, output_path)
    elif target_ext == ".xlsx":
        if in_ext == ".xlsx":
            result = solve_xlsx(input_path, output_path)
        elif in_ext == ".ods":
            sheet_name, rows = read_ods_rows(input_path)
            result = _write_rows_as_solved_xlsx(sheet_name, rows, output_path)
        else:
            sheet_name, rows = read_xls_rows(input_path)
            result = _write_rows_as_solved_xlsx(sheet_name, rows, output_path)
    else:
        raise ValueError(f"Формат сохранения должен быть .ods или .xlsx, получено: {target_ext}")

    return output_path, result


def _discover_candidates(directory: Path) -> list[Path]:
    found: list[Path] = []
    for p in sorted(directory.iterdir()):
        if not p.is_file():
            continue
        if p.name.startswith(("~$", ".~lock.")):
            continue
        if p.stem.endswith("_solved"):
            continue
        if p.suffix.lower() in SUPPORTED_EXTS:
            found.append(p)
    return found


def _pick_file_interactively() -> Path | None:
    cwd = Path.cwd()
    candidates = _discover_candidates(cwd)

    if candidates:
        print("\nНайдены таблицы в текущей папке:")
        for i, p in enumerate(candidates, start=1):
            print(f"  [{i}] {p.name}")
        print("Введите номер файла или перетащите другой файл (.ods/.xlsx/.xls) в окно и нажмите Enter:")
        choice = input("> ").strip().strip('"').strip("'")
        if not choice and len(candidates) == 1:
            return candidates[0]
        if choice.isdigit():
            idx = int(choice)
            if 1 <= idx <= len(candidates):
                return candidates[idx - 1]
        if choice:
            return Path(choice)
        return None

    # Try Tkinter file dialog if available, else fall back to console input
    print("\nВ текущей папке не найдено файлов .ods / .xlsx / .xls.")
    print("Перетащите файл таблицы в это окно (или введите путь) и нажмите Enter:")
    raw = input("> ").strip().strip('"').strip("'")
    if raw:
        return Path(raw)

    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        selected = filedialog.askopenfilename(
            title="Выберите файл таблицы (.ods, .xlsx, .xls)",
            filetypes=[
                ("Электронные таблицы", "*.ods *.xlsx *.xls"),
                ("LibreOffice Calc (*.ods)", "*.ods"),
                ("Excel (*.xlsx;*.xls)", "*.xlsx *.xls"),
                ("Все файлы", "*.*"),
            ],
        )
        root.destroy()
        return Path(selected) if selected else None
    except Exception:
        return None


def _print_result(output_path: Path, result: Task14Result) -> None:
    print("\n" + "=" * 60)
    print("ГОТОВО! Задание 14 (Вариант ИН2290203) выполнено:")
    print("=" * 60)
    print(f"  H2 (ср. осадки осенью: сен, окт, ноя): {format_ru_number(result.avg_autumn_precip, 2)} "
          f"(точное: {result.avg_autumn_precip:.6f})")
    print(f"  H3 (ср. температура при ветре «С»):    {format_ru_number(result.avg_north_temp, 2)} "
          f"(точное: {result.avg_north_temp:.6f})")
    counts_str = ", ".join(f"«{w}»={result.wind_counts[w]}" for w in PIE_WINDS)
    print(f"  J1:K4 (таблица для диаграммы):         {counts_str}")
    print("  G6 (круговая диаграмма):               вставлена (с легендой и подписями значений)")
    print(f"\nСохранено в: {output_path}")
    print("=" * 60)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="hw09cio",
        description="Авторешатель задания 14 (ОГЭ Информатика, вариант ИН2290203) для LibreOffice Calc (.ods) и Excel (.xlsx/.xls).",
    )
    parser.add_argument(
        "input_file",
        nargs="?",
        help="Путь к исходной таблице (.ods, .xlsx или .xls). Если не указан — интерактивный выбор.",
    )
    parser.add_argument(
        "-o",
        "--output",
        help="Путь или имя итогового файла (по умолчанию: <имя>_solved.ods / .xlsx).",
    )
    parser.add_argument(
        "-f",
        "--format",
        choices=("ods", "xlsx"),
        help="Принудительный формат сохранения: ods (LibreOffice Calc) или xlsx.",
    )
    parser.add_argument(
        "--open",
        action="store_true",
        help="Сразу открыть итоговый файл в LibreOffice Calc после сохранения.",
    )
    parser.add_argument(
        "--no-open",
        action="store_true",
        help="Не предлагать открытие файла в LibreOffice Calc.",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )

    args = parser.parse_args(argv)

    interactive = args.input_file is None
    in_path = Path(args.input_file) if args.input_file else _pick_file_interactively()
    if in_path is None:
        print("Файл не выбран. Выход.")
        return 1

    out_path = Path(args.output) if args.output else None
    out_format = args.format

    # If user ran interactively and didn't specify --format, default .xls -> .ods, preserve .ods/.xlsx
    try:
        saved_path, result = solve_spreadsheet(in_path, out_path, out_format)
    except Exception as exc:
        print(f"\n[ОШИБКА] {exc}", file=sys.stderr)
        return 1

    _print_result(saved_path, result)

    if args.open:
        if open_in_libreoffice(saved_path):
            print("Открываю файл в LibreOffice Calc...")
    elif interactive and not args.no_open:
        ans = input("\nОткрыть итоговый файл в LibreOffice Calc? [Y/n]: ").strip().lower()
        if ans in ("", "y", "yes", "д", "да"):
            if open_in_libreoffice(saved_path):
                print("Открываю файл в LibreOffice Calc...")
            else:
                print("Не удалось автоматически запустить LibreOffice Calc. Откройте файл вручную.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
