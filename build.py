"""
Скрипт сборки TSV_Converter.exe через PyInstaller по спецификации TSV_Converter.spec.

Запуск: python build.py  (или двойным кликом — консоль не закроется до нажатия Enter)
"""

import os
import subprocess
import sys
import time
from pathlib import Path

# Корень проекта: каталог, где лежат этот скрипт и spec-файл
PROJECT_DIR = Path(__file__).resolve().parent
SPEC_FILE = PROJECT_DIR / "TSV_Converter.spec"
DIST_DIR = PROJECT_DIR / "dist"
EXE_NAME = "TSV_Converter.exe"


def find_exe() -> Path | None:
    """Ищет собранный EXE (PyInstaller 5.x кладёт one-file в dist/)."""
    candidate = DIST_DIR / EXE_NAME
    return candidate if candidate.is_file() else None


def format_size(size_bytes: int) -> str:
    """Размер в человекочитаемом виде (МБ с двумя знаками)."""
    return f"{size_bytes / (1024 * 1024):.2f} МБ"


def main() -> int:
    if not SPEC_FILE.is_file():
        print(f"[ОШИБКА] Спецификация не найдена: {SPEC_FILE}")
        return 1

    print("=" * 70)
    print("Сборка TSV Converter в EXE")
    print(f"Проект:  {PROJECT_DIR}")
    print(f"Спека:   {SPEC_FILE.name}")
    print("=" * 70)

    start_time = time.monotonic()

    # -m PyInstaller вместо вызова exe: исключает проблемы с PATH
    # --noconfirm: перезаписывать dist/build без вопросов
    # --clean: чистить кэш PyInstaller от прошлых сборок
    command = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        SPEC_FILE.name,
    ]
    print(f"Команда: {' '.join(command)}\n")

    # stdout/stderr наследуются: вывод PyInstaller идёт в консоль в реальном времени
    exit_code = subprocess.call(command, cwd=PROJECT_DIR)

    elapsed = time.monotonic() - start_time
    minutes, seconds = divmod(int(elapsed), 60)

    print("\n" + "=" * 70)
    if exit_code != 0:
        print(f"[ОШИБКА] Сборка завершилась с кодом {exit_code} "
              f"(время: {minutes:02d}:{seconds:02d}).")
        print("Подробности выше в выводе PyInstaller.")
        return exit_code

    exe_path = find_exe()
    if exe_path is None:
        print(f"[ОШИБКА] Сборка отработала, но {EXE_NAME} не найден в {DIST_DIR}")
        return 1

    print("[УСПЕХ] Сборка успешно завершена!")
    print(f"Время сборки: {minutes:02d}:{seconds:02d}")
    print(f"Файл:         {exe_path.name}")
    print(f"Расположение: {exe_path}")
    print(f"Размер:       {format_size(exe_path.stat().st_size)}")
    print("=" * 70)
    return 0


if __name__ == "__main__":
    try:
        exit_code = main()
    except KeyboardInterrupt:
        print("\n[ПРЕРВАНО] Сборка остановлена пользователем.")
        exit_code = 130
    print("\nНажмите Enter для выхода...")
    input()
    sys.exit(exit_code)
