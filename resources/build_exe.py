"""
Скрипт сборки портативного exe с помощью PyInstaller.

Запуск (в виртуальном окружении Windows):
    python build_exe.py

Требования: установлены зависимости из requirements.txt и PyInstaller.
Скрипт сам вызовет `playwright install chromium` c PLAYWRIGHT_BROWSERS_PATH=0,
чтобы Chromium попал внутрь сборки.
"""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path


def ensure_pyinstaller() -> None:
    try:
        import PyInstaller  # noqa: F401
    except ImportError as exc:  # noqa: BLE001
        raise SystemExit("PyInstaller не установлен. Установите: pip install pyinstaller") from exc


def install_browsers(env: dict[str, str]) -> None:
    subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"], env=env, check=True)


def build() -> None:
    ensure_pyinstaller()
    import PyInstaller.__main__  # type: ignore
    import playwright  # noqa: WPS433

    env = os.environ.copy()
    env.setdefault("PLAYWRIGHT_BROWSERS_PATH", "0")
    os.environ.setdefault("PLAYWRIGHT_BROWSERS_PATH", "0")

    print("→ Скачиваем Chromium для Playwright (PLAYWRIGHT_BROWSERS_PATH=0)…")
    install_browsers(env)

    browser_dir = Path(playwright.__file__).parent / "driver" / ".local-browsers"
    if not browser_dir.exists():
        raise SystemExit(f"Не найден каталог браузеров {browser_dir}.")

    add_data_arg = f"{browser_dir}{os.pathsep}playwright/driver/.local-browsers"
    print(f"→ Браузеры: {browser_dir}")

    args = [
        "--name",
        "EPL_Polling_GUI",
        "--onefile",
        "--noconsole",
        "--clean",
        "--collect-all",
        "playwright",
        "--collect-all",
        "pandas",
        "--collect-all",
        "numpy",
        "--collect-all",
        "openpyxl",
        "--collect-data",
        "playwright",
        "--collect-submodules",
        "playwright",
        "--add-data",
        add_data_arg,
        "gui_app.py",
    ]

    print("→ Запускаем PyInstaller…")
    PyInstaller.__main__.run(args)
    dist_path = Path("dist") / "EPL_Polling_GUI.exe"
    print(f"Готово. Проверяйте {dist_path}")


if __name__ == "__main__":
    build()
