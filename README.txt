Инструкция по сборке portable EXE (Windows)
-------------------------------------------

Что нужно заранее:
1) Интернет-доступ (для скачивания Python, зависимостей и Chromium Playwright).
2) PowerShell (входит в Windows).

Шаги:
1) Откройте папку проекта в Проводнике.
2) Зажмите Shift + ПКМ в пустом месте папки и выберите «Открыть окно PowerShell здесь» (или «Open PowerShell window here»). Альтернативно: откройте PowerShell и перейдите в каталог проекта командой:
   cd "C:\путь\до\папки\проекта"
3) Разрешите выполнение скрипта на текущую сессию (если требуется):
   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
4) Запустите сборку:
   .\installer.ps1

Что делает скрипт:
- Скачивает и ставит локальный Python (с Tkinter) в каталог .py-runtime.
- Устанавливает зависимости (playwright без greenlet, openpyxl, odfpy, fpdf2, tkinterdnd2, pyinstaller и др.).
- Скачивает Chromium внутрь пакета Playwright (PLAYWRIGHT_BROWSERS_PATH=0).
- Собирает EXE из resources\gui_app.py с иконкой resources\app.ico.
- Копирует итоговый EXE в корень проекта.
- Убирает временный мусор: .py-runtime, build/dist из каталога resources, временный инсталлятор Python.
 - Работает с файлами внутри каталога resources (иконка, скрипты, зависимости).

Результат:
- Готовый файл: EPL_Polling_GUI.exe в корне проекта.

Запуск:
- Дважды кликните EPL_Polling_GUI.exe (или через PowerShell/CMD).
- Выберите или перетащите входной файл (ODS/XLSX/CSV/XML), нажмите «Старт».
- По завершении появится диалог сохранения результата (формат выбирается по расширению файла, по умолчанию .ods).

Входной формат:
- 1 столбец — Табельный номер сотрудника.
- 2 столбец — Адрес регистрации.

Если Windows блокирует EXE или PowerShell-скрипты:
- Запустите PowerShell от имени администратора и выполните:
  Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
- Затем повторите шаги сборки.
