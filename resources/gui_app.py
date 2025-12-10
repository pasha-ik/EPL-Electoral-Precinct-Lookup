"""Минимальный GUI: выбор файла + кнопка Старт; drag-and-drop через tkinterdnd2 (если доступен)."""
import asyncio
import contextlib
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
from xml.etree import ElementTree as ET

from fpdf import FPDF
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD  # type: ignore
    HAS_DND = True
except Exception:
    DND_FILES = "DND_Files"
    HAS_DND = False
from odf.opendocument import OpenDocumentSpreadsheet
from odf.table import Table, TableCell, TableRow
from odf.text import P
from openpyxl import Workbook

from polling_parser import load_addresses, normalize_address, run_scraper, write_results

DEFAULT_URL = "http://www.cikrf.ru/digital-services/nayti-svoy-izbiratelnyy-uchastok/"
DEFAULT_TIMEOUT = 20000  # мс
DEFAULT_DELAY = 1000  # мс
PROGRESS_PREFIX = "[GUI]"
OUTPUT_CHOICES = [
    ("ods", "LibreOffice (.ods)"),
    ("xlsx", "Excel (.xlsx)"),
    ("csv", "CSV"),
    ("xml", "XML"),
    ("pdf", "PDF"),
]
BG_MAIN = "#f6f7fb"
CARD_BG = "#ffffff"
BORDER = "#dfe3ec"
ACCENT = "#2b74f7"
ACCENT_HOVER = "#1f64d8"
TEXT_MAIN = "#0f172a"
TEXT_MUTED = "#6b7280"
LOG_BG = "#f2f4f8"
LOG_FG = "#0f172a"


class ParserApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Парсер избирательных участков")
        self.root.configure(bg=BG_MAIN)
        self.running = False

        self.file_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Перетащите файл или выберите его и нажмите Старт.")

        self._build_ui()

    def _build_ui(self) -> None:
        padx = 12
        pady = 8
        self.root.grid_columnconfigure(0, weight=1)

        title = tk.Label(
            self.root,
            text="Входные данные: 1 столбец – Табельный номер сотрудника, 2 столбец – Адрес регистрации (поддерживаются форматы: ODS, XLSX, CSV, XML)",
            anchor="w",
            justify="left",
            wraplength=740,
            bg=BG_MAIN,
            fg=TEXT_MAIN,
            font=("Segoe UI Variable", 12, "bold"),
        )
        title.grid(row=0, column=0, sticky="we", padx=padx, pady=(pady, 4))

        drop_frame = tk.Frame(self.root, bd=0, bg=BG_MAIN)
        drop_frame.grid(row=1, column=0, sticky="we", padx=padx, pady=(0, pady))
        drop_frame.grid_columnconfigure(0, weight=1)

        card = tk.Frame(drop_frame, bg=CARD_BG, bd=0, highlightthickness=1, highlightbackground=BORDER)
        card.grid(row=0, column=0, columnspan=2, sticky="we")
        card.grid_columnconfigure(0, weight=1)

        drop_label = tk.Label(card, text="Перетащите файл сюда или выберите вручную", fg=TEXT_MUTED, bg=CARD_BG, font=("Segoe UI Variable", 10))
        drop_label.grid(row=0, column=0, columnspan=2, sticky="we", padx=10, pady=(10, 4))

        entry = tk.Entry(card, textvariable=self.file_var, state="readonly", relief="flat", highlightthickness=1, highlightbackground=BORDER, font=("Segoe UI", 10), background=CARD_BG)
        entry.grid(row=1, column=0, sticky="we", padx=10, pady=(0, 10))

        browse_btn = tk.Button(card, text="Обзор…", command=self.choose_file, bg=CARD_BG, relief="solid", bd=1, highlightthickness=0, fg=TEXT_MAIN, activebackground="#e5e7eb")
        browse_btn.grid(row=1, column=1, padx=(6, 10), pady=(0, 10))

        self._enable_dnd(card, entry)

        btn_frame = tk.Frame(self.root, bg=BG_MAIN)
        btn_frame.grid(row=2, column=0, sticky="w", padx=padx, pady=(4, pady))
        self.start_btn = tk.Button(
            btn_frame,
            text="Старт",
            command=self.start,
            width=14,
            bg=ACCENT,
            fg="white",
            activebackground=ACCENT_HOVER,
            activeforeground="white",
            relief="flat",
            font=("Segoe UI Variable", 11, "bold"),
            cursor="hand2",
            padx=10,
            pady=6,
        )
        self.start_btn.pack(side=tk.LEFT, padx=(0, 10))

        tk.Label(self.root, textvariable=self.status_var, fg=TEXT_MUTED, bg=BG_MAIN, font=("Segoe UI", 10)).grid(row=3, column=0, sticky="w", padx=padx, pady=(0, 6))
        tk.Label(self.root, text="Лог выполнения", bg=BG_MAIN, fg=TEXT_MAIN, font=("Segoe UI Variable", 11, "bold")).grid(row=4, column=0, sticky="w", padx=padx, pady=(0, 4))
        self.log_box = tk.Text(self.root, height=18, width=90, state="disabled", wrap="word", bg=LOG_BG, fg=LOG_FG, insertbackground=LOG_FG, relief="flat", font=("Consolas", 10))
        self.log_box.grid(row=5, column=0, sticky="nsew", padx=padx, pady=(0, pady))
        self.root.grid_rowconfigure(4, weight=0)
        self.root.grid_rowconfigure(5, weight=1)
        self.root.minsize(720, 520)
        self._apply_icon()

    def _enable_dnd(self, frame: tk.Frame, entry: tk.Entry) -> None:
        """Добавляем поддержку drag-and-drop, если доступен tk.dnd."""
        def on_drop(event) -> None:
            data = event.data.strip()
            if data.startswith("{") and data.endswith("}"):
                data = data[1:-1]
            if Path(data).exists():
                self.file_var.set(data)

        if not HAS_DND:
            return
        try:
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind("<<Drop>>", on_drop)
            frame.drop_target_register(DND_FILES)
            frame.dnd_bind("<<Drop>>", on_drop)
            entry.drop_target_register(DND_FILES)
            entry.dnd_bind("<<Drop>>", on_drop)
        except Exception:
            return

    def choose_file(self) -> None:
        path = filedialog.askopenfilename(
            filetypes=[
                ("Таблицы", "*.xlsx *.xls *.ods *.csv *.xml"),
                ("Все файлы", "*.*"),
            ]
        )
        if not path:
            return
        self.file_var.set(path)

    def start(self) -> None:
        if self.running:
            return
        file_path = Path(self.file_var.get())
        if not file_path.exists():
            messagebox.showerror("Ошибка", "Укажите существующий файл с адресами.")
            return

        default_ext = ".ods"
        output_path = file_path.with_name(f"{file_path.stem}_result{default_ext}")
        url = DEFAULT_URL
        timeout_ms = DEFAULT_TIMEOUT
        delay_ms = DEFAULT_DELAY

        self.running = True
        self.start_btn.config(state="disabled")
        self._log("Запуск парсинга…")
        thread = threading.Thread(
            target=self._run_parser,
            args=(file_path, output_path, url, timeout_ms, delay_ms),
            daemon=True,
        )
        thread.start()

    def _run_parser(self, file_path: Path, output_path: Path, url: str, timeout_ms: int, delay_ms: int) -> None:
        try:
            addresses = load_addresses(file_path, None, None, None)
            if not addresses:
                raise ValueError("Не удалось найти адреса в выбранном файле.")

            prepared = []
            for item in addresses:
                addr_val = item["address"]
                person = item.get("personal_number") or item.get("voter_name", "")
                prepared.append(
                    {
                        "personal_number": person,
                        "input_address": addr_val,
                        "normalized_address": normalize_address(addr_val),
                    }
                )

            self._log(f"Адресов: {len(prepared)}. Открываю браузер…")
            def log_sink(msg: str) -> None:
                cleaned = msg.rstrip()
                if cleaned:
                    self._log(cleaned)

            class _Writer:
                def write(self, m):  # type: ignore[override]
                    log_sink(str(m))

                def flush(self):  # type: ignore[override]
                    pass

            writer = _Writer()
            with contextlib.redirect_stdout(writer), contextlib.redirect_stderr(writer):
                results = asyncio.run(
                    run_scraper(
                        url=url,
                        addresses=prepared,
                        headless=True,
                        timeout_ms=timeout_ms,
                        delay=delay_ms / 1000.0,
                        proxy=None,
                    )
                )
            save_path = self._ask_save_path(default_path=output_path)
            if not save_path:
                self._log("Сохранение отменено пользователем.")
                self._set_status("Отменено.")
                return
            saved_path = self._export_results(results, save_path)
            self._log(f"Готово. Сохранено в {saved_path}")
            self._set_status(f"Сохранено: {saved_path}")
        except Exception as exc:  # noqa: BLE001
            self._log(f"Ошибка: {exc}")
            self._set_status("Ошибка, детали в логе.")
            self.root.after(0, lambda: messagebox.showerror("Ошибка", str(exc)))
        finally:
            self.root.after(0, self._reset_state)

    def _log(self, text: str) -> None:
        def append() -> None:
            self.log_box.configure(state="normal")
            self.log_box.insert(tk.END, text + "\n")
            self.log_box.see(tk.END)
            self.log_box.configure(state="disabled")

        self.root.after(0, append)

    def _set_status(self, text: str) -> None:
        self.root.after(0, lambda: self.status_var.set(text))

    def _reset_state(self) -> None:
        self.running = False
        self.start_btn.config(state="normal")
        if not self.status_var.get():
            self.status_var.set("Готово.")

    def _apply_icon(self) -> None:
        """Устанавливаем иконку, если app.ico лежит рядом с исполняемым файлом."""
        icon_path = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)).joinpath("app.ico")
        if not icon_path.exists():
            icon_path = Path(__file__).resolve().parent.joinpath("app.ico")
        if icon_path.exists():
            try:
                self.root.iconbitmap(icon_path)
            except Exception:
                try:
                    img = tk.PhotoImage(file=icon_path)
                    self.root.iconphoto(False, img)
                except Exception:
                    pass

    def _ask_save_path(self, default_path: Path) -> Path | None:
        """Запрашиваем путь сохранения у пользователя (в UI-потоке)."""
        choice = {"path": None}
        done = threading.Event()

        def choose() -> None:
            path = filedialog.asksaveasfilename(
                initialfile=default_path.name,
                defaultextension=default_path.suffix,
                filetypes=[
                    ("ODS", "*.ods"),
                    ("Excel", "*.xlsx"),
                    ("CSV", "*.csv"),
                    ("XML", "*.xml"),
                    ("PDF", "*.pdf"),
                    ("Все файлы", "*.*"),
                ],
            )
            choice["path"] = Path(path) if path else None
            done.set()

        self.root.after(0, choose)
        done.wait()
        return choice["path"]

    def _export_results(self, rows, base_path: Path) -> Path:
        """Сохраняем результат в выбранном формате, опираясь на расширение файла."""
        fmt = base_path.suffix.lower().lstrip(".")
        columns = [
            ("personal_number", "Табельный номер сотрудника"),
            ("input_address", "Исходный адрес"),
            ("normalized_address", "Нормализованный адрес"),
            ("commission_title", "Название избирательной комиссии"),
            ("commission_address", "Адрес избирательной комиссии"),
            ("commission_phone", "Телефон избирательной комиссии"),
            ("voting_address", "Адрес избирательного участка"),
            ("voting_phone", "Телефон избирательного участка"),
            ("error", ""),  # столбец ошибок без подписи
        ]
        headers = [h for _, h in columns]

        if fmt == "csv":
            path = base_path.with_suffix(".csv")
            # пишем CSV вручную с заголовками на русском
            import csv

            with path.open("w", newline="", encoding="utf-8-sig") as handle:
                writer = csv.writer(handle)
                writer.writerow(headers)
                for r in rows:
                    writer.writerow([r.get(field, "") for field, _ in columns])
            return path

        if fmt == "xlsx":
            path = base_path.with_suffix(".xlsx")
            wb = Workbook()
            ws = wb.active
            ws.append(headers)
            for r in rows:
                ws.append([r.get(field, "") for field, _ in columns])
            wb.save(path)
            return path

        if fmt == "ods":
            path = base_path.with_suffix(".ods")
            doc = OpenDocumentSpreadsheet()
            table = Table(name="Результаты")
            header_row = TableRow()
            for _, title in columns:
                cell = TableCell()
                cell.addElement(P(text=title))
                header_row.addElement(cell)
            table.addElement(header_row)
            for r in rows:
                tr = TableRow()
                for field, _ in columns:
                    cell = TableCell()
                    cell.addElement(P(text=str(r.get(field, ""))))
                    tr.addElement(cell)
                table.addElement(tr)
            doc.spreadsheet.addElement(table)
            doc.save(str(path), addsuffix=False)
            return path

        if fmt == "xml":
            path = base_path.with_suffix(".xml")
            root = ET.Element("results")
            for r in rows:
                row_el = ET.SubElement(root, "row")
                for field, title in columns:
                    tag = field if field else "error"
                    el = ET.SubElement(row_el, tag)
                    el.text = str(r.get(field, "") or "")
            tree = ET.ElementTree(root)
            tree.write(path, encoding="utf-8", xml_declaration=True)
            return path

        if fmt == "pdf":
            path = base_path.with_suffix(".pdf")
            pdf = FPDF()
            font_candidates = [
                Path("C:/Windows/Fonts/arial.ttf"),
                Path("C:/Windows/Fonts/arialuni.ttf"),
                Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
                Path("/System/Library/Fonts/Supplemental/Arial Unicode.ttf"),
            ]
            font_path = next((str(p) for p in font_candidates if p.exists()), None)
            font_name = "Helvetica"
            if font_path:
                try:
                    pdf.add_font("Custom", "", font_path, uni=True)
                    font_name = "Custom"
                except Exception:
                    font_name = "Helvetica"
            pdf.add_page()
            pdf.set_font(font_name, size=10)
            col_width = pdf.w - 20
            pdf.multi_cell(col_width, 8, "Результаты поиска участков", align="L")
            pdf.ln(2)
            header_line = " | ".join(title for _, title in columns)
            pdf.multi_cell(col_width, 6, header_line, align="L")
            pdf.ln(1)
            for r in rows:
                line = " | ".join(str(r.get(field, "")) for field, _ in columns)
                try:
                    pdf.multi_cell(col_width, 6, line, align="L")
                except Exception:
                    pdf.multi_cell(col_width, 6, line.encode("latin-1", "replace").decode("latin-1"), align="L")
                pdf.ln(1)
            pdf.output(str(path))
            return path

        # Fallback
        fallback = base_path.with_suffix(".csv")
        import csv
        with fallback.open("w", newline="", encoding="utf-8-sig") as handle:
            writer = csv.writer(handle)
            writer.writerow(headers)
            for r in rows:
                writer.writerow([r.get(field, "") for field, _ in columns])
        return fallback


def main() -> None:
    if HAS_DND:
        try:
            root = TkinterDnD.Tk()  # type: ignore
        except Exception:
            root = tk.Tk()
    else:
        root = tk.Tk()
    ParserApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
