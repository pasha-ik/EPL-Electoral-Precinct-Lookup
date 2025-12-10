"""Парсер участков: читает персональный номер + адрес из CSV/XLSX/ODS/XML и сохраняет результат в CSV."""
import argparse
import asyncio
import csv
import re
import sys
import time
from pathlib import Path
from typing import Dict, Iterable, List, Optional
import xml.etree.ElementTree as ET

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from playwright.async_api import TimeoutError as PlaywrightTimeoutError
from playwright.async_api import async_playwright

ADDRESS_PLACEHOLDER = "Введите адрес"
ADDRESS_TAB_TEXT = "По адресу места жительства"
SEARCH_BUTTON_TEXT = "Найти"
RESULTS_CONTAINER = ".find-election-polling-map__header-info"
INPUT_SELECTOR = f'div.g-tabs__content div.active input[placeholder=\"{ADDRESS_PLACEHOLDER}\"]'
SUBMIT_SELECTOR = f'div.g-tabs__content div.active button:has-text(\"{SEARCH_BUTTON_TEXT}\")'
INPUT_FALLBACK = 'input[placeholder*=\"Введите адрес\"]'
BUTTON_FALLBACK = f'button:has-text(\"{SEARCH_BUTTON_TEXT}\")'
EMPTY_RESULT_SELECTOR = ".find-election-empty"
NO_DATA_TEXT = "сведения об избирательном участке"


def _is_header_row(personal: str, address: str) -> bool:
    """Пытаемся распознать строку-заголовок, чтобы не считать её данными."""
    p = personal.lower()
    a = address.lower()
    keywords = ("табель", "персон", "фио", "сотруд", "номер", "id")
    if any(k in p for k in keywords) or "адрес" in p:
        return True
    if "адрес" in a or "address" in a:
        return True
    # если оба поля без цифр и короткие — вероятно, заголовок
    if (not any(ch.isdigit() for ch in personal)) and (not any(ch.isdigit() for ch in address)):
        return True
    return False


def infer_address_field(fieldnames: Optional[List[str]]) -> Optional[str]:
    """Определяем колонку с адресом по заголовкам, если пользователь не указал явно."""
    if not fieldnames:
        return None
    lowered = [name.lower() for name in fieldnames]
    for name, low in zip(fieldnames, lowered):
        if "адрес" in low or "address" in low:
            return name
    return fieldnames[0] if fieldnames else None

def load_csv_addresses(path: Path, address_column: Optional[str]) -> List[Dict[str, str]]:
    """Читаем адреса; первая колонка интерпретируется как персональный номер/ФИО."""
    with path.open(newline="", encoding="utf-8") as handle:
        sample = handle.read(2048)
        handle.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample)
        except csv.Error:
            dialect = csv.excel

        reader = csv.DictReader(handle, dialect=dialect)
        if reader.fieldnames:
            column = address_column or infer_address_field(reader.fieldnames)
            if not column:
                raise ValueError("Не удалось определить колонку с адресами в CSV.")
            rows: List[Dict[str, str]] = []
            for row in reader:
                addr = row.get(column, "").strip()
                if not addr:
                    continue
                personal_number = ""
                if reader.fieldnames:
                    first_field = reader.fieldnames[0]
                    if first_field != column:
                        personal_number = row.get(first_field, "").strip()
                rows.append({"personal_number": personal_number, "address": addr})
            if rows:
                if rows and _is_header_row(rows[0].get("personal_number", ""), rows[0].get("address", "")):
                    rows = rows[1:]
                if rows:
                    return rows

        handle.seek(0)
        simple_reader = csv.reader(handle, dialect=dialect)
        rows = []
        for row in simple_reader:
            if not row:
                continue
            if len(row) == 1:
                personal_number = ""
                addr = row[0].strip()
            else:
                personal_number = row[0].strip()
                addr = row[1].strip()
            if not addr:
                continue
            rows.append({"personal_number": personal_number, "address": addr})
        if rows and _is_header_row(rows[0].get("personal_number", ""), rows[0].get("address", "")):
            rows = rows[1:]
        return rows

def load_excel_addresses(path: Path, address_column: Optional[str], sheet_name: Optional[str]) -> List[Dict[str, str]]:
    """Читаем Excel, угадываем колонку адреса и подтягиваем персональный номер из первой колонки."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    sheet = workbook[sheet_name] if sheet_name else workbook.active
    all_rows = list(sheet.iter_rows(values_only=True))
    if not all_rows:
        return []

    header = all_rows[0]
    header_names = [cell if isinstance(cell, str) else "" for cell in header]
    data_rows = all_rows[1:]
    num_cols = max(len(r) for r in all_rows if r) if any(all_rows) else 0

    def resolve_column_index(addr_col: str) -> int:
        col = addr_col.strip()
        if col.isdigit():
            return int(col) - 1
        try:
            return column_index_from_string(col) - 1
        except ValueError:
            pass
        for i, name in enumerate(header_names):
            if name.lower() == col.lower():
                return i
        raise ValueError(f"Колонка '{addr_col}' не найдена в Excel.")

    def looks_like_address(value: str) -> bool:
        low = value.lower()
        hints = ("ул", "улица", "пр", "просп", "дом", "д.", "область", "район", "р-н", "шоссе", "пр-д", "пер", "проспект")
        return any(h in low for h in hints) or ("," in value and any(ch.isdigit() for ch in value))

    def personal_index_for(addr_idx: Optional[int]) -> Optional[int]:
        if num_cols == 0:
            return None
        if addr_idx is None:
            return 0 if num_cols > 1 else None
        if addr_idx == 0:
            return 1 if num_cols > 1 else None
        return 0

    def collect_rows(addr_idx: int, personal_idx: Optional[int]) -> List[Dict[str, str]]:
        out: List[Dict[str, str]] = []
        for row in data_rows:
            if row and len(row) > addr_idx and row[addr_idx]:
                addr_val = str(row[addr_idx]).strip()
                personal_val = ""
                if personal_idx is not None and len(row) > personal_idx and row[personal_idx]:
                    personal_val = str(row[personal_idx]).strip()
                out.append({"personal_number": personal_val, "address": addr_val})
        if not out and header and len(header) > addr_idx and header[addr_idx]:
            addr_val = str(header[addr_idx]).strip()
            personal_val = ""
            if personal_idx is not None and len(header) > personal_idx and header[personal_idx]:
                personal_val = str(header[personal_idx]).strip()
            out.append({"personal_number": personal_val, "address": addr_val})
        return out

    col_index: Optional[int] = None
    if address_column:
        col_index = resolve_column_index(address_column)
    elif header and any(isinstance(cell, str) for cell in header):
        inferred = infer_address_field(header_names)
        if inferred:
            col_index = header_names.index(inferred)

    if col_index is not None:
        rows_out = collect_rows(col_index, personal_index_for(col_index))
        if rows_out and _is_header_row(rows_out[0].get("personal_number", ""), rows_out[0].get("address", "")):
            rows_out = rows_out[1:]
        if rows_out:
            return rows_out

    best_idx = None
    best_score = -1.0
    for idx in range(num_cols):
        col_values = [r[idx] for r in all_rows if r and len(r) > idx and r[idx]]
        score = sum(1 for val in col_values if looks_like_address(str(val))) / max(len(col_values), 1)
        if score > best_score:
            best_score = score
            best_idx = idx
    if best_idx is not None and best_score > 0:
        rows_out = collect_rows(best_idx, personal_index_for(best_idx))
        if rows_out and _is_header_row(rows_out[0].get("personal_number", ""), rows_out[0].get("address", "")):
            rows_out = rows_out[1:]
        if rows_out:
            return rows_out

    for idx in range(num_cols):
        col_values = [str(r[idx]).strip() for r in all_rows if r and len(r) > idx and r[idx]]
        if col_values:
            personal_val = str(all_rows[0][0]).strip() if all_rows and all_rows[0] else ""
            rows_final = [{"personal_number": personal_val, "address": val} for val in col_values]
            if rows_final and _is_header_row(rows_final[0].get("personal_number", ""), rows_final[0].get("address", "")):
                rows_final = rows_final[1:]
            return rows_final
    return []

def load_ods_addresses(path: Path, address_column: Optional[str], sheet_name: Optional[str]) -> List[Dict[str, str]]:
    """Читаем LibreOffice ODS без pandas: первая колонка — персональный номер, вторая — адрес."""
    try:
        from odf import text  # type: ignore
        from odf.opendocument import load as odf_load  # type: ignore
        from odf.table import Table, TableCell, TableRow  # type: ignore
    except ImportError as exc:  # noqa: WPS440
        raise ImportError("Для работы с .ods установите odfpy (есть в requirements.txt).") from exc

    doc = odf_load(str(path))
    tables = doc.getElementsByType(Table)
    table = None
    if sheet_name:
        for t in tables:
            if t.getAttribute("name") == sheet_name:
                table = t
                break
    if table is None:
        table = tables[0] if tables else None
    if table is None:
        return []

    def cell_text(cell: TableCell) -> str:
        parts: List[str] = []
        for p in cell.getElementsByType(text.P):
            for node in p.childNodes:
                if node.nodeType == node.TEXT_NODE:
                    parts.append(node.data)
        return "".join(parts).strip()

    def expand_cells(cells: List[TableCell]) -> List[TableCell]:
        expanded: List[TableCell] = []
        for cell in cells:
            repeat = int(cell.getAttribute("numbercolumnsrepeated") or 1)
            expanded.extend([cell] * repeat)
        return expanded

    rows_out: List[Dict[str, str]] = []
    for row in table.getElementsByType(TableRow):
        cells = expand_cells(row.getElementsByType(TableCell))
        if not cells:
            continue
        personal_val = cell_text(cells[0]) if len(cells) > 0 else ""
        addr_val = cell_text(cells[1]) if len(cells) > 1 else (cell_text(cells[0]) if cells else "")
        if address_column:
            # If user specified a column name, we can't map reliably without headers in ODS; skip custom mapping.
            pass
        if not addr_val:
            continue
        rows_out.append({"personal_number": personal_val, "address": addr_val})
    if rows_out and _is_header_row(rows_out[0].get("personal_number", ""), rows_out[0].get("address", "")):
        rows_out = rows_out[1:]
    return rows_out

def load_xml_addresses(path: Path, xpath: str) -> List[Dict[str, str]]:
    """Берём адреса из XML по XPath; ФИО оставляем пустым."""
    tree = ET.parse(path)
    root = tree.getroot()
    query = xpath or ".//address"
    if query.startswith("//"):
        query = "." + query
    addresses: List[Dict[str, str]] = []
    for node in root.findall(query):
        if node.text and node.text.strip():
            addresses.append({"personal_number": "", "address": node.text.strip()})
    return addresses

def load_addresses(path: Path, address_column: Optional[str], sheet_name: Optional[str], xpath: Optional[str]) -> List[Dict[str, str]]:
    """Роутим загрузку по расширению файла."""
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return load_csv_addresses(path, address_column)
    if suffix in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        return load_excel_addresses(path, address_column, sheet_name)
    if suffix == ".ods":
        return load_ods_addresses(path, address_column, sheet_name)
    if suffix == ".xml":
        return load_xml_addresses(path, xpath or ".//address")
    raise ValueError(f"Неподдерживаемое расширение файла: {suffix}")

def clean_label(text: Optional[str]) -> str:
    """Убираем подпись до двоеточия у адреса/телефона."""
    if not text:
        return ""
    pieces = text.split(":", 1)
    return pieces[1].strip() if len(pieces) == 2 else text.strip()

COUNTRY_KEYWORDS = ("россия", "рф", "российская федерация")
REGION_KEYWORDS = ("область", "обл.", "край", "республика", "респ.", "автономн", "ао", "округ", "обл ")
DISTRICT_KEYWORDS = ("район", "р-н")
CITY_KEYWORDS = ("город", "г.", "г ", "гор.", "городской округ", "пгт", "поселок городского типа", "посёлок городского типа")
SETTLEMENT_KEYWORDS = ("село", "деревня", "поселок", "посёлок", "п.", "станица", "аул", "слобода", "хутор", "снт", "днт", "кп")
STREET_KEYWORDS = (
    "улица",
    "ул.",
    "ул ",
    "проспект",
    "пр-т",
    "пр-т.",
    "просп.",
    "просп ",
    "пр-д",
    "проезд",
    "пер.",
    "переулок",
    "шоссе",
    "ш.",
    "бульвар",
    "бул.",
    "б-р",
    "набережная",
    "наб.",
    "площадь",
    "пл.",
    "тракт",
    "аллея",
    "ал.",
)

def is_house(token: str) -> bool:
    """Признаём, похоже ли на номер дома/корпуса."""
    stripped = token.strip()
    if not stripped:
        return False
    if re.fullmatch(r"\d+[а-яa-z\-\/]*", stripped):
        return True
    if re.search(r"(^|\\s)(д\\.?|дом|корп\\.?|к\\.?|стр\\.?|строение)\\s*\\d", stripped.lower()):
        return True
    return False

def extract_house_tokens(address: str) -> List[str]:
    """Выделяем части адреса с цифрами — помогает выбрать подсказку."""
    parts = [p.strip() for p in re.split(r"[;,]", address) if p.strip()]
    house_parts = []
    for p in parts:
        if re.search(r"\d", p):
            house_parts.append(p)
    return house_parts

def classify_token(token: str) -> str:
    """Относим фрагмент адреса к стране/региону/городу/улице/дому."""
    low = token.lower()
    if any(key in low for key in COUNTRY_KEYWORDS):
        return "country"
    if any(key in low for key in REGION_KEYWORDS):
        return "region"
    if any(key in low for key in DISTRICT_KEYWORDS):
        return "district"
    if any(key in low for key in CITY_KEYWORDS):
        return "city"
    if any(key in low for key in SETTLEMENT_KEYWORDS):
        return "settlement"
    if any(key in low for key in STREET_KEYWORDS):
        return "street"
    if is_house(token):
        return "house"
    return "other"

def normalize_address(address: str) -> str:
    """Переставляем компоненты адреса в фиксированный порядок."""
    normalized_tokens: Dict[str, List[str]] = {k: [] for k in ("country", "region", "district", "city", "settlement", "street", "house", "other")}
    raw_tokens = [t.strip() for t in re.split(r"[;,\\n]+", address) if t.strip()]
    for token in raw_tokens:
        kind = classify_token(token)
        normalized_tokens[kind].append(token)

    # Promote unclassified tokens to fill gaps in the expected order
    if not normalized_tokens["city"] and normalized_tokens["other"]:
        normalized_tokens["city"].append(normalized_tokens["other"].pop(0))
    if not normalized_tokens["street"] and normalized_tokens["other"]:
        normalized_tokens["street"].append(normalized_tokens["other"].pop(0))
    if not normalized_tokens["house"]:
        remaining_house = [t for t in normalized_tokens["other"] if is_house(t)]
        for t in remaining_house:
            normalized_tokens["other"].remove(t)
        normalized_tokens["house"].extend(remaining_house)

    ordered_keys = ["country", "region", "district", "city", "settlement", "street", "house", "other"]
    result_parts: List[str] = []
    for key in ordered_keys:
        result_parts.extend(normalized_tokens[key])
    return ", ".join(result_parts)

async def wait_for_results(page, timeout_ms: int) -> None:
    """Ждём либо результат, либо предупреждение об отсутствии участка."""
    try:
        await page.wait_for_selector(".loading", state="attached", timeout=3000)
    except PlaywrightTimeoutError:
        pass
    try:
        await page.wait_for_selector(".loading", state="detached", timeout=timeout_ms)
    except PlaywrightTimeoutError:
        pass

    deadline = time.monotonic() + (timeout_ms / 1000)
    while time.monotonic() < deadline:
        if await page.locator(RESULTS_CONTAINER).count():
            return
        if await page.locator(EMPTY_RESULT_SELECTOR).count():
            return
        if await page.locator(f"text={NO_DATA_TEXT}").count():
            return
        await page.wait_for_timeout(300)
    raise PlaywrightTimeoutError(f"Timeout {timeout_ms}ms waiting for results or empty state")

async def extract_result(page) -> Dict[str, str]:
    """Собираем данные комиссии или фиксируем отсутствие участка."""
    if await page.locator(EMPTY_RESULT_SELECTOR).count() or await page.locator(f"text={NO_DATA_TEXT}").count():
        return {
            "commission_title": "",
            "commission_address": "",
            "commission_phone": "",
            "voting_address": "",
            "voting_phone": "",
            "error": "В БД ЦИК нет данных об избирательном участке",
        }
    commission_title = await page.locator(".find-election-polling-map__header .custom-select__text").inner_text()
    commission_address_raw = await page.locator(".find-election-polling-map__header-info__commission p").inner_text()
    commission_phone_raw = await page.locator(".find-election-polling-map__header-info__commission div").first.inner_text()
    voting_address_raw = await page.locator(".find-election-polling-map__header-info__voting-room p").inner_text()
    voting_phone_raw = await page.locator(".find-election-polling-map__header-info__voting-room div").first.inner_text()

    return {
        "commission_title": commission_title.strip(),
        "commission_address": clean_label(commission_address_raw),
        "commission_phone": clean_label(commission_phone_raw),
        "voting_address": clean_label(voting_address_raw),
        "voting_phone": clean_label(voting_phone_raw),
        "error": "",
    }

async def process_address(page, address: str, timeout_ms: int) -> Dict[str, str]:
    """Вводим адрес, выбираем подсказку, жмём поиск и ждём результат."""
    try:
        tab = page.locator(f'div.tabs div:has-text(\"{ADDRESS_TAB_TEXT}\")')
        if await tab.count():
            await tab.first.click(timeout=2000)
    except Exception:
        pass

    input_locator = page.locator(INPUT_SELECTOR)
    if not await input_locator.count():
        input_locator = page.locator(INPUT_FALLBACK)
    await input_locator.first.fill("")
    await input_locator.first.fill(address)

    await choose_suggestion(page, address, timeout_ms)

    button_locator = page.locator(SUBMIT_SELECTOR)
    if not await button_locator.count():
        button_locator = page.locator(BUTTON_FALLBACK)
    btn = button_locator.first

    # Даем форме время на валидацию и включение кнопки.
    await page.wait_for_timeout(1200)
    clicked = False
    for _ in range(12):  # ~6 секунд ожидания
        try:
            disabled = False
            try:
                disabled = await btn.is_disabled()
            except Exception:
                pass
            classes = (await btn.get_attribute("class")) or ""
            if "disabled" in classes or disabled:
                await page.wait_for_timeout(500)
                continue
            await btn.click(timeout=timeout_ms)
            clicked = True
            break
        except PlaywrightTimeoutError:
            await page.wait_for_timeout(300)
        except Exception:
            await page.wait_for_timeout(300)

    if not clicked:
        try:
            await input_locator.first.press("Enter")
        except Exception:
            pass

    await wait_for_results(page, timeout_ms)
    return await extract_result(page)

async def ensure_form_ready(page, timeout_ms: int) -> None:
    """Проверяем, что вкладка и поле поиска адреса доступны."""
    await page.wait_for_selector(f'div.tabs div:has-text("{ADDRESS_TAB_TEXT}")', timeout=timeout_ms)
    try:
        await page.wait_for_selector(INPUT_SELECTOR, timeout=timeout_ms)
    except PlaywrightTimeoutError:
        await page.wait_for_selector(INPUT_FALLBACK, timeout=timeout_ms)

async def choose_suggestion(page, address: str, timeout_ms: int) -> None:
    """Кликает подходящую подсказку в .dropdown, если она есть."""
    dropdown = page.locator(".dropdown div")
    try:
        await dropdown.first.wait_for(state="visible", timeout=min(timeout_ms, 2000))
    except PlaywrightTimeoutError:
        return

    house_tokens = extract_house_tokens(address)
    option_to_click = None
    if house_tokens:
        for token in house_tokens:
            candidates = dropdown.filter(has_text=re.escape(token))
            if await candidates.count():
                option_to_click = candidates.first
                break
    if not option_to_click:
        option_to_click = dropdown.first
    try:
        await option_to_click.click(timeout=2000)
    except Exception:
        pass

async def dismiss_info_modal(page, timeout_ms: int) -> None:
    """Закрываем модальное уведомление, если оно мешает вводу."""
    # Закрываем возможное модальное окно с кнопкой вроде "Ознакомлен"/"Понятно".
    selectors = [
        'button:has-text("Ознакомлен")',
        'button:has-text("Ознакомлена")',
        'button:has-text("Понятно")',
        ".g-modal__footer button",
    ]
    for sel in selectors:
        try:
            modal_btn = page.locator(sel)
            if await modal_btn.count():
                await modal_btn.first.click(timeout=2000)
                await page.wait_for_timeout(500)
                break
        except PlaywrightTimeoutError:
            continue
        except Exception:
            continue

def get_iframe(page):
    """Находим iframe с сервисом поиска участка."""
    for frame in page.frames:
        if "find-polling-station" in (frame.url or ""):
            return frame
    return None

async def navigate_with_fallback(page, url: str, timeout_ms: int) -> str:
    """Открываем страницу сервиса, при отказе https пробуем http."""
    # Открыть URL, при ошибке ERR_CONNECTION_REFUSED на https попробовать http.
    # Возвращает фактически открытую ссылку.
    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=timeout_ms)
        return url
    except Exception as exc:  # noqa: BLE001
        msg = str(exc)
        if "ERR_CONNECTION_REFUSED" in msg and url.startswith("https://"):
            http_url = "http://" + url[len("https://") :]
            await page.goto(http_url, wait_until="domcontentloaded", timeout=timeout_ms)
            return http_url
        raise

async def run_scraper(
    url: str,
    addresses: Iterable[Dict[str, str]],
    headless: bool,
    timeout_ms: int,
    delay: float,
    proxy: Optional[str],
) -> List[Dict[str, str]]:
    """Основной цикл Playwright: перебираем адреса, собираем результаты."""
    addr_list = list(addresses)
    results: List[Dict[str, str]] = []
    total = len(addr_list)

    def identity(address: Dict[str, str]) -> str:
        return address.get("personal_number") or address.get("voter_name", "")

    def show_progress(done: int) -> None:
        percent = (done / total) * 100 if total else 100
        bar_length = 30
        filled = int(bar_length * done / total) if total else bar_length
        bar = "#" * filled + "." * (bar_length - filled)
        sys.stdout.write(f"\r[{bar}] {done}/{total} ({percent:5.1f}%)")
        sys.stdout.flush()

    async with async_playwright() as p:
        launch_kwargs = {"headless": headless}
        if proxy:
            launch_kwargs["proxy"] = {"server": proxy}
        browser = await p.chromium.launch(**launch_kwargs)
        page = await browser.new_page()
        nav_timeout = max(timeout_ms, 60000)
        try:
            effective_url = await navigate_with_fallback(page, url, nav_timeout)
            await dismiss_info_modal(page, timeout_ms)
            frame = get_iframe(page)
            if not frame:
                raise RuntimeError("Не найден iframe find-polling-station")
            await ensure_form_ready(frame, timeout_ms)
        except Exception as exc:  # noqa: BLE001
            error = f"Не удалось открыть страницу {url}: {exc}"
            for address in addr_list:
                person = identity(address)
                results.append(
                    {
                        "personal_number": person,
                        "input_address": address["input_address"],
                        "normalized_address": address["normalized_address"],
                        "commission_title": "",
                        "commission_address": "",
                        "commission_phone": "",
                        "voting_address": "",
                        "voting_phone": "",
                        "error": error,
                    }
                )
            await browser.close()
            show_progress(total)
            return results
        page.set_default_timeout(timeout_ms)
        show_progress(0)
        for idx, address in enumerate(addr_list, start=1):
            label = f"[{idx}] {address['normalized_address']}"
            print(f"{label} ...", end=" ", flush=True)
            try:
                if page.is_closed():
                    page = await browser.new_page()
                await page.goto(effective_url, wait_until="domcontentloaded", timeout=nav_timeout)
                await dismiss_info_modal(page, timeout_ms)
                frame = get_iframe(page)
                if not frame:
                    raise RuntimeError("Не найден iframe find-polling-station")
                await ensure_form_ready(frame, timeout_ms)
                data = await process_address(frame, address["normalized_address"], timeout_ms)
                if data.get("error"):
                    print(data["error"])
                else:
                    print("ok")
                person = identity(address)
                results.append(
                    {
                        "personal_number": person,
                        "input_address": address["input_address"],
                        "normalized_address": address["normalized_address"],
                        **data,
                        "error": data.get("error", ""),
                    }
                )
            except PlaywrightTimeoutError:
                person = identity(address)
                results.append(
                    {
                        "personal_number": person,
                        "input_address": address["input_address"],
                        "normalized_address": address["normalized_address"],
                        "commission_title": "",
                        "commission_address": "",
                        "commission_phone": "",
                        "voting_address": "",
                        "voting_phone": "",
                        "error": "Не дождался ответа от страницы",
                    }
                )
                print("timeout")
            except Exception as exc:  # noqa: BLE001
                person = identity(address)
                results.append(
                    {
                        "personal_number": person,
                        "input_address": address["input_address"],
                        "normalized_address": address["normalized_address"],
                        "commission_title": "",
                        "commission_address": "",
                        "commission_phone": "",
                        "voting_address": "",
                        "voting_phone": "",
                        "error": str(exc),
                    }
                )
                print(f"error: {exc}")
            if delay:
                await page.wait_for_timeout(int(delay * 1000))
            show_progress(idx)
        await browser.close()
    print()  # перенос строки после прогресса
    return results

def write_results(path: Path, rows: List[Dict[str, str]]) -> None:
    """Сохраняем результат в CSV с BOM для Excel."""
    fieldnames = [
        "personal_number",
        "input_address",
        "normalized_address",
        "commission_title",
        "commission_address",
        "commission_phone",
        "voting_address",
        "voting_phone",
        "error",
    ]
    # utf-8-sig добавляет BOM, чтобы Excel корректно открывал русский текст без кракозябр.
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)

def parse_args(argv: List[str]) -> argparse.Namespace:
    """Разбираем аргументы CLI."""
    parser = argparse.ArgumentParser(description="Парсер избирательных участков по адресу.")
    parser.add_argument("input_file", type=Path, help="Путь к файлу CSV/XLSX/ODS/XML с адресами.")
    parser.add_argument("--url", required=True, help="URL страницы 'Найти свой избирательный участок'.")
    parser.add_argument("--output", type=Path, default=Path("polling_results.csv"), help="Путь для сохранения CSV результата.")
    parser.add_argument("--address-column", help="Название колонки с адресом (если нет, берется первая подходящая).")
    parser.add_argument("--sheet", help="Название листа Excel/ODS (по умолчанию первый).")
    parser.add_argument("--xpath", help="XPath для выборки адресов из XML (по умолчанию .//address).")
    parser.add_argument("--timeout", type=int, default=20000, help="Таймаут ожидания ответа страницы в мс.")
    parser.add_argument("--delay", type=float, default=0.0, help="Пауза между запросами, секунды.")
    parser.add_argument("--headful", action="store_true", help="Открывать браузер в видимом режиме (по умолчанию headless).")
    parser.add_argument("--no-normalize", action="store_true", help="Не менять порядок компонентов адреса (по умолчанию нормализуется).")
    parser.add_argument("--proxy", help="Прокси для Playwright, формат http://user:pass@host:port или socks5://host:port.")
    return parser.parse_args(argv)

def main(argv: List[str]) -> None:
    """Точка входа: читаем входные адреса, запускаем браузер и сохраняем CSV."""
    args = parse_args(argv)
    addresses = load_addresses(args.input_file, args.address_column, args.sheet, args.xpath)
    if not addresses:
        print("Адреса не найдены в исходном файле.", file=sys.stderr)
        sys.exit(1)
    prepared = []
    for item in addresses:
        addr_val = item["address"]
        person = item.get("personal_number") or item.get("voter_name", "")
        prepared.append(
            {
                "personal_number": person,
                "input_address": addr_val,
                "normalized_address": normalize_address(addr_val) if not args.no_normalize else addr_val.strip(),
            }
        )
    print(f"Найдено адресов: {len(prepared)}")
    results = asyncio.run(run_scraper(args.url, prepared, not args.headful, args.timeout, args.delay, args.proxy))
    write_results(args.output, results)
    print(f"Сохранено: {args.output}")

if __name__ == "__main__":
    main(sys.argv[1:])
