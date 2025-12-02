# EPL (Electoral Precinct Lookup)

Консольный парсер, который:
- читает адреса и ФИО из CSV/XLSX/XML;
- приводит адрес к фиксированному порядку компонентов;
- автоматически вводит адрес в сервис ЦИК и выбирает подсказку;
- закрывает мешающие модальные окна;
- снимает данные комиссии и помещения для голосования;
- сохраняет результат в CSV (utf-8-sig) с полями `voter_name`, `input_address`, `normalized_address`, `commission_*`, `voting_*`, `error`.

## Требования
- Python 3.9+
- Playwright + Chromium: `pip install -r requirements.txt` и `python -m playwright install chromium`

## Запуск
```
python3 polling_parser.py addressdata.xlsx \
  --url http://www.cikrf.ru/digital-services/nayti-svoy-izbiratelnyy-uchastok/ \
  --sheet Лист1 \
  --address-column 2 \
  --output polling_results.csv \
  --timeout 90000
```
Ключи:
- `--headful` — открыть браузер визуально (по умолчанию скрытый).
- `--proxy` — прокси для Playwright (http/https/socks).
- `--no-normalize` — не переставлять компоненты адреса.

## Результаты
На каждый адрес формируется строка с ФИО, исходным и нормализованным адресом, данными комиссии/помещения и полем `error` (включая сообщение об отсутствии участка или сетевые ошибки). Прогресс отображается в консоли.
