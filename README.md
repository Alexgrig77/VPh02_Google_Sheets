# Google Sheets CRUD (Service Account)

Минимальный Python-модуль для CRUD-операций с Google Таблицами через Google Sheets API, подключение через **service account** (JSON-ключ лежит в проекте).

## Стек

- Python 3.11+
- `google-api-python-client`, `google-auth`

## Установка

```bash
python -m pip install -r requirements.txt
```

## Быстрая проверка чтения (entrypoint внизу модуля)

Передайте ID таблицы и название вкладки:

```bash
python google_sheets.py --spreadsheet-id "<SPREADSHEET_ID>" --sheet "Sheet1"
```

Или через переменные окружения:

- `GOOGLE_SPREADSHEET_ID`
- `GOOGLE_SHEET_NAME` (опционально)
- `GOOGLE_SERVICE_ACCOUNT_FILE` (опционально; по умолчанию используется `excel-factory-488805-bbd794debfc7.json`)

Важно: таблица должна быть расшарена на email сервисного аккаунта (поле `client_email` внутри JSON).

## Генератор отчётов (tkinter)

Приложение `report_generator.py` генерирует случайные отчёты и записывает их в указанную таблицу с автоформатированием (объединение ячейки заголовка, цвета, жирный шрифт, чередование строк).

Запуск:

```bash
python report_generator.py
```

В окне укажите ID таблицы, имя листа и путь к JSON учётных данных (или оставьте значения из `.env`), нажмите «Сгенерировать и записать отчёт». Используются те же переменные окружения, что и для `google_sheets.py`.

