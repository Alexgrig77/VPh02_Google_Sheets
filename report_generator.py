"""
Генератор случайных отчётов с записью в Google Таблицу и автоформатированием.
Использует google_sheets.py для записи и оформления (цвета, шрифты, объединение ячеек).
"""

from __future__ import annotations

import os
import random
from datetime import datetime, timedelta
from typing import Callable
from tkinter import Button, Entry, Frame, Label, Tk, messagebox
from tkinter.scrolledtext import ScrolledText

from dotenv import load_dotenv

from google_sheets import GoogleSheetsConfig, GoogleSheetsCRUD

load_dotenv()

# Случайные данные для генерации отчёта
REPORT_TITLES = (
    "Еженедельный отчёт",
    "Сводка за период",
    "Операционный отчёт",
    "Отчёт по показателям",
    "Итоговый отчёт",
)
METRICS = (
    ("Выручка", "тыс. руб.", "План выполнен"),
    ("Расходы", "тыс. руб.", "В пределах сметы"),
    ("Посещаемость", "чел.", "Рост к прошлому периоду"),
    ("Конверсия", "%", "Целевой уровень"),
    ("Средний чек", "руб.", "Стабильно"),
    ("Новые клиенты", "шт.", "Выше плана"),
    ("Возвраты", "шт.", "Минимальные"),
    ("Оценка качества", "балл", "Выше 4.5"),
)
NUM_DATA_ROWS = 6
NUM_COLS = 3  # Показатель, Значение, Примечание


def _default_credentials_path() -> str:
    return os.environ.get(
        "GOOGLE_SERVICE_ACCOUNT_FILE", "excel-factory-488805-bbd794debfc7.json"
    )


def generate_report_data() -> list[list[str]]:
    """Формирует случайный отчёт: заголовок, шапка таблицы, строки данных."""
    title = random.choice(REPORT_TITLES)
    report_date = (datetime.now() - timedelta(days=random.randint(0, 30))).strftime(
        "%d.%m.%Y"
    )
    header_row = ["Показатель", "Значение", "Примечание"]
    rows: list[list[str]] = [
        [f"{title} — {report_date}"],
        [],
        header_row,
    ]
    chosen = random.sample(list(METRICS), min(NUM_DATA_ROWS, len(METRICS)))
    for name, unit, note in chosen:
        value = (
            random.randint(100, 9999)
            if unit in ("тыс. руб.", "руб.", "чел.", "шт.")
            else f"{random.uniform(1, 99):.1f}"
        )
        rows.append([name, f"{value} {unit}", note])
    return rows


def _ensure_columns(row: list[str]) -> list[str]:
    while len(row) < NUM_COLS:
        row.append("")
    return row[:NUM_COLS]


def write_report_with_format(
    client: GoogleSheetsCRUD,
    sheet_name: str,
    data: list[list[str]],
    log_callback: Callable[[str], None] | None = None,
) -> None:
    """
    Записывает данные отчёта и применяет форматирование:
    объединение ячейки заголовка, цвет фона, жирный шрифт, разный стиль шапки и данных.
    """
    def log(msg: str) -> None:
        if log_callback:
            log_callback(msg)

    # Нормализуем строки до NUM_COLS столбцов
    normalized = []
    for r in data:
        normalized.append(_ensure_columns(list(r)) if isinstance(r, (list, tuple)) else [str(r)])
    data = normalized

    # Размер таблицы: одна колонка для заголовка (объединённая), потом NUM_COLS
    total_rows = len(data)
    range_sheet = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    range_a1 = f"{range_sheet}!A1"

    # Записываем значения (перезапись)
    client.update_values(range_a1, data, value_input_option="USER_ENTERED")
    log("Данные записаны.")

    try:
        sheet_id = client.get_sheet_id(sheet_name)
    except ValueError as e:
        log(f"Ошибка: {e}")
        return

    # Запросы форматирования через batch_update
    requests: list[dict] = []

    # 1) Объединить ячейки заголовка (первая строка, все столбцы)
    requests.append({
        "mergeCells": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": 0,
                "endRowIndex": 1,
                "startColumnIndex": 0,
                "endColumnIndex": NUM_COLS,
            },
            "mergeType": "MERGE_ALL",
        }
    })

    # 2) Стиль заголовка: жирный, крупный шрифт, фон
    requests.append({
        "repeatCell": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": 0,
                "endRowIndex": 1,
                "startColumnIndex": 0,
                "endColumnIndex": NUM_COLS,
            },
            "cell": {
                "userEnteredFormat": {
                    "backgroundColor": {"red": 0.2, "green": 0.4, "blue": 0.8},
                    "textFormat": {
                        "bold": True,
                        "fontSize": 14,
                        "foregroundColor": {"red": 1, "green": 1, "blue": 1},
                    },
                }
            },
            "fields": "userEnteredFormat(backgroundColor,textFormat(bold,fontSize,foregroundColor))",
        }
    })

    # 3) Стиль шапки таблицы (строка с "Показатель", "Значение", "Примечание")
    header_row_index = 2
    requests.append({
        "repeatCell": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": header_row_index,
                "endRowIndex": header_row_index + 1,
                "startColumnIndex": 0,
                "endColumnIndex": NUM_COLS,
            },
            "cell": {
                "userEnteredFormat": {
                    "backgroundColor": {"red": 0.85, "green": 0.85, "blue": 0.85},
                    "textFormat": {"bold": True, "fontSize": 11},
                }
            },
            "fields": "userEnteredFormat(backgroundColor,textFormat(bold,fontSize))",
        }
    })

    # 4) Чередование фона строк данных (светло-серый / белый)
    data_start = header_row_index + 1
    for i in range(data_start, total_rows):
        bg = (0.95, 0.95, 0.95) if (i - data_start) % 2 == 1 else (1, 1, 1)
        requests.append({
            "repeatCell": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": i,
                    "endRowIndex": i + 1,
                    "startColumnIndex": 0,
                    "endColumnIndex": NUM_COLS,
                },
                "cell": {
                    "userEnteredFormat": {
                        "backgroundColor": {"red": bg[0], "green": bg[1], "blue": bg[2]},
                    }
                },
                "fields": "userEnteredFormat.backgroundColor",
            }
        })

    client.batch_update(requests)
    log("Форматирование применено (заголовок объединён, цвета, шрифты).")


def main() -> None:
    root = Tk()
    root.title("Генератор отчётов → Google Таблицы")
    root.minsize(480, 360)
    root.geometry("560x420")

    # Конфиг из .env по умолчанию
    default_id = os.environ.get("GOOGLE_SPREADSHEET_ID", "")
    default_sheet = os.environ.get("GOOGLE_SHEET_NAME", "Отчёты")
    default_creds = _default_credentials_path()

    frame = Frame(root, padx=12, pady=12)
    frame.pack(fill="both", expand=True)

    Label(frame, text="ID таблицы:").grid(row=0, column=0, sticky="w", pady=(0, 4))
    entry_spreadsheet_id = Entry(frame, width=50)
    entry_spreadsheet_id.insert(0, default_id)
    entry_spreadsheet_id.grid(row=1, column=0, sticky="ew", pady=(0, 8))

    Label(frame, text="Имя листа:").grid(row=2, column=0, sticky="w", pady=(0, 4))
    entry_sheet_name = Entry(frame, width=50)
    entry_sheet_name.insert(0, default_sheet)
    entry_sheet_name.grid(row=3, column=0, sticky="ew", pady=(0, 8))

    Label(frame, text="Файл учётных данных (JSON):").grid(row=4, column=0, sticky="w", pady=(0, 4))
    entry_credentials = Entry(frame, width=50)
    entry_credentials.insert(0, default_creds)
    entry_credentials.grid(row=5, column=0, sticky="ew", pady=(0, 8))

    log_area = ScrolledText(frame, height=10, width=60, state="disabled")
    log_area.grid(row=6, column=0, sticky="nsew", pady=(8, 8))
    frame.columnconfigure(0, weight=1)
    frame.rowconfigure(6, weight=1)

    def log(msg: str) -> None:
        log_area.configure(state="normal")
        log_area.insert("end", msg + "\n")
        log_area.see("end")
        log_area.configure(state="disabled")

    def on_generate() -> None:
        spreadsheet_id = entry_spreadsheet_id.get().strip()
        sheet_name = entry_sheet_name.get().strip()
        creds_path = entry_credentials.get().strip()
        if not spreadsheet_id:
            messagebox.showerror("Ошибка", "Укажите ID таблицы.")
            return
        if not sheet_name:
            messagebox.showerror("Ошибка", "Укажите имя листа.")
            return
        if not os.path.isfile(creds_path):
            messagebox.showerror("Ошибка", f"Файл учётных данных не найден: {creds_path}")
            return
        log("Генерация отчёта...")
        data = generate_report_data()
        log(f"Строк: {len(data)}")
        try:
            config = GoogleSheetsConfig(
                spreadsheet_id=spreadsheet_id,
                service_account_file=creds_path,
            )
            client = GoogleSheetsCRUD(config)
            write_report_with_format(client, sheet_name, data, log_callback=log)
            messagebox.showinfo("Готово", "Отчёт записан и отформатирован.")
        except Exception as e:
            log(f"Ошибка: {e}")
            messagebox.showerror("Ошибка", str(e))

    btn = Button(frame, text="Сгенерировать и записать отчёт", command=on_generate)
    btn.grid(row=7, column=0, pady=(0, 8))

    root.mainloop()


if __name__ == "__main__":
    main()
