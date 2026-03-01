from __future__ import annotations

import argparse
import os
import sys
from dataclasses import dataclass
from datetime import datetime
from typing import Any, Iterable, Literal, Sequence

from dotenv import load_dotenv
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build


SheetsMajorDimension = Literal["ROWS", "COLUMNS"]
ValueInputOption = Literal["RAW", "USER_ENTERED"]


@dataclass(frozen=True, slots=True)
class GoogleSheetsConfig:
    spreadsheet_id: str
    service_account_file: str
    scopes: tuple[str, ...] = ("https://www.googleapis.com/auth/spreadsheets",)


class GoogleSheetsCRUD:
    """
    Минимальный OOP-обёртка-клиент для Google Sheets API (service account).

    CRUD в контексте Sheets:
    - Create: append values, add sheet
    - Read: get values
    - Update: update values
    - Delete: clear range, delete rows/sheet
    """

    def __init__(self, config: GoogleSheetsConfig) -> None:
        self._config = config
        self._creds = Credentials.from_service_account_file(
            config.service_account_file, scopes=list(config.scopes)
        )
        self._service = build("sheets", "v4", credentials=self._creds, cache_discovery=False)

    @property
    def spreadsheet_id(self) -> str:
        return self._config.spreadsheet_id

    def read_values(
        self,
        range_a1: str,
        *,
        major_dimension: SheetsMajorDimension = "ROWS",
        value_render_option: str = "UNFORMATTED_VALUE",
        date_time_render_option: str = "SERIAL_NUMBER",
    ) -> list[list[Any]]:
        """
        Read (R): читает значения по A1-диапазону (например, 'Sheet1!A1:C10' или 'Sheet1').
        """
        resp = (
            self._service.spreadsheets()
            .values()
            .get(
                spreadsheetId=self.spreadsheet_id,
                range=range_a1,
                majorDimension=major_dimension,
                valueRenderOption=value_render_option,
                dateTimeRenderOption=date_time_render_option,
            )
            .execute()
        )
        return list(resp.get("values", []))

    def read_all(self, sheet_name: str) -> list[list[Any]]:
        """
        Read (R): читает все занятые ячейки листа (используется range='SheetName').
        """
        return self.read_values(sheet_name)

    def append_values(
        self,
        range_a1: str,
        values: Sequence[Sequence[Any]],
        *,
        value_input_option: ValueInputOption = "USER_ENTERED",
        insert_data_option: str = "INSERT_ROWS",
    ) -> dict[str, Any]:
        """
        Create (C): добавляет строки/значения (обычно range вида 'Sheet1!A1' или 'Sheet1!A:A').
        """
        body = {"values": [list(row) for row in values]}
        return (
            self._service.spreadsheets()
            .values()
            .append(
                spreadsheetId=self.spreadsheet_id,
                range=range_a1,
                valueInputOption=value_input_option,
                insertDataOption=insert_data_option,
                body=body,
            )
            .execute()
        )

    def update_values(
        self,
        range_a1: str,
        values: Sequence[Sequence[Any]],
        *,
        value_input_option: ValueInputOption = "USER_ENTERED",
    ) -> dict[str, Any]:
        """
        Update (U): перезаписывает значения в диапазоне.
        """
        body = {"values": [list(row) for row in values]}
        return (
            self._service.spreadsheets()
            .values()
            .update(
                spreadsheetId=self.spreadsheet_id,
                range=range_a1,
                valueInputOption=value_input_option,
                body=body,
            )
            .execute()
        )

    def clear_range(self, range_a1: str) -> dict[str, Any]:
        """
        Delete (D): очищает значения в диапазоне (без удаления строк/столбцов).
        """
        return (
            self._service.spreadsheets()
            .values()
            .clear(spreadsheetId=self.spreadsheet_id, range=range_a1, body={})
            .execute()
        )

    def get_sheet_id(self, sheet_name: str) -> int:
        """
        Вспомогательный метод: получить sheetId по названию вкладки.
        """
        meta = (
            self._service.spreadsheets()
            .get(spreadsheetId=self.spreadsheet_id, includeGridData=False)
            .execute()
        )
        for sh in meta.get("sheets", []):
            props = sh.get("properties", {})
            if props.get("title") == sheet_name:
                return int(props["sheetId"])
        raise ValueError(f"Лист не найден: {sheet_name!r}")

    def batch_update(self, requests: Sequence[dict[str, Any]]) -> dict[str, Any]:
        """
        Низкоуровневый доступ к spreadsheets.batchUpdate.
        """
        return (
            self._service.spreadsheets()
            .batchUpdate(spreadsheetId=self.spreadsheet_id, body={"requests": list(requests)})
            .execute()
        )

    def add_sheet(self, title: str, *, rows: int = 1000, cols: int = 26) -> dict[str, Any]:
        """
        Create (C): создать новую вкладку.
        """
        return self.batch_update(
            [
                {
                    "addSheet": {
                        "properties": {
                            "title": title,
                            "gridProperties": {"rowCount": rows, "columnCount": cols},
                        }
                    }
                }
            ]
        )

    def delete_sheet(self, sheet_id: int) -> dict[str, Any]:
        """
        Delete (D): удалить вкладку по sheetId.
        """
        return self.batch_update([{"deleteSheet": {"sheetId": int(sheet_id)}}])

    def delete_rows(self, sheet_id: int, start_index: int, end_index: int) -> dict[str, Any]:
        """
        Delete (D): удалить строки [start_index, end_index) по нулевой индексации API.
        Пример: удалить 2-ю строку (UI) => start_index=1, end_index=2.
        """
        if start_index < 0 or end_index < 0 or end_index <= start_index:
            raise ValueError("Некорректный диапазон строк для удаления.")
        return self.batch_update(
            [
                {
                    "deleteDimension": {
                        "range": {
                            "sheetId": int(sheet_id),
                            "dimension": "ROWS",
                            "startIndex": int(start_index),
                            "endIndex": int(end_index),
                        }
                    }
                }
            ]
        )

    def merge_cells(
        self,
        sheet_id: int,
        start_row: int,
        end_row: int,
        start_col: int,
        end_col: int,
        *,
        merge_type: str = "MERGE_ALL",
    ) -> dict[str, Any]:
        """Объединить ячейки в диапазоне (индексы с 0)."""
        return self.batch_update(
            [
                {
                    "mergeCells": {
                        "range": {
                            "sheetId": sheet_id,
                            "startRowIndex": start_row,
                            "endRowIndex": end_row,
                            "startColumnIndex": start_col,
                            "endColumnIndex": end_col,
                        },
                        "mergeType": merge_type,
                    }
                }
            ]
        )

    def format_cells(
        self,
        sheet_id: int,
        start_row: int,
        end_row: int,
        start_col: int,
        end_col: int,
        *,
        bold: bool | None = None,
        font_size: int | None = None,
        bg_red: float | None = None,
        bg_green: float | None = None,
        bg_blue: float | None = None,
        fg_red: float | None = None,
        fg_green: float | None = None,
        fg_blue: float | None = None,
    ) -> dict[str, Any]:
        """
        Применить форматирование к диапазону (индексы с 0).
        Цвета — числа 0.0–1.0 (RGB).
        """
        fmt: dict[str, Any] = {}
        if bold is not None or font_size is not None or fg_red is not None:
            fmt["textFormat"] = {}
            if bold is not None:
                fmt["textFormat"]["bold"] = bold
            if font_size is not None:
                fmt["textFormat"]["fontSize"] = font_size
            if fg_red is not None and fg_green is not None and fg_blue is not None:
                fmt["textFormat"]["foregroundColor"] = {
                    "red": fg_red,
                    "green": fg_green,
                    "blue": fg_blue,
                }
        if bg_red is not None and bg_green is not None and bg_blue is not None:
            fmt["backgroundColor"] = {
                "red": bg_red,
                "green": bg_green,
                "blue": bg_blue,
            }
        if not fmt:
            return {}
        field_parts: list[str] = []
        if "backgroundColor" in fmt:
            field_parts.append("userEnteredFormat.backgroundColor")
        if "textFormat" in fmt:
            for k in fmt["textFormat"]:
                field_parts.append(f"userEnteredFormat.textFormat.{k}")
        fields = ",".join(field_parts)
        return self.batch_update(
            [
                {
                    "repeatCell": {
                        "range": {
                            "sheetId": sheet_id,
                            "startRowIndex": start_row,
                            "endRowIndex": end_row,
                            "startColumnIndex": start_col,
                            "endColumnIndex": end_col,
                        },
                        "cell": {"userEnteredFormat": fmt},
                        "fields": f"userEnteredFormat({fields})",
                    }
                }
            ]
        )


def _format_table(values: list[list[Any]]) -> str:
    if not values:
        return "<пусто>"

    rows = [[("" if v is None else str(v)) for v in row] for row in values]
    col_count = max((len(r) for r in rows), default=0)
    for r in rows:
        if len(r) < col_count:
            r.extend([""] * (col_count - len(r)))

    widths = [0] * col_count
    for r in rows:
        for i, cell in enumerate(r):
            widths[i] = max(widths[i], len(cell))
    widths = [min(w, 40) for w in widths]

    def clip(s: str, w: int) -> str:
        return s if len(s) <= w else (s[: max(0, w - 1)] + "…")

    out_lines: list[str] = []
    for r in rows:
        out_lines.append(
            " | ".join(clip(r[i], widths[i]).ljust(widths[i]) for i in range(col_count)).rstrip()
        )
    return "\n".join(out_lines)


def _default_credentials_path() -> str:
    # Ожидаем, что JSON-ключ лежит рядом с модулем/в корне проекта.
    return os.environ.get("GOOGLE_SERVICE_ACCOUNT_FILE", "excel-factory-488805-bbd794debfc7.json")


def main(argv: Iterable[str] | None = None) -> int:
    # Загружаем .env из текущей директории (если есть)
    load_dotenv()

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description="Проверка чтения Google Таблицы через service account.")
    parser.add_argument(
        "--spreadsheet-id",
        default=os.environ.get("GOOGLE_SPREADSHEET_ID", ""),
        help="ID таблицы (можно также через переменную окружения GOOGLE_SPREADSHEET_ID).",
    )
    parser.add_argument(
        "--sheet",
        default=os.environ.get("GOOGLE_SHEET_NAME", "Sheet1"),
        help="Название вкладки (по умолчанию Sheet1).",
    )
    parser.add_argument(
        "--credentials",
        default=_default_credentials_path(),
        help="Путь к service account JSON (по умолчанию берётся из GOOGLE_SERVICE_ACCOUNT_FILE).",
    )
    args = parser.parse_args(list(argv) if argv is not None else None)

    if not args.spreadsheet_id:
        print("Не задан spreadsheet id. Передай --spreadsheet-id или задай GOOGLE_SPREADSHEET_ID.")
        return 2

    client = GoogleSheetsCRUD(
        GoogleSheetsConfig(
            spreadsheet_id=args.spreadsheet_id,
            service_account_file=args.credentials,
        )
    )

    sheet_name = args.sheet.strip()
    test_row = ["DEMO", datetime.now().isoformat(timespec="seconds")]
    # append: в URL передаётся диапазон вида Sheet1!A1:E1 (пример из доки), не A:B
    range_sheet = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    client.append_values(f"{range_sheet}!A1:B1", [test_row])
    print("Записана тестовая строка:", test_row)

    values = client.read_all(f"'{sheet_name}'")
    print("Текущее содержимое листа:")
    print(_format_table(values))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

