import argparse
import os
import sqlite3
from typing import Any, Dict, List, Optional

from dotenv import load_dotenv

from db import (
    DEFAULT_CATEGORY,
    SHEET_COLUMNS,
    _ensure_grid_capacity,
    _parse_row_id,
    _record_to_sheet_row,
    _safe_sheet_float,
    _with_gsheets_retry,
    get_worksheet,
    normalize_category,
    normalize_currency,
    normalize_supplier,
    normalize_unit,
)

DEFAULT_SQLITE_PATH = "prices.db"


def read_sqlite_items(sqlite_path: str = DEFAULT_SQLITE_PATH) -> List[Dict[str, Any]]:
    """Reads all item rows from local SQLite DB, ignoring any legacy quantity column."""
    if not os.path.exists(sqlite_path):
        raise FileNotFoundError(f"SQLite файл не найден: {sqlite_path}")

    conn = sqlite3.connect(sqlite_path)
    conn.row_factory = sqlite3.Row
    try:
        cursor = conn.cursor()
        cursor.execute("PRAGMA table_info(items)")
        columns = {row["name"] for row in cursor.fetchall()}
        if not columns:
            return []

        id_expr = "id" if "id" in columns else "NULL AS id"
        cat_expr = (
            "category" if "category" in columns else f"'{DEFAULT_CATEGORY}' AS category"
        )
        cursor.execute(
            f"""
            SELECT {id_expr}, updated_at, supplier, {cat_expr}, item_name, unit,
                   price_no_vat, price_with_vat, currency
            FROM items
            ORDER BY id ASC
            """
        )

        records_by_name: Dict[str, Dict[str, Any]] = {}
        ordered_keys: List[str] = []
        used_ids = set()

        for row in cursor.fetchall():
            item_name = str(row["item_name"] or "").strip()
            if not item_name:
                continue

            key = item_name.casefold()
            parsed_id = _parse_row_id(row["id"])
            if parsed_id is not None and parsed_id not in used_ids:
                used_ids.add(parsed_id)
            else:
                parsed_id = None

            rec = {
                "id": parsed_id,
                "updated_at": str(row["updated_at"] or "").strip(),
                "supplier": normalize_supplier(row["supplier"]),
                "category": normalize_category(row["category"], DEFAULT_CATEGORY),
                "item_name": item_name,
                "unit": normalize_unit(row["unit"], default="шт") or "шт",
                "price_no_vat": _safe_sheet_float(row["price_no_vat"]),
                "price_with_vat": _safe_sheet_float(row["price_with_vat"]),
                "currency": normalize_currency(row["currency"], default="UAH"),
            }
            if key in records_by_name:
                if records_by_name[key]["id"] is not None:
                    rec["id"] = records_by_name[key]["id"]
                records_by_name[key] = rec
            else:
                records_by_name[key] = rec
                ordered_keys.append(key)

        next_id = (max(used_ids) + 1) if used_ids else 1
        result: List[Dict[str, Any]] = []
        for key in ordered_keys:
            rec = records_by_name[key]
            if rec["id"] is None:
                rec["id"] = next_id
                next_id += 1
            result.append(rec)
        return result
    finally:
        conn.close()


def migrate_sqlite_to_gsheets(
    sqlite_path: str = DEFAULT_SQLITE_PATH,
    sheet_id: Optional[str] = None,
    worksheet_name: Optional[str] = None,
    worksheet: Optional[Any] = None,
    overwrite: bool = False,
) -> Dict[str, int]:
    """
    Uploads all items and headers from SQLite to Google Sheets in a single batch call.
    Refuses to overwrite a non-empty Google Sheet unless overwrite=True (--force).
    """
    records = read_sqlite_items(sqlite_path)
    ws = (
        worksheet
        if worksheet is not None
        else get_worksheet(sheet_id=sheet_id, worksheet_name=worksheet_name)
    )

    existing_values = _with_gsheets_retry(ws.get_all_values)
    prev_row_count = len(existing_values)
    existing_data_rows = sum(
        1 for row in existing_values[1:] if any(str(c).strip() for c in row)
    )
    if existing_data_rows > 0 and not overwrite:
        raise RuntimeError(
            f"Целевая Google Таблица уже содержит {existing_data_rows} записей "
            f"(в SQLite: {len(records)}). Чтобы предотвратить потерю данных, "
            "перезапись заблокирована. Передайте флаг --force (или overwrite=True), "
            "если вы точно хотите полностью заменить данные в таблице."
        )

    matrix = [SHEET_COLUMNS] + [_record_to_sheet_row(r) for r in records]
    _ensure_grid_capacity(ws, len(matrix), len(SHEET_COLUMNS))
    _with_gsheets_retry(
        lambda: ws.update(
            values=matrix,
            range_name=f"A1:I{len(matrix)}",
            value_input_option="RAW",
        )
    )
    if prev_row_count > len(matrix):
        _with_gsheets_retry(
            lambda: ws.batch_clear([f"A{len(matrix) + 1}:I{prev_row_count}"])
        )

    return {"read": len(records), "uploaded": len(records)}


def main() -> None:
    load_dotenv()
    parser = argparse.ArgumentParser(
        description="Одноразовый перенос позиций из локальной SQLite БД (prices.db) в Google Таблицу."
    )
    parser.add_argument(
        "--sqlite",
        default=DEFAULT_SQLITE_PATH,
        help=f"Путь к локальному файлу SQLite (по умолчанию: {DEFAULT_SQLITE_PATH})",
    )
    parser.add_argument(
        "--sheet-id",
        default=None,
        help="ID Google Таблицы (если не указан, берется из GOOGLE_SHEET_ID)",
    )
    parser.add_argument(
        "--worksheet",
        default=None,
        help="Название листа (если не указано, используется первый лист или GOOGLE_WORKSHEET_NAME)",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Принудительно перезаписать непустую Google Таблицу (ОПАСНО: удалит все текущие данные в листе).",
    )
    args = parser.parse_args()

    stats = migrate_sqlite_to_gsheets(
        sqlite_path=args.sqlite,
        sheet_id=args.sheet_id,
        worksheet_name=args.worksheet,
        overwrite=args.force,
    )
    print(
        f"Миграция завершена: прочитано из SQLite {stats['read']}, "
        f"загружено в Google Таблицу {stats['uploaded']} позиций."
    )


if __name__ == "__main__":
    main()
