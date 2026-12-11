import io
import json
import os
import re
import sqlite3
import sys
import tempfile
import types
from datetime import datetime
from unittest.mock import MagicMock, patch

import openpyxl
from docx import Document

from db import (
    DEFAULT_CATEGORY,
    DEFAULT_COLUMN_WIDTHS,
    DELETE_COLUMN,
    MAX_COLUMN_WIDTH_PX,
    MIN_COLUMN_WIDTH_PX,
    REQUIRED_COLUMNS,
    SHEET_COLUMNS,
    _clean_float,
    _ensure_grid_capacity,
    _load_service_account_info,
    apply_editor_changes,
    calculate_vat,
    export_df_to_excel_bytes,
    get_all_categories,
    get_all_items_df,
    get_catalog_context,
    get_config,
    get_fuzzy_candidates,
    get_item_by_name,
    get_ui_column_widths,
    init_db,
    normalize_category,
    normalize_currency,
    normalize_supplier,
    normalize_unit,
    save_ui_column_widths,
    upsert_item,
    upsert_items,
)
from migrate_sqlite_to_gsheets import migrate_sqlite_to_gsheets
from parser import (
    BASE_CATEGORIES,
    DEFAULT_GEMINI_MODEL,
    DailyQuotaExceededError,
    ExtractedItem,
    InvoiceData,
    LocalDocumentParseError,
    MatchDecision,
    MatchDecisionBatch,
    _generate_invoice_data,
    _is_daily_quota_error,
    _select_candidates_for_text,
    build_system_instruction,
    extract_chunks_from_xlsx,
    extract_text_from_docx,
    extract_text_from_xlsx,
    get_gemini_model,
    group_image_batches,
    parse_document,
    parse_images_batch,
)


def _col_to_idx(col_letters: str) -> int:
    idx = 0
    for ch in col_letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _parse_a1_range(a1: str):
    clean = a1.split("!")[-1].strip()
    if ":" in clean:
        start_s, end_s = clean.split(":", 1)
    else:
        start_s = end_s = clean
    m1 = re.fullmatch(r"([A-Za-z]+)(\d+)", start_s)
    m2 = re.fullmatch(r"([A-Za-z]+)(\d+)", end_s)
    if not m1 or not m2:
        raise ValueError(f"Invalid A1 range: {a1}")
    c1, r1 = _col_to_idx(m1.group(1)), int(m1.group(2)) - 1
    c2, r2 = _col_to_idx(m2.group(1)), int(m2.group(2)) - 1
    return r1, c1, r2, c2


class FakeWorksheet:
    """Lightweight in-memory mock of gspread.Worksheet."""

    def __init__(self, initial_rows=None, rows=100, cols=9):
        self.grid = [list(r) for r in (initial_rows or [])]
        self.row_count = rows
        self.col_count = cols
        self.read_calls = 0
        self.write_calls = []

    def reset_counters(self):
        self.read_calls = 0
        self.write_calls.clear()

    def _ensure_cell(self, r: int, c: int):
        while len(self.grid) <= r:
            self.grid.append([])
        while len(self.grid[r]) <= c:
            self.grid[r].append("")

    def _trim_trailing_empty(self):
        while self.grid and not any(str(v).strip() for v in self.grid[-1]):
            self.grid.pop()

    def get_all_values(self):
        self.read_calls += 1
        return [["" if v is None else str(v) for v in row] for row in self.grid]

    def resize(self, rows=None, cols=None):
        if rows is not None:
            self.row_count = rows
        if cols is not None:
            self.col_count = cols

    def update(self, values, range_name="A1", value_input_option="RAW"):
        self.write_calls.append(("update", range_name, len(values)))
        r1, c1, _, _ = _parse_a1_range(range_name)
        for dr, row_vals in enumerate(values):
            for dc, val in enumerate(row_vals):
                self._ensure_cell(r1 + dr, c1 + dc)
                self.grid[r1 + dr][c1 + dc] = "" if val is None else str(val)
        self._trim_trailing_empty()

    def batch_update(self, data, value_input_option="RAW"):
        self.write_calls.append(("batch_update", [d["range"] for d in data]))
        for entry in data:
            r1, c1, _, _ = _parse_a1_range(entry["range"])
            for dr, row_vals in enumerate(entry["values"]):
                for dc, val in enumerate(row_vals):
                    self._ensure_cell(r1 + dr, c1 + dc)
                    self.grid[r1 + dr][c1 + dc] = "" if val is None else str(val)
        self._trim_trailing_empty()

    def batch_clear(self, ranges):
        self.write_calls.append(("batch_clear", list(ranges)))
        for rng in ranges:
            r1, c1, r2, c2 = _parse_a1_range(rng)
            for r in range(r1, min(r2 + 1, len(self.grid))):
                for c in range(c1, min(c2 + 1, len(self.grid[r]))):
                    self.grid[r][c] = ""
        self._trim_trailing_empty()


def test_core_db_and_vat():
    assert len(REQUIRED_COLUMNS) == 8
    assert len(SHEET_COLUMNS) == 9
    assert "Категория" in REQUIRED_COLUMNS
    assert "Кол-во" not in REQUIRED_COLUMNS

    ws = FakeWorksheet()
    init_db(worksheet=ws)
    assert ws.get_all_values()[0] == SHEET_COLUMNS

    item1 = {
        "supplier": "Поставщик А",
        "category": "Кабельно-проводниковая продукция",
        "item_name": "Кабель ВВГнг 3х2.5",
        "unit": "м",
        "price_with_vat": 120.0,
        "currency": "UAH",
    }
    is_inserted, name = upsert_item(item1, worksheet=ws)
    assert is_inserted is True
    assert name == "Кабель ВВГнг 3х2.5"

    row1 = get_item_by_name("Кабель ВВГнг 3х2.5", worksheet=ws)
    assert row1 is not None
    assert row1["supplier"] == "Поставщик А"
    assert row1["category"] == "Кабельно-проводниковая продукция"
    assert row1["price_with_vat"] == 120.0
    assert row1["price_no_vat"] == 100.0

    # Fuzzy candidates
    candidates = get_fuzzy_candidates("Кабель силовий ВВГнг 3х2,5", limit=5, worksheet=ws)
    assert "Кабель ВВГнг 3х2.5" in candidates, f"Candidate not found in {candidates}"

    # Upsert with matched_existing_name
    item2 = {
        "supplier": "Поставщик Б",
        "category": "Прочее",
        "raw_item_name": "Кабель силовий ВВГнг 3х2,5",
        "matched_existing_name": "Кабель ВВГнг 3х2.5",
        "unit": "м",
        "price_no_vat": 150.0,
        "currency": "UAH",
    }
    is_inserted_2, name_2 = upsert_item(item2, worksheet=ws)
    assert is_inserted_2 is False
    assert name_2 == "Кабель ВВГнг 3х2.5"

    df = get_all_items_df(worksheet=ws)
    assert len(df) == 1
    assert list(df.columns) == REQUIRED_COLUMNS

    row2 = get_item_by_name("Кабель ВВГнг 3х2.5", worksheet=ws)
    assert row2["supplier"] == "Поставщик Б"
    assert row2["price_no_vat"] == 150.0
    assert row2["price_with_vat"] == 180.0

    # In-memory Excel export
    df_with_id = get_all_items_df(include_id=True, worksheet=ws)
    assert list(df_with_id.columns) == SHEET_COLUMNS
    excel_buf = export_df_to_excel_bytes(df_with_id)
    wb = openpyxl.load_workbook(excel_buf)
    try:
        sheet = wb.active
        excel_headers = [cell.value for cell in sheet[1]]
        assert excel_headers == REQUIRED_COLUMNS
        assert "id" not in excel_headers
        assert sheet.max_row == 2
    finally:
        wb.close()


def test_human_edits_and_readonly_load():
    human_ws = FakeWorksheet(
        initial_rows=[
            SHEET_COLUMNS,
            ["", "", "", "", "", "", "", "", ""],
            [
                "",
                "2026-12-01",
                "  Поставщик Ручной  ",
                "  Освещение ",
                "  Прожектор 50Вт  ",
                " шт ",
                "1 250,50",
                "1\u00a0500,60",
                " UAH ",
            ],
            [
                "5",
                "2026-12-01",
                "Поставщик 5",
                "Прочее",
                "Клемма 5",
                "шт",
                "10,25",
                "12,30",
                "EUR",
            ],
            ["", "2026-12-01", "Пустое имя", "Прочее", "   ", "шт", "10", "12", "UAH"],
            [
                "abc",
                "2026-12-02",
                "Поставщик БезID",
                "",
                "Стяжка 200мм",
                "",
                " 250,00 ",
                "",
                "",
            ],
        ]
    )

    # Read-only load (User role) must NEVER write back to Google Sheet
    human_ws.reset_counters()
    ro_df = get_all_items_df(include_id=True, worksheet=human_ws, persist_missing_ids=False)
    assert len(ro_df) == 3
    assert len(human_ws.write_calls) == 0

    # Admin load (persist_missing_ids=True) backfills missing IDs in 1 batch_update
    human_ws.reset_counters()
    human_df = get_all_items_df(include_id=True, worksheet=human_ws, persist_missing_ids=True)
    assert len(human_df) == 3
    assert len(human_ws.write_calls) == 1
    assert human_ws.write_calls[0][0] == "batch_update"

    proj_row = get_item_by_name("Прожектор 50Вт", worksheet=human_ws)
    assert proj_row is not None
    assert proj_row["id"] == 6
    assert proj_row["supplier"] == "Поставщик Ручной"
    assert proj_row["category"] == "Освещение"
    assert proj_row["price_no_vat"] == 1250.5
    assert proj_row["price_with_vat"] == 1500.6

    tie_row = get_item_by_name("Стяжка 200мм", worksheet=human_ws)
    assert tie_row is not None
    assert tie_row["id"] == 7
    assert tie_row["category"] == DEFAULT_CATEGORY
    assert tie_row["unit"] == "шт"
    assert tie_row["price_no_vat"] == 250.0
    assert tie_row["currency"] == "UAH"


def test_normalization_unit_protection_and_noop_updates():
    # Normalization helpers
    assert normalize_category("Арматура і ЛЭП") == "Арматура и ЛЭП"
    assert normalize_unit("пог.м") == "пог. м"
    assert normalize_unit("Послуга") == "послуга"
    assert normalize_unit("паков") == "пак"
    assert normalize_unit(None, default=None) is None
    assert normalize_currency("грн.") == "UAH"
    assert normalize_currency("$") == "USD"
    assert normalize_currency("€") == "EUR"

    # Case-insensitive & normalized x/х, ,/. Cyrillic upsert
    cyr_ws = FakeWorksheet()
    init_db(worksheet=cyr_ws)
    ins_c1, _ = upsert_item(
        {"supplier": "П1", "item_name": "Кабель ВВГнг 3х2.5", "unit": "м", "price_no_vat": 100.0},
        worksheet=cyr_ws,
    )
    ins_c2, _ = upsert_item(
        {"supplier": "П2", "item_name": "кабель ввгнг 3x2,5", "unit": None, "price_no_vat": 200.0},
        worksheet=cyr_ws,
    )
    assert ins_c1 is True and ins_c2 is False
    assert len(get_all_items_df(worksheet=cyr_ws)) == 1
    cyr_row = get_item_by_name("Кабель ВВГнг 3х2.5", worksheet=cyr_ws)
    assert cyr_row["price_no_vat"] == 200.0 and cyr_row["price_with_vat"] == 240.0
    # REGRESSION: unit="м" MUST NOT be overwritten with "шт" when incoming unit is None!
    assert cyr_row["unit"] == "м"

    # calculate_vat zero, human format, and negative price rejection
    assert calculate_vat(0.0, None) == (0.0, 0.0)
    assert calculate_vat(None, 0.0) == (0.0, 0.0)
    assert calculate_vat(0.0, 120.0) == (0.0, 120.0)
    assert calculate_vat("1 000,00", None) == (1000.0, 1200.0)
    for neg_args in ((-10.0, None), (None, -12.0), (-5.0, -6.0)):
        try:
            calculate_vat(*neg_args)
            assert False, f"calculate_vat should reject negative values {neg_args}"
        except ValueError:
            pass

    # Category protection, "Прочее" upgradeability, no-op update preserves updated_at
    meta_ws = FakeWorksheet()
    init_db(worksheet=meta_ws)
    upsert_item(
        {
            "updated_at": "2020-01-01",
            "supplier": "Поставщик USD",
            "category": "Автоматика и защита",
            "item_name": "Автомат 16А",
            "unit": "   ",
            "price_no_vat": 10.0,
            "currency": "USD",
        },
        worksheet=meta_ws,
    )
    row_auto = get_item_by_name("Автомат 16А", worksheet=meta_ws)
    assert row_auto["unit"] == "шт"

    # No-op update (no prices, no changed metadata) must NOT bump updated_at or write to sheet!
    meta_ws.reset_counters()
    noop_stats = upsert_items(
        [
            {
                "supplier": None,
                "category": "Освещение",
                "item_name": "Автомат 16А",
                "unit": None,
                "price_no_vat": None,
                "price_with_vat": None,
                "currency": None,
            }
        ],
        worksheet=meta_ws,
    )
    assert noop_stats == {"inserted": 0, "updated": 0}
    assert len(meta_ws.write_calls) == 0
    row_auto_after = get_item_by_name("Автомат 16А", worksheet=meta_ws)
    assert row_auto_after["updated_at"] == "2020-01-01"
    assert row_auto_after["category"] == "Автоматика и защита"
    assert row_auto_after["supplier"] == "Поставщик USD"
    assert row_auto_after["currency"] == "USD"
    assert row_auto_after["price_no_vat"] == 10.0
    assert row_auto_after["price_with_vat"] == 12.0

    # Weak category "Прочее" can be upgraded to a specific category
    upsert_item(
        {"item_name": "Фонарь LED", "category": "Прочее", "price_no_vat": 50.0},
        worksheet=meta_ws,
    )
    upsert_item(
        {"item_name": "Фонарь LED", "category": "Освещение", "price_no_vat": 55.0},
        worksheet=meta_ws,
    )
    assert get_item_by_name("Фонарь LED", worksheet=meta_ws)["category"] == "Освещение"
    # Once specific, "Прочее" must NOT downgrade it
    upsert_item(
        {"item_name": "Фонарь LED", "category": "Прочее", "price_no_vat": 60.0},
        worksheet=meta_ws,
    )
    assert get_item_by_name("Фонарь LED", worksheet=meta_ws)["category"] == "Освещение"

    # Repeated "Без названия"
    ins_e1, n_e1 = upsert_item({"item_name": "   ", "price_no_vat": 10.0}, worksheet=meta_ws)
    ins_e2, n_e2 = upsert_item({"item_name": "", "price_no_vat": 25.0}, worksheet=meta_ws)
    assert ins_e1 is True and n_e1 == "Без названия"
    assert ins_e2 is False and n_e2 == "Без названия"
    assert get_item_by_name("Без названия", worksheet=meta_ws)["price_no_vat"] == 25.0

    # Batch upsert atomicity + grid col resize
    batch_ws = FakeWorksheet(rows=10, cols=5)
    _ensure_grid_capacity(batch_ws, 5, len(SHEET_COLUMNS))
    assert batch_ws.col_count == len(SHEET_COLUMNS)
    init_db(worksheet=batch_ws)
    batch_ws.reset_counters()
    batch_res = upsert_items(
        [
            {"item_name": "Пакетный 1", "price_no_vat": 10.0},
            {"item_name": "Пакетный 2", "price_no_vat": 20.0},
            {"item_name": "Пакетный 3", "price_no_vat": 30.0},
            {"item_name": "Пакетный 1", "price_no_vat": 15.0},
        ],
        worksheet=batch_ws,
    )
    assert batch_res == {"inserted": 3, "updated": 1}
    assert len(batch_ws.write_calls) == 1
    assert get_item_by_name("Пакетный 1", worksheet=batch_ws)["price_no_vat"] == 15.0

    batch_ws.reset_counters()
    try:
        upsert_items(
            [
                {"item_name": "Не должен попасть", "price_no_vat": 50.0},
                {"item_name": "Битая цена", "price_no_vat": "nan"},
            ],
            worksheet=batch_ws,
        )
        assert False, "Expected ValueError on nan price"
    except ValueError:
        pass
    assert len(batch_ws.write_calls) == 0
    assert get_item_by_name("Не должен попасть", worksheet=batch_ws) is None

    for bad_val in ("nan", "inf", "-inf", float("inf"), float("-inf"), True, [1]):
        try:
            _clean_float(bad_val, "Цена")
            assert False, f"_clean_float should reject {bad_val!r}"
        except ValueError:
            pass
    assert _clean_float(float("nan"), "Цена") is None
    assert _clean_float("1 250,50", "Цена") == 1250.5


def test_editor_changes_and_concurrency_counts():
    editor_ws = FakeWorksheet()
    init_db(worksheet=editor_ws)
    upsert_items(
        [
            {
                "updated_at": "2020-01-01",
                "supplier": "Поставщик А",
                "category": "Кабельно-проводниковая продукция",
                "item_name": "Кабель А",
                "unit": "м",
                "price_no_vat": 100.0,
                "currency": "UAH",
            },
            {
                "updated_at": "2020-01-01",
                "supplier": "Поставщик Б",
                "category": "Автоматика и защита",
                "item_name": "Автомат Б",
                "unit": "шт",
                "price_no_vat": 200.0,
                "currency": "UAH",
            },
            {
                "updated_at": "2020-01-01",
                "supplier": "Поставщик В",
                "category": "Освещение",
                "item_name": "Светильник В",
                "unit": "шт",
                "price_no_vat": 300.0,
                "currency": "UAH",
            },
        ],
        worksheet=editor_ws,
    )

    full_df = get_all_items_df(include_id=True, worksheet=editor_ws)
    original_filtered = full_df[
        full_df["Наименование позиции"].isin(["Кабель А", "Автомат Б"])
    ].copy()

    edited_filtered = original_filtered[
        original_filtered["Наименование позиции"] != "Автомат Б"
    ].copy()
    mask_cable = edited_filtered["Наименование позиции"] == "Кабель А"
    edited_filtered.loc[mask_cable, "Категория"] = "Арматура и ЛЭП"
    edited_filtered.loc[mask_cable, "Цена без НДС"] = 150.0
    edited_filtered.loc[int(edited_filtered.index.max()) + 1] = {
        "id": float("nan"),
        "Дата изменения": "",
        "Поставщик": "Поставщик Новый",
        "Категория": "Крепеж и расходники",
        "Наименование позиции": "Болт М10",
        "Ед. изм.": "шт",
        "Цена без НДС": float("nan"),
        "Цена с НДС": 60.0,
        "Валюта": "UAH",
    }

    ed_stats = apply_editor_changes(original_filtered, edited_filtered, worksheet=editor_ws)
    assert ed_stats == {"inserted": 1, "updated": 1, "deleted": 1}

    today_str = datetime.now().strftime("%Y-%m-%d")
    cable_after = get_item_by_name("Кабель А", worksheet=editor_ws)
    assert cable_after["category"] == "Арматура и ЛЭП"
    assert cable_after["price_no_vat"] == 150.0
    assert cable_after["price_with_vat"] == 180.0
    assert cable_after["updated_at"] == today_str
    assert get_item_by_name("Автомат Б", worksheet=editor_ws) is None

    bolt_after = get_item_by_name("Болт М10", worksheet=editor_ws)
    assert bolt_after is not None and bolt_after["price_no_vat"] == 50.0

    lamp_after = get_item_by_name("Светильник В", worksheet=editor_ws)
    assert lamp_after is not None and lamp_after["updated_at"] == "2020-01-01"

    # Rollback on duplicate against hidden row
    orig_bolt_only = get_all_items_df(include_id=True, worksheet=editor_ws)
    orig_bolt_only = orig_bolt_only[
        orig_bolt_only["Наименование позиции"] == "Болт М10"
    ].copy()
    bad_edit_dup = orig_bolt_only.copy()
    bad_edit_dup.loc[:, "Наименование позиции"] = "светильник в"
    editor_ws.reset_counters()
    try:
        apply_editor_changes(orig_bolt_only, bad_edit_dup, worksheet=editor_ws)
        assert False, "Expected ValueError on duplicate name"
    except ValueError:
        pass
    assert len(editor_ws.write_calls) == 0

    # Negative price rejected in editor
    bad_neg = orig_bolt_only.copy()
    bad_neg.loc[:, "Цена без НДС"] = -5.0
    try:
        apply_editor_changes(orig_bolt_only, bad_neg, worksheet=editor_ws)
        assert False, "Expected ValueError on negative editor price"
    except ValueError:
        pass

    # No phantom UPDATE when clearing default unit/currency/one price
    orig_lamp = get_all_items_df(include_id=True, worksheet=editor_ws)
    orig_lamp = orig_lamp[orig_lamp["Наименование позиции"] == "Светильник В"].copy()
    edit_lamp = orig_lamp.copy()
    edit_lamp.loc[:, "Ед. изм."] = ""
    edit_lamp.loc[:, "Валюта"] = ""
    edit_lamp.loc[:, "Цена без НДС"] = float("nan")
    editor_ws.reset_counters()
    ph_stats = apply_editor_changes(orig_lamp, edit_lamp, worksheet=editor_ws)
    assert ph_stats == {"inserted": 0, "updated": 0, "deleted": 0}
    assert len(editor_ws.write_calls) == 0
    assert get_item_by_name("Светильник В", worksheet=editor_ws)["updated_at"] == "2020-01-01"

    # Accurate counts when row was concurrently deleted before Save
    stale_snapshot = get_all_items_df(include_id=True, worksheet=editor_ws)
    stale_bolt = stale_snapshot[stale_snapshot["Наименование позиции"] == "Болт М10"].copy()
    # Admin B deletes Болт М10 first
    apply_editor_changes(stale_bolt, stale_bolt.iloc[0:0].copy(), worksheet=editor_ws)
    assert get_item_by_name("Болт М10", worksheet=editor_ws) is None
    # Admin A edits stale Болт М10 and saves -> actual_updated must be 0, no write
    stale_bolt_edited = stale_bolt.copy()
    stale_bolt_edited.loc[:, "Цена без НДС"] = 999.0
    editor_ws.reset_counters()
    conc_stats = apply_editor_changes(stale_bolt, stale_bolt_edited, worksheet=editor_ws)
    assert conc_stats == {"inserted": 0, "updated": 0, "deleted": 0}
    assert len(editor_ws.write_calls) == 0


def test_config_and_credentials():
    fake_st = types.ModuleType("streamlit")
    fake_st.secrets = {
        "TEST_SECRET_KEY": "from_secrets",
        "gcp_service_account": {"type": "service_account", "project_id": "demo-proj"},
    }
    with patch.dict(sys.modules, {"streamlit": fake_st}), patch.dict(
        os.environ, {}, clear=False
    ):
        os.environ.pop("TEST_SECRET_KEY", None)
        os.environ.pop("GOOGLE_CREDENTIALS_JSON", None)
        os.environ.pop("GOOGLE_CREDENTIALS_FILE", None)
        assert get_config("TEST_SECRET_KEY") == "from_secrets"
        os.environ["TEST_SECRET_KEY"] = "from_env"
        assert get_config("TEST_SECRET_KEY") == "from_env"
        sa_info = _load_service_account_info()
        assert sa_info["project_id"] == "demo-proj"

        os.environ["GOOGLE_CREDENTIALS_JSON"] = json.dumps(
            {"type": "service_account", "project_id": "env-json"}
        )
        assert _load_service_account_info()["project_id"] == "env-json"
        os.environ.pop("GOOGLE_CREDENTIALS_JSON", None)

        sa_dir = tempfile.TemporaryDirectory()
        try:
            sa_file = os.path.join(sa_dir.name, "sa.json")
            with open(sa_file, "w", encoding="utf-8") as fh:
                json.dump({"type": "service_account", "project_id": "env-file"}, fh)
            os.environ["GOOGLE_CREDENTIALS_FILE"] = sa_file
            assert _load_service_account_info()["project_id"] == "env-file"
        finally:
            os.environ.pop("GOOGLE_CREDENTIALS_FILE", None)
            sa_dir.cleanup()


def test_parser_matching_retries_and_extractors():
    parser_ws = FakeWorksheet()
    init_db(worksheet=parser_ws)
    upsert_item(
        {
            "supplier": "KABLEX UKRAINE",
            "item_name": "Тестовый кабель 3х2.5",
            "category": "Спецкатегория",
            "price_no_vat": 100.0,
        },
        worksheet=parser_ws,
    )

    with patch("db.get_worksheet", return_value=parser_ws):
        assert get_all_categories() == ["Спецкатегория"]
        ctx = get_catalog_context()
        assert ctx["names"] == ["Тестовый кабель 3х2.5"]
        assert ctx["suppliers"] == ["KABLEX UKRAINE"]

        cat_prompt = build_system_instruction(
            [f"Товар {i:04d}" for i in range(100)],
            existing_categories=["Спецкатегория", "Арматура і ЛЭП", DEFAULT_CATEGORY],
            existing_suppliers=["KABLEX UKRAINE"],
        )
        for base_cat in BASE_CATEGORIES:
            assert base_cat in cat_prompt
        assert "Спецкатегория" in cat_prompt
        assert "Арматура і ЛЭП" not in cat_prompt
        assert "KABLEX UKRAINE" in cat_prompt
        assert DEFAULT_CATEGORY not in cat_prompt

        with patch.dict(os.environ, {}, clear=False):
            os.environ.pop("GEMINI_MODEL", None)
            assert get_gemini_model() == DEFAULT_GEMINI_MODEL
            os.environ["GEMINI_MODEL"] = "gemini-2.5-pro"
            assert get_gemini_model() == "gemini-2.5-pro"

        mock_items = [
            ExtractedItem(
                supplier="Поставщик 1",
                raw_item_name=f"Позиция с фото {idx}",
                price_no_vat=10.0 * idx,
            )
            for idx in (1, 2, 3)
        ]
        mock_response = MagicMock()
        mock_response.parsed = InvoiceData(items=mock_items)

        # Verify single Google Sheet read (via get_catalog_context) instead of 2 reads
        parser_ws.reset_counters()
        with patch("parser.genai.Client") as mock_client_cls, patch.dict(
            os.environ, {"GEMINI_MODEL": "gemini-2.5-flash-lite"}, clear=False
        ):
            mock_client = mock_client_cls.return_value
            mock_client.models.generate_content.return_value = mock_response
            imgs = [
                (b"png-bytes-1", "page1.png"),
                (b"png-bytes-2", "page2.png"),
                (b"png-bytes-3", "page3.png"),
            ]
            result_items = parse_images_batch(imgs, api_key="test_key")
            assert len(result_items) == 3
            assert parser_ws.read_calls == 1, f"Expected 1 sheet read, got {parser_ws.read_calls}"
            assert mock_client.models.generate_content.call_count == 1
            assert (
                mock_client.models.generate_content.call_args.kwargs["model"]
                == "gemini-2.5-flash-lite"
            )

        # Retry invokes on_before_api_call on EVERY attempt
        rpm_err = RuntimeError(
            "429 RESOURCE_EXHAUSTED: Quota exceeded for metric: generate_content_free_tier_requests, RequestsPerMinute"
        )
        assert _is_daily_quota_error(rpm_err) is False
        attempt_hooks = []
        with patch("parser.genai.Client") as mock_client_cls, patch("parser.time.sleep") as mock_sleep:
            mock_client = mock_client_cls.return_value
            mock_client.models.generate_content.side_effect = [rpm_err, mock_response]
            rpm_items = parse_images_batch(
                [(b"png-1", "rpm.png")],
                api_key="test_key",
                retry_base_delay=2.0,
                on_before_api_call=lambda: attempt_hooks.append(1),
            )
            assert len(rpm_items) == 3
            assert mock_client.models.generate_content.call_count == 2
            assert len(attempt_hooks) == 2
            mock_sleep.assert_called_once_with(2.0)

        # Daily quota error stops immediately without retry
        with patch("parser.genai.Client") as mock_client_cls, patch("parser.time.sleep") as mock_sleep:
            mock_client = mock_client_cls.return_value
            mock_client.models.generate_content.side_effect = RuntimeError(
                "429 RESOURCE_EXHAUSTED: GenerateRequestsPerDayPerProjectPerModel"
            )
            try:
                parse_images_batch([(b"png-1", "rpd.png")], api_key="test_key")
                assert False, "Expected DailyQuotaExceededError"
            except DailyQuotaExceededError:
                pass
            assert mock_client.models.generate_content.call_count == 1
            mock_sleep.assert_not_called()

        # Unsupported extension raises LocalDocumentParseError before creating client
        with patch("parser.genai.Client") as mock_client_cls:
            try:
                parse_document(b"abc", "bad.exe", api_key="test_key")
                assert False, "Expected LocalDocumentParseError"
            except LocalDocumentParseError:
                pass
            mock_client_cls.assert_not_called()

        # Two-stage matching when catalog exceeds DIRECT_PROMPT_ITEM_LIMIT
        large_catalog = {
            "names": ["Кабель ВВГнг 3х2.5", "Автомат 16А Schneider", "Лампа LED 12Вт"],
            "categories": ["Освещение"],
            "suppliers": ["KABLEX UKRAINE"],
        }
        stage1_resp = MagicMock()
        stage1_resp.parsed = InvoiceData(
            items=[
                # Exact normalized match (x->х, ,->.) -> resolved locally without LLM
                ExtractedItem(raw_item_name="Кабель ВВГнг 3x2,5", price_no_vat=90.0),
                # Fuzzy match -> sent to batched LLM disambiguation
                ExtractedItem(raw_item_name="Автомат Schneider 16А", price_no_vat=120.0),
            ]
        )
        stage2_resp = MagicMock()
        stage2_resp.parsed = MatchDecisionBatch(
            decisions=[MatchDecision(index=1, matched_existing_name="Автомат 16А Schneider")]
        )
        with patch("parser.DIRECT_PROMPT_ITEM_LIMIT", 2), patch("parser.genai.Client") as mock_client_cls:
            mock_client = mock_client_cls.return_value
            mock_client.models.generate_content.side_effect = [stage1_resp, stage2_resp]
            two_stage_items = parse_images_batch(
                [(b"png", "bigdb.png")],
                api_key="test_key",
                catalog_context=large_catalog,
            )
            assert mock_client.models.generate_content.call_count == 2
            assert two_stage_items[0].matched_existing_name == "Кабель ВВГнг 3х2.5"
            assert two_stage_items[1].matched_existing_name == "Автомат 16А Schneider"

    # Dict parsing, unit=None preservation, negative/empty/zero sanitization
    dict_client = MagicMock()
    dict_resp = MagicMock()
    dict_resp.parsed = {
        "items": [
            {
                "supplier": None,
                "category": "Арматура і ЛЭП",
                "raw_item_name": "Позиция из dict",
                "unit": None,
                "price_no_vat": 50.0,
                "currency": "грн",
            },
            {
                "raw_item_name": "Скидка",
                "price_no_vat": -100.0,
            },
            {
                "raw_item_name": "   ",
                "price_no_vat": 10.0,
            },
            {
                "raw_item_name": "Бонус нулевой",
                "price_no_vat": 0.0,
                "price_with_vat": 0.0,
            },
        ]
    }
    dict_client.models.generate_content.return_value = dict_resp
    dict_items = _generate_invoice_data(dict_client, ["test"], "sys")
    assert len(dict_items) == 2
    assert dict_items[0].category == "Арматура и ЛЭП"
    assert dict_items[0].unit is None
    assert dict_items[0].currency == "UAH"
    assert dict_items[1].raw_item_name == "Бонус нулевой"
    assert dict_items[1].price_no_vat is None and dict_items[1].price_with_vat is None

    # MAX_TOKENS truncation error message
    trunc_client = MagicMock()
    trunc_resp = MagicMock()
    trunc_resp.parsed = None
    trunc_resp.text = '{"items": [{"raw_item_name": "обрезано'
    trunc_cand = MagicMock()
    trunc_cand.finish_reason = "MAX_TOKENS"
    trunc_resp.candidates = [trunc_cand]
    trunc_client.models.generate_content.return_value = trunc_resp
    try:
        _generate_invoice_data(trunc_client, ["test"], "sys")
        assert False, "Expected RuntimeError on truncated JSON"
    except RuntimeError as err:
        assert "обрезан" in str(err)

    # Batch grouping by count AND total byte size
    entries = [("img1", 6_000_000), ("img2", 6_000_000), ("img3", 6_000_000), ("img4", 6_000_000)]
    batches = group_image_batches(entries, max_count=8, max_total_bytes=15_000_000)
    assert batches == [["img1", "img2"], ["img3", "img4"]]

    # Pre-filtering candidates for text documents
    big_names = [f"Товар номер {i}" for i in range(600)] + ["Кабель ВВГнг 3х2.5"]
    picked = _select_candidates_for_text("Позиция | Кабель ВВГнг 3x2,5 | 100", big_names, max_candidates=20)
    assert "Кабель ВВГнг 3х2.5" in picked and len(picked) <= 20

    # DOCX extraction: preserves true paragraph/table order AND nested tables
    docx_buf = io.BytesIO()
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "ООО Поставщик Шапка"
    doc.sections[0].footer.paragraphs[0].text = "Подвал документа"
    doc.add_paragraph("Раздел 1: USD без НДС")
    tbl1 = doc.add_table(rows=1, cols=3)
    merged_cell = tbl1.cell(0, 0).merge(tbl1.cell(0, 1))
    merged_cell.text = "Объединенная"
    tbl1.cell(0, 2).text = "Значение"
    nested = tbl1.cell(0, 2).add_table(rows=1, cols=2)
    nested.cell(0, 0).text = "ВложеннаяЯчейка"
    nested.cell(0, 1).text = "999"
    doc.add_paragraph("Раздел 2: UAH с НДС")
    tbl2 = doc.add_table(rows=1, cols=2)
    tbl2.cell(0, 0).text = "Позиция2"
    tbl2.cell(0, 1).text = "500"
    doc.save(docx_buf)

    docx_text = extract_text_from_docx(docx_buf.getvalue())
    assert "ООО Поставщик Шапка" in docx_text
    assert "Подвал документа" in docx_text
    assert docx_text.count("Объединенная") == 1
    assert "ВложеннаяЯчейка | 999" in docx_text
    assert docx_text.index("Раздел 1") < docx_text.index("Объединенная") < docx_text.index("Раздел 2") < docx_text.index("Позиция2")

    # XLSX extraction: trims trailing empties and chunks large sheets
    xlsx_buf = io.BytesIO()
    wb_src = openpyxl.Workbook()
    ws_src = wb_src.active
    ws_src.append(["Наименование", "Цена", None, None, None])
    for i in range(1, 10):
        ws_src.append([f"Кабель {i}", 100.0 + i, None, None, None])
    wb_src.save(xlsx_buf)
    wb_src.close()

    xlsx_text = extract_text_from_xlsx(xlsx_buf.getvalue())
    assert "Кабель 1 | 101" in xlsx_text
    assert "101 | " not in xlsx_text

    chunks = extract_chunks_from_xlsx(xlsx_buf.getvalue(), max_rows_per_chunk=5)
    assert len(chunks) >= 2
    assert "Наименование | Цена" in chunks[0]
    assert "Наименование | Цена" in chunks[1]


def test_migration_and_overwrite_protection():
    with tempfile.TemporaryDirectory() as tmp_dir:
        mig_sqlite = os.path.join(tmp_dir, "legacy_local.db")
        conn = sqlite3.connect(mig_sqlite)
        try:
            conn.execute(
                """
                CREATE TABLE items (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    updated_at TEXT,
                    supplier TEXT,
                    category TEXT,
                    item_name TEXT UNIQUE,
                    unit TEXT,
                    quantity REAL,
                    price_no_vat REAL,
                    price_with_vat REAL,
                    currency TEXT
                )
                """
            )
            conn.execute(
                """
                INSERT INTO items (
                    updated_at, supplier, category, item_name, unit, quantity,
                    price_no_vat, price_with_vat, currency
                ) VALUES
                ('2026-12-01', 'Поставщик 1', 'Освещение', 'Лампа 1', 'шт', 10, 100.0, 120.0, 'UAH'),
                ('2026-12-02', 'Поставщик 2', 'Арматура і ЛЭП', 'Кабель 2', 'пог.м', 50, 200.0, 240.0, 'EUR')
                """
            )
            conn.commit()
        finally:
            conn.close()

        # Succeeds on empty worksheet
        mig_ws = FakeWorksheet()
        mig_stats = migrate_sqlite_to_gsheets(sqlite_path=mig_sqlite, worksheet=mig_ws)
        assert mig_stats == {"read": 2, "uploaded": 2}
        assert len(mig_ws.write_calls) == 1
        assert mig_ws.write_calls[0][0] == "update"
        migrated_grid = mig_ws.get_all_values()
        assert migrated_grid[0] == SHEET_COLUMNS
        assert len(migrated_grid) == 3
        assert get_item_by_name("Лампа 1", worksheet=mig_ws)["price_with_vat"] == 120.0
        cable2 = get_item_by_name("Кабель 2", worksheet=mig_ws)
        assert cable2["currency"] == "EUR"
        assert cable2["category"] == "Арматура и ЛЭП"
        assert cable2["unit"] == "пог. м"

        # Refuses to overwrite non-empty worksheet unless overwrite=True
        try:
            migrate_sqlite_to_gsheets(sqlite_path=mig_sqlite, worksheet=mig_ws, overwrite=False)
            assert False, "Expected RuntimeError when overwriting non-empty sheet without overwrite=True"
        except RuntimeError:
            pass

        # Succeeds when overwrite=True is explicitly provided
        forced_stats = migrate_sqlite_to_gsheets(
            sqlite_path=mig_sqlite, worksheet=mig_ws, overwrite=True
        )
        assert forced_stats == {"read": 2, "uploaded": 2}


def test_supplier_normalization_and_ui_widths_and_delete_col():
    # 1. Supplier normalization: full Ukrainian LLC forms + typos + guillemets -> ТОВ
    assert (
        normalize_supplier('ТОВАРИСТВО З ОБМЕЖЕНОЮ ВІДПОВІДАЛЬНІСТЮ "АЛІТ"')
        == 'ТОВ "АЛІТ"'
    )
    assert (
        normalize_supplier('ТОВАРИВСТВО З ОБМЕЖЕННОЮ ВІДПОВІДАЛЬНОСТЬЮ "ТЕСТ"')
        == 'ТОВ "ТЕСТ"'
    )
    assert (
        normalize_supplier('ТОВАРЕЦТВО З ОБМЕЖЕНОЮ ВІДПОВІДАЛЬНІСТЮ "КАБЛЕКС-УКРАЇНА"')
        == 'ТОВ "КАБЛЕКС-УКРАЇНА"'
    )
    assert (
        normalize_supplier('Товариство з обмеженою відповідальністю "Вольта-А"')
        == 'ТОВ "Вольта-А"'
    )
    assert normalize_supplier("ТОВ «АЛЬФАМЕТ КОМПАНІ»") == 'ТОВ "АЛЬФАМЕТ КОМПАНІ"'
    assert normalize_supplier('ТзОВ "Захід"') == 'ТОВ "Захід"'
    assert normalize_supplier('т.о.в. "Енерго"') == 'ТОВ "Енерго"'
    assert normalize_supplier("АВТОТОВАРИ") == "АВТОТОВАРИ"
    assert normalize_supplier("KABLEX UKRAINE") == "KABLEX UKRAINE"
    assert normalize_supplier("") == ""
    assert normalize_supplier(None) == ""

    # ExtractedItem automatically normalizes supplier
    ex = ExtractedItem(
        supplier='ТОВАРИСТВО З ОБМЕЖЕНОЮ ВІДПОВІДАЛЬНІСТЮ "ФЕНІКС КОНТАКТ"',
        raw_item_name="Клемма 1",
        price_no_vat=100.0,
    )
    assert ex.supplier == 'ТОВ "ФЕНІКС КОНТАКТ"'

    # 2. Editor: checkbox row deletion + blank trailing row ignore + supplier normalization + no phantom unit update
    ws = FakeWorksheet(
        initial_rows=[
            SHEET_COLUMNS,
            [
                "1",
                "2026-12-01",
                'ТОВАРИСТВО З ОБМЕЖЕНОЮ ВІДПОВІДАЛЬНІСТЮ "АЛІТ"',
                "Освещение",
                "Лампа 1",
                "пог.м",
                "100",
                "120",
                "UAH",
            ],
            [
                "2",
                "2026-12-01",
                "Металопрокат",
                "Прочее",
                "Позиция на удаление",
                "шт",
                "50",
                "60",
                "UAH",
            ],
            [
                "3",
                "2026-12-01",
                "KABLEX UKRAINE",
                "Кабельно-проводниковая продукция",
                "Кабель неизменный",
                "пог.м",
                "200",
                "240",
                "UAH",
            ],
        ]
    )
    base_df = get_all_items_df(include_id=True, worksheet=ws, persist_missing_ids=False)
    # Read already shows normalized ТОВ
    assert 'ТОВ "АЛІТ"' in set(base_df["Поставщик"])

    edited_df = base_df.copy()
    edited_df.insert(1, DELETE_COLUMN, False)
    # Mark row 2 for deletion via checkbox
    edited_df.loc[edited_df["Наименование позиции"] == "Позиция на удаление", DELETE_COLUMN] = True
    # Edit row 1 supplier with full LLC string -> must normalize to ТОВ
    edited_df.loc[
        edited_df["Наименование позиции"] == "Лампа 1", "Поставщик"
    ] = 'ТОВАРИВСТВО З ОБМЕЖЕННОЮ ВІДПОВІДАЛЬНОСТЬЮ "НОВИЙ"'
    # Add an accidental completely blank row at the bottom -> must be silently ignored
    edited_df.loc[int(edited_df.index.max()) + 1] = {
        "id": float("nan"),
        DELETE_COLUMN: False,
        "Дата изменения": "",
        "Поставщик": "",
        "Категория": DEFAULT_CATEGORY,
        "Наименование позиции": "",
        "Ед. изм.": "",
        "Цена без НДС": float("nan"),
        "Цена с НДС": float("nan"),
        "Валюта": "UAH",
    }

    stats = apply_editor_changes(base_df, edited_df, worksheet=ws)
    # Only row 1 updated (row 3 with "пог.м" must NOT trigger phantom update!), row 2 deleted
    assert stats == {"inserted": 0, "updated": 1, "deleted": 1}, f"Unexpected stats: {stats}"
    assert get_item_by_name("Позиция на удаление", worksheet=ws) is None
    assert get_item_by_name("Лампа 1", worksheet=ws)["supplier"] == 'ТОВ "НОВИЙ"'
    assert get_item_by_name("Кабель неизменный", worksheet=ws)["updated_at"] == "2026-12-01"

    # 3. Persistent UI column widths save/load/clamping
    settings_ws = FakeWorksheet(rows=20, cols=2)
    assert get_ui_column_widths(worksheet=settings_ws) == DEFAULT_COLUMN_WIDTHS

    saved = save_ui_column_widths(
        {
            "Поставщик": 310,
            "Наименование позиции": 520,
            "Валюта": 10,  # below min -> clamped
            "Категория": 5000,  # above max -> clamped
        },
        worksheet=settings_ws,
    )
    assert saved["Поставщик"] == 310
    assert saved["Наименование позиции"] == 520
    assert saved["Валюта"] == MIN_COLUMN_WIDTH_PX
    assert saved["Категория"] == MAX_COLUMN_WIDTH_PX

    loaded = get_ui_column_widths(worksheet=settings_ws)
    assert loaded == saved


def run_smoke_test():
    test_core_db_and_vat()
    test_human_edits_and_readonly_load()
    test_normalization_unit_protection_and_noop_updates()
    test_editor_changes_and_concurrency_counts()
    test_config_and_credentials()
    test_parser_matching_retries_and_extractors()
    test_migration_and_overwrite_protection()
    test_supplier_normalization_and_ui_widths_and_delete_col()
    print("SMOKE TEST PASSED SUCCESSFULLY")


if __name__ == "__main__":
    run_smoke_test()
