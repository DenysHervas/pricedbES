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
    REQUIRED_COLUMNS,
    SHEET_COLUMNS,
    _clean_float,
    _load_service_account_info,
    apply_editor_changes,
    calculate_vat,
    export_df_to_excel_bytes,
    get_all_categories,
    get_all_items_df,
    get_config,
    get_fuzzy_candidates,
    get_item_by_name,
    init_db,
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
    _generate_invoice_data,
    _is_daily_quota_error,
    build_system_instruction,
    extract_text_from_docx,
    extract_text_from_xlsx,
    get_gemini_model,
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


def run_smoke_test():
    assert len(REQUIRED_COLUMNS) == 8
    assert len(SHEET_COLUMNS) == 9
    assert "Категория" in REQUIRED_COLUMNS
    assert "Кол-во" not in REQUIRED_COLUMNS

    # 1. Initialize FakeWorksheet & upsert item with price_with_vat only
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

    # 2. Test get_fuzzy_candidates (rapidfuzz)
    candidates = get_fuzzy_candidates("Кабель силовий ВВГнг 3х2,5", limit=5, worksheet=ws)
    assert "Кабель ВВГнг 3х2.5" in candidates, f"Candidate not found in {candidates}"

    # 3. Upsert with matched_existing_name from Supplier B with price_no_vat only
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

    # 4. In-memory Excel export (no "id" column, 8 columns)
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

    # 5a. Human manual edits in Google Sheet: spaces/commas/NBSP in prices, blank rows, missing id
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
    human_ws.reset_counters()
    human_df = get_all_items_df(include_id=True, worksheet=human_ws)
    assert len(human_df) == 3
    # Backfilled IDs (max existing was 5 -> 6 and 7) written in a single batch_update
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

    # 5b. Case-insensitive Cyrillic upsert
    cyr_ws = FakeWorksheet()
    init_db(worksheet=cyr_ws)
    ins_c1, _ = upsert_item(
        {"supplier": "П1", "item_name": "Кабель ВВГнг 3х2.5", "price_no_vat": 100.0},
        worksheet=cyr_ws,
    )
    ins_c2, _ = upsert_item(
        {"supplier": "П2", "item_name": "кабель ввгнг 3х2.5", "price_no_vat": 200.0},
        worksheet=cyr_ws,
    )
    assert ins_c1 is True and ins_c2 is False
    assert len(get_all_items_df(worksheet=cyr_ws)) == 1
    cyr_row = get_item_by_name("кабель ввгнг 3х2.5", worksheet=cyr_ws)
    assert cyr_row["price_no_vat"] == 200.0 and cyr_row["price_with_vat"] == 240.0

    # 5c. calculate_vat with zero prices and human formatting
    assert calculate_vat(0.0, None) == (0.0, 0.0)
    assert calculate_vat(None, 0.0) == (0.0, 0.0)
    assert calculate_vat(0.0, 120.0) == (0.0, 120.0)
    assert calculate_vat("1 000,00", None) == (1000.0, 1200.0)

    # 5d. Category protection, supplier/currency/price preservation on None, repeated "Без названия"
    meta_ws = FakeWorksheet()
    init_db(worksheet=meta_ws)
    upsert_item(
        {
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

    upsert_item(
        {
            "supplier": None,
            "category": "Освещение",
            "item_name": "Автомат 16А",
            "price_no_vat": None,
            "price_with_vat": None,
            "currency": None,
        },
        worksheet=meta_ws,
    )
    row_auto_after = get_item_by_name("Автомат 16А", worksheet=meta_ws)
    assert row_auto_after["category"] == "Автоматика и защита"
    assert row_auto_after["supplier"] == "Поставщик USD"
    assert row_auto_after["currency"] == "USD"
    assert row_auto_after["price_no_vat"] == 10.0
    assert row_auto_after["price_with_vat"] == 12.0

    ins_e1, n_e1 = upsert_item({"item_name": "   ", "price_no_vat": 10.0}, worksheet=meta_ws)
    ins_e2, n_e2 = upsert_item({"item_name": "", "price_no_vat": 25.0}, worksheet=meta_ws)
    assert ins_e1 is True and n_e1 == "Без названия"
    assert ins_e2 is False and n_e2 == "Без названия"
    assert get_item_by_name("Без названия", worksheet=meta_ws)["price_no_vat"] == 25.0

    # 5e. Batch upsert_items: 1 API write call for multiple items + atomic rollback on error
    batch_ws = FakeWorksheet()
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
    assert len(batch_ws.write_calls) == 1, f"Expected single batch write, got {batch_ws.write_calls}"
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

    # 5f. _clean_float & calculate_vat reject NaN/Inf/bool
    for bad_val in ("nan", "inf", "-inf", float("inf"), float("-inf"), True, [1]):
        try:
            _clean_float(bad_val, "Цена")
            assert False, f"_clean_float should reject {bad_val!r}"
        except ValueError:
            pass
    assert _clean_float(float("nan"), "Цена") is None
    assert _clean_float("1 250,50", "Цена") == 1250.5

    # 6. apply_editor_changes on filtered subset, rollback on duplicate, no phantom UPDATE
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

    # 7. get_config and _load_service_account_info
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

        os.environ["GOOGLE_CREDENTIALS_JSON"] = json.dumps({"type": "service_account", "project_id": "env-json"})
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

    # 8. Parser tests with db.get_worksheet patched to FakeWorksheet
    parser_ws = FakeWorksheet()
    init_db(worksheet=parser_ws)
    upsert_item(
        {"item_name": "Тестовый кабель", "category": "Спецкатегория", "price_no_vat": 100.0},
        worksheet=parser_ws,
    )

    with patch("db.get_worksheet", return_value=parser_ws):
        assert get_all_categories() == ["Спецкатегория"]
        cat_prompt = build_system_instruction(
            [f"Товар {i:04d}" for i in range(900)],
            existing_categories=["Спецкатегория", DEFAULT_CATEGORY],
        )
        for base_cat in BASE_CATEGORIES:
            assert base_cat in cat_prompt
        assert "Спецкатегория" in cat_prompt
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
            assert mock_client.models.generate_content.call_count == 1
            assert mock_client.models.generate_content.call_args.kwargs["model"] == "gemini-2.5-flash-lite"

        rpm_err = RuntimeError(
            "429 RESOURCE_EXHAUSTED: Quota exceeded for metric: generate_content_free_tier_requests, RequestsPerMinute"
        )
        assert _is_daily_quota_error(rpm_err) is False
        with patch("parser.genai.Client") as mock_client_cls, patch("parser.time.sleep") as mock_sleep:
            mock_client = mock_client_cls.return_value
            mock_client.models.generate_content.side_effect = [rpm_err, mock_response]
            rpm_items = parse_images_batch(
                [(b"png-1", "rpm.png")],
                api_key="test_key",
                retry_base_delay=2.0,
            )
            assert len(rpm_items) == 3
            assert mock_client.models.generate_content.call_count == 2
            mock_sleep.assert_called_once_with(2.0)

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

        with patch("parser.genai.Client") as mock_client_cls:
            try:
                parse_document(b"abc", "bad.exe", api_key="test_key")
                assert False, "Expected LocalDocumentParseError"
            except LocalDocumentParseError:
                pass
            mock_client_cls.assert_not_called()

    dict_client = MagicMock()
    dict_resp = MagicMock()
    dict_resp.parsed = {
        "items": [
            {
                "supplier": None,
                "category": None,
                "raw_item_name": "Позиция из dict",
                "unit": None,
                "price_no_vat": 50.0,
                "currency": None,
            }
        ]
    }
    dict_client.models.generate_content.return_value = dict_resp
    dict_items = _generate_invoice_data(dict_client, ["test"], "sys")
    assert len(dict_items) == 1
    assert dict_items[0].category == "Прочее"
    assert dict_items[0].unit == "шт"

    # DOCX & XLSX extraction checks
    docx_buf = io.BytesIO()
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "ООО Поставщик Шапка"
    doc.sections[0].footer.paragraphs[0].text = "Подвал документа"
    tbl = doc.add_table(rows=1, cols=3)
    merged_cell = tbl.cell(0, 0).merge(tbl.cell(0, 1))
    merged_cell.text = "Объединенная"
    tbl.cell(0, 2).text = "Значение"
    doc.save(docx_buf)
    docx_text = extract_text_from_docx(docx_buf.getvalue())
    assert "ООО Поставщик Шапка" in docx_text
    assert "Подвал документа" in docx_text
    assert docx_text.count("Объединенная") == 1

    xlsx_buf = io.BytesIO()
    wb_src = openpyxl.Workbook()
    ws_src = wb_src.active
    ws_src.append(["Наименование", "Цена"])
    ws_src.append(["Кабель", 123.45])
    wb_src.save(xlsx_buf)
    wb_src.close()
    assert "Кабель | 123.45" in extract_text_from_xlsx(xlsx_buf.getvalue())

    # 9. migrate_sqlite_to_gsheets single-batch upload ignoring legacy quantity column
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
                ('2026-12-02', 'Поставщик 2', 'Прочее', 'Кабель 2', 'м', 50, 200.0, 240.0, 'EUR')
                """
            )
            conn.commit()
        finally:
            conn.close()

        mig_ws = FakeWorksheet()
        mig_stats = migrate_sqlite_to_gsheets(sqlite_path=mig_sqlite, worksheet=mig_ws)
        assert mig_stats == {"read": 2, "uploaded": 2}
        assert len(mig_ws.write_calls) == 1
        assert mig_ws.write_calls[0][0] == "update"
        migrated_grid = mig_ws.get_all_values()
        assert migrated_grid[0] == SHEET_COLUMNS
        assert len(migrated_grid) == 3
        assert get_item_by_name("Лампа 1", worksheet=mig_ws)["price_with_vat"] == 120.0
        assert get_item_by_name("Кабель 2", worksheet=mig_ws)["currency"] == "EUR"

    print("SMOKE TEST PASSED SUCCESSFULLY")


if __name__ == "__main__":
    run_smoke_test()
