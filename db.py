import io
import json
import math
import os
import re
import time
from datetime import datetime
from typing import Any, Callable, Dict, List, Optional, Tuple, TypeVar

import pandas as pd
from rapidfuzz import fuzz, process

DB_PATH = "google_sheets"
DEFAULT_CATEGORY = "Без категории"
FALLBACK_CATEGORY = "Прочее"
DELETE_COLUMN = "Удалить"
SETTINGS_WORKSHEET_NAME = "_ui_settings"
GOOGLE_SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

MIN_COLUMN_WIDTH_PX = 60
MAX_COLUMN_WIDTH_PX = 800
DEFAULT_COLUMN_WIDTHS: Dict[str, int] = {
    "Дата изменения": 120,
    "Поставщик": 220,
    "Категория": 220,
    "Наименование позиции": 380,
    "Ед. изм.": 85,
    "Цена без НДС": 125,
    "Цена с НДС": 125,
    "Валюта": 85,
}

REQUIRED_COLUMNS = [
    "Дата изменения",
    "Поставщик",
    "Категория",
    "Наименование позиции",
    "Ед. изм.",
    "Цена без НДС",
    "Цена с НДС",
    "Валюта",
]
SHEET_COLUMNS = ["id"] + REQUIRED_COLUMNS

_WORKSHEET_CACHE_TTL_SEC = 300.0
_WORKSHEET_CACHE: Dict[Tuple[str, str, str], Tuple[float, Any]] = {}
_GSHEETS_RETRY_DELAYS = (2.0, 4.0, 8.0)

_CATEGORY_ALIASES = {
    "арматура і лэп": "Арматура и ЛЭП",
    "арматура і леп": "Арматура и ЛЭП",
    "арматура и леп": "Арматура и ЛЭП",
    "кабельно-провідникова продукція": "Кабельно-проводниковая продукция",
    "кріплення та витратні матеріали": "Крепеж и расходники",
    "освітлення": "Освещение",
    "інше": "Прочее",
    "без категорії": DEFAULT_CATEGORY,
}

_UNIT_ALIASES = {
    "пог.м": "пог. м",
    "пог м": "пог. м",
    "п.м": "пог. м",
    "п.м.": "пог. м",
    "п/м": "пог. м",
    "м.п.": "пог. м",
    "м.п": "пог. м",
    "м/п": "пог. м",
    "шт.": "шт",
    "м.": "м",
    "кг.": "кг",
    "т.": "т",
    "тн": "т",
    "тн.": "т",
    "паков": "пак",
    "паков.": "пак",
    "пак.": "пак",
    "уп.": "уп",
    "упак": "уп",
    "упак.": "уп",
    "компл.": "компл",
    "послуга": "послуга",
    "услуга": "услуга",
    "пар.": "пар",
}

_CURRENCY_ALIASES = {
    "грн": "UAH",
    "грн.": "UAH",
    "uah": "UAH",
    "₴": "UAH",
    "usd": "USD",
    "$": "USD",
    "дол": "USD",
    "дол.": "USD",
    "eur": "EUR",
    "€": "EUR",
    "евро": "EUR",
    "євро": "EUR",
    "rub": "RUB",
    "руб": "RUB",
    "руб.": "RUB",
    "₽": "RUB",
}

_TOV_FULL_RE = re.compile(
    r"(?<!\w)товар[ие]\w{0,3}[сц]тво\s+з\s+обмежен{1,2}ою\s+відповідальн[іо]ст[ь]?ю(?!\w)",
    re.IGNORECASE | re.UNICODE,
)
_TOV_SHORT_RE = re.compile(
    r"(?<!\w)(?:т\.?\s*з\.?\s*о\.?\s*в\.?|т\.?\s*о\.?\s*в\.?)(?=\s|[\"'«„“”]|$)",
    re.IGNORECASE | re.UNICODE,
)
_FANCY_QUOTES_RE = re.compile(r"[«»„“”]")

T = TypeVar("T")


def normalize_supplier(val: Any) -> str:
    """Normalizes supplier names, shortening Ukrainian LLC full form (and typos) to 'ТОВ'."""
    if val is None:
        return ""
    if not isinstance(val, str) and pd.isna(val):
        return ""
    text = str(val).strip()
    if not text:
        return ""
    text = _FANCY_QUOTES_RE.sub('"', text)
    text = re.sub(r"\s+", " ", text).strip()
    text = _TOV_FULL_RE.sub("ТОВ", text)
    text = _TOV_SHORT_RE.sub("ТОВ", text)
    text = re.sub(r'(?<!\w)ТОВ"', 'ТОВ "', text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_item_key(name: str) -> str:
    """Normalizes an item name for exact/near-exact spelling comparison (x/х, decimal ,/., spaces)."""
    text = str(name or "").strip().casefold()
    text = re.sub(r"(\d),(\d)", r"\1.\2", text)
    text = text.replace("x", "х").replace("×", "х")
    text = re.sub(r"\s+", " ", text)
    return text


def normalize_category(val: Any, default: str = DEFAULT_CATEGORY) -> str:
    if val is None:
        return default
    if not isinstance(val, str) and pd.isna(val):
        return default
    text = re.sub(r"\s+", " ", str(val)).strip()
    if not text:
        return default
    return _CATEGORY_ALIASES.get(text.casefold(), text)


def normalize_unit(val: Any, default: Optional[str] = "шт") -> Optional[str]:
    if val is None:
        return default
    if not isinstance(val, str) and pd.isna(val):
        return default
    text = re.sub(r"\s+", " ", str(val)).strip()
    if not text:
        return default
    return _UNIT_ALIASES.get(text.casefold(), text)


def normalize_currency(val: Any, default: str = "") -> str:
    if val is None:
        return default
    if not isinstance(val, str) and pd.isna(val):
        return default
    text = re.sub(r"\s+", " ", str(val)).strip()
    if not text:
        return default
    mapped = _CURRENCY_ALIASES.get(text.casefold())
    if mapped:
        return mapped
    return text.upper() if len(text) <= 4 and text.isascii() else text


def clear_worksheet_cache() -> None:
    """Clears the cached gspread worksheet handles."""
    _WORKSHEET_CACHE.clear()


def _is_retryable_gsheets_error(err: Exception) -> bool:
    resp = getattr(err, "response", None)
    status_code = getattr(resp, "status_code", None)
    if status_code in (429, 500, 502, 503, 504):
        return True
    msg = str(err).lower()
    return any(
        marker in msg
        for marker in (
            "429",
            "quota exceeded",
            "rate limit",
            "500",
            "502",
            "503",
            "504",
            "service unavailable",
            "temporarily unavailable",
            "connection reset",
            "timed out",
        )
    )


def _with_gsheets_retry(fn: Callable[[], T]) -> T:
    """Retries transient Google Sheets API errors with short exponential backoff."""
    for attempt, delay in enumerate(_GSHEETS_RETRY_DELAYS, start=1):
        try:
            return fn()
        except Exception as err:
            if not _is_retryable_gsheets_error(err):
                raise
            time.sleep(delay)
    return fn()


def get_config(key: str, default: str = "") -> str:
    """Reads configuration from os.getenv first, then safely falls back to st.secrets."""
    env_val = os.getenv(key)
    if env_val is not None and env_val.strip():
        return env_val.strip()

    try:
        import streamlit as st

        secrets = getattr(st, "secrets", None)
        if secrets is not None and key in secrets:
            secret_val = secrets[key]
            if secret_val is not None and str(secret_val).strip():
                return str(secret_val).strip()
    except Exception:
        pass

    return default


def _load_service_account_info() -> Dict[str, Any]:
    """Loads Google Service Account credentials from env or st.secrets."""
    env_json = os.getenv("GOOGLE_CREDENTIALS_JSON")
    if env_json and env_json.strip():
        info = json.loads(env_json)
        if isinstance(info, dict):
            return info
        raise ValueError("GOOGLE_CREDENTIALS_JSON должен содержать JSON-объект.")

    env_file = os.getenv("GOOGLE_CREDENTIALS_FILE")
    if env_file and env_file.strip():
        cred_path = env_file.strip()
        if not os.path.exists(cred_path):
            raise FileNotFoundError(f"Файл учетных данных Google не найден: {cred_path}")
        with open(cred_path, "r", encoding="utf-8") as fh:
            info = json.load(fh)
        if isinstance(info, dict):
            return info
        raise ValueError("Файл GOOGLE_CREDENTIALS_FILE должен содержать JSON-объект.")

    try:
        import streamlit as st

        secrets = getattr(st, "secrets", None)
        if secrets is not None:
            if "gcp_service_account" in secrets:
                raw_sa = secrets["gcp_service_account"]
                if raw_sa is not None:
                    return dict(raw_sa)
            if "GOOGLE_CREDENTIALS_JSON" in secrets:
                secret_json = secrets["GOOGLE_CREDENTIALS_JSON"]
                if secret_json and str(secret_json).strip():
                    info = json.loads(str(secret_json))
                    if isinstance(info, dict):
                        return info
    except ValueError:
        raise
    except Exception:
        pass

    raise ValueError(
        "Учетные данные Google Service Account не заданы. "
        "Укажите GOOGLE_CREDENTIALS_FILE / GOOGLE_CREDENTIALS_JSON или [gcp_service_account] в Secrets."
    )


def _get_gspread_client() -> Any:
    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError as exc:
        raise RuntimeError(
            "Для работы с Google Таблицами установите пакеты gspread и google-auth."
        ) from exc

    info = _load_service_account_info()
    creds = Credentials.from_service_account_info(info, scopes=GOOGLE_SCOPES)
    return gspread.authorize(creds)


def get_worksheet(
    sheet_id: Optional[str] = None,
    worksheet_name: Optional[str] = None,
    use_cache: bool = True,
) -> Any:
    """Opens the configured Google Sheet worksheet (first sheet by default), with TTL caching."""
    effective_sheet_id = (sheet_id or get_config("GOOGLE_SHEET_ID")).strip()
    if not effective_sheet_id:
        raise ValueError(
            "GOOGLE_SHEET_ID не задан. Укажите ID Google Таблицы в .env или Secrets."
        )

    effective_ws_name = (worksheet_name or get_config("GOOGLE_WORKSHEET_NAME")).strip()
    cred_sig = (
        os.getenv("GOOGLE_CREDENTIALS_FILE", "").strip()
        or str(len(os.getenv("GOOGLE_CREDENTIALS_JSON", "")))
    )
    cache_key = (effective_sheet_id, effective_ws_name, cred_sig)
    now = time.monotonic()

    if use_cache and cache_key in _WORKSHEET_CACHE:
        cached_at, cached_ws = _WORKSHEET_CACHE[cache_key]
        if now - cached_at < _WORKSHEET_CACHE_TTL_SEC:
            return cached_ws

    def _open() -> Any:
        client = _get_gspread_client()
        spreadsheet = client.open_by_key(effective_sheet_id)
        if effective_ws_name:
            try:
                return spreadsheet.worksheet(effective_ws_name)
            except Exception as err:
                if err.__class__.__name__ == "WorksheetNotFound":
                    return spreadsheet.add_worksheet(
                        title=effective_ws_name,
                        rows=1000,
                        cols=len(SHEET_COLUMNS),
                    )
                raise
        return spreadsheet.sheet1

    ws = _with_gsheets_retry(_open)
    if use_cache:
        _WORKSHEET_CACHE[cache_key] = (now, ws)
    return ws


def _get_settings_worksheet(
    create_if_missing: bool = False,
    sheet_id: Optional[str] = None,
) -> Optional[Any]:
    """Opens the dedicated UI settings worksheet without modifying the main data sheet."""
    effective_sheet_id = (sheet_id or get_config("GOOGLE_SHEET_ID")).strip()
    if not effective_sheet_id:
        return None

    cred_sig = (
        os.getenv("GOOGLE_CREDENTIALS_FILE", "").strip()
        or str(len(os.getenv("GOOGLE_CREDENTIALS_JSON", "")))
    )
    cache_key = (effective_sheet_id, SETTINGS_WORKSHEET_NAME, cred_sig)
    now = time.monotonic()

    if cache_key in _WORKSHEET_CACHE:
        cached_at, cached_ws = _WORKSHEET_CACHE[cache_key]
        if now - cached_at < _WORKSHEET_CACHE_TTL_SEC:
            return cached_ws

    def _open_settings() -> Optional[Any]:
        client = _get_gspread_client()
        spreadsheet = client.open_by_key(effective_sheet_id)
        try:
            return spreadsheet.worksheet(SETTINGS_WORKSHEET_NAME)
        except Exception as err:
            if err.__class__.__name__ == "WorksheetNotFound":
                if not create_if_missing:
                    return None
                ws_new = spreadsheet.add_worksheet(
                    title=SETTINGS_WORKSHEET_NAME,
                    rows=20,
                    cols=2,
                )
                ws_new.update(
                    values=[["key", "value"]],
                    range_name="A1:B1",
                    value_input_option="RAW",
                )
                return ws_new
            raise

    ws = _with_gsheets_retry(_open_settings)
    if ws is not None:
        _WORKSHEET_CACHE[cache_key] = (now, ws)
    return ws


def _sanitize_column_widths(raw_widths: Optional[Dict[str, Any]]) -> Dict[str, int]:
    result = dict(DEFAULT_COLUMN_WIDTHS)
    if not isinstance(raw_widths, dict):
        return result
    for col in REQUIRED_COLUMNS:
        if col in raw_widths:
            try:
                val = int(round(float(raw_widths[col])))
                result[col] = max(MIN_COLUMN_WIDTH_PX, min(MAX_COLUMN_WIDTH_PX, val))
            except (TypeError, ValueError):
                pass
    return result


def get_ui_column_widths(
    worksheet: Optional[Any] = None,
    sheet_id: Optional[str] = None,
) -> Dict[str, int]:
    """Loads saved table column widths (px) from the _ui_settings sheet, falling back to defaults."""
    try:
        ws = (
            worksheet
            if worksheet is not None
            else _get_settings_worksheet(create_if_missing=False, sheet_id=sheet_id)
        )
        if ws is None:
            return dict(DEFAULT_COLUMN_WIDTHS)
        rows = _with_gsheets_retry(ws.get_all_values)
        for row in rows[1:] if len(rows) > 1 else rows:
            if len(row) >= 2 and str(row[0]).strip() == "column_widths":
                parsed = json.loads(str(row[1]))
                return _sanitize_column_widths(parsed)
    except Exception:
        pass
    return dict(DEFAULT_COLUMN_WIDTHS)


def save_ui_column_widths(
    widths: Dict[str, Any],
    worksheet: Optional[Any] = None,
    sheet_id: Optional[str] = None,
) -> Dict[str, int]:
    """Persists table column widths (px) to the _ui_settings worksheet in Google Sheets."""
    clean_widths = _sanitize_column_widths(widths)
    ws = (
        worksheet
        if worksheet is not None
        else _get_settings_worksheet(create_if_missing=True, sheet_id=sheet_id)
    )
    if ws is None:
        raise ValueError(
            "GOOGLE_SHEET_ID не задан. Невозможно сохранить настройки ширины столбцов."
        )

    existing_rows = _with_gsheets_retry(ws.get_all_values)
    kv_rows: List[List[str]] = []
    found = False
    start_idx = 1 if (existing_rows and existing_rows[0] and str(existing_rows[0][0]).strip() == "key") else 0
    for row in existing_rows[start_idx:]:
        if not row or not str(row[0]).strip():
            continue
        k = str(row[0]).strip()
        v = str(row[1]) if len(row) > 1 else ""
        if k == "column_widths":
            kv_rows.append(["column_widths", json.dumps(clean_widths, ensure_ascii=False)])
            found = True
        else:
            kv_rows.append([k, v])
    if not found:
        kv_rows.append(["column_widths", json.dumps(clean_widths, ensure_ascii=False)])

    matrix = [["key", "value"]] + kv_rows
    _ensure_grid_capacity(ws, len(matrix), 2)
    _with_gsheets_retry(
        lambda: ws.update(
            values=matrix,
            range_name=f"A1:B{len(matrix)}",
            value_input_option="RAW",
        )
    )
    return clean_widths


def _parse_human_float(
    val: Any, field_name: str = "", allow_nan_as_none: bool = False
) -> Optional[float]:
    """Parses numbers robustly including human formatting like '1 250,50' or NBSP."""
    if val is None:
        return None
    label = f" в поле «{field_name}»" if field_name else ""
    if isinstance(val, bool):
        raise ValueError(f"Некорректное числовое значение{label}: «{val}».")
    if isinstance(val, (int, float)):
        f = float(val)
        if math.isnan(f):
            if allow_nan_as_none:
                return None
            raise ValueError(f"Некорректное числовое значение{label}: «{val}».")
        if not math.isfinite(f):
            raise ValueError(f"Некорректное числовое значение{label}: «{val}».")
        return f
    if not isinstance(val, str):
        if allow_nan_as_none and pd.isna(val):
            return None
        raise ValueError(f"Некорректное числовое значение{label}: «{val}».")

    text = re.sub(r"\s+", "", val)
    if not text:
        return None

    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        if text.count(",") == 1:
            text = text.replace(",", ".")
        else:
            text = text.replace(",", "")

    try:
        f = float(text)
    except ValueError as exc:
        raise ValueError(f"Некорректное числовое значение{label}: «{val}».") from exc
    if not math.isfinite(f):
        raise ValueError(f"Некорректное числовое значение{label}: «{val}».")
    return f


def _safe_sheet_float(val: Any) -> Optional[float]:
    try:
        return _parse_human_float(val, allow_nan_as_none=True)
    except ValueError:
        return None


def calculate_vat(
    price_no_vat: Optional[float], price_with_vat: Optional[float]
) -> Tuple[Optional[float], Optional[float]]:
    """Calculates missing VAT component with 20% rate. Rejects negative prices."""
    p_no_vat = _parse_human_float(price_no_vat, "Цена без НДС", allow_nan_as_none=False)
    p_with_vat = _parse_human_float(price_with_vat, "Цена с НДС", allow_nan_as_none=False)

    if p_no_vat is not None and p_no_vat < 0:
        raise ValueError(f"Цена без НДС не может быть отрицательной: {p_no_vat}.")
    if p_with_vat is not None and p_with_vat < 0:
        raise ValueError(f"Цена с НДС не может быть отрицательной: {p_with_vat}.")

    if p_with_vat is not None and p_no_vat is None:
        p_no_vat = round(p_with_vat / 1.2, 2)
        p_with_vat = round(p_with_vat, 2)
    elif p_no_vat is not None and p_with_vat is None:
        p_with_vat = round(p_no_vat * 1.2, 2)
        p_no_vat = round(p_no_vat, 2)
    elif p_no_vat is not None and p_with_vat is not None:
        p_no_vat = round(p_no_vat, 2)
        p_with_vat = round(p_with_vat, 2)
    return p_no_vat, p_with_vat


def _parse_row_id(val: Any) -> Optional[int]:
    if val is None:
        return None
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        if math.isnan(float(val)) or not math.isfinite(float(val)):
            return None
        rid = int(val)
        return rid if rid > 0 else None
    if not isinstance(val, str):
        if pd.isna(val):
            return None
        return None
    text = re.sub(r"\s+", "", val).replace(",", ".")
    if not text:
        return None
    try:
        parsed = float(text)
    except ValueError:
        return None
    if not math.isfinite(parsed):
        return None
    rid = int(parsed)
    return rid if rid > 0 else None


def _clean_str(val: Any, default: str = "") -> str:
    if val is None:
        return default
    if not isinstance(val, str) and pd.isna(val):
        return default
    text = str(val).strip()
    return text if text else default


def _clean_float(val: Any, field_name: str = "") -> Optional[float]:
    return _parse_human_float(val, field_name=field_name, allow_nan_as_none=True)


def _floats_equal(a: Optional[float], b: Optional[float]) -> bool:
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    return abs(a - b) < 1e-6


def _ensure_grid_capacity(
    ws: Any, needed_rows: int, needed_cols: int = len(SHEET_COLUMNS)
) -> None:
    current_rows = getattr(ws, "row_count", None)
    current_cols = getattr(ws, "col_count", None)
    rows_short = isinstance(current_rows, int) and needed_rows > current_rows
    cols_short = isinstance(current_cols, int) and needed_cols > current_cols
    if (rows_short or cols_short) and hasattr(ws, "resize"):
        target_rows = (
            max(needed_rows + 100, current_rows * 2)
            if rows_short and isinstance(current_rows, int)
            else (current_rows if isinstance(current_rows, int) else max(needed_rows, 100))
        )
        target_cols = (
            max(current_cols, needed_cols)
            if isinstance(current_cols, int)
            else needed_cols
        )
        _with_gsheets_retry(lambda: ws.resize(rows=target_rows, cols=target_cols))


def _record_to_sheet_row(rec: Dict[str, Any]) -> List[Any]:
    return [
        rec["id"],
        rec["updated_at"],
        rec["supplier"],
        rec["category"],
        rec["item_name"],
        rec["unit"],
        "" if rec["price_no_vat"] is None else rec["price_no_vat"],
        "" if rec["price_with_vat"] is None else rec["price_with_vat"],
        rec["currency"],
    ]


def _get_cell(row: List[Any], idx: Optional[int]) -> Any:
    if idx is None or idx < 0 or idx >= len(row):
        return ""
    return row[idx]


def _read_sheet_state(
    ws: Any, persist_missing_ids: bool = True
) -> Dict[str, Any]:
    raw_values: List[List[Any]] = _with_gsheets_retry(ws.get_all_values)
    if not raw_values:
        return {
            "records": [],
            "has_canonical_header": False,
            "raw_row_count": 0,
            "next_id": 1,
            "id_backfill_rows": set(),
        }

    header = [str(cell).strip() for cell in raw_values[0]]
    has_canonical_header = (
        len(header) >= len(SHEET_COLUMNS)
        and header[: len(SHEET_COLUMNS)] == SHEET_COLUMNS
    )
    col_map = {name: idx for idx, name in enumerate(header) if name}
    has_named_headers = "Наименование позиции" in col_map

    if not has_named_headers:
        if len(raw_values) == 1 and not any(header):
            return {
                "records": [],
                "has_canonical_header": False,
                "raw_row_count": 1,
                "next_id": 1,
                "id_backfill_rows": set(),
            }
        # Fallback to positional SHEET_COLUMNS mapping if someone erased Row 1 headers
        col_map = {name: idx for idx, name in enumerate(SHEET_COLUMNS)}
        data_start_idx = 0
        has_canonical_header = False
    else:
        data_start_idx = 1

    records: List[Dict[str, Any]] = []
    used_ids = set()

    for row_offset, raw_row in enumerate(raw_values[data_start_idx:], start=data_start_idx):
        if not any(str(c).strip() for c in raw_row):
            continue

        item_name = _clean_str(_get_cell(raw_row, col_map.get("Наименование позиции")))
        if not item_name:
            continue

        parsed_id = _parse_row_id(_get_cell(raw_row, col_map.get("id")))
        if parsed_id is not None and parsed_id not in used_ids:
            used_ids.add(parsed_id)
        else:
            parsed_id = None

        rec = {
            "sheet_row": row_offset + 1,
            "id": parsed_id,
            "updated_at": _clean_str(_get_cell(raw_row, col_map.get("Дата изменения"))),
            "supplier": normalize_supplier(_get_cell(raw_row, col_map.get("Поставщик"))),
            "category": normalize_category(
                _get_cell(raw_row, col_map.get("Категория")), DEFAULT_CATEGORY
            ),
            "item_name": item_name,
            "unit": _clean_str(_get_cell(raw_row, col_map.get("Ед. изм.")), "шт"),
            "price_no_vat": _safe_sheet_float(
                _get_cell(raw_row, col_map.get("Цена без НДС"))
            ),
            "price_with_vat": _safe_sheet_float(
                _get_cell(raw_row, col_map.get("Цена с НДС"))
            ),
            "currency": normalize_currency(
                _get_cell(raw_row, col_map.get("Валюта")), "UAH"
            ),
        }
        records.append(rec)

    next_id = (max(used_ids) + 1) if used_ids else 1
    id_backfills: List[Tuple[int, int]] = []
    id_backfill_rows = set()
    for rec in records:
        if rec["id"] is None:
            rec["id"] = next_id
            next_id += 1
            id_backfills.append((rec["sheet_row"], rec["id"]))
            id_backfill_rows.add(rec["sheet_row"])

    if persist_missing_ids and id_backfills and has_canonical_header:
        _with_gsheets_retry(
            lambda: ws.batch_update(
                [
                    {"range": f"A{sheet_row}", "values": [[assigned_id]]}
                    for sheet_row, assigned_id in id_backfills
                ],
                value_input_option="RAW",
            )
        )
        id_backfill_rows.clear()

    return {
        "records": records,
        "has_canonical_header": has_canonical_header,
        "raw_row_count": len(raw_values),
        "next_id": next_id,
        "id_backfill_rows": id_backfill_rows,
    }


def _rewrite_sheet_full(
    ws: Any, records: List[Dict[str, Any]], prev_row_count: int
) -> None:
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


def init_db(db_path: str = DB_PATH, worksheet: Optional[Any] = None) -> None:
    """Ensures the Google Sheet has the canonical 9-column header row."""
    ws = worksheet if worksheet is not None else get_worksheet()
    raw_values = _with_gsheets_retry(ws.get_all_values)
    if not raw_values or not any(str(c).strip() for c in raw_values[0]):
        _ensure_grid_capacity(ws, 1, len(SHEET_COLUMNS))
        _with_gsheets_retry(
            lambda: ws.update(
                values=[SHEET_COLUMNS],
                range_name="A1:I1",
                value_input_option="RAW",
            )
        )


def get_catalog_context(
    worksheet: Optional[Any] = None,
) -> Dict[str, List[str]]:
    """Reads item names, categories, and suppliers from the sheet in a SINGLE API read."""
    ws = worksheet if worksheet is not None else get_worksheet()
    state = _read_sheet_state(ws, persist_missing_ids=False)
    records = state["records"]
    names = [r["item_name"] for r in records if r["item_name"]]
    categories = sorted(
        {
            r["category"]
            for r in records
            if r["category"] and str(r["category"]).strip()
        }
    )
    suppliers = sorted(
        {
            r["supplier"]
            for r in records
            if r["supplier"] and str(r["supplier"]).strip()
        }
    )
    return {
        "names": names,
        "categories": categories,
        "suppliers": suppliers,
    }


def get_all_item_names(
    db_path: str = DB_PATH, worksheet: Optional[Any] = None
) -> List[str]:
    return get_catalog_context(worksheet=worksheet)["names"]


def find_fuzzy_candidates_in_list(
    raw_name: str,
    existing_names: List[str],
    limit: int = 5,
    score_cutoff: float = 70.0,
) -> List[str]:
    """Finds matching candidates in an already-loaded list of item names."""
    if not raw_name or not existing_names:
        return []
    matches = process.extract(
        raw_name,
        existing_names,
        scorer=fuzz.WRatio,
        limit=limit,
        score_cutoff=score_cutoff,
    )
    return [match[0] for match in matches]


def get_fuzzy_candidates(
    raw_name: str,
    limit: int = 5,
    db_path: str = DB_PATH,
    worksheet: Optional[Any] = None,
) -> List[str]:
    """Finds existing item names matching raw_name with cutoff 70."""
    if not raw_name:
        return []
    all_names = get_all_item_names(db_path=db_path, worksheet=worksheet)
    return find_fuzzy_candidates_in_list(raw_name, all_names, limit=limit, score_cutoff=70.0)


def get_all_categories(
    db_path: str = DB_PATH, worksheet: Optional[Any] = None
) -> List[str]:
    return get_catalog_context(worksheet=worksheet)["categories"]


def get_all_items_df(
    db_path: str = DB_PATH,
    include_id: bool = False,
    worksheet: Optional[Any] = None,
    persist_missing_ids: bool = True,
) -> pd.DataFrame:
    ws = worksheet if worksheet is not None else get_worksheet()
    state = _read_sheet_state(ws, persist_missing_ids=persist_missing_ids)
    records = sorted(state["records"], key=lambda r: r["id"], reverse=True)

    rows_data = [
        (
            r["id"],
            r["updated_at"],
            r["supplier"],
            r["category"],
            r["item_name"],
            r["unit"],
            r["price_no_vat"],
            r["price_with_vat"],
            r["currency"],
        )
        for r in records
    ]
    df = pd.DataFrame(rows_data, columns=SHEET_COLUMNS)
    if include_id:
        return df
    return df.drop(columns=["id"])


def get_item_by_name(
    name: str, db_path: str = DB_PATH, worksheet: Optional[Any] = None
) -> Optional[Dict[str, Any]]:
    target = name.strip().casefold()
    if not target:
        return None
    ws = worksheet if worksheet is not None else get_worksheet()
    state = _read_sheet_state(ws, persist_missing_ids=False)
    for rec in state["records"]:
        if rec["item_name"].casefold() == target:
            return {
                "id": rec["id"],
                "updated_at": rec["updated_at"],
                "supplier": rec["supplier"],
                "category": rec["category"],
                "item_name": rec["item_name"],
                "unit": rec["unit"],
                "price_no_vat": rec["price_no_vat"],
                "price_with_vat": rec["price_with_vat"],
                "currency": rec["currency"],
            }
    return None


def export_df_to_excel_bytes(df: pd.DataFrame) -> io.BytesIO:
    """Exports the given DataFrame to an in-memory Excel BytesIO buffer."""
    export_df = df.copy()
    if "id" in export_df.columns:
        export_df = export_df.drop(columns=["id"])

    ordered_cols = [col for col in REQUIRED_COLUMNS if col in export_df.columns]
    extra_cols = [col for col in export_df.columns if col not in ordered_cols]
    if ordered_cols:
        export_df = export_df[ordered_cols + extra_cols]

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        export_df.to_excel(writer, index=False)
    output.seek(0)
    return output


def _apply_upsert_in_memory(
    state: Dict[str, Any], items: List[Dict[str, Any]]
) -> Dict[str, Any]:
    records: List[Dict[str, Any]] = [dict(r) for r in state["records"]]
    by_name: Dict[str, Dict[str, Any]] = {
        rec["item_name"].casefold(): rec for rec in records
    }
    by_norm_name: Dict[str, Dict[str, Any]] = {
        normalize_item_key(rec["item_name"]): rec for rec in records
    }
    dirty_sheet_rows = set(state["id_backfill_rows"])
    new_records: List[Dict[str, Any]] = []
    inserted = 0
    updated = 0
    last_result = (False, "")

    weak_categories = {"", DEFAULT_CATEGORY, FALLBACK_CATEGORY}

    for item_dict in items:
        raw_matched = item_dict.get("matched_existing_name")
        matched_existing_name = (
            str(raw_matched).strip() if raw_matched is not None else ""
        )
        raw_name = (
            str(item_dict.get("item_name") or "").strip()
            or str(item_dict.get("raw_item_name") or "").strip()
        )

        incoming_supplier = normalize_supplier(item_dict.get("supplier"))
        incoming_category = normalize_category(
            item_dict.get("category"), DEFAULT_CATEGORY
        )
        incoming_unit = normalize_unit(item_dict.get("unit"), default=None)

        price_no_vat, price_with_vat = calculate_vat(
            item_dict.get("price_no_vat"), item_dict.get("price_with_vat")
        )

        incoming_currency = normalize_currency(item_dict.get("currency"), default="")
        raw_updated_at = item_dict.get("updated_at")
        updated_at = (
            str(raw_updated_at).strip()
            if raw_updated_at is not None and str(raw_updated_at).strip()
            else datetime.now().strftime("%Y-%m-%d")
        )

        existing_rec: Optional[Dict[str, Any]] = None
        if matched_existing_name:
            existing_rec = by_name.get(matched_existing_name.casefold()) or by_norm_name.get(
                normalize_item_key(matched_existing_name)
            )
        if existing_rec is None and raw_name:
            existing_rec = by_name.get(raw_name.casefold()) or by_norm_name.get(
                normalize_item_key(raw_name)
            )

        final_name = raw_name if raw_name else (matched_existing_name or "Без названия")
        if existing_rec is None and not raw_name and not matched_existing_name:
            existing_rec = by_name.get(final_name.casefold())

        if existing_rec is not None:
            existing_category = normalize_category(
                existing_rec["category"], DEFAULT_CATEGORY
            )
            existing_supplier = normalize_supplier(existing_rec["supplier"])
            existing_currency = normalize_currency(
                existing_rec["currency"], default=""
            )
            existing_unit = str(existing_rec["unit"] or "").strip() or "шт"

            if existing_category not in weak_categories:
                final_category = existing_category
            elif incoming_category not in weak_categories:
                final_category = incoming_category
            elif existing_category == FALLBACK_CATEGORY:
                final_category = existing_category
            else:
                final_category = incoming_category

            final_supplier = incoming_supplier if incoming_supplier else existing_supplier
            final_currency = (
                incoming_currency if incoming_currency else (existing_currency or "UAH")
            )
            final_unit = incoming_unit if incoming_unit else existing_unit

            has_incoming_price = price_no_vat is not None or price_with_vat is not None
            if not has_incoming_price:
                final_price_no_vat = existing_rec["price_no_vat"]
                final_price_with_vat = existing_rec["price_with_vat"]
            else:
                final_price_no_vat = price_no_vat
                final_price_with_vat = price_with_vat

            metadata_changed = (
                existing_supplier != final_supplier
                or existing_rec["category"] != final_category
                or existing_unit != final_unit
                or (existing_currency or "UAH") != final_currency
            )
            prices_changed = (
                not _floats_equal(existing_rec["price_no_vat"], final_price_no_vat)
                or not _floats_equal(existing_rec["price_with_vat"], final_price_with_vat)
            )

            # Skip no-op updates when neither price nor metadata was provided/changed
            if not has_incoming_price and not metadata_changed:
                last_result = (False, existing_rec["item_name"])
                continue

            if has_incoming_price or metadata_changed or prices_changed:
                existing_rec["updated_at"] = updated_at
                existing_rec["supplier"] = final_supplier
                existing_rec["category"] = final_category
                existing_rec["unit"] = final_unit
                existing_rec["price_no_vat"] = final_price_no_vat
                existing_rec["price_with_vat"] = final_price_with_vat
                existing_rec["currency"] = final_currency

                if existing_rec.get("sheet_row") is not None:
                    dirty_sheet_rows.add(existing_rec["sheet_row"])
                updated += 1
            last_result = (False, existing_rec["item_name"])
        else:
            insert_currency = incoming_currency if incoming_currency else "UAH"
            insert_unit = incoming_unit if incoming_unit else "шт"
            new_rec = {
                "sheet_row": None,
                "id": state["next_id"],
                "updated_at": updated_at,
                "supplier": incoming_supplier,
                "category": incoming_category,
                "item_name": final_name,
                "unit": insert_unit,
                "price_no_vat": price_no_vat,
                "price_with_vat": price_with_vat,
                "currency": insert_currency,
            }
            state["next_id"] += 1
            records.append(new_rec)
            new_records.append(new_rec)
            by_name[final_name.casefold()] = new_rec
            by_norm_name[normalize_item_key(final_name)] = new_rec
            inserted += 1
            last_result = (True, final_name)

    return {
        "records": records,
        "dirty_sheet_rows": dirty_sheet_rows,
        "new_records": new_records,
        "inserted": inserted,
        "updated": updated,
        "last_result": last_result,
    }


def _persist_batch_mutations(
    ws: Any, state: Dict[str, Any], mutation: Dict[str, Any]
) -> None:
    records = mutation["records"]
    dirty_sheet_rows = mutation["dirty_sheet_rows"]
    new_records = mutation["new_records"]

    if not state["has_canonical_header"]:
        _rewrite_sheet_full(ws, records, state["raw_row_count"])
        return

    batch_payload: List[Dict[str, Any]] = []
    rec_by_sheet_row = {
        rec["sheet_row"]: rec for rec in records if rec.get("sheet_row") is not None
    }
    for row_num in sorted(dirty_sheet_rows):
        rec = rec_by_sheet_row.get(row_num)
        if rec is not None:
            batch_payload.append(
                {"range": f"A{row_num}:I{row_num}", "values": [_record_to_sheet_row(rec)]}
            )

    if new_records:
        start_row = max(state["raw_row_count"], 1) + 1
        end_row = start_row + len(new_records) - 1
        _ensure_grid_capacity(ws, end_row, len(SHEET_COLUMNS))
        batch_payload.append(
            {
                "range": f"A{start_row}:I{end_row}",
                "values": [_record_to_sheet_row(r) for r in new_records],
            }
        )

    if batch_payload:
        _with_gsheets_retry(
            lambda: ws.batch_update(batch_payload, value_input_option="RAW")
        )


def upsert_items(
    items: List[Dict[str, Any]],
    db_path: str = DB_PATH,
    worksheet: Optional[Any] = None,
) -> Dict[str, int]:
    """Upserts a batch of items using minimal batch Google Sheets API calls."""
    if not items:
        return {"inserted": 0, "updated": 0}

    ws = worksheet if worksheet is not None else get_worksheet()
    state = _read_sheet_state(ws, persist_missing_ids=False)
    mutation = _apply_upsert_in_memory(state, items)
    if mutation["dirty_sheet_rows"] or mutation["new_records"] or not state["has_canonical_header"]:
        _persist_batch_mutations(ws, state, mutation)
    return {"inserted": mutation["inserted"], "updated": mutation["updated"]}


def upsert_item(
    item_dict: Dict[str, Any],
    db_path: str = DB_PATH,
    worksheet: Optional[Any] = None,
) -> Tuple[bool, str]:
    """
    Upserts an item enforcing 1 item = 1 row.
    Returns (is_inserted, item_name).
    """
    ws = worksheet if worksheet is not None else get_worksheet()
    state = _read_sheet_state(ws, persist_missing_ids=False)
    mutation = _apply_upsert_in_memory(state, [item_dict])
    if mutation["dirty_sheet_rows"] or mutation["new_records"] or not state["has_canonical_header"]:
        _persist_batch_mutations(ws, state, mutation)
    return mutation["last_result"]


def apply_editor_changes(
    original_df: pd.DataFrame,
    edited_df: pd.DataFrame,
    db_path: str = DB_PATH,
    worksheet: Optional[Any] = None,
) -> Dict[str, int]:
    """Applies deletions, updates, and insertions from data_editor in a single batch write."""
    today_str = datetime.now().strftime("%Y-%m-%d")

    orig_by_id: Dict[int, Dict[str, Any]] = {}
    if not original_df.empty and "id" in original_df.columns:
        for _, row in original_df.iterrows():
            rid = _parse_row_id(row.get("id"))
            if rid is not None:
                orig_unit_raw = _clean_str(row.get("Ед. изм."))
                orig_unit_norm = (
                    (normalize_unit(orig_unit_raw, default=orig_unit_raw) or orig_unit_raw)
                    if orig_unit_raw
                    else ""
                )
                orig_by_id[rid] = {
                    "updated_at": _clean_str(row.get("Дата изменения")),
                    "supplier": normalize_supplier(row.get("Поставщик")),
                    "category": normalize_category(row.get("Категория"), DEFAULT_CATEGORY),
                    "item_name": _clean_str(row.get("Наименование позиции")),
                    "unit": orig_unit_norm,
                    "price_no_vat": _clean_float(row.get("Цена без НДС"), "Цена без НДС"),
                    "price_with_vat": _clean_float(row.get("Цена с НДС"), "Цена с НДС"),
                    "currency": normalize_currency(row.get("Валюта"), default=""),
                }

    seen_names: Dict[str, str] = {}
    kept_ids = set()
    updates_by_id: Dict[int, Dict[str, Any]] = {}
    inserts: List[Dict[str, Any]] = []

    has_delete_col = DELETE_COLUMN in edited_df.columns

    for _, row in edited_df.iterrows():
        rid = _parse_row_id(row.get("id")) if "id" in edited_df.columns else None

        if has_delete_col:
            del_val = row.get(DELETE_COLUMN)
            if del_val is not None and not pd.isna(del_val) and bool(del_val):
                continue

        item_name = _clean_str(row.get("Наименование позиции"))
        supplier = normalize_supplier(row.get("Поставщик"))
        edit_no_vat = _clean_float(row.get("Цена без НДС"), "Цена без НДС")
        edit_with_vat = _clean_float(row.get("Цена с НДС"), "Цена с НДС")

        if not item_name:
            # Silently ignore accidentally added completely blank rows at the bottom
            if (
                (rid is None or rid not in orig_by_id)
                and not supplier
                and edit_no_vat is None
                and edit_with_vat is None
            ):
                continue
            raise ValueError("Наименование позиции не может быть пустым.")

        name_key = item_name.casefold()
        if name_key in seen_names:
            raise ValueError(f"Обнаружен дубликат наименования позиции: «{item_name}».")
        seen_names[name_key] = item_name

        category = normalize_category(row.get("Категория"), DEFAULT_CATEGORY)
        unit = normalize_unit(row.get("Ед. изм."), default="шт") or "шт"
        if edit_no_vat is not None and edit_no_vat < 0:
            raise ValueError(f"Цена без НДС не может быть отрицательной: {edit_no_vat}.")
        if edit_with_vat is not None and edit_with_vat < 0:
            raise ValueError(f"Цена с НДС не может быть отрицательной: {edit_with_vat}.")
        currency = normalize_currency(row.get("Валюта"), default="UAH")
        edit_updated_at = _clean_str(row.get("Дата изменения"))

        if rid is not None and rid in orig_by_id:
            kept_ids.add(rid)
            orig = orig_by_id[rid]
            edit_unit_raw = _clean_str(row.get("Ед. изм."))
            final_unit = (
                (normalize_unit(edit_unit_raw, default=edit_unit_raw) or edit_unit_raw)
                if edit_unit_raw
                else ("" if not orig["unit"] else "шт")
            )
            edit_currency_raw = normalize_currency(row.get("Валюта"), default="")
            final_currency = (
                edit_currency_raw
                if edit_currency_raw
                else ("" if not orig["currency"] else "UAH")
            )

            no_changed = not _floats_equal(orig["price_no_vat"], edit_no_vat)
            with_changed = not _floats_equal(orig["price_with_vat"], edit_with_vat)

            if no_changed and not with_changed:
                if edit_no_vat is not None:
                    final_no_vat = round(edit_no_vat, 2)
                    final_with_vat = round(edit_no_vat * 1.2, 2)
                else:
                    final_no_vat, final_with_vat = calculate_vat(edit_no_vat, edit_with_vat)
            elif with_changed and not no_changed:
                if edit_with_vat is not None:
                    final_with_vat = round(edit_with_vat, 2)
                    final_no_vat = round(edit_with_vat / 1.2, 2)
                else:
                    final_no_vat, final_with_vat = calculate_vat(edit_no_vat, edit_with_vat)
            elif no_changed and with_changed:
                final_no_vat, final_with_vat = calculate_vat(edit_no_vat, edit_with_vat)
            else:
                final_no_vat = orig["price_no_vat"]
                final_with_vat = orig["price_with_vat"]

            final_prices_changed = (
                not _floats_equal(orig["price_no_vat"], final_no_vat)
            ) or (not _floats_equal(orig["price_with_vat"], final_with_vat))

            business_changed = (
                orig["supplier"] != supplier
                or orig["category"] != category
                or orig["item_name"] != item_name
                or orig["unit"] != final_unit
                or final_prices_changed
                or orig["currency"] != final_currency
            )
            date_changed = orig["updated_at"] != edit_updated_at

            if business_changed or date_changed:
                new_updated_at = today_str if business_changed else edit_updated_at
                updates_by_id[rid] = {
                    "updated_at": new_updated_at,
                    "supplier": supplier,
                    "category": category,
                    "item_name": item_name,
                    "unit": final_unit or "шт",
                    "price_no_vat": final_no_vat,
                    "price_with_vat": final_with_vat,
                    "currency": final_currency or "UAH",
                }
        else:
            final_no_vat, final_with_vat = calculate_vat(edit_no_vat, edit_with_vat)
            inserts.append(
                {
                    "updated_at": edit_updated_at or today_str,
                    "supplier": supplier,
                    "category": category,
                    "item_name": item_name,
                    "unit": unit,
                    "price_no_vat": final_no_vat,
                    "price_with_vat": final_with_vat,
                    "currency": currency,
                }
            )

    deleted_ids = {rid for rid in orig_by_id if rid not in kept_ids}
    if not inserts and not updates_by_id and not deleted_ids:
        return {"inserted": 0, "updated": 0, "deleted": 0}

    ws = worksheet if worksheet is not None else get_worksheet()
    state = _read_sheet_state(ws, persist_missing_ids=False)
    records: List[Dict[str, Any]] = [dict(r) for r in state["records"]]

    other_db_names = {
        rec["item_name"].strip().casefold(): rec["item_name"]
        for rec in records
        if rec["id"] not in orig_by_id
    }
    for name_key, orig_label in seen_names.items():
        if name_key in other_db_names:
            raise ValueError(
                f"Позиция с наименованием «{orig_label}» уже существует в базе данных."
            )

    actual_deleted = 0
    actual_updated = 0

    if deleted_ids or not state["has_canonical_header"]:
        kept_records: List[Dict[str, Any]] = []
        for rec in records:
            if rec["id"] in deleted_ids:
                actual_deleted += 1
                continue
            upd = updates_by_id.get(rec["id"])
            if upd is not None:
                rec.update(upd)
                actual_updated += 1
            kept_records.append(rec)

        for ins in inserts:
            kept_records.append(
                {
                    "id": state["next_id"],
                    "updated_at": ins["updated_at"],
                    "supplier": ins["supplier"],
                    "category": ins["category"],
                    "item_name": ins["item_name"],
                    "unit": ins["unit"],
                    "price_no_vat": ins["price_no_vat"],
                    "price_with_vat": ins["price_with_vat"],
                    "currency": ins["currency"],
                }
            )
            state["next_id"] += 1

        if actual_deleted > 0 or actual_updated > 0 or inserts or not state["has_canonical_header"]:
            _rewrite_sheet_full(ws, kept_records, state["raw_row_count"])
    else:
        dirty_sheet_rows = set(state["id_backfill_rows"])
        for rec in records:
            upd = updates_by_id.get(rec["id"])
            if upd is not None:
                rec.update(upd)
                actual_updated += 1
                if rec.get("sheet_row") is not None:
                    dirty_sheet_rows.add(rec["sheet_row"])

        new_records: List[Dict[str, Any]] = []
        for ins in inserts:
            new_rec = {
                "sheet_row": None,
                "id": state["next_id"],
                "updated_at": ins["updated_at"],
                "supplier": ins["supplier"],
                "category": ins["category"],
                "item_name": ins["item_name"],
                "unit": ins["unit"],
                "price_no_vat": ins["price_no_vat"],
                "price_with_vat": ins["price_with_vat"],
                "currency": ins["currency"],
            }
            state["next_id"] += 1
            records.append(new_rec)
            new_records.append(new_rec)

        if dirty_sheet_rows or new_records:
            _persist_batch_mutations(
                ws,
                state,
                {
                    "records": records,
                    "dirty_sheet_rows": dirty_sheet_rows,
                    "new_records": new_records,
                },
            )

    return {
        "inserted": len(inserts),
        "updated": actual_updated,
        "deleted": actual_deleted,
    }
