import io
import math
import os
import time
from typing import Callable, Dict, List, Optional, Tuple

import openpyxl
from docx import Document
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph
from google import genai
from google.genai import types
from pydantic import BaseModel, Field, field_validator
from rapidfuzz import fuzz, process

from db import (
    DB_PATH,
    DEFAULT_CATEGORY,
    find_fuzzy_candidates_in_list,
    get_catalog_context,
    get_config,
    normalize_category,
    normalize_currency,
    normalize_item_key,
    normalize_supplier,
    normalize_unit,
)

DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"
DEFAULT_HTTP_TIMEOUT_MS = 120_000
DIRECT_PROMPT_ITEM_LIMIT = 2000
MAX_TEXT_CANDIDATES = 250
XLSX_MAX_ROWS_PER_CHUNK = 250
MAX_BATCH_INLINE_BYTES = 15 * 1024 * 1024


def group_image_batches(
    entries: List[Tuple[object, int]],
    max_count: int,
    max_total_bytes: int = MAX_BATCH_INLINE_BYTES,
) -> List[List[object]]:
    """Groups (payload, size_bytes) entries into batches respecting both count and total byte size."""
    if not entries:
        return []
    safe_max_count = max(1, int(max_count))
    batches: List[List[object]] = []
    current_batch: List[object] = []
    current_bytes = 0

    for payload, size_bytes in entries:
        item_size = max(0, int(size_bytes))
        if current_batch and (
            len(current_batch) >= safe_max_count
            or (current_bytes + item_size > max_total_bytes)
        ):
            batches.append(current_batch)
            current_batch = []
            current_bytes = 0
        current_batch.append(payload)
        current_bytes += item_size

    if current_batch:
        batches.append(current_batch)
    return batches

BASE_CATEGORIES = [
    "Кабельно-проводниковая продукция",
    "Арматура и ЛЭП",
    "Автоматика и защита",
    "Электрооборудование и щиты",
    "Освещение",
    "Крепеж и расходники",
    "Металлоконструкции и опоры",
    "Инструмент и СИЗ",
    "Строительные материалы",
    "Прочее",
]


def _clean_optional_float(v: object) -> Optional[float]:
    if v is None or isinstance(v, bool):
        return None
    try:
        f = float(v)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return None
    if not math.isfinite(f):
        return None
    return f


class ExtractedItem(BaseModel):
    supplier: Optional[str] = Field(
        default=None,
        description="Поставщик или продавец из документа, либо null, если в документе/скриншоте нет названия поставщика",
    )
    category: Optional[str] = Field(
        default="Прочее",
        description="Краткая категория товара строго из предложенного списка (или 'Прочее', если ничего не подходит)",
    )
    raw_item_name: str = Field(description="Точное наименование товара или услуги из документа")
    matched_existing_name: Optional[str] = Field(
        default=None,
        description="Точное наименование из переданного списка существующих товаров в базе, если это тот же товар, иначе null",
    )
    unit: Optional[str] = Field(
        default=None,
        description="Единица измерения (шт, м, пог. м, кг, т, компл, пак и т.д.), либо null, если в документе не указана",
    )
    price_no_vat: Optional[float] = Field(
        default=None,
        description="Цена без НДС за единицу (только если прямо указана в документе и > 0, иначе null)",
    )
    price_with_vat: Optional[float] = Field(
        default=None,
        description="Цена с НДС за единицу (только если прямо указана в документе и > 0, иначе null)",
    )
    currency: Optional[str] = Field(
        default=None,
        description="Валюта документа ('UAH', 'USD', 'EUR', 'RUB'), либо null, если валюта явно не указана",
    )

    @field_validator("raw_item_name", mode="before")
    @classmethod
    def _normalize_raw_name(cls, v: object) -> str:
        if v is None:
            return ""
        return str(v).strip()

    @field_validator("supplier", mode="before")
    @classmethod
    def _normalize_supplier(cls, v: object) -> Optional[str]:
        cleaned = normalize_supplier(v)
        return cleaned if cleaned else None

    @field_validator("category", mode="before")
    @classmethod
    def _normalize_category_field(cls, v: object) -> str:
        return normalize_category(v, default="Прочее")

    @field_validator("unit", mode="before")
    @classmethod
    def _normalize_unit_field(cls, v: object) -> Optional[str]:
        return normalize_unit(v, default=None)

    @field_validator("currency", mode="before")
    @classmethod
    def _normalize_currency_field(cls, v: object) -> Optional[str]:
        cleaned = normalize_currency(v, default="")
        return cleaned if cleaned else None

    @field_validator("price_no_vat", "price_with_vat", mode="before")
    @classmethod
    def _normalize_price_field(cls, v: object) -> Optional[float]:
        return _clean_optional_float(v)


class InvoiceData(BaseModel):
    items: List[ExtractedItem] = Field(default_factory=list)


class MatchDecision(BaseModel):
    index: int = Field(description="Индекс позиции из переданного списка (0-based)")
    matched_existing_name: Optional[str] = Field(
        default=None,
        description="Точное имя из списка кандидатов, если это тот же товар с теми же тех. характеристиками, иначе null",
    )


class MatchDecisionBatch(BaseModel):
    decisions: List[MatchDecision] = Field(default_factory=list)


def _extract_table_lines(table: Table) -> List[str]:
    table_lines: List[str] = []
    for row in table.rows:
        seen_tcs = set()
        cells: List[str] = []
        nested_lines: List[str] = []
        for cell in row.cells:
            tc_id = id(cell._tc)
            if tc_id in seen_tcs:
                continue
            seen_tcs.add(tc_id)
            cell_paragraphs = [
                p.text.strip().replace("\n", " ")
                for p in cell.paragraphs
                if p.text and p.text.strip()
            ]
            cells.append(" ".join(cell_paragraphs))
            for nested_tbl in cell.tables:
                nested_lines.extend(_extract_table_lines(nested_tbl))
        if any(cells):
            table_lines.append(" | ".join(cells))
        if nested_lines:
            table_lines.extend(nested_lines)
    return table_lines


def _extract_container_lines(container, seen_blocks: set) -> List[str]:
    lines: List[str] = []
    for paragraph in container.paragraphs:
        txt = paragraph.text.strip()
        if txt and ("p", txt) not in seen_blocks:
            seen_blocks.add(("p", txt))
            lines.append(txt)
    for table in container.tables:
        t_lines = _extract_table_lines(table)
        if t_lines:
            sig = ("t", tuple(t_lines))
            if sig not in seen_blocks:
                seen_blocks.add(sig)
                lines.append("\n" + "\n".join(t_lines) + "\n")
    return lines


def extract_text_from_docx(file_bytes: bytes) -> str:
    """Extracts headers, body (preserving paragraph/table order & nested tables), and footers from docx."""
    doc = Document(io.BytesIO(file_bytes))
    header_lines: List[str] = []
    footer_lines: List[str] = []
    seen_header_blocks = set()
    seen_footer_blocks = set()

    for section in doc.sections:
        header_lines.extend(_extract_container_lines(section.header, seen_header_blocks))
        footer_lines.extend(_extract_container_lines(section.footer, seen_footer_blocks))

    body_lines: List[str] = []
    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            txt = Paragraph(child, doc).text.strip()
            if txt:
                body_lines.append(txt)
        elif isinstance(child, CT_Tbl):
            table_lines = _extract_table_lines(Table(child, doc))
            if table_lines:
                body_lines.append("\n" + "\n".join(table_lines) + "\n")

    return "\n".join(header_lines + body_lines + footer_lines)


def _trim_row_cells(row: Tuple[object, ...]) -> List[str]:
    cells = [str(val).strip() if val is not None else "" for val in row]
    while cells and not cells[-1]:
        cells.pop()
    return cells


def _extract_xlsx_rows(file_bytes: bytes, data_only: bool = True) -> List[Tuple[str, List[str]]]:
    """Returns a list of (sheet_name, non_empty_formatted_lines) tuples."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=data_only)
    sheets_data: List[Tuple[str, List[str]]] = []
    try:
        for sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]
            sheet_lines: List[str] = []
            for row in sheet.iter_rows(values_only=True):
                row_cells = _trim_row_cells(row)
                if any(row_cells):
                    sheet_lines.append(" | ".join(row_cells))
            if sheet_lines:
                sheets_data.append((sheet_name, sheet_lines))
    finally:
        wb.close()
    return sheets_data


def extract_chunks_from_xlsx(
    file_bytes: bytes, max_rows_per_chunk: int = XLSX_MAX_ROWS_PER_CHUNK
) -> List[str]:
    """Extracts xlsx into one or more text chunks, preserving sheet headers on each chunk."""
    sheets_data = _extract_xlsx_rows(file_bytes, data_only=True)
    if not sheets_data:
        # Fallback if formulas were saved without cached values
        sheets_data = _extract_xlsx_rows(file_bytes, data_only=False)
    if not sheets_data:
        return []

    chunks: List[str] = []
    current_lines: List[str] = []
    current_rows = 0

    for sheet_name, sheet_lines in sheets_data:
        header_context = sheet_lines[:2]
        idx = 0
        while idx < len(sheet_lines):
            remaining_capacity = max_rows_per_chunk - current_rows
            if remaining_capacity <= len(header_context) and current_lines:
                chunks.append("\n".join(current_lines))
                current_lines = []
                current_rows = 0
                remaining_capacity = max_rows_per_chunk

            if idx == 0:
                slice_lines = sheet_lines[:remaining_capacity]
                current_lines.append(f"\n--- Лист: {sheet_name} ---")
                current_lines.extend(slice_lines)
                current_rows += len(slice_lines)
                idx += len(slice_lines)
            else:
                body_capacity = max(1, remaining_capacity - len(header_context))
                slice_lines = sheet_lines[idx : idx + body_capacity]
                current_lines.append(f"\n--- Лист: {sheet_name} (продолжение) ---")
                current_lines.extend(header_context)
                current_lines.extend(slice_lines)
                current_rows += len(header_context) + len(slice_lines)
                idx += len(slice_lines)

            if current_rows >= max_rows_per_chunk:
                chunks.append("\n".join(current_lines))
                current_lines = []
                current_rows = 0

    if current_lines:
        chunks.append("\n".join(current_lines))

    return chunks


def extract_text_from_xlsx(file_bytes: bytes) -> str:
    """Extracts cell values from xlsx into a markdown formatted text string."""
    sheets_data = _extract_xlsx_rows(file_bytes, data_only=True)
    if not sheets_data:
        sheets_data = _extract_xlsx_rows(file_bytes, data_only=False)
    lines: List[str] = []
    for sheet_name, sheet_lines in sheets_data:
        lines.append(f"\n--- Лист: {sheet_name} ---")
        lines.extend(sheet_lines)
    return "\n".join(lines)


def _select_candidates_for_text(
    doc_text: str,
    existing_names: List[str],
    max_candidates: int = MAX_TEXT_CANDIDATES,
) -> List[str]:
    """Pre-filters existing item names relevant to a text document using rapidfuzz."""
    if not existing_names:
        return []
    if len(existing_names) <= max_candidates:
        return list(existing_names)

    scored: Dict[str, float] = {}
    seen_queries = set()
    for line in doc_text.splitlines():
        for segment in line.split("|"):
            q = segment.strip()
            if len(q) < 4 or len(q) > 200:
                continue
            if not any(ch.isalpha() for ch in q):
                continue
            q_key = q.casefold()
            if q_key in seen_queries:
                continue
            seen_queries.add(q_key)
            for match_name, score, _ in process.extract(
                q,
                existing_names,
                scorer=fuzz.WRatio,
                limit=5,
                score_cutoff=65.0,
            ):
                if score > scored.get(match_name, 0.0):
                    scored[match_name] = score

    ranked = sorted(scored.items(), key=lambda kv: kv[1], reverse=True)
    return [name for name, _ in ranked[:max_candidates]]


def build_system_instruction(
    existing_names: List[str],
    existing_categories: Optional[List[str]] = None,
    existing_suppliers: Optional[List[str]] = None,
    include_names_block: bool = True,
) -> str:
    unique_sorted_names = sorted(
        {str(name).strip() for name in existing_names if name and str(name).strip()}
    )
    if include_names_block and unique_sorted_names:
        formatted_names = "\n".join(f"- {name}" for name in unique_sorted_names)
        names_block = (
            "Список уже существующих наименований товаров в базе (для сопоставления matched_existing_name):\n"
            f"{formatted_names}\n\n"
            "Инструкция по сопоставлению:\n"
            "- ОБЪЕДИНЯЙ семантически идентичные товары (разный порядок слов, регистр, замена латинской 'x' на кириллическую 'х', "
            "разделители точка/запятая в числах, например '3x2.5' и '3х2,5'). В этом случае укажи в matched_existing_name ТОЧНОЕ наименование из списка выше.\n"
            "- СТРОГО ЗАПРЕЩЕНО объединять позиции с разными техническими характеристиками: сечением, номиналом, размером, "
            "напряжением, маркой или моделью (например, '3х2.5' и '3х1.5', '16А' и '25А', '220В' и '380В').\n"
            "- Если точного соответствия по характеристикам нет или это новая позиция, обязательно укажи matched_existing_name: null.\n"
        )
    elif include_names_block:
        names_block = "База товаров пуста. Для всех позиций укажи matched_existing_name: null.\n"
    else:
        names_block = "Для всех позиций укажи matched_existing_name: null (сопоставление выполняется на следующем этапе).\n"

    categories_set = {cat.strip() for cat in BASE_CATEGORIES if cat and cat.strip()}
    if existing_categories:
        for cat in existing_categories:
            cleaned_cat = normalize_category(cat, default="")
            if cleaned_cat and cleaned_cat != DEFAULT_CATEGORY:
                categories_set.add(cleaned_cat)

    extra_categories = sorted(c for c in categories_set if c not in BASE_CATEGORIES)
    merged_categories = [c for c in BASE_CATEGORIES if c != DEFAULT_CATEGORY] + extra_categories
    categories_block = (
        "Список категорий товаров (используй СТРОГО точное написание из этого списка, не переводи названия на другой язык):\n"
        + "\n".join(f"- {cat}" for cat in merged_categories)
        + "\n"
        + "Примечание: строительная стальная арматура (А500С, В500С, металлопрокат) относится к «Строительные материалы» "
        + "или «Металлоконструкции и опоры», а НЕ к «Арматура и ЛЭП» (которая предназначена для электротехнической арматуры ЛЭП/СИП).\n\n"
    )

    suppliers_block = ""
    if existing_suppliers:
        clean_suppliers = sorted(
            {normalize_supplier(s) for s in existing_suppliers if normalize_supplier(s)}
        )[:200]
        if clean_suppliers:
            suppliers_block = (
                "Известные поставщики в базе (если в документе тот же поставщик, используй ТОЧНОЕ написание из списка, "
                "чтобы не плодить дубли и опечатки):\n"
                + "\n".join(f"- {s}" for s in clean_suppliers)
                + "\n\n"
            )

    system_prompt = (
        "Ты — профессиональный эксперт по обработке счетов, коммерческих предложений и накладных.\n"
        "Твоя задача — извлечь все товарные позиции из переданного документа.\n\n"
        "Правила извлечения:\n"
        "1. supplier: название поставщика/продавца (из шапки или реквизитов документа). Всегда сокращай «Товариство з обмеженою відповідальністю» (и «ТзОВ») до короткого «ТОВ» (например: ТОВ \"АЛІТ\"). Если на скриншоте или в документе нет названия поставщика — ОБЯЗАТЕЛЬНО верни null и НЕ придумывай заглушки вроде «Не указан», «Продавец» или «Поставщик».\n"
        "2. category: наиболее подходящая категория СТРОГО из списка категорий ниже (или 'Прочее', если ничего не подходит).\n"
        "3. raw_item_name: оригинальное наименование товара из документа.\n"
        "4. matched_existing_name: точное имя из списка существующих товаров в базе (если совпадает) или null.\n"
        "5. unit: стандартная единица измерения ('шт', 'м', 'пог. м', 'кг', 'т', 'компл', 'пак', 'уп', 'пар', 'л', 'м2', 'м3'). Если единица измерения явно НЕ указана в документе — верни null.\n"
        "6. price_no_vat: цена за единицу БЕЗ НДС (только если прямо указана в документе и > 0, иначе null).\n"
        "7. price_with_vat: цена за единицу С НДС (только если прямо указана в документе и > 0, иначе null).\n"
        "8. currency: валюта документа ('UAH', 'USD', 'EUR', 'RUB'). Если валюта явно не указана — ОБЯЗАТЕЛЬНО верни null.\n\n"
        "КРИТИЧЕСКИ ВАЖНО:\n"
        "- В одном запросе может быть передано несколько отдельных скриншотов/таблиц — извлеки все товарные позиции со всех прикрепленных изображений.\n"
        "- НЕ включай строки итогов («Итого», «Всього», «НДС/ПДВ»), скидок/возвратов с отрицательными ценами, а также разовые услуги доставки/транспортно-експедиційні послуги.\n"
        "- НЕ производи математический пересчет НДС самостоятельно! Извлекай только явно указанные в документе цифры.\n"
        "- Если в документе указана только цена с НДС — заполни price_with_vat, а price_no_vat оставь null.\n"
        "- Если в документе указана только цена без НДС — заполни price_no_vat, а price_with_vat оставь null.\n\n"
        f"{categories_block}"
        f"{suppliers_block}"
        f"{names_block}"
    )
    return system_prompt


class DailyQuotaExceededError(RuntimeError):
    pass


class LocalDocumentParseError(ValueError):
    pass


def get_gemini_model() -> str:
    return get_config("GEMINI_MODEL", DEFAULT_GEMINI_MODEL) or DEFAULT_GEMINI_MODEL


def _is_daily_quota_error(err: Exception) -> bool:
    msg = str(err).lower()
    if "limit: 0" in msg or "limit:0" in msg:
        return True
    has_quota_code = ("429" in msg) or ("resource_exhausted" in msg)
    has_minute_marker = any(
        marker in msg
        for marker in ("perminute", "per_minute", "requestsperminute", "per minute", "rpm")
    )
    has_daily_marker = any(
        marker in msg
        for marker in ("perday", "per_day", "requestsperday", "per day", "daily", "rpd")
    )
    return has_quota_code and has_daily_marker and not has_minute_marker


def _is_retryable_api_error(err: Exception) -> bool:
    if _is_daily_quota_error(err):
        return False
    msg = str(err).lower()
    return any(
        marker in msg
        for marker in ("429", "resource_exhausted", "503", "504", "unavailable", "deadline")
    )


def _create_gemini_client(
    api_key: Optional[str] = None,
    timeout_ms: int = DEFAULT_HTTP_TIMEOUT_MS,
) -> genai.Client:
    effective_api_key = api_key or get_config("GEMINI_API_KEY")
    if not effective_api_key or effective_api_key == "your_key_here":
        raise ValueError(
            "GEMINI_API_KEY не установлен. Укажите действительный ключ в .env или Secrets."
        )

    return genai.Client(
        api_key=effective_api_key,
        http_options=types.HttpOptions(timeout=timeout_ms),
    )


def _prepare_gemini_context(
    api_key: Optional[str] = None,
    db_path: str = DB_PATH,
    timeout_ms: int = DEFAULT_HTTP_TIMEOUT_MS,
    catalog_context: Optional[Dict[str, List[str]]] = None,
    candidate_names_override: Optional[List[str]] = None,
    include_names_block: bool = True,
) -> Tuple[genai.Client, str, Dict[str, List[str]]]:
    client = _create_gemini_client(api_key=api_key, timeout_ms=timeout_ms)
    catalog = catalog_context if catalog_context is not None else get_catalog_context()
    prompt_names = (
        candidate_names_override
        if candidate_names_override is not None
        else catalog["names"]
    )
    system_instruction = build_system_instruction(
        prompt_names,
        existing_categories=catalog["categories"],
        existing_suppliers=catalog.get("suppliers"),
        include_names_block=include_names_block,
    )
    return client, system_instruction, catalog


def _sanitize_extracted_items(items: List[ExtractedItem]) -> List[ExtractedItem]:
    """Filters out empty rows and negative-price discount lines; clears zero prices."""
    cleaned: List[ExtractedItem] = []
    for item in items:
        if not item.raw_item_name or not item.raw_item_name.strip():
            continue
        if (item.price_no_vat is not None and item.price_no_vat < 0) or (
            item.price_with_vat is not None and item.price_with_vat < 0
        ):
            continue
        p_no = None if (item.price_no_vat is not None and item.price_no_vat <= 0) else item.price_no_vat
        p_with = (
            None if (item.price_with_vat is not None and item.price_with_vat <= 0) else item.price_with_vat
        )
        if p_no != item.price_no_vat or p_with != item.price_with_vat:
            item = item.model_copy(update={"price_no_vat": p_no, "price_with_vat": p_with})
        cleaned.append(item)
    return cleaned


def _check_max_tokens_truncation(response: object) -> bool:
    candidates = getattr(response, "candidates", None)
    if not candidates:
        return False
    for cand in candidates:
        reason = str(getattr(cand, "finish_reason", "") or "").upper()
        if "MAX_TOKENS" in reason:
            return True
    return False


def _call_gemini_structured(
    client,
    contents,
    system_instruction: str,
    response_schema,
    model_name: Optional[str] = None,
    max_retries: int = 2,
    retry_base_delay: float = 15.0,
    on_before_api_call: Optional[Callable[[], None]] = None,
):
    effective_model = (model_name or get_gemini_model()).strip() or DEFAULT_GEMINI_MODEL
    config = types.GenerateContentConfig(
        system_instruction=system_instruction,
        response_mime_type="application/json",
        response_schema=response_schema,
        temperature=0.1,
    )

    response = None
    for attempt in range(1, max_retries + 2):
        if on_before_api_call is not None:
            on_before_api_call()
        try:
            response = client.models.generate_content(
                model=effective_model,
                contents=contents,
                config=config,
            )
            break
        except Exception as err:
            if _is_daily_quota_error(err):
                raise DailyQuotaExceededError(str(err)) from err
            if _is_retryable_api_error(err) and attempt <= max_retries:
                time.sleep(retry_base_delay * attempt)
                continue
            raise

    return response


def _generate_invoice_data(
    client,
    contents,
    system_instruction: str,
    model_name: Optional[str] = None,
    max_retries: int = 2,
    retry_base_delay: float = 15.0,
    on_before_api_call: Optional[Callable[[], None]] = None,
) -> List[ExtractedItem]:
    response = _call_gemini_structured(
        client=client,
        contents=contents,
        system_instruction=system_instruction,
        response_schema=InvoiceData,
        model_name=model_name,
        max_retries=max_retries,
        retry_base_delay=retry_base_delay,
        on_before_api_call=on_before_api_call,
    )

    if response is not None and hasattr(response, "parsed") and response.parsed is not None:
        parsed_obj = response.parsed
        if isinstance(parsed_obj, InvoiceData):
            return _sanitize_extracted_items(parsed_obj.items)
        if isinstance(parsed_obj, dict):
            return _sanitize_extracted_items(InvoiceData.model_validate(parsed_obj).items)
        if hasattr(parsed_obj, "items") and not callable(parsed_obj.items):
            return _sanitize_extracted_items(list(parsed_obj.items))

    raw_text = (response.text if response is not None else None) or "{}"
    try:
        validated = InvoiceData.model_validate_json(raw_text)
    except Exception as err:
        if response is not None and _check_max_tokens_truncation(response):
            raise RuntimeError(
                "Ответ ИИ был обрезан из-за слишком большого числа позиций в одном запросе. "
                "Уменьшите размер пачки скриншотов или разбейте документ на части."
            ) from err
        raise RuntimeError(f"Некорректный JSON-ответ от Gemini: {err}") from err
    return _sanitize_extracted_items(validated.items)


def _post_match_items(
    items: List[ExtractedItem],
    existing_names: List[str],
    client=None,
    allow_llm_disambiguation: bool = False,
    model_name: Optional[str] = None,
    max_retries: int = 2,
    retry_base_delay: float = 15.0,
    on_before_api_call: Optional[Callable[[], None]] = None,
) -> List[ExtractedItem]:
    """Applies local normalized exact matching and optional batched rapidfuzz+LLM disambiguation."""
    if not items or not existing_names:
        return items

    by_norm: Dict[str, str] = {}
    for name in existing_names:
        key = normalize_item_key(name)
        if key and key not in by_norm:
            by_norm[key] = name

    resolved: List[ExtractedItem] = []
    ambiguous_indices: List[int] = []
    ambiguous_candidates: Dict[int, List[str]] = {}

    for idx, item in enumerate(items):
        if item.matched_existing_name:
            norm_m = normalize_item_key(item.matched_existing_name)
            if norm_m in by_norm:
                resolved.append(item.model_copy(update={"matched_existing_name": by_norm[norm_m]}))
                continue
            item = item.model_copy(update={"matched_existing_name": None})

        norm_raw = normalize_item_key(item.raw_item_name)
        if norm_raw in by_norm:
            resolved.append(item.model_copy(update={"matched_existing_name": by_norm[norm_raw]}))
            continue

        resolved.append(item)
        if allow_llm_disambiguation:
            cands = find_fuzzy_candidates_in_list(
                item.raw_item_name,
                existing_names,
                limit=5,
                score_cutoff=70.0,
            )
            if cands:
                ambiguous_indices.append(idx)
                ambiguous_candidates[idx] = cands

    if not allow_llm_disambiguation or not ambiguous_indices or client is None:
        return resolved

    lines = [
        "Сопоставь каждую новую позицию с кандидатами из базы данных.",
        "Объединяй ТОЛЬКО семантически идентичные товары с одинаковыми техническими характеристиками "
        "(сечение, номинал, размер, напряжение, марка, модель). Если точного совпадения нет — верни null.",
        "",
    ]
    for idx in ambiguous_indices:
        lines.append(f"[{idx}] Новый товар: {resolved[idx].raw_item_name}")
        lines.append("    Кандидаты:")
        for cand in ambiguous_candidates[idx]:
            lines.append(f"    - {cand}")

    response = _call_gemini_structured(
        client=client,
        contents=["\n".join(lines)],
        system_instruction=(
            "Ты — строгий эксперт по дедупликации товарных позиций. "
            "Возвращай matched_existing_name только если это абсолютно тот же товар с теми же тех. параметрами."
        ),
        response_schema=MatchDecisionBatch,
        model_name=model_name,
        max_retries=max_retries,
        retry_base_delay=retry_base_delay,
        on_before_api_call=on_before_api_call,
    )

    decisions: List[MatchDecision] = []
    if response is not None and hasattr(response, "parsed") and response.parsed is not None:
        parsed_obj = response.parsed
        if isinstance(parsed_obj, MatchDecisionBatch):
            decisions = parsed_obj.decisions
        elif isinstance(parsed_obj, dict):
            decisions = MatchDecisionBatch.model_validate(parsed_obj).decisions
    elif response is not None and getattr(response, "text", None):
        decisions = MatchDecisionBatch.model_validate_json(response.text).decisions

    for dec in decisions:
        if dec.index in ambiguous_candidates and dec.matched_existing_name:
            cand_norm = {normalize_item_key(c): c for c in ambiguous_candidates[dec.index]}
            chosen = cand_norm.get(normalize_item_key(dec.matched_existing_name))
            if chosen:
                resolved[dec.index] = resolved[dec.index].model_copy(
                    update={"matched_existing_name": chosen}
                )

    return resolved


IMAGE_MIME_TYPES = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
}


def parse_images_batch(
    images: List[Tuple[bytes, str]],
    api_key: Optional[str] = None,
    db_path: str = DB_PATH,
    model_name: Optional[str] = None,
    max_retries: int = 2,
    retry_base_delay: float = 15.0,
    on_before_api_call: Optional[Callable[[], None]] = None,
    catalog_context: Optional[Dict[str, List[str]]] = None,
) -> List[ExtractedItem]:
    """
    Parses a batch of image invoices/screenshots in a single Gemini API request.
    Automatically switches to 2-stage rapidfuzz matching when DB exceeds DIRECT_PROMPT_ITEM_LIMIT.
    Supported extensions: .png, .jpg, .jpeg.
    """
    if not images:
        return []

    contents: List[object] = []
    for idx, (file_bytes, filename) in enumerate(images, start=1):
        ext = os.path.splitext(filename.lower())[1]
        mime_type = IMAGE_MIME_TYPES.get(ext)
        if not mime_type:
            raise LocalDocumentParseError(f"Неподдерживаемый формат изображения: {ext}")
        contents.append(types.Part.from_text(text=f"Изображение {idx}: {filename}"))
        contents.append(types.Part.from_bytes(data=file_bytes, mime_type=mime_type))

    contents.append(
        types.Part.from_text(
            text="Извлеки все товарные позиции со всех прикрепленных изображений."
        )
    )

    catalog = catalog_context if catalog_context is not None else get_catalog_context()
    use_two_stage = len(catalog["names"]) > DIRECT_PROMPT_ITEM_LIMIT

    client, system_instruction, catalog = _prepare_gemini_context(
        api_key=api_key,
        db_path=db_path,
        catalog_context=catalog,
        candidate_names_override=[] if use_two_stage else catalog["names"],
        include_names_block=not use_two_stage,
    )

    items = _generate_invoice_data(
        client=client,
        contents=contents,
        system_instruction=system_instruction,
        model_name=model_name,
        max_retries=max_retries,
        retry_base_delay=retry_base_delay,
        on_before_api_call=on_before_api_call,
    )
    return _post_match_items(
        items,
        catalog["names"],
        client=client,
        allow_llm_disambiguation=use_two_stage,
        model_name=model_name,
        max_retries=max_retries,
        retry_base_delay=retry_base_delay,
        on_before_api_call=on_before_api_call,
    )


def parse_document(
    file_bytes: bytes,
    filename: str,
    api_key: Optional[str] = None,
    db_path: str = DB_PATH,
    model_name: Optional[str] = None,
    max_retries: int = 2,
    retry_base_delay: float = 15.0,
    on_before_api_call: Optional[Callable[[], None]] = None,
    catalog_context: Optional[Dict[str, List[str]]] = None,
) -> List[ExtractedItem]:
    """
    Parses an uploaded invoice/quote using Gemini and returns extracted items.
    Supported extensions: .pdf, .png, .jpg, .jpeg, .docx, .xlsx.
    """
    ext = os.path.splitext(filename.lower())[1]

    if ext == ".xlsx":
        try:
            chunks = extract_chunks_from_xlsx(file_bytes)
        except Exception as err:
            raise LocalDocumentParseError(f"Не удалось прочитать .xlsx файл: {err}") from err
        if not chunks:
            return []

        catalog = catalog_context if catalog_context is not None else get_catalog_context()
        client = _create_gemini_client(api_key=api_key)
        all_items: List[ExtractedItem] = []

        for chunk_text in chunks:
            candidates = _select_candidates_for_text(chunk_text, catalog["names"])
            system_instruction = build_system_instruction(
                candidates,
                existing_categories=catalog["categories"],
                existing_suppliers=catalog.get("suppliers"),
                include_names_block=True,
            )
            chunk_items = _generate_invoice_data(
                client=client,
                contents=[f"Извлеки все товарные позиции из следующей таблицы .xlsx:\n\n{chunk_text}"],
                system_instruction=system_instruction,
                model_name=model_name,
                max_retries=max_retries,
                retry_base_delay=retry_base_delay,
                on_before_api_call=on_before_api_call,
            )
            all_items.extend(
                _post_match_items(chunk_items, catalog["names"], allow_llm_disambiguation=False)
            )
        return all_items

    if ext == ".docx":
        try:
            doc_text = extract_text_from_docx(file_bytes)
        except Exception as err:
            raise LocalDocumentParseError(f"Не удалось прочитать .docx файл: {err}") from err
        if not doc_text.strip():
            return []

        catalog = catalog_context if catalog_context is not None else get_catalog_context()
        candidates = _select_candidates_for_text(doc_text, catalog["names"])
        client, system_instruction, catalog = _prepare_gemini_context(
            api_key=api_key,
            db_path=db_path,
            catalog_context=catalog,
            candidate_names_override=candidates,
            include_names_block=True,
        )
        items = _generate_invoice_data(
            client=client,
            contents=[f"Извлеки все товарные позиции из следующего текста документа .docx:\n\n{doc_text}"],
            system_instruction=system_instruction,
            model_name=model_name,
            max_retries=max_retries,
            retry_base_delay=retry_base_delay,
            on_before_api_call=on_before_api_call,
        )
        return _post_match_items(items, catalog["names"], allow_llm_disambiguation=False)

    if ext == ".pdf":
        part = types.Part.from_bytes(data=file_bytes, mime_type="application/pdf")
        contents = [part, "Извлеки все товарные позиции из этого PDF документа."]
    elif ext in IMAGE_MIME_TYPES:
        part = types.Part.from_bytes(data=file_bytes, mime_type=IMAGE_MIME_TYPES[ext])
        contents = [part, "Извлеки все товарные позиции из этого изображения."]
    else:
        raise LocalDocumentParseError(f"Неподдерживаемый формат файла: {ext}")

    catalog = catalog_context if catalog_context is not None else get_catalog_context()
    use_two_stage = len(catalog["names"]) > DIRECT_PROMPT_ITEM_LIMIT

    client, system_instruction, catalog = _prepare_gemini_context(
        api_key=api_key,
        db_path=db_path,
        catalog_context=catalog,
        candidate_names_override=[] if use_two_stage else catalog["names"],
        include_names_block=not use_two_stage,
    )

    items = _generate_invoice_data(
        client=client,
        contents=contents,
        system_instruction=system_instruction,
        model_name=model_name,
        max_retries=max_retries,
        retry_base_delay=retry_base_delay,
        on_before_api_call=on_before_api_call,
    )
    return _post_match_items(
        items,
        catalog["names"],
        client=client,
        allow_llm_disambiguation=use_two_stage,
        model_name=model_name,
        max_retries=max_retries,
        retry_base_delay=retry_base_delay,
        on_before_api_call=on_before_api_call,
    )
