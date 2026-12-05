import io
import os
import time
from typing import Callable, Optional, List, Tuple
import openpyxl
from docx import Document
from pydantic import BaseModel, Field, field_validator
from google import genai
from google.genai import types

from db import get_all_item_names, get_all_categories, get_config, DEFAULT_CATEGORY, DB_PATH

DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"
DEFAULT_HTTP_TIMEOUT_MS = 120_000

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


class ExtractedItem(BaseModel):
    supplier: Optional[str] = Field(
        default=None,
        description="Поставщик или продавец из документа, либо null, если в документе/скриншоте нет названия поставщика",
    )
    category: Optional[str] = Field(
        default="Прочее",
        description="Краткая категория товара из предложенного списка (или 'Прочее', если ничего не подходит)",
    )
    raw_item_name: str = Field(description="Точное наименование товара или услуги из документа")
    matched_existing_name: Optional[str] = Field(
        default=None,
        description="Точное наименование из переданного списка существующих товаров в базе, если это тот же товар, иначе null",
    )
    unit: Optional[str] = Field(default="шт", description="Единица измерения (шт, м, кг, т и т.д.)")
    price_no_vat: Optional[float] = Field(
        default=None,
        description="Цена без НДС за единицу (только если прямо указана в документе, иначе null)",
    )
    price_with_vat: Optional[float] = Field(
        default=None,
        description="Цена с НДС за единицу (только если прямо указана в документе, иначе null)",
    )
    currency: Optional[str] = Field(
        default=None,
        description="Валюта документа ('UAH', 'USD', 'EUR', 'RUB'), либо null, если валюта явно не указана",
    )

    @field_validator("category", mode="before")
    @classmethod
    def _normalize_category(cls, v: object) -> str:
        if v is None:
            return "Прочее"
        text = str(v).strip()
        return text if text else "Прочее"

    @field_validator("unit", mode="before")
    @classmethod
    def _normalize_unit(cls, v: object) -> str:
        if v is None:
            return "шт"
        text = str(v).strip()
        return text if text else "шт"


class InvoiceData(BaseModel):
    items: List[ExtractedItem] = Field(default_factory=list)


def _extract_table_lines(table) -> List[str]:
    table_lines: List[str] = []
    for row in table.rows:
        seen_tcs = set()
        cells: List[str] = []
        for cell in row.cells:
            tc_id = id(cell._tc)
            if tc_id in seen_tcs:
                continue
            seen_tcs.add(tc_id)
            cells.append(cell.text.strip().replace("\n", " "))
        if any(cells):
            table_lines.append(" | ".join(cells))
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
    """Extracts text, headers/footers, and deduplicated tables from docx into a markdown string."""
    doc = Document(io.BytesIO(file_bytes))
    header_lines: List[str] = []
    footer_lines: List[str] = []
    seen_header_blocks = set()
    seen_footer_blocks = set()

    for section in doc.sections:
        header_lines.extend(_extract_container_lines(section.header, seen_header_blocks))
        footer_lines.extend(_extract_container_lines(section.footer, seen_footer_blocks))

    body_lines: List[str] = []
    for paragraph in doc.paragraphs:
        txt = paragraph.text.strip()
        if txt:
            body_lines.append(txt)

    for table in doc.tables:
        table_lines = _extract_table_lines(table)
        if table_lines:
            body_lines.append("\n" + "\n".join(table_lines) + "\n")

    return "\n".join(header_lines + body_lines + footer_lines)


def extract_text_from_xlsx(file_bytes: bytes) -> str:
    """Extracts cell values from xlsx into a markdown formatted text string."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    lines: List[str] = []
    try:
        for sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]
            lines.append(f"\n--- Лист: {sheet_name} ---")
            for row in sheet.iter_rows(values_only=True):
                row_cells = [str(val).strip() if val is not None else "" for val in row]
                if any(row_cells):
                    lines.append(" | ".join(row_cells))
    finally:
        wb.close()

    return "\n".join(lines)


def build_system_instruction(
    existing_names: List[str],
    existing_categories: Optional[List[str]] = None,
) -> str:
    unique_sorted_names = sorted(
        {str(name).strip() for name in existing_names if name and str(name).strip()}
    )[:5000]
    names_block = ""
    if unique_sorted_names:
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
    else:
        names_block = "База товаров пуста. Для всех позиций укажи matched_existing_name: null.\n"

    categories_set = {cat.strip() for cat in BASE_CATEGORIES if cat and cat.strip()}
    if existing_categories:
        for cat in existing_categories:
            cleaned_cat = str(cat).strip() if cat is not None else ""
            if cleaned_cat and cleaned_cat != DEFAULT_CATEGORY:
                categories_set.add(cleaned_cat)

    extra_categories = sorted(c for c in categories_set if c not in BASE_CATEGORIES)
    merged_categories = [c for c in BASE_CATEGORIES if c != DEFAULT_CATEGORY] + extra_categories
    categories_block = (
        "Список категорий товаров:\n"
        + "\n".join(f"- {cat}" for cat in merged_categories)
        + "\n\n"
    )

    system_prompt = (
        "Ты — профессиональный эксперт по обработке счетов, коммерческих предложений и накладных.\n"
        "Твоя задача — извлечь все товарные позиции из переданного документа.\n\n"
        "Правила извлечения:\n"
        "1. supplier: название поставщика/продавца (из шапки или реквизитов документа). Если на скриншоте или в документе нет названия поставщика — ОБЯЗАТЕЛЬНО верни null и НЕ придумывай заглушки вроде «Не указан», «Продавец» или «Поставщик».\n"
        "2. category: наиболее подходящая краткая категория товара из списка категорий ниже (или 'Прочее', если ничего не подходит).\n"
        "3. raw_item_name: оригинальное наименование товара/услуги из документа.\n"
        "4. matched_existing_name: точное имя из списка существующих товаров в базе (если совпадает) или null.\n"
        "5. unit: единица измерения (шт, м, кг, компл и т.д., по умолчанию 'шт').\n"
        "6. price_no_vat: цена за единицу БЕЗ НДС (только если прямо указана в документе, иначе null).\n"
        "7. price_with_vat: цена за единицу С НДС (только если прямо указана в документе, иначе null).\n"
        "8. currency: валюта документа ('UAH', 'USD', 'EUR', 'RUB' и т.д.). Если валюта явно не указана на скриншоте или в документе — ОБЯЗАТЕЛЬНО верни null и НЕ придумывай заглушку или значение по умолчанию.\n\n"
        "КРИТИЧЕСКИ ВАЖНО:\n"
        "- В одном запросе может быть передано несколько отдельных скриншотов/таблиц — извлеки все товарные позиции со всех прикрепленных изображений.\n"
        "- Если на скриншоте или в документе нет названия поставщика или обозначения валюты — обязательно верни null и НЕ придумывай заглушки вроде «Не указан» или «Продавец».\n"
        "- НЕ производи математический пересчет НДС самостоятельно! Извлекай только явно указанные в документе цифры.\n"
        "- Если в документе указана только цена с НДС — заполни price_with_vat, а price_no_vat оставь null.\n"
        "- Если в документе указана только цена без НДС — заполни price_no_vat, а price_with_vat оставь null.\n\n"
        f"{categories_block}"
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


def _prepare_gemini_context(
    api_key: Optional[str] = None,
    db_path: str = DB_PATH,
    timeout_ms: int = DEFAULT_HTTP_TIMEOUT_MS,
) -> Tuple[genai.Client, str]:
    effective_api_key = api_key or get_config("GEMINI_API_KEY")
    if not effective_api_key or effective_api_key == "your_key_here":
        raise ValueError(
            "GEMINI_API_KEY не установлен. Укажите действительный ключ в .env или Secrets."
        )

    client = genai.Client(
        api_key=effective_api_key,
        http_options=types.HttpOptions(timeout=timeout_ms),
    )

    existing_names = get_all_item_names(db_path=db_path)
    existing_categories = get_all_categories(db_path=db_path)
    system_instruction = build_system_instruction(
        existing_names,
        existing_categories=existing_categories,
    )
    return client, system_instruction


def _generate_invoice_data(
    client,
    contents,
    system_instruction: str,
    model_name: Optional[str] = None,
    max_retries: int = 2,
    retry_base_delay: float = 15.0,
    on_before_api_call: Optional[Callable[[], None]] = None,
) -> List[ExtractedItem]:
    effective_model = (model_name or get_gemini_model()).strip() or DEFAULT_GEMINI_MODEL
    config = types.GenerateContentConfig(
        system_instruction=system_instruction,
        response_mime_type="application/json",
        response_schema=InvoiceData,
        temperature=0.1,
    )

    if on_before_api_call is not None:
        on_before_api_call()

    response = None
    for attempt in range(1, max_retries + 2):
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

    if response is not None and hasattr(response, "parsed") and response.parsed is not None:
        parsed_obj = response.parsed
        if isinstance(parsed_obj, InvoiceData):
            return parsed_obj.items
        if isinstance(parsed_obj, dict):
            return InvoiceData.model_validate(parsed_obj).items
        if hasattr(parsed_obj, "items") and not callable(parsed_obj.items):
            return list(parsed_obj.items)

    raw_text = (response.text if response is not None else None) or "{}"
    validated = InvoiceData.model_validate_json(raw_text)
    return validated.items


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
) -> List[ExtractedItem]:
    """
    Parses a batch of image invoices/screenshots in a single Gemini API request.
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

    client, system_instruction = _prepare_gemini_context(api_key=api_key, db_path=db_path)

    return _generate_invoice_data(
        client=client,
        contents=contents,
        system_instruction=system_instruction,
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
) -> List[ExtractedItem]:
    """
    Parses an uploaded invoice/quote using Gemini and returns extracted items.
    Supported extensions: .pdf, .png, .jpg, .jpeg, .docx, .xlsx.
    """
    ext = os.path.splitext(filename.lower())[1]

    if ext == ".pdf":
        part = types.Part.from_bytes(data=file_bytes, mime_type="application/pdf")
        contents = [part, "Извлеки все товарные позиции из этого PDF документа."]
    elif ext in IMAGE_MIME_TYPES:
        part = types.Part.from_bytes(data=file_bytes, mime_type=IMAGE_MIME_TYPES[ext])
        contents = [part, "Извлеки все товарные позиции из этого изображения."]
    elif ext == ".docx":
        try:
            doc_text = extract_text_from_docx(file_bytes)
        except Exception as err:
            raise LocalDocumentParseError(f"Не удалось прочитать .docx файл: {err}") from err
        contents = [f"Извлеки все товарные позиции из следующего текста документа .docx:\n\n{doc_text}"]
    elif ext == ".xlsx":
        try:
            sheet_text = extract_text_from_xlsx(file_bytes)
        except Exception as err:
            raise LocalDocumentParseError(f"Не удалось прочитать .xlsx файл: {err}") from err
        contents = [f"Извлеки все товарные позиции из следующей таблицы .xlsx:\n\n{sheet_text}"]
    else:
        raise LocalDocumentParseError(f"Неподдерживаемый формат файла: {ext}")

    client, system_instruction = _prepare_gemini_context(api_key=api_key, db_path=db_path)

    return _generate_invoice_data(
        client=client,
        contents=contents,
        system_instruction=system_instruction,
        model_name=model_name,
        max_retries=max_retries,
        retry_base_delay=retry_base_delay,
        on_before_api_call=on_before_api_call,
    )
