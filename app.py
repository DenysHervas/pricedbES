import hashlib
import hmac
import os
import time
import pandas as pd
import streamlit as st
from dotenv import load_dotenv

from db import (
    DEFAULT_CATEGORY,
    apply_editor_changes,
    export_df_to_excel_bytes,
    get_all_items_df,
    get_config,
    upsert_items,
)
from parser import (
    BASE_CATEGORIES,
    DailyQuotaExceededError,
    LocalDocumentParseError,
    get_gemini_model,
    parse_document,
    parse_images_batch,
)

MAX_FILE_SIZE_MB = 20
MAX_FILE_SIZE_BYTES = MAX_FILE_SIZE_MB * 1024 * 1024
DEFAULT_IMAGE_BATCH_SIZE = 8
MIN_REQUEST_INTERVAL_SEC = 13.0
DEFAULT_ADMIN_PASSWORD_PLACEHOLDER = "change_me"

st.set_page_config(
    page_title="База закупочных цен",
    layout="wide",
    initial_sidebar_state="expanded",
)


@st.cache_resource
def _bootstrap_app() -> bool:
    load_dotenv()
    return True


@st.cache_data(ttl=60, show_spinner="Загрузка данных из Google Таблицы...")
def load_items_cached() -> pd.DataFrame:
    return get_all_items_df(include_id=True)


_bootstrap_app()

# ----------------- SESSION STATE -----------------
if "is_admin" not in st.session_state:
    st.session_state["is_admin"] = False
if "flash_message" not in st.session_state:
    st.session_state["flash_message"] = None
if "custom_categories" not in st.session_state:
    st.session_state["custom_categories"] = []
if "uploader_nonce" not in st.session_state:
    st.session_state["uploader_nonce"] = 0
if "editor_nonce" not in st.session_state:
    st.session_state["editor_nonce"] = 0

# ----------------- CORPORATE MINIMALIST CSS -----------------
st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
    }
    [data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 6px;
        padding: 0.85rem 1rem;
    }
    [data-testid="stMetricLabel"] {
        color: #475569;
        font-size: 0.85rem;
    }
    [data-testid="stMetricValue"] {
        color: #0F172A;
        font-size: 1.5rem;
        font-weight: 600;
    }
    footer {
        visibility: hidden;
    }
    [data-testid="stAppDeployButton"],
    .stDeployButton {
        display: none;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ----------------- SIDEBAR: AUTH & ROLE -----------------
with st.sidebar:
    st.markdown("### Доступ к системе")
    admin_password_env = get_config("ADMIN_PASSWORD")
    admin_auth_configured = bool(
        admin_password_env and admin_password_env != DEFAULT_ADMIN_PASSWORD_PLACEHOLDER
    )

    if st.session_state["is_admin"]:
        st.success("Роль: Админ")
        if st.button("Выйти", width="stretch"):
            st.session_state["is_admin"] = False
            st.rerun()
    else:
        st.info("Роль: Юзер")
        with st.form("admin_login_form", clear_on_submit=True):
            password_input = st.text_input("Пароль админа", type="password")
            login_submitted = st.form_submit_button("Войти", width="stretch")

            if login_submitted:
                if not admin_password_env:
                    st.error("Вход запрещен: переменная ADMIN_PASSWORD не задана.")
                elif admin_password_env == DEFAULT_ADMIN_PASSWORD_PLACEHOLDER:
                    st.error("Вход запрещен: замените шаблонный ADMIN_PASSWORD в .env или Secrets.")
                elif hmac.compare_digest(
                    password_input.encode("utf-8"),
                    admin_password_env.encode("utf-8"),
                ):
                    st.session_state["is_admin"] = True
                    st.rerun()
                else:
                    st.error("Неверный пароль.")

        if not admin_password_env:
            st.warning("Переменная ADMIN_PASSWORD не задана. Вход админа отключен.")
        elif not admin_auth_configured:
            st.warning("Задайте уникальный ADMIN_PASSWORD в .env или Secrets (значение по умолчанию запрещено).")

    st.divider()
    if st.button("Обновить из Google Таблицы", width="stretch"):
        load_items_cached.clear()
        st.session_state["editor_nonce"] += 1
        st.rerun()

is_admin = bool(st.session_state["is_admin"])

# ----------------- FLASH MESSAGE -----------------
flash = st.session_state.pop("flash_message", None)
if flash:
    level = flash.get("level", "info")
    text = flash.get("text", "")
    details = flash.get("details") or []
    message_body = text
    if details:
        message_body = text + "\n\n" + "\n".join(f"- {item}" for item in details)

    if level == "success":
        st.success(message_body)
    elif level == "warning":
        st.warning(message_body)
    elif level == "error":
        st.error(message_body)
    else:
        st.info(message_body)

# ----------------- HEADER & KPI -----------------
st.title("База закупочных цен")
st.caption("Корпоративный реестр актуальных закупочных цен поставщиков")

try:
    full_df = load_items_cached()
except Exception as err:
    st.error(f"Не удалось загрузить данные из Google Таблицы: {err}")
    st.stop()

total_items = len(full_df)
unique_suppliers = (
    full_df["Поставщик"].dropna().astype(str).str.strip().replace("", pd.NA).dropna().nunique()
    if not full_df.empty
    else 0
)
unique_categories = (
    full_df["Категория"].dropna().astype(str).str.strip().replace("", pd.NA).dropna().nunique()
    if not full_df.empty
    else 0
)
dates_series = (
    full_df["Дата изменения"].dropna().astype(str).str.strip().replace("", pd.NA).dropna()
    if not full_df.empty
    else pd.Series(dtype="object")
)
if not dates_series.empty:
    parsed_dates = pd.to_datetime(dates_series, format="%Y-%m-%d", errors="coerce")
    missing_mask = parsed_dates.isna()
    if missing_mask.any():
        parsed_dates.loc[missing_mask] = pd.to_datetime(
            dates_series.loc[missing_mask], dayfirst=True, errors="coerce"
        )
    valid_dates = parsed_dates.dropna()
    last_updated = (
        valid_dates.max().strftime("%Y-%m-%d")
        if not valid_dates.empty
        else str(dates_series.max())
    )
else:
    last_updated = "—"

kpi_cols = st.columns(4)
with kpi_cols[0]:
    st.metric("Всего позиций", total_items)
with kpi_cols[1]:
    st.metric("Поставщиков", unique_suppliers)
with kpi_cols[2]:
    st.metric("Категорий", unique_categories)
with kpi_cols[3]:
    st.metric("Последнее обновление", last_updated)

# ----------------- COMMON FILTERS -----------------
category_options = sorted(
    {str(v).strip() for v in full_df["Категория"].dropna() if str(v).strip()}
)
supplier_options = sorted(
    {str(v).strip() for v in full_df["Поставщик"].dropna() if str(v).strip()}
)
currency_options = sorted(
    {str(v).strip() for v in full_df["Валюта"].dropna() if str(v).strip()}
)

filter_cols = st.columns([3, 2, 2, 1.5])
with filter_cols[0]:
    search_query = st.text_input(
        "Поиск по наименованию позиции",
        placeholder="Введите подстроку для поиска...",
    )
with filter_cols[1]:
    selected_categories = st.multiselect(
        "Категория",
        options=category_options,
        placeholder="Все категории",
    )
with filter_cols[2]:
    selected_suppliers = st.multiselect(
        "Поставщик",
        options=supplier_options,
        placeholder="Все поставщики",
    )
with filter_cols[3]:
    selected_currencies = st.multiselect(
        "Валюта",
        options=currency_options,
        placeholder="Все",
    )

filtered_df = full_df.copy()
if search_query.strip():
    filtered_df = filtered_df[
        filtered_df["Наименование позиции"]
        .fillna("")
        .astype(str)
        .str.contains(search_query.strip(), case=False, na=False, regex=False)
    ]
if selected_categories:
    filtered_df = filtered_df[
        filtered_df["Категория"].fillna("").astype(str).str.strip().isin(selected_categories)
    ]
if selected_suppliers:
    filtered_df = filtered_df[
        filtered_df["Поставщик"].fillna("").astype(str).str.strip().isin(selected_suppliers)
    ]
if selected_currencies:
    filtered_df = filtered_df[
        filtered_df["Валюта"].fillna("").astype(str).str.strip().isin(selected_currencies)
    ]

READONLY_COLUMN_CONFIG = {
    "Цена без НДС": st.column_config.NumberColumn("Цена без НДС", format="%.2f"),
    "Цена с НДС": st.column_config.NumberColumn("Цена с НДС", format="%.2f"),
}


def render_registry_table(df: pd.DataFrame, total_count: int) -> None:
    display_df = df.drop(columns=["id"], errors="ignore")
    st.dataframe(
        display_df,
        width="stretch",
        hide_index=True,
        column_config=READONLY_COLUMN_CONFIG,
    )
    st.caption(f"Показано {len(df)} из {total_count}")


# ----------------- ROLE VIEWS -----------------
if not is_admin:
    render_registry_table(filtered_df, len(full_df))
else:
    tab_registry, tab_editor, tab_upload = st.tabs(
        ["Реестр и экспорт", "Ручной редактор", "Загрузка документов"]
    )

    # --- TAB 1: REGISTRY & EXPORT ---
    with tab_registry:
        render_registry_table(filtered_df, len(full_df))

        exp_col1, exp_col2, _ = st.columns([2, 2, 4])
        with exp_col1:
            filtered_export_source = filtered_df.copy()
            st.download_button(
                label="Скачать выборку (.xlsx)",
                data=(
                    (lambda df=filtered_export_source: export_df_to_excel_bytes(df))
                    if not filtered_export_source.empty
                    else b""
                ),
                file_name="prices_filtered.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                disabled=filtered_export_source.empty,
                width="stretch",
            )
        with exp_col2:
            full_export_source = full_df.copy()
            st.download_button(
                label="Скачать всю базу (.xlsx)",
                data=(
                    (lambda df=full_export_source: export_df_to_excel_bytes(df))
                    if not full_export_source.empty
                    else b""
                ),
                file_name="database.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                disabled=full_export_source.empty,
                width="stretch",
            )

    # --- TAB 2: MANUAL EDITOR ---
    with tab_editor:
        with st.form("add_category_form", clear_on_submit=True):
            cat_col1, cat_col2, _ = st.columns([3, 1.5, 3.5])
            with cat_col1:
                new_category_input = st.text_input(
                    "Новая категория",
                    placeholder="Новая категория для списка...",
                    label_visibility="collapsed",
                )
            with cat_col2:
                add_cat_submitted = st.form_submit_button(
                    "Добавить категорию",
                    width="stretch",
                )
            if add_cat_submitted:
                cleaned_new_cat = new_category_input.strip()
                if cleaned_new_cat:
                    if cleaned_new_cat not in st.session_state["custom_categories"]:
                        st.session_state["custom_categories"].append(cleaned_new_cat)
                    st.rerun()

        sorted_all_categories = sorted(
            {
                *BASE_CATEGORIES,
                *category_options,
                DEFAULT_CATEGORY,
                *st.session_state["custom_categories"],
            }
        )

        editor_column_config = {
            "id": None,
            "Дата изменения": st.column_config.TextColumn("Дата изменения", disabled=True),
            "Категория": st.column_config.SelectboxColumn(
                "Категория",
                options=sorted_all_categories,
                required=True,
                default=DEFAULT_CATEGORY,
            ),
            "Цена без НДС": st.column_config.NumberColumn(
                "Цена без НДС",
                min_value=0.0,
                format="%.2f",
            ),
            "Цена с НДС": st.column_config.NumberColumn(
                "Цена с НДС",
                min_value=0.0,
                format="%.2f",
            ),
        }

        filter_sig = hashlib.sha256(
            repr(
                (
                    search_query,
                    tuple(selected_categories),
                    tuple(selected_suppliers),
                    tuple(selected_currencies),
                    st.session_state["editor_nonce"],
                )
            ).encode("utf-8")
        ).hexdigest()[:12]

        snapshot_key = f"editor_snapshot_{filter_sig}"
        editor_key = f"price_data_editor_{filter_sig}"
        for stale_key in list(st.session_state.keys()):
            if (
                stale_key.startswith("editor_snapshot_")
                and stale_key != snapshot_key
            ) or (
                stale_key.startswith("price_data_editor_")
                and stale_key != editor_key
            ):
                del st.session_state[stale_key]

        if snapshot_key not in st.session_state:
            snapshot_df = filtered_df.reset_index(drop=True).copy()
            st.session_state[snapshot_key] = {
                "df": snapshot_df,
                "displayed_ids": snapshot_df["id"].tolist() if "id" in snapshot_df.columns else [],
            }

        editor_base_df = st.session_state[snapshot_key]["df"]
        st.caption(
            f"Открыто записей в редакторе: {len(editor_base_df)}. "
            "При изменении только одной цены (без НДС или с НДС) вторая пересчитывается автоматически по ставке 20% при сохранении."
        )

        edited_df = st.data_editor(
            editor_base_df,
            num_rows="dynamic",
            hide_index=True,
            width="stretch",
            column_config=editor_column_config,
            key=editor_key,
        )

        if st.button("Сохранить изменения", type="primary"):
            try:
                stats = apply_editor_changes(editor_base_df, edited_df)
                total_changes = stats["inserted"] + stats["updated"] + stats["deleted"]
                if total_changes > 0:
                    st.session_state["flash_message"] = {
                        "level": "success",
                        "text": (
                            f"Изменения сохранены: добавлено {stats['inserted']}, "
                            f"обновлено {stats['updated']}, удалено {stats['deleted']}."
                        ),
                    }
                    load_items_cached.clear()
                    st.session_state.pop(snapshot_key, None)
                    st.session_state["editor_nonce"] += 1
                    st.rerun()
                else:
                    st.info("Изменений не обнаружено.")
            except ValueError as err:
                st.error(str(err))
            except Exception as err:
                st.error(f"Ошибка при сохранении изменений: {err}")

    # --- TAB 3: DOCUMENT UPLOAD ---
    with tab_upload:
        st.caption(
            f"Активная модель: {get_gemini_model()} (настраивается через GEMINI_MODEL в .env или Secrets)"
        )

        uploaded_files = st.file_uploader(
            "Выберите счета или коммерческие предложения (макс. 20 МБ на файл)",
            type=["pdf", "png", "jpg", "jpeg", "docx", "xlsx"],
            accept_multiple_files=True,
            key=f"doc_uploader_{st.session_state['uploader_nonce']}",
        )

        upload_opt_col1, upload_opt_col2, upload_opt_col3 = st.columns([2, 1, 1])
        with upload_opt_col1:
            selected_upload_supplier = st.selectbox(
                "Поставщик (локально, не передается в ИИ)",
                options=["Авто (из документа)", "Указать нового..."] + supplier_options,
            )
            new_upload_supplier = ""
            if selected_upload_supplier == "Указать нового...":
                new_upload_supplier = st.text_input(
                    "Название поставщика",
                    placeholder="Например: ТОВ Електропоставка",
                )
        with upload_opt_col2:
            selected_upload_currency = st.selectbox(
                "Валюта (локально)",
                options=["Авто (из документа)", "UAH", "USD", "EUR"],
            )
        with upload_opt_col3:
            batch_options = [1, 4, 6, 8, 10]
            batch_size = st.selectbox(
                "Скриншотов в пачке",
                options=batch_options,
                index=batch_options.index(DEFAULT_IMAGE_BATCH_SIZE),
                help="Группировка PNG/JPG экономит дневной лимит запросов.",
            )

        if st.button(
            "Обработать и обновить базу",
            type="primary",
            disabled=not uploaded_files,
        ):
            if selected_upload_supplier == "Указать нового..." and not new_upload_supplier.strip():
                st.error("Укажите название поставщика или выберите режим «Авто (из документа)».")
            else:
                if selected_upload_supplier == "Указать нового...":
                    override_supplier = new_upload_supplier.strip()
                elif selected_upload_supplier != "Авто (из документа)":
                    override_supplier = selected_upload_supplier
                else:
                    override_supplier = None

                override_currency = (
                    selected_upload_currency
                    if selected_upload_currency != "Авто (из документа)"
                    else None
                )

                api_key = get_config("GEMINI_API_KEY")
                if not api_key or api_key == "your_key_here":
                    st.error("Ошибка: переменная GEMINI_API_KEY не задана в .env или Secrets.")
                else:
                    total_files = len(uploaded_files)
                    total_added = 0
                    total_updated = 0
                    throttle_state = {"last_request_ts": None, "api_requests": 0}
                    errors = []
                    warnings = []
                    processed_files = []
                    unprocessed_files = []
                    image_files = []
                    doc_files = []

                    for uploaded_file in uploaded_files:
                        file_size = getattr(uploaded_file, "size", None)
                        if file_size is not None:
                            if file_size == 0:
                                errors.append(f"{uploaded_file.name}: файл пустой (0 байт).")
                                unprocessed_files.append(uploaded_file.name)
                                continue
                            if file_size > MAX_FILE_SIZE_BYTES:
                                errors.append(
                                    f"{uploaded_file.name}: размер файла превышает {MAX_FILE_SIZE_MB} МБ."
                                )
                                unprocessed_files.append(uploaded_file.name)
                                continue

                        file_bytes = uploaded_file.read()
                        if len(file_bytes) == 0:
                            errors.append(f"{uploaded_file.name}: файл пустой (0 байт).")
                            unprocessed_files.append(uploaded_file.name)
                            continue
                        if len(file_bytes) > MAX_FILE_SIZE_BYTES:
                            errors.append(
                                f"{uploaded_file.name}: размер файла превышает {MAX_FILE_SIZE_MB} МБ."
                            )
                            unprocessed_files.append(uploaded_file.name)
                            continue

                        ext = os.path.splitext(uploaded_file.name.lower())[1]
                        if ext in (".png", ".jpg", ".jpeg"):
                            image_files.append((file_bytes, uploaded_file.name))
                        else:
                            doc_files.append((file_bytes, uploaded_file.name))

                    tasks = []
                    for i in range(0, len(image_files), batch_size):
                        tasks.append(("images", image_files[i : i + batch_size]))
                    for doc_pair in doc_files:
                        tasks.append(("doc", [doc_pair]))

                    total_tasks = len(tasks)
                    progress_bar = st.progress(0, text="Подготовка к обработке документов...")

                    for task_idx, (task_kind, task_payload) in enumerate(tasks):
                        task_filenames = [name for _, name in task_payload]
                        label = (
                            f"пачка из {len(task_payload)} изобр."
                            if task_kind == "images"
                            else task_filenames[0]
                        )
                        progress_bar.progress(
                            task_idx / total_tasks,
                            text=f"Подготовка {task_idx + 1} из {total_tasks}: {label}",
                        )

                        def _before_api_call(idx: int = task_idx, lbl: str = label) -> None:
                            prev_ts = throttle_state["last_request_ts"]
                            if prev_ts is not None:
                                elapsed = time.monotonic() - prev_ts
                                remaining = MIN_REQUEST_INTERVAL_SEC - elapsed
                                if remaining > 0:
                                    progress_bar.progress(
                                        idx / total_tasks,
                                        text=(
                                            f"Пауза {remaining:.1f} с перед запросом "
                                            f"{idx + 1} из {total_tasks} (лимит 5 RPM)..."
                                        ),
                                    )
                                    time.sleep(remaining)
                            throttle_state["last_request_ts"] = time.monotonic()
                            throttle_state["api_requests"] += 1
                            progress_bar.progress(
                                idx / total_tasks,
                                text=f"Запрос {idx + 1} из {total_tasks}: {lbl}",
                            )

                        try:
                            if task_kind == "images":
                                extracted_items = parse_images_batch(
                                    images=task_payload,
                                    api_key=api_key,
                                    on_before_api_call=_before_api_call,
                                )
                            else:
                                doc_bytes, doc_name = task_payload[0]
                                extracted_items = parse_document(
                                    file_bytes=doc_bytes,
                                    filename=doc_name,
                                    api_key=api_key,
                                    on_before_api_call=_before_api_call,
                                )

                            if not extracted_items:
                                warnings.append(
                                    f"{', '.join(task_filenames)}: позиции не найдены."
                                )
                            else:
                                payloads = []
                                for item in extracted_items:
                                    payload = item.model_dump()
                                    if override_supplier:
                                        payload["supplier"] = override_supplier
                                    if override_currency:
                                        payload["currency"] = override_currency
                                    payloads.append(payload)

                                batch_stats = upsert_items(payloads)
                                total_added += batch_stats["inserted"]
                                total_updated += batch_stats["updated"]

                            processed_files.extend(task_filenames)
                        except LocalDocumentParseError as err:
                            errors.append(f"{', '.join(task_filenames)}: {err}")
                            unprocessed_files.extend(task_filenames)
                        except DailyQuotaExceededError:
                            errors.append(
                                "Исчерпан дневной лимит запросов Gemini API (RPD). "
                                "Обработка остановлена, успешно разобранные позиции сохранены."
                            )
                            for _, remaining_payload in tasks[task_idx:]:
                                unprocessed_files.extend(
                                    name for _, name in remaining_payload
                                )
                            break
                        except Exception as err:
                            errors.append(f"{', '.join(task_filenames)}: {err}")
                            unprocessed_files.extend(task_filenames)

                    progress_bar.progress(1.0, text="Обработка завершена.")

                    if errors and (processed_files or (total_added + total_updated) > 0):
                        level = "warning"
                    elif errors:
                        level = "error"
                    elif warnings:
                        level = "warning"
                    else:
                        level = "success"

                    details = list(errors) + list(warnings)
                    if unprocessed_files:
                        details.append(
                            "Необработанные файлы: " + ", ".join(unprocessed_files)
                        )

                    st.session_state["flash_message"] = {
                        "level": level,
                        "text": (
                            f"Обработано файлов: {len(processed_files)} из {total_files}. "
                            f"Выполнено API-запросов: {throttle_state['api_requests']}. "
                            f"Добавлено позиций: {total_added}, обновлено: {total_updated}."
                        ),
                        "details": details,
                    }
                    if total_added + total_updated > 0:
                        load_items_cached.clear()
                    st.session_state["uploader_nonce"] += 1
                    st.session_state["editor_nonce"] += 1
                    st.rerun()
