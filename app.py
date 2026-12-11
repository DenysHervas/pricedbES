import hashlib
import hmac
import os
import time
import pandas as pd
import streamlit as st
from dotenv import load_dotenv

from db import (
    DEFAULT_CATEGORY,
    DEFAULT_COLUMN_WIDTHS,
    DELETE_COLUMN,
    MAX_COLUMN_WIDTH_PX,
    MIN_COLUMN_WIDTH_PX,
    REQUIRED_COLUMNS,
    apply_editor_changes,
    clear_worksheet_cache,
    export_df_to_excel_bytes,
    get_all_items_df,
    get_catalog_context,
    get_config,
    get_ui_column_widths,
    normalize_supplier,
    save_ui_column_widths,
    upsert_items,
)
from parser import (
    BASE_CATEGORIES,
    MAX_BATCH_INLINE_BYTES,
    DailyQuotaExceededError,
    LocalDocumentParseError,
    get_gemini_model,
    group_image_batches,
    parse_document,
    parse_images_batch,
)

MAX_FILE_SIZE_MB = 20
MAX_FILE_SIZE_BYTES = MAX_FILE_SIZE_MB * 1024 * 1024
DEFAULT_IMAGE_BATCH_SIZE = 8
MIN_REQUEST_INTERVAL_SEC = 13.0
DEFAULT_ADMIN_PASSWORD_PLACEHOLDER = "change_me"
EMPTY_SUPPLIER_LABEL = "— Без поставщика —"
MAX_LOGIN_ATTEMPTS = 5
LOGIN_LOCKOUT_SEC = 60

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
def load_items_cached(persist_missing_ids: bool = False) -> pd.DataFrame:
    return get_all_items_df(include_id=True, persist_missing_ids=persist_missing_ids)


@st.cache_data(ttl=300, show_spinner=False)
def load_column_widths_cached() -> dict:
    return get_ui_column_widths()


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
if "login_failed_attempts" not in st.session_state:
    st.session_state["login_failed_attempts"] = 0
if "login_lockout_until" not in st.session_state:
    st.session_state["login_lockout_until"] = 0.0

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
        now_ts = time.monotonic()
        lockout_remaining = int(st.session_state["login_lockout_until"] - now_ts)
        with st.form("admin_login_form", clear_on_submit=True):
            password_input = st.text_input("Пароль админа", type="password")
            login_submitted = st.form_submit_button("Войти", width="stretch")

            if login_submitted:
                if lockout_remaining > 0:
                    st.error(
                        f"Слишком много неудачных попыток. Повторите через {lockout_remaining} сек."
                    )
                elif not admin_password_env:
                    st.error("Вход запрещен: переменная ADMIN_PASSWORD не задана.")
                elif admin_password_env == DEFAULT_ADMIN_PASSWORD_PLACEHOLDER:
                    st.error("Вход запрещен: замените шаблонный ADMIN_PASSWORD в .env или Secrets.")
                elif hmac.compare_digest(
                    password_input.encode("utf-8"),
                    admin_password_env.encode("utf-8"),
                ):
                    st.session_state["is_admin"] = True
                    st.session_state["login_failed_attempts"] = 0
                    st.session_state["login_lockout_until"] = 0.0
                    st.rerun()
                else:
                    st.session_state["login_failed_attempts"] += 1
                    attempts = st.session_state["login_failed_attempts"]
                    if attempts >= MAX_LOGIN_ATTEMPTS:
                        st.session_state["login_lockout_until"] = (
                            time.monotonic() + LOGIN_LOCKOUT_SEC
                        )
                        st.session_state["login_failed_attempts"] = 0
                        st.error(
                            f"Превышено число попыток входа. Блокировка на {LOGIN_LOCKOUT_SEC} сек."
                        )
                    else:
                        time.sleep(min(2.0, 0.5 * attempts))
                        st.error(
                            f"Неверный пароль (осталось попыток: {MAX_LOGIN_ATTEMPTS - attempts})."
                        )

        if not admin_password_env:
            st.warning("Переменная ADMIN_PASSWORD не задана. Вход админа отключен.")
        elif not admin_auth_configured:
            st.warning("Задайте уникальный ADMIN_PASSWORD в .env или Secrets (значение по умолчанию запрещено).")

    st.divider()
    if st.button("Обновить из Google Таблицы", width="stretch"):
        clear_worksheet_cache()
        load_items_cached.clear()
        load_column_widths_cached.clear()
        st.session_state["editor_nonce"] += 1
        st.rerun()

is_admin = bool(st.session_state["is_admin"])

# ----------------- FLASH MESSAGE (FIXED SLOT TO PREVENT TAB RESET) -----------------
flash_slot = st.empty()
flash = st.session_state.pop("flash_message", None)
if flash:
    level = flash.get("level", "info")
    text = flash.get("text", "")
    details = flash.get("details") or []
    message_body = text
    if details:
        message_body = text + "\n\n" + "\n".join(f"- {item}" for item in details)

    with flash_slot.container():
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
    full_df = load_items_cached(persist_missing_ids=is_admin)
except Exception as err:
    st.error(f"Не удалось загрузить данные из Google Таблицы: {err}")
    st.stop()

total_items = len(full_df)
supplier_series = (
    full_df["Поставщик"].fillna("").astype(str).str.strip()
    if not full_df.empty
    else pd.Series(dtype="object")
)
unique_suppliers = supplier_series.replace("", pd.NA).dropna().nunique() if not full_df.empty else 0
has_empty_suppliers = bool((supplier_series == "").any()) if not full_df.empty else False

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
            dates_series.loc[missing_mask], format="mixed", dayfirst=True, errors="coerce"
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
supplier_filter_options = (
    [EMPTY_SUPPLIER_LABEL] + supplier_options if has_empty_suppliers else list(supplier_options)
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
        options=supplier_filter_options,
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
    sup_clean = filtered_df["Поставщик"].fillna("").astype(str).str.strip()
    wanted_named = [s for s in selected_suppliers if s != EMPTY_SUPPLIER_LABEL]
    mask = sup_clean.isin(wanted_named)
    if EMPTY_SUPPLIER_LABEL in selected_suppliers:
        mask = mask | (sup_clean == "")
    filtered_df = filtered_df[mask]
if selected_currencies:
    filtered_df = filtered_df[
        filtered_df["Валюта"].fillna("").astype(str).str.strip().isin(selected_currencies)
    ]

col_widths = load_column_widths_cached()


def _build_readonly_column_config(widths: dict) -> dict:
    return {
        "Дата изменения": st.column_config.TextColumn(
            "Дата изменения", width=widths["Дата изменения"]
        ),
        "Поставщик": st.column_config.TextColumn(
            "Поставщик", width=widths["Поставщик"]
        ),
        "Категория": st.column_config.TextColumn(
            "Категория", width=widths["Категория"]
        ),
        "Наименование позиции": st.column_config.TextColumn(
            "Наименование позиции", width=widths["Наименование позиции"]
        ),
        "Ед. изм.": st.column_config.TextColumn(
            "Ед. изм.", width=widths["Ед. изм."]
        ),
        "Цена без НДС": st.column_config.NumberColumn(
            "Цена без НДС", format="%.2f", width=widths["Цена без НДС"]
        ),
        "Цена с НДС": st.column_config.NumberColumn(
            "Цена с НДС", format="%.2f", width=widths["Цена с НДС"]
        ),
        "Валюта": st.column_config.TextColumn(
            "Валюта", width=widths["Валюта"]
        ),
    }


def render_registry_table(df: pd.DataFrame, total_count: int) -> None:
    display_df = df.drop(columns=["id"], errors="ignore")
    st.dataframe(
        display_df,
        width="stretch",
        hide_index=True,
        column_config=_build_readonly_column_config(col_widths),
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

        with st.expander("Ширина столбцов (сохраняется для всех пользователей)", expanded=False):
            with st.form("column_widths_form"):
                width_inputs = {}
                w_cols_top = st.columns(4)
                w_cols_bot = st.columns(4)
                for idx_col, col_name in enumerate(REQUIRED_COLUMNS):
                    target_col = w_cols_top[idx_col] if idx_col < 4 else w_cols_bot[idx_col - 4]
                    with target_col:
                        width_inputs[col_name] = st.number_input(
                            f"{col_name} (px)",
                            min_value=MIN_COLUMN_WIDTH_PX,
                            max_value=MAX_COLUMN_WIDTH_PX,
                            value=int(col_widths.get(col_name, DEFAULT_COLUMN_WIDTHS[col_name])),
                            step=10,
                            key=f"col_width_input_{idx_col}_{st.session_state['editor_nonce']}",
                        )
                w_btn_col1, w_btn_col2, _ = st.columns([2, 2, 4])
                with w_btn_col1:
                    save_widths_clicked = st.form_submit_button(
                        "Сохранить ширину столбцов",
                        type="primary",
                        width="stretch",
                    )
                with w_btn_col2:
                    reset_widths_clicked = st.form_submit_button(
                        "Сбросить по умолчанию",
                        width="stretch",
                    )

            if save_widths_clicked or reset_widths_clicked:
                try:
                    target_widths = (
                        dict(DEFAULT_COLUMN_WIDTHS)
                        if reset_widths_clicked
                        else width_inputs
                    )
                    save_ui_column_widths(target_widths)
                    load_column_widths_cached.clear()
                    st.session_state["editor_nonce"] += 1
                    st.session_state["flash_message"] = {
                        "level": "success",
                        "text": (
                            "Ширина столбцов сброшена по умолчанию и сохранена."
                            if reset_widths_clicked
                            else "Ширина столбцов сохранена в Google Таблице."
                        ),
                    }
                    st.rerun()
                except Exception as err:
                    st.error(f"Не удалось сохранить ширину столбцов: {err}")

        sorted_all_categories = sorted(
            {
                *BASE_CATEGORIES,
                *category_options,
                DEFAULT_CATEGORY,
                *st.session_state["custom_categories"],
            }
        )
        sorted_all_currencies = sorted({"UAH", "USD", "EUR", "RUB", *currency_options})

        editor_column_config = {
            "id": None,
            DELETE_COLUMN: st.column_config.CheckboxColumn(
                DELETE_COLUMN,
                help="Отметьте строки для полного удаления при нажатии «Сохранить изменения»",
                default=False,
                width=75,
            ),
            "Дата изменения": st.column_config.TextColumn(
                "Дата изменения",
                disabled=True,
                width=col_widths["Дата изменения"],
            ),
            "Поставщик": st.column_config.TextColumn(
                "Поставщик",
                width=col_widths["Поставщик"],
            ),
            "Категория": st.column_config.SelectboxColumn(
                "Категория",
                options=sorted_all_categories,
                required=True,
                default=DEFAULT_CATEGORY,
                width=col_widths["Категория"],
            ),
            "Наименование позиции": st.column_config.TextColumn(
                "Наименование позиции",
                width=col_widths["Наименование позиции"],
            ),
            "Ед. изм.": st.column_config.TextColumn(
                "Ед. изм.",
                width=col_widths["Ед. изм."],
            ),
            "Цена без НДС": st.column_config.NumberColumn(
                "Цена без НДС",
                min_value=0.0,
                format="%.2f",
                width=col_widths["Цена без НДС"],
            ),
            "Цена с НДС": st.column_config.NumberColumn(
                "Цена с НДС",
                min_value=0.0,
                format="%.2f",
                width=col_widths["Цена с НДС"],
            ),
            "Валюта": st.column_config.SelectboxColumn(
                "Валюта",
                options=sorted_all_currencies,
                default="UAH",
                width=col_widths["Валюта"],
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
                stale_key.startswith("price_data_editor_") and stale_key != editor_key
            ) or (
                stale_key.startswith("editor_snapshot_") and stale_key != snapshot_key
            ):
                del st.session_state[stale_key]

        if snapshot_key not in st.session_state:
            snapshot_df = filtered_df.reset_index(drop=True).copy()
            st.session_state[snapshot_key] = {"df": snapshot_df}

        editor_base_df = st.session_state[snapshot_key]["df"]
        editor_input_df = editor_base_df.copy()
        insert_pos = 1 if "id" in editor_input_df.columns else 0
        editor_input_df.insert(insert_pos, DELETE_COLUMN, False)

        st.caption(
            f"Открыто записей в редакторе: {len(editor_base_df)}. "
            "Чтобы полностью удалить строки, отметьте флажок «Удалить» (или выберите строки слева и нажмите Delete) "
            "и нажмите «Сохранить изменения». При изменении одной цены вторая пересчитывается по НДС 20%."
        )

        with st.form(f"manual_editor_form_{filter_sig}"):
            edited_df = st.data_editor(
                editor_input_df,
                num_rows="dynamic",
                hide_index=True,
                width="stretch",
                column_config=editor_column_config,
                key=editor_key,
            )
            save_clicked = st.form_submit_button("Сохранить изменения", type="primary")

        if save_clicked:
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

        nonce = st.session_state["uploader_nonce"]
        uploaded_files = st.file_uploader(
            "Выберите счета или коммерческие предложения (макс. 20 МБ на файл)",
            type=["pdf", "png", "jpg", "jpeg", "docx", "xlsx"],
            accept_multiple_files=True,
            key=f"doc_uploader_{nonce}",
        )

        upload_opt_col1, upload_opt_col2, upload_opt_col3 = st.columns([2, 1, 1])
        with upload_opt_col1:
            selected_upload_supplier = st.selectbox(
                "Поставщик (локально, не передается в ИИ)",
                options=["Авто (из документа)", "Указать нового..."] + supplier_options,
                key=f"upload_supplier_{nonce}",
            )
            new_upload_supplier = ""
            if selected_upload_supplier == "Указать нового...":
                new_upload_supplier = st.text_input(
                    "Название поставщика",
                    placeholder="Например: ТОВ Електропоставка",
                    key=f"upload_new_supplier_{nonce}",
                )
        with upload_opt_col2:
            selected_upload_currency = st.selectbox(
                "Валюта (локально)",
                options=["Авто (из документа)", "UAH", "USD", "EUR"],
                key=f"upload_currency_{nonce}",
            )
        with upload_opt_col3:
            batch_options = [1, 4, 6, 8, 10]
            batch_size = st.selectbox(
                "Скриншотов в пачке",
                options=batch_options,
                index=batch_options.index(DEFAULT_IMAGE_BATCH_SIZE),
                help="Группировка PNG/JPG экономит дневной лимит запросов (до 15 МБ на пачку).",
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
                    override_supplier = normalize_supplier(new_upload_supplier)
                elif selected_upload_supplier != "Авто (из документа)":
                    override_supplier = normalize_supplier(selected_upload_supplier)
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
                    image_entries = []
                    doc_entries = []

                    # Validate metadata lazily without loading all files into RAM at once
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

                        ext = os.path.splitext(uploaded_file.name.lower())[1]
                        approx_size = file_size if file_size is not None else 0
                        if ext in (".png", ".jpg", ".jpeg"):
                            image_entries.append((uploaded_file, approx_size))
                        else:
                            doc_entries.append(uploaded_file)

                    tasks = []
                    for img_batch in group_image_batches(
                        image_entries,
                        max_count=batch_size,
                        max_total_bytes=MAX_BATCH_INLINE_BYTES,
                    ):
                        tasks.append(("images", img_batch))
                    for doc_file in doc_entries:
                        tasks.append(("doc", [doc_file]))

                    total_tasks = len(tasks)
                    progress_bar = st.progress(0, text="Подготовка к обработке документов...")

                    # Read catalog context ONCE from Google Sheets for the entire run
                    try:
                        catalog_context = get_catalog_context() if tasks else None
                    except Exception as err:
                        st.error(f"Не удалось прочитать каталог из Google Таблицы: {err}")
                        st.stop()

                    for task_idx, (task_kind, task_files) in enumerate(tasks):
                        task_payload = []
                        for uf in task_files:
                            raw_bytes = uf.getvalue()
                            if len(raw_bytes) == 0:
                                errors.append(f"{uf.name}: файл пустой (0 байт).")
                                unprocessed_files.append(uf.name)
                                continue
                            if len(raw_bytes) > MAX_FILE_SIZE_BYTES:
                                errors.append(
                                    f"{uf.name}: размер файла превышает {MAX_FILE_SIZE_MB} МБ."
                                )
                                unprocessed_files.append(uf.name)
                                continue
                            task_payload.append((raw_bytes, uf.name))

                        if not task_payload:
                            continue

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
                                    catalog_context=catalog_context,
                                )
                            else:
                                doc_bytes, doc_name = task_payload[0]
                                extracted_items = parse_document(
                                    file_bytes=doc_bytes,
                                    filename=doc_name,
                                    api_key=api_key,
                                    on_before_api_call=_before_api_call,
                                    catalog_context=catalog_context,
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

                                # Keep in-memory catalog fresh across tasks in the same run
                                if catalog_context is not None:
                                    known_names = {n.casefold() for n in catalog_context["names"]}
                                    known_cats = set(catalog_context["categories"])
                                    known_sups = set(catalog_context["suppliers"])
                                    for p in payloads:
                                        nm = str(p.get("raw_item_name") or "").strip()
                                        if nm and nm.casefold() not in known_names:
                                            catalog_context["names"].append(nm)
                                            known_names.add(nm.casefold())
                                        ct = str(p.get("category") or "").strip()
                                        if ct and ct not in known_cats:
                                            catalog_context["categories"].append(ct)
                                            known_cats.add(ct)
                                        sp = str(p.get("supplier") or "").strip()
                                        if sp and sp not in known_sups:
                                            catalog_context["suppliers"].append(sp)
                                            known_sups.add(sp)

                            processed_files.extend(task_filenames)
                        except LocalDocumentParseError as err:
                            errors.append(f"{', '.join(task_filenames)}: {err}")
                            unprocessed_files.extend(task_filenames)
                        except DailyQuotaExceededError:
                            errors.append(
                                "Исчерпан дневной лимит запросов Gemini API (RPD). "
                                "Обработка остановлена, успешно разобранные позиции сохранены."
                            )
                            for _, remaining_files in tasks[task_idx:]:
                                unprocessed_files.extend(uf.name for uf in remaining_files)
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
