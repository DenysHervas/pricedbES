# База закупочных цен

Корпоративный веб-реестр закупочных цен поставщиков на базе **Streamlit**, **Google Gemini** и **Google Sheets**.

## Возможности

- **Ролевой доступ**:
  - **Юзер** — просмотр реестра, поиск и фильтрация по категориям, поставщикам и валютам, кнопка принудительного обновления данных из таблицы.
  - **Админ** — ручной редактор (`st.data_editor`), загрузка счетов и коммерческих предложений (`.pdf`, `.png`, `.jpg`, `.jpeg`, `.docx`, `.xlsx`) через Gemini AI и экспорт выборки или всей базы в `.xlsx`.
- **Google Таблица как единственная БД**: до 10 000 позиций, устойчивость к ручным правкам (пробелы и запятые в ценах вроде `"1 250,50"`, строки без `id`), пакетная запись (защита от лимита 60 запросов/мин) и кэширование чтения (`ttl=60`).
- **Единая карточка товара (`1 товар = 1 строка`)**: регистронезависимая дедупликация с учетом кириллицы, авторасчет НДС 20%, защита вручную проставленных категорий, поставщика, валюты и цен.

---

## Шаг 1. Настройка Google Service Account и Google Таблицы

1. Откройте [Google Cloud Console](https://console.cloud.google.com/) и создайте проект (или выберите существующий).
2. Перейдите в **APIs & Services → Library**, найдите **Google Sheets API** и нажмите **Enable**.
3. Перейдите в **IAM & Admin → Service Accounts → Create Service Account**, задайте имя (например, `prices-bot`) и нажмите **Done**.
4. Откройте созданный сервисный аккаунт → вкладка **Keys → Add Key → Create new key → JSON**. Скачается файл ключей (например, `service_account.json`). **Не загружайте этот файл в GitHub!**
5. Создайте новую Google Таблицу (или откройте существующую).
6. Нажмите **Поделиться (Share)**, вставьте `client_email` из скачанного JSON-файла и выдайте права **Редактор (Editor)**.
7. Скопируйте ID таблицы из URL:
   `https://docs.google.com/spreadsheets/d/<GOOGLE_SHEET_ID>/edit`

---

## Шаг 2. Локальный запуск

1. Установите зависимости:
   ```bash
   pip install -r requirements.txt
   ```
2. Скопируйте `.env.example` в `.env`:
   ```bash
   cp .env.example .env
   ```
3. Положите скачанный JSON-ключ рядом с проектом как `service_account.json` (или задайте путь в `GOOGLE_CREDENTIALS_FILE` / содержимое в `GOOGLE_CREDENTIALS_JSON`) и заполните в `.env`:
   - `GOOGLE_SHEET_ID` — ID вашей Google Таблицы;
   - `GOOGLE_WORKSHEET_NAME` — название листа (оставьте пустым для первого листа);
   - `GEMINI_API_KEY` — ключ Google Gemini API;
   - `ADMIN_PASSWORD` — надежный пароль для роли **Админ** (шаблон `change_me` заблокирован).
4. Проверьте тесты и запустите приложение:
   ```bash
   python test_smoke.py
   streamlit run app.py
   ```

---

## Шаг 3. Разовый перенос данных из локального `prices.db`

Если у вас есть накопленная локальная база `prices.db`, перенесите все позиции и заголовки одним пакетным запросом:

```bash
python migrate_sqlite_to_gsheets.py --sqlite prices.db
```

Опционально можно передать `--sheet-id <ID>`, `--worksheet "<Название листа>"` и `--force` (если целевая таблица уже содержит данные и вы осознанно хотите полностью перезаписать её). Устаревшая колонка `quantity` при переносе игнорируется.

---

## Шаг 4. Деплой на Streamlit Community Cloud

1. Опубликуйте репозиторий на GitHub (убедитесь, что `.env`, `service_account.json`, `*.db` и `.streamlit/secrets.toml` не попали в коммит — они уже в `.gitignore`).
2. Перейдите на [share.streamlit.io](https://share.streamlit.io), нажмите **Create app** и выберите ваш репозиторий, ветку и файл `app.py`.
3. Откройте **Advanced settings... → Secrets** (или после создания: меню `⋮` → **Settings → Secrets**) и вставьте секреты в формате TOML, перенеся поля из JSON-ключа сервисного аккаунта в секцию `[gcp_service_account]`:
   ```toml
   GOOGLE_SHEET_ID = "ваш_id_таблицы"
   GOOGLE_WORKSHEET_NAME = ""
   GEMINI_API_KEY = "AIza..."
   ADMIN_PASSWORD = "ваш_надежный_пароль"
   GEMINI_MODEL = "gemini-2.5-flash"

   [gcp_service_account]
   type = "service_account"
   project_id = "your-project-id"
   private_key_id = "key-id"
   private_key = "-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----\n"
   client_email = "prices-bot@your-project-id.iam.gserviceaccount.com"
   client_id = "1234567890"
   auth_uri = "https://accounts.google.com/o/oauth2/auth"
   token_uri = "https://oauth2.googleapis.com/token"
   auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"
   client_x509_cert_url = "https://www.googleapis.com/robot/v1/metadata/x509/..."
   ```
4. Сохраните Secrets и нажмите **Deploy**.
