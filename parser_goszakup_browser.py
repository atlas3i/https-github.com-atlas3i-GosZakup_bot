from playwright.sync_api import sync_playwright
import re, requests, io, fitz, docx, openpyxl, tempfile, zipfile, os



BASE_URL = "https://v3bl.goszakup.gov.kz"

def extract_text_from_pdf_bytes(b):
    txt = []
    with fitz.open(stream=b, filetype="pdf") as doc:
        for page in doc:
            txt.append(page.get_text("text"))
    return "\n".join(txt)

def extract_text_from_docx_bytes(b):
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
    tmp.write(b)
    tmp.close()
    d = docx.Document(tmp.name)
    text = "\n".join(p.text for p in d.paragraphs)
    os.unlink(tmp.name)
    return text

def extract_text_from_xlsx_bytes(b):
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
    tmp.write(b)
    tmp.close()
    wb = openpyxl.load_workbook(tmp.name, data_only=True)
    text = []
    for sheet in wb.worksheets:
        for row in sheet.iter_rows(values_only=True):
            line = " ".join(str(cell) for cell in row if cell)
            text.append(line)
    os.unlink(tmp.name)
    return "\n".join(text)

def extract_text_from_attachment(content, name):
    n = name.lower()
    if n.endswith(".pdf"):
        return extract_text_from_pdf_bytes(content)
    if n.endswith(".docx"):
        return extract_text_from_docx_bytes(content)
    if n.endswith(".xlsx"):
        return extract_text_from_xlsx_bytes(content)
    return ""

def check_url_for_keywords_browser(url, filters):
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, args=["--start-maximized"])

        # Загружаем cookies
        import json
        with open("cookies.json", "r", encoding="utf-8") as f:
            cookies = json.load(f)

        for c in cookies:
            if c.get("sameSite") not in ("Strict", "Lax", "None"):
                c["sameSite"] = "Lax"
            c.pop("storeId", None)
            c.pop("sameParty", None)
            c.pop("sourcePort", None)
            c.pop("sourceScheme", None)
            c["domain"] = ".goszakup.gov.kz"

        # создаём контекст с cookies
        context = browser.new_context(storage_state="auth_state.json")
        page = context.new_page()
        print("[OK] Используется сохранённая авторизация из auth_state.json")

        print(f"[INFO] Открываю {url}")
        from urllib.parse import urlparse

        page.goto(url, wait_until="domcontentloaded", timeout=60000)
        print("[INFO] Страница загружена, пробую открыть вкладку 'Документация'...")

        # --- Шаг 1: пробуем кликнуть по вкладке ---
        tab_selectors = [
            "text=Документация",
            "text=Документы",
            "text=Вложения",
            "[role='tab']:has-text('Документация')",
            "[role='tab']:has-text('Документы')"
        ]

        clicked = False
        for sel in tab_selectors:
            try:
                page.wait_for_selector(sel, timeout=5000)
                page.click(sel)
                print(f"[OK] Перешёл по вкладке через {sel}")
                clicked = True
                break
            except:
                continue

        if not clicked:
            print("[WARN] Не удалось кликнуть вкладку, возможно она уже открыта или загружается через JS.")

        # --- Шаг 2: ждём таблицу с документами ---
        try:
            page.wait_for_selector("table", timeout=20000)
            print("[OK] Таблица документов найдена.")
            html = page.content()
        except:
            print("[WARN] Таблица не появилась — пробую напрямую запросить AJAX API...")

            parsed = urlparse(url)
            announce_id = None
            if "announce/index/" in parsed.path:
                try:
                    announce_id = parsed.path.split("announce/index/")[1].split("?")[0]
                except Exception:
                    pass

            if announce_id:
                print(f"[INFO] Пробую загрузить документы напрямую через API (announceId={announce_id})")
                api_urls = [
                    f"https://v3bl.goszakup.gov.kz/ru/announce/files?announceId={announce_id}",
                    f"https://v3bl.goszakup.gov.kz/ru/announce/get-documents?id={announce_id}"
                ]
                html = ""
                for api_url in api_urls:
                    js_code = f"""
                        async () => {{
                            try {{
                                const response = await fetch("{api_url}");
                                if (response.ok) {{
                                    const text = await response.text();
                                    return text;
                                }}
                                return null;
                            }} catch (e) {{
                                return null;
                            }}
                        }}
                    """
                    try:
                        response_text = page.evaluate(js_code)
                        if response_text and len(response_text) > 50:
                            print(f"[OK] Получен ответ от {api_url}")
                            html = response_text
                            break
                        else:
                            print(f"[WARN] API {api_url} не вернул данных.")
                    except Exception as e:
                        print(f"[ERROR] Ошибка при запросе {api_url}: {e}")
            else:
                print("[ERROR] Не удалось определить announceId из URL.")

        # --- Шаг 3: если ничего не нашли ---
        if not html:
            try:
                html = page.content()
                print("[WARN] Использую HTML страницы как fallback.")
            except:
                html = ""
                print("[ERROR] Не удалось получить HTML страницы.")



        # Теперь ждём таблицу с документами
        page.wait_for_selector("table", timeout=60000)
        print("[OK] Таблица документов найдена.")
        html = page.content()


        from bs4 import BeautifulSoup

        print("[INFO] Начинаю парсинг таблицы документов...")

        soup = BeautifulSoup(html, "html.parser")
        docs = []

        # Ищем все строки таблицы, где есть ссылки на документы
        for link in soup.find_all("a", href=True):
            href = link["href"]
            text = link.get_text(strip=True)
            if "download-file" in href:
                full_url = f"https://v3bl.goszakup.gov.kz{href}" if href.startswith("/") else href
                docs.append({"name": text or "Без названия", "url": full_url})

        if not docs:
            print("[WARN] Документы не найдены в таблице.")
        else:
            print(f"[OK] Найдено документов: {len(docs)}")

            # создаём папку downloads, если её нет
            os.makedirs("downloads", exist_ok=True)

            for doc in docs:
                filename = re.sub(r'[\\/*?:"<>|]', "_", doc["name"])[:80]
                filepath = os.path.join("downloads", filename)
                try:
                    r = requests.get(doc["url"], cookies={}, stream=True)
                    with open(filepath, "wb") as f:
                        for chunk in r.iter_content(1024):
                            f.write(chunk)
                    print(f"[OK] Скачан файл: {filename}")
                except Exception as e:
                    print(f"[ERROR] Не удалось скачать {filename}: {e}")

        # --- Проверяем файлы по ключевым словам ---
        keywords = ["компьютер", "системный блок", "процессор"]
        print("[INFO] Проверяю документы по ключевым словам...")

        os.makedirs("downloads", exist_ok=True)

        from pypdf import PdfReader
        import docx

        matches = []
        for filename in os.listdir("downloads"):
            filepath = os.path.join("downloads", filename)
            try:
                text = ""
                if filename.lower().endswith(".pdf"):
                    with open(filepath, "rb") as f:
                        pdf = PdfReader(f)
                        for page in pdf.pages:
                            text += page.extract_text() or ""
                elif filename.lower().endswith(".docx"):
                    doc = docx.Document(filepath)
                    text = " ".join([p.text for p in doc.paragraphs])
                for kw in keywords:
                    if kw.lower() in text.lower():
                        matches.append((filename, kw))
            except Exception as e:
                print(f"[WARN] Ошибка при анализе {filename}: {e}")

        if matches:
            print("[RESULT] Найдены совпадения:")
            for name, kw in matches:
                print(f" → {kw} в файле: {name}")
        else:
            print("[RESULT] Совпадений не найдено.")

        browser.close()

    # --- ищем downloadFile('id') и названия ---
    rows = re.findall(r'<tr.*?</tr>', html, re.S)
    links = []
    for row in rows:
        m = re.search(r"downloadFile\(['\"]([\w\-]+)['\"]\)", row)
        if m:
            file_id = m.group(1)
            file_name = re.sub(r"<.*?>", "", row)
            if any(k in file_name.lower() for k in ["техническая спецификация", "описание товара", "техническое задание"]):
                file_url = f"{BASE_URL}/ru/common/download-file?id={file_id}"
                links.append((file_url, file_name.strip()))
                print(f"[OK] Найден файл: {file_name} ({file_id})")

    hits = []
    s = requests.Session()
    for link, name in links:
        fid = re.search(r"id=([\w\-]+)", link).group(1)
        r = s.post(f"{BASE_URL}/ru/common/download-file", data={"id": fid})
        if r.status_code == 200:
            text = extract_text_from_attachment(r.content, name)
            found = filters.match_text_keywords(text)
            for kw in found:
                hits.append((name, kw))
    return hits


# --- Адаптер для совместимости со старым bot.py ---
def check_url_for_keywords(session=None, url=None, filters=None, progress_callback=None):
    """Совместимость с bot.py — вызывает браузерный парсер"""
    try:
        if progress_callback:
            progress_callback("🔎 Проверяю страницу, подожди...")
        hits = check_url_for_keywords_browser(url, filters)
        if not hits and progress_callback:
            progress_callback("❌ Совпадений не найдено.")
        elif hits and progress_callback:
            for name, kw in hits:
                progress_callback(f"✅ Найдено слово «{kw}» в документе: {name}")
        return hits
    except Exception as e:
        print(f"[ERROR] check_url_for_keywords() — {e}")
        if progress_callback:
            progress_callback(f"⚠️ Ошибка при проверке: {e}")
        return []
