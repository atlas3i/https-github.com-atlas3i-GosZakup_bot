import requests, re, io, os, time, tempfile, zipfile, fitz, docx, openpyxl
from bs4 import BeautifulSoup
from urllib.parse import urljoin

BASE_URL = "https://v3bl.goszakup.gov.kz"


# --- 1️⃣ Получаем страницу объявления ---
def fetch_search_page(session, page=1):
    """Загружает страницу со списком закупок"""
    url = f"{BASE_URL}/ru/announce/index/page/{page}"
    print(f"[INFO] Загружаю страницу объявлений: {url}")
    try:
        r = session.get(url, timeout=15)
        r.raise_for_status()
        return r.text
    except Exception as e:
        print(f"[ERROR] Ошибка загрузки страницы: {e}")
        return ""


def parse_announcements(html):
    """Извлекает ссылки на закупки"""
    soup = BeautifulSoup(html, "html.parser")
    items = []
    for a in soup.select("a[href*='/ru/announce/index/']"):
        href = a.get("href", "")
        if not href.startswith("/ru/announce/index/"):
            continue
        title = a.get_text(strip=True)
        full_url = urljoin(BASE_URL, href)
        item_id = re.sub(r"\\W+", "_", full_url)
        items.append({"id": item_id, "title": title, "url": full_url})
    return items


# --- 2️⃣ Находим вложения ---
def find_attachments_on_page(html, base_url):
    """Находит вложения на странице, включая скрытые 'Перейти'-кнопки и их названия"""
    soup = BeautifulSoup(html, "html.parser")
    links = []

    # --- 1️⃣ Ищем downloadFile(...) с названием документа ---
    rows = soup.select("table tbody tr")
    for row in rows:
        text = row.get_text(" ", strip=True).lower()
        onclick = ""
        a = row.select_one("a[onclick]")
        if a and "downloadFile" in a.get("onclick", ""):
            onclick = a["onclick"]

        m = re.search(r"downloadFile\(['\"]([\w\-]+)['\"]\)", onclick or "")
        if m:
            file_id = m.group(1)
            file_url = f"{BASE_URL}/ru/common/download-file?id={file_id}"
            print(f"[INFO] Нашёл файл: {file_url} | название: {text}")
            # фильтруем только релевантные документы
            if any(word in text for word in ["техническая спецификация", "описание товара", "техническое задание"]):
                links.append(file_url)

    # --- 2️⃣ Если ничего не нашли, пробуем открыть вкладку документов ---
    if not links and "?tab=documents" not in base_url:
        docs_url = f"{base_url.split('?')[0]}?tab=documents"
        print(f"[INFO] Пробую открыть вкладку документов: {docs_url}")
        try:
            r3 = requests.get(docs_url, timeout=15)
            if r3.status_code == 200:
                new_links = find_attachments_on_page(r3.text, docs_url)
                links.extend(new_links)
        except Exception as e:
            print(f"[WARN] Ошибка при загрузке вкладки документов: {e}")

    # --- 3️⃣ Если всё ещё пусто — делаем AJAX-запросы ---
    if not links:
        m = re.search(r"/announce/index/(\d+)", base_url)
        if m:
            announce_id = m.group(1)
            ajax_urls = [
                f"{BASE_URL}/ru/announce/files?announceId={announce_id}",
                f"{BASE_URL}/ru/announce/get-documents?id={announce_id}",
            ]
            for ajax_url in ajax_urls:
                print(f"[INFO] Пробую загрузить документы через AJAX: {ajax_url}")
                try:
                    r2 = requests.get(ajax_url, timeout=10)
                    if r2.status_code == 200 and "downloadFile" in r2.text:
                        ajax_html = r2.text
                        file_ids = re.findall(r"downloadFile\(['\"]([\w\-]+)['\"]\)", ajax_html)
                        for fid in file_ids:
                            file_url = f"{BASE_URL}/ru/common/download-file?id={fid}"
                            print(f"[OK] Нашёл через AJAX файл: {file_url}")
                            links.append(file_url)
                        if links:
                            break
                except Exception as e:
                    print(f"[WARN] Ошибка AJAX-запроса: {e}")

    print(f"[INFO] Всего найдено {len(links)} вложений")
    return list(set(links))




def download_attachment(session, attachment_url, max_size=None):
    """Скачивает файл (GET или POST)"""
    print(f"[INFO] Скачиваю файл: {attachment_url}")
    try:
        # если ссылка содержит '?id=', извлечём ID
        m = re.search(r"id=([\w\-]+)", attachment_url)
        if m:
            file_id = m.group(1)
            # пробуем POST-запрос (основной способ на v3bl)
            r = session.post(f"{BASE_URL}/ru/common/download-file", data={"id": file_id}, timeout=25)
        else:
            # fallback: обычный GET
            r = session.get(attachment_url, stream=True, timeout=25)

        if r.status_code != 200:
            print(f"[WARN] Не удалось скачать файл, код {r.status_code}")
            return None

        buf = io.BytesIO(r.content)
        print(f"[OK] Файл скачан ({round(len(r.content)/1024/1024, 2)} МБ)")
        return buf.getvalue()

    except requests.exceptions.Timeout:
        print("[WARN] Таймаут при скачивании файла.")
        return None
    except Exception as e:
        print(f"[ERROR] Ошибка при скачивании: {e}")
        return None



# --- 3️⃣ Извлечение текста из разных форматов ---
def extract_text_from_pdf_bytes(b):
    txt = []
    try:
        with fitz.open(stream=b, filetype="pdf") as doc:
            for page in doc:
                txt.append(page.get_text("text"))
        return "\\n".join(txt)
    except Exception as e:
        print(f"[ERROR] Ошибка чтения PDF: {e}")
        return ""


def extract_text_from_docx_bytes(b):
    try:
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
        tmp.write(b)
        tmp.close()
        doc = docx.Document(tmp.name)
        text = "\\n".join(p.text for p in doc.paragraphs)
        os.unlink(tmp.name)
        return text
    except Exception as e:
        print(f"[ERROR] Ошибка чтения DOCX: {e}")
        return ""


def extract_text_from_xlsx_bytes(b):
    try:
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
        return "\\n".join(text)
    except Exception as e:
        print(f"[ERROR] Ошибка чтения XLSX: {e}")
        return ""


def extract_text_from_zip_bytes(b):
    text = []
    try:
        with zipfile.ZipFile(io.BytesIO(b)) as zf:
            for name in zf.namelist():
                if name.lower().endswith((".pdf", ".docx", ".xlsx", ".xls")):
                    print(f"[INFO] Распаковываю {name}")
                    content = zf.read(name)
                    text.append(extract_text_from_attachment(content, name))
        return "\\n".join(text)
    except Exception as e:
        print(f"[ERROR] Ошибка при распаковке ZIP: {e}")
        return ""


def extract_text_from_attachment(content, filename):
    name = filename.lower()
    if name.endswith(".pdf"):
        return extract_text_from_pdf_bytes(content)
    if name.endswith((".docx", ".doc")):
        return extract_text_from_docx_bytes(content)
    if name.endswith((".xlsx", ".xls")):
        return extract_text_from_xlsx_bytes(content)
    if name.endswith(".zip"):
        return extract_text_from_zip_bytes(content)
    return ""


# --- 4️⃣ Основные функции ---
def find_announcements_with_attachments(session, pages_to_check=1):
    """Находит закупки с тех. спецификациями"""
    results = []
    for page in range(1, pages_to_check + 1):
        html = fetch_search_page(session, page)
        if not html:
            continue
        items = parse_announcements(html)
        print(f"[INFO] На странице {page} найдено {len(items)} закупок")
        for it in items:
            try:
                print(f"[INFO] Проверяю закупку: {it['title']}")
                r = session.get(it["url"], timeout=15)
                r.raise_for_status()
                att_links = find_attachments_on_page(r.text, it["url"])
                if att_links:
                    print(f"[OK] Найдено {len(att_links)} вложений")
                    it["attachments"] = att_links
                    results.append(it)
                time.sleep(1.5)
            except Exception as e:
                print(f"[ERROR] Ошибка при проверке закупки: {e}")
                continue
    return results


def check_url_for_keywords(session, url, filters, progress_callback=None):
    """Проверяет конкретное объявление"""
    try:
        print(f"[INFO] Проверяю ссылку: {url}")
        r = session.get(url, timeout=15)
        r.raise_for_status()
    except Exception as e:
        print(f"[ERROR] Не удалось открыть ссылку: {e}")
        return []

    att_links = find_attachments_on_page(r.text, url)
    print(f"[INFO] Найдено {len(att_links)} вложений")
    if progress_callback:
        progress_callback(f"🔎 Найдено {len(att_links)} вложений, начинаю проверку...")

    hits = []
    for i, link in enumerate(att_links, 1):
        if progress_callback:
            progress_callback(f"⏳ Проверяю файл {i}/{len(att_links)}...")
        content = download_attachment(session, link)
        if not content:
            if progress_callback:
                progress_callback(f"⚠️ Файл {os.path.basename(link)} не удалось скачать.")
            continue
        text = extract_text_from_attachment(content, link)
        found = filters.match_text_keywords(text)
        for kw in found:
            hits.append((link, kw))
            if progress_callback:
                progress_callback(f"✅ Найдено слово «{kw}» в файле {os.path.basename(link)}")
    return hits
