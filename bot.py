import logging, threading, requests
from telegram import Update, ParseMode
from telegram.ext import Updater, CommandHandler, CallbackContext

from config import BOT_TOKEN, MIN_SUM, REGIONS, KEYWORDS, DB_PATH, MAX_ATTACHMENT_SIZE
from storage import Storage
from parser_goszakup_browser import check_url_for_keywords

from filters import Filters

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

storage = Storage(DB_PATH)
filters = Filters(MIN_SUM, REGIONS, KEYWORDS)
session = requests.Session()

def format_hit(item, keyword):
    return f"🔍 <b>Совпадение:</b> {keyword}\n<b>Закупка:</b> {item['title']}\n{item['url']}"

def check_and_find_hits():
    hits = []
    try:
        announcements = find_announcements_with_attachments(session)
    except Exception as e:
        logger.error(e)
        return hits

    for ann in announcements:
        if storage.is_seen(ann['id']):
            continue
        for att in ann.get('attachments', []):
            try:
                content = download_attachment(session, att, MAX_ATTACHMENT_SIZE)
                text = extract_text_from_attachment(content, att)
                for kw in filters.match_text_keywords(text):
                    storage.add_hit(ann['id'], ann['title'], ann['url'], kw)
                    hits.append((ann, kw))
                    break
            except Exception:
                continue
        storage.mark_seen(ann['id'], ann['title'], ann['url'])
    return hits

def start(update: Update, _: CallbackContext):
    update.message.reply_text('Привет! Используй /check чтобы проверить новые объявления или /checkurl <ссылка>.')

def check_command(update: Update, _: CallbackContext):
    update.message.reply_text('🔎 Ищу совпадения, подожди...')

    def job():
        hits = check_url_for_keywords(url, filters)
        if not hits:
            update.message.reply_text('❌ Совпадений не найдено.')
            return
        for name, kw in hits:
            update.message.reply_text(f'✅ Найдено слово «{kw}» в документе: {name}')
    threading.Thread(target=job).start()

def last_command(update: Update, _: CallbackContext):
    rows = storage.last_hits(10)
    if not rows:
        update.message.reply_text('Совпадений пока нет.')
        return
    for _, title, url, kw, _ in rows:
        update.message.reply_text(f'{kw} — {title}\n{url}')

def checkurl_command(update: Update, context: CallbackContext):
    if not context.args:
        update.message.reply_text('Используй: /checkurl <ссылка на объявление>')
        return
    url = context.args[0]
    update.message.reply_text('🔎 Проверяю ссылку, подожди...')
    def send_progress(msg):
        update.message.reply_text(msg)
    def job():
        hits = check_url_for_keywords(session, url, filters, progress_callback=send_progress)
        if not hits:
            update.message.reply_text('❌ Совпадений не найдено.')
            return
        for link, kw in hits:
            update.message.reply_text(f'✅ Найдено слово «{kw}» во вложении:\\n{link}')
    threading.Thread(target=job).start()


def main():
    updater = Updater(BOT_TOKEN, use_context=True)
    dp = updater.dispatcher
    dp.add_handler(CommandHandler('start', start))
    dp.add_handler(CommandHandler('check', check_command))
    dp.add_handler(CommandHandler('last', last_command))
    dp.add_handler(CommandHandler('checkurl', checkurl_command))
    updater.start_polling()
    updater.idle()

if __name__ == '__main__':
    main()
