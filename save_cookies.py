from playwright.sync_api import sync_playwright

def save_goszakup_cookies():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()

        print("🔑 Открываю страницу входа на госзакупки...")
        page.goto("https://v3bl.goszakup.gov.kz/ru/user/login")

        print("🕐 У тебя есть 60 секунд, чтобы войти вручную (через ЭЦП или пароль).")
        print("Когда попадёшь в личный кабинет — просто жди, бот всё сохранит.")

        # ждём 60 секунд — ты входишь
        page.wait_for_timeout(60000)

        # сохраняем cookies
        context.storage_state(path="cookies.json")
        print("✅ Cookies сохранены в файл cookies.json")

        browser.close()

if __name__ == "__main__":
    save_goszakup_cookies()
