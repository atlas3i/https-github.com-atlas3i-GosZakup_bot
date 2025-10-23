from playwright.sync_api import sync_playwright

def save_auth_state():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, args=["--start-maximized"])
        context = browser.new_context()
        page = context.new_page()

        print("🔑 Открыл сайт госзакупок. Войди вручную через ЭЦП (или SSO).")
        print("После успешного входа просто жди 90 секунд — всё сохранится автоматически.")
        page.goto("https://v3bl.goszakup.gov.kz/")

        # ждем вход вручную
        page.wait_for_timeout(90000)  # 90 секунд

        context.storage_state(path="auth_state.json")
        print("✅ Авторизация сохранена в auth_state.json")
        browser.close()

if __name__ == "__main__":
    save_auth_state()
