import asyncio
import json
import os
import sys
from playwright.async_api import async_playwright

AUTH_STATE_FILE = "linkedin_auth_state.json"
USER_DATA_DIR = "linkedin_browser_session"

async def main():
    print("=" * 75)
    print("🔐 LINKEDIN LOGIN HELPER")
    print("=" * 75)
    print("1. A browser window will open on your screen.")
    print("2. Please log into your LinkedIn account.")
    print("3. Once logged in (when you reach your feed/home page), your session will be saved automatically!")
    print("=" * 75)

    async with async_playwright() as p:
        browser_context = await p.chromium.launch_persistent_context(
            user_data_dir=USER_DATA_DIR,
            headless=False,
            args=["--no-sandbox", "--disable-blink-features=AutomationControlled"],
            viewport={"width": 1280, "height": 800}
        )
        
        page = browser_context.pages[0] if browser_context.pages else await browser_context.new_page()
        await page.goto("https://www.linkedin.com/login")

        print("\n⏳ Waiting for you to log in...")
        
        logged_in = False
        for _ in range(300):  # Wait up to 5 minutes
            await asyncio.sleep(2)
            url = page.url
            cookies = await browser_context.cookies()
            li_at_cookie = any(c['name'] == 'li_at' for c in cookies)
            
            if "linkedin.com/feed" in url or "linkedin.com/in/" in url or li_at_cookie:
                print("\n🎉 LOGIN DETECTED! Saving authenticated session cookies...")
                await asyncio.sleep(3)  # Allow remaining tokens to settle
                storage_state = await browser_context.storage_state()
                with open(AUTH_STATE_FILE, "w") as f:
                    json.dump(storage_state, f, indent=2)
                print(f"✅ Session saved successfully to {AUTH_STATE_FILE}!")
                logged_in = True
                break

        if not logged_in:
            print("\n⚠️ Login timed out or not completed.")

        await browser_context.close()

if __name__ == "__main__":
    asyncio.run(main())
