import asyncio
import os
from playwright.async_api import async_playwright

USER_DATA_DIR = os.path.abspath("./portal_browser_session")

async def init_login():
    print("=" * 70)
    print("🌐 LAUNCHING BROWSER FOR PORTAL LOGIN")
    print("=" * 70)
    print(f"Session will be saved persistently in: {USER_DATA_DIR}")
    print("A browser window will open. Please log in to Internshala & Unstop.")
    print("Once logged in, come back here and press ENTER to start auto-applying!")
    print("=" * 70)
    
    async with async_playwright() as p:
        context = await p.chromium.launch_persistent_context(
            user_data_dir=USER_DATA_DIR,
            headless=False,
            viewport={"width": 1280, "height": 800},
            args=["--no-sandbox", "--disable-blink-features=AutomationControlled"]
        )
        
        page = context.pages[0] if context.pages else await context.new_page()
        
        # Open Internshala Login
        await page.goto("https://internshala.com/login/user", wait_until="domcontentloaded")
        print("\n👉 Opened Internshala in your browser. Please log in.")
        
        # Also open Unstop in a new tab
        tab2 = await context.new_page()
        await tab2.goto("https://unstop.com/auth/login", wait_until="domcontentloaded")
        print("👉 Opened Unstop in Tab 2. Please log in if applicable.\n")
        
        input("Press [ENTER] in this terminal after you have logged in to both/either portals...")
        
        await context.storage_state(path="portal_auth_state.json")
        print("✅ Authentication state saved to portal_auth_state.json!")
        await context.close()

if __name__ == "__main__":
    asyncio.run(init_login())
