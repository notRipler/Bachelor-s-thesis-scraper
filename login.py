import os
from dotenv import load_dotenv
from playwright.async_api import async_playwright

URL = "https://portal.giu-uni.de/GIUb/EXTStudent/ChooseThesis_m.aspx"


async def login():
    load_dotenv()
    username = os.getenv("GIU_USERNAME")
    password = os.getenv("GIU_PASSWORD")

    if not username or not password:
        raise ValueError("GIU_USERNAME or GIU_PASSWORD is missing from .env")

    playwright = await async_playwright().start()
    browser = await playwright.chromium.launch(headless=False)
    context = await browser.new_context(
        http_credentials={"username": username, "password": password}
    )
    page = await context.new_page()
    await page.goto(URL, wait_until="networkidle")

    if page.url.rstrip("/").lower().endswith("/home.aspx"):
        await page.goto(URL, wait_until="networkidle")

    print("Current URL:", page.url)
    print("Page title:", await page.title())
    return playwright, browser, page
