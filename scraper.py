import asyncio
import re

import pandas as pd

from excel import save_to_excel
from login import login
from validation import validate_scrape


async def scrape(page):
    body_text = await page.locator("body").inner_text()
    match = re.search(r"Available Thesis\s*:\s*(\d+)", body_text, re.IGNORECASE)
    if not match:
        raise RuntimeError("Could not find 'Available Thesis: XXX' on the page.")

    expected_count = int(match.group(1))
    topic_elements = page.locator("li.li_availableThesis")
    dom_count = await topic_elements.count()
    if dom_count != expected_count:
        raise RuntimeError(
            f"COUNT MISMATCH: portal={expected_count}, DOM={dom_count}"
        )

    topics = []
    for index in range(dom_count):
        topic = topic_elements.nth(index)
        topics.append({
            "number": index + 1,
            "raw_topic": (await topic.inner_text()).strip(),
        })

    dataframe = pd.DataFrame(topics)
    for index in range(len(dataframe)):
        topic = topic_elements.nth(index)
        previous_close = page.locator("#popupCloseRight")
        if await previous_close.count() > 0:
            await previous_close.click(force=True)
        await topic.get_by_text("Description", exact=True).click()
        try:
            popup = page.locator("#popupThesisDetails-popup")
            await popup.wait_for(state="visible")
            description_locator = page.locator("#popupThesisDescription")
            description = ""
            for _ in range(50):
                description = (await description_locator.inner_text()).strip()
                if description and description.lower() != "loading...":
                    break
                await asyncio.sleep(0.2)
            dataframe.loc[index, "Description"] = description
        except Exception as error:
            print(f"Description failed for topic {index + 1}: {error}")
            dataframe.loc[index, "Description"] = ""
        finally:
            close_button = page.locator("#popupCloseRight")
            if await close_button.count() > 0:
                await close_button.click(force=True)
            await page.keyboard.press("Escape")
            try:
                await page.locator(
                    "#popupThesisDetails-popup.ui-popup-active"
                ).wait_for(state="detached", timeout=5000)
            except Exception:
                try:
                    await page.locator(
                        "#popupThesisDetails-screen.ui-overlay-b"
                    ).wait_for(state="hidden", timeout=2000)
                except Exception:
                    print(f"Warning: popup did not close for topic {index + 1}")

    return expected_count, dataframe


async def main():
    playwright, browser, page = await login()

    try:
        expected_count, dataframe = await scrape(page)
        print(dataframe.head())
        validate_scrape(expected_count, dataframe)
        save_to_excel(dataframe)
    finally:
        await browser.close()
        await playwright.stop()


if __name__ == "__main__":
    asyncio.run(main())
