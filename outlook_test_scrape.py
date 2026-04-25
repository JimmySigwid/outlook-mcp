"""
Intercept the Graph API calls that Outlook Web makes internally to extract calendar data.
This is more reliable than DOM scraping.
"""
from playwright.sync_api import sync_playwright
import os, json

PROFILE_DIR = os.path.join(os.path.dirname(__file__), "browser_profile")

captured = []

def handle_response(response):
    if "graph.microsoft.com" in response.url and "calendarView" in response.url:
        try:
            data = response.json()
            if "value" in data:
                captured.extend(data["value"])
                print(f"  Captured {len(data['value'])} events from: {response.url[:80]}")
        except:
            pass

with sync_playwright() as p:
    context = p.chromium.launch_persistent_context(
        PROFILE_DIR,
        headless=False,
        args=["--no-sandbox"],
        viewport={"width": 1400, "height": 900},
    )

    page = context.pages[0] if context.pages else context.new_page()
    page.on("response", handle_response)

    print("Opening Outlook — intercepting Graph API calls...")
    page.goto("https://outlook.office.com/calendar/view/workweek")
    page.wait_for_timeout(20000)

    print(f"\nTotal events captured: {len(captured)}")
    for e in captured[:10]:
        subject = e.get("subject", "No subject")
        start = e.get("start", {}).get("dateTime", "")[:16]
        print(f"  {start}  {subject}")

    context.close()
