"""
Run this once to log in to Outlook Web and save the session.
Uses a persistent browser profile so Microsoft SSO cookies are preserved.
"""
from playwright.sync_api import sync_playwright
import os

PROFILE_DIR = os.path.join(os.path.dirname(__file__), "browser_profile")

with sync_playwright() as p:
    context = p.chromium.launch_persistent_context(
        PROFILE_DIR,
        headless=False,
        args=["--no-sandbox"],
    )
    page = context.new_page()

    print("Opening Outlook Web - please log in...")
    page.goto("https://outlook.office.com/calendar/")

    input("\n>>> Log in completely in the browser, then press ENTER here to save the session...")

    page.screenshot(path="login_success.png")
    print("Session saved to browser_profile/")
    context.close()
