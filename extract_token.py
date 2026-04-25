"""
Capture a fresh OWA Bearer token from Chrome automatically.
Can be run manually or called by outlook_mcp.py when token expires.
"""
from playwright.sync_api import sync_playwright
import os, json

TOKENS_FILE = os.path.join(os.path.dirname(__file__), "token_1.json")
PROFILE_DIR = os.path.join(os.path.dirname(__file__), "browser_profile")
CHROME_PATH = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

captured_tokens = {}

def handle_request(request):
    auth = request.headers.get("authorization", "")
    if auth.startswith("Bearer "):
        token = auth[7:]
        if token not in captured_tokens:
            captured_tokens[token] = request.url
            print(f"  Captured token from: {request.url[:80]}")
            with open(TOKENS_FILE, "w") as f:
                json.dump({"access_token": token, "url": request.url}, f)


def capture(timeout_seconds: int = 30) -> bool:
    """
    Launch Chrome, open Outlook, wait for a Bearer token to be captured.
    Returns True if successful, False if timed out.
    """
    import subprocess, time

    # Kill any existing Chrome to avoid profile lock
    subprocess.run(["pkill", "-9", "Google Chrome"], capture_output=True)
    time.sleep(1)

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            PROFILE_DIR,
            headless=False,
            executable_path=CHROME_PATH,
            args=["--no-sandbox"],
            viewport={"width": 1400, "height": 900},
        )

        page = context.pages[0] if context.pages else context.new_page()
        context.on("request", handle_request)

        print("Opening Outlook to capture token...")
        page.goto("https://outlook.office.com/calendar/view/workweek")

        # Wait up to timeout_seconds for a token to appear
        start = time.time()
        while time.time() - start < timeout_seconds:
            if captured_tokens:
                print("Token captured successfully!")
                context.close()
                return True
            page.wait_for_timeout(500)

        context.close()
        print(f"Timed out after {timeout_seconds}s — no token captured.")
        return False


if __name__ == "__main__":
    success = capture()
    if not success:
        print("Failed to capture token. Make sure you're logged in to Outlook in Chrome.")
