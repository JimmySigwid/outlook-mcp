import json
import os
import webbrowser
from http.server import BaseHTTPRequestHandler, HTTPServer
from urllib.parse import urlparse, parse_qs
import requests

CLIENT_ID = os.environ.get("OUTLOOK_CLIENT_ID", "")
CLIENT_SECRET = os.environ.get("OUTLOOK_CLIENT_SECRET", "")
TENANT_ID = os.environ.get("OUTLOOK_TENANT_ID", "")
REDIRECT_URI = "http://localhost:8080/callback"
SCOPES = "Calendars.ReadWrite User.Read offline_access"
TOKENS_FILE = os.path.join(os.path.dirname(__file__), "tokens.json")

AUTH_URL = (
    f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/authorize"
    f"?client_id={CLIENT_ID}"
    f"&response_type=code"
    f"&redirect_uri={REDIRECT_URI}"
    f"&scope={SCOPES.replace(' ', '%20')}"
    f"&response_mode=query"
)

auth_code = None


class CallbackHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        global auth_code
        params = parse_qs(urlparse(self.path).query)
        if "code" in params:
            auth_code = params["code"][0]
            self.send_response(200)
            self.end_headers()
            self.wfile.write(b"Auth successful! You can close this tab.")
        else:
            self.send_response(400)
            self.end_headers()
            self.wfile.write(b"Auth failed - no code received.")

    def log_message(self, format, *args):
        pass  # suppress server logs


def run():
    print("Opening browser for Microsoft login...")
    webbrowser.open(AUTH_URL)

    server = HTTPServer(("localhost", 8080), CallbackHandler)
    print("Waiting for callback on http://localhost:8080/callback ...")
    server.handle_request()

    if not auth_code:
        print("No auth code received. Aborting.")
        return

    print("Exchanging code for tokens...")
    resp = requests.post(
        f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token",
        data={
            "client_id": CLIENT_ID,
            "client_secret": CLIENT_SECRET,
            "code": auth_code,
            "redirect_uri": REDIRECT_URI,
            "grant_type": "authorization_code",
            "scope": SCOPES,
        },
    )
    resp.raise_for_status()
    tokens = resp.json()

    save = {
        "access_token": tokens["access_token"],
        "refresh_token": tokens.get("refresh_token"),
        "expires_at": __import__("time").time() + tokens["expires_in"],
    }
    with open(TOKENS_FILE, "w") as f:
        json.dump(save, f, indent=2)

    print(f"Tokens saved to {TOKENS_FILE}")
    print("Auth complete!")


if __name__ == "__main__":
    run()
