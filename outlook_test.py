import json
import time
import os
import requests

CLIENT_ID = os.environ.get("OUTLOOK_CLIENT_ID", "")
CLIENT_SECRET = os.environ.get("OUTLOOK_CLIENT_SECRET", "")
TENANT_ID = os.environ.get("OUTLOOK_TENANT_ID", "")
TOKENS_FILE = os.path.join(os.path.dirname(__file__), "tokens.json")


def get_access_token():
    with open(TOKENS_FILE) as f:
        tokens = json.load(f)

    if time.time() > tokens["expires_at"] - 60:
        print("Refreshing token...")
        resp = requests.post(
            f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token",
            data={
                "client_id": CLIENT_ID,
                "client_secret": CLIENT_SECRET,
                "refresh_token": tokens["refresh_token"],
                "grant_type": "refresh_token",
                "scope": "Calendars.ReadWrite User.Read offline_access",
            },
        )
        resp.raise_for_status()
        new = resp.json()
        tokens = {
            "access_token": new["access_token"],
            "refresh_token": new.get("refresh_token", tokens["refresh_token"]),
            "expires_at": time.time() + new["expires_in"],
        }
        with open(TOKENS_FILE, "w") as f:
            json.dump(tokens, f, indent=2)

    return tokens["access_token"]


def test_me():
    token = get_access_token()
    resp = requests.get(
        "https://graph.microsoft.com/v1.0/me",
        headers={"Authorization": f"Bearer {token}"},
    )
    resp.raise_for_status()
    me = resp.json()
    print(f"Logged in as: {me['displayName']} ({me['mail'] or me['userPrincipalName']})")


def test_list_events():
    token = get_access_token()
    resp = requests.get(
        "https://graph.microsoft.com/v1.0/me/events?$top=5&$select=subject,start,end,organizer",
        headers={"Authorization": f"Bearer {token}"},
    )
    resp.raise_for_status()
    events = resp.json().get("value", [])
    print(f"\nNext {len(events)} calendar events:")
    for e in events:
        print(f"  {e['start']['dateTime'][:16]}  {e['subject']}")


if __name__ == "__main__":
    test_me()
    test_list_events()
