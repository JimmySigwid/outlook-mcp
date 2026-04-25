import base64
import json
import os
import sys
import time
import requests
from mcp.server.fastmcp import FastMCP

TOKENS_FILE = os.path.join(os.path.dirname(__file__), "token_1.json")
OWA_BASE = "https://outlook.office.com/api/v2.0/me"
TIMEZONE = "Europe/Stockholm"

mcp = FastMCP("Outlook")


def decode_jwt_expiry(token: str) -> int:
    """Decode the exp claim from a JWT without verifying signature."""
    try:
        payload = token.split(".")[1]
        # Add padding if needed
        payload += "=" * (4 - len(payload) % 4)
        data = json.loads(base64.urlsafe_b64decode(payload))
        return data.get("exp", 0)
    except Exception:
        return 0


def refresh_token() -> str:
    """Auto-capture a fresh token by opening Chrome + Outlook."""
    print("Token expired — auto-capturing fresh token...", flush=True)
    # Import here to avoid circular issues
    sys.path.insert(0, os.path.dirname(__file__))
    from extract_token import capture
    success = capture(timeout_seconds=30)
    if not success:
        raise RuntimeError("Auto token refresh failed. Please open Outlook in Chrome and try again.")
    with open(TOKENS_FILE) as f:
        return json.load(f)["access_token"]


def load_token() -> str:
    """Load token, auto-refreshing if expired or missing."""
    if not os.path.exists(TOKENS_FILE):
        return refresh_token()

    with open(TOKENS_FILE) as f:
        data = json.load(f)
    token = data["access_token"]

    # Check expiry — refresh if less than 5 minutes left
    exp = decode_jwt_expiry(token)
    if exp and time.time() > exp - 300:
        token = refresh_token()

    return token


def api(method: str, path: str, **kwargs):
    """Make an OWA API call, auto-refreshing token on 401."""
    token = load_token()
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
        "Prefer": f'outlook.timezone="{TIMEZONE}"',
    }
    resp = requests.request(
        method,
        f"{OWA_BASE}{path}",
        headers=headers,
        **kwargs,
    )
    if resp.status_code == 401:
        # Token rejected — force refresh and retry once
        token = refresh_token()
        headers["Authorization"] = f"Bearer {token}"
        resp = requests.request(method, f"{OWA_BASE}{path}", headers=headers, **kwargs)
    resp.raise_for_status()
    return resp


@mcp.tool()
def create_event(
    subject: str,
    start: str,
    end: str,
    location: str = "",
    body: str = "",
    attendees: str = "",
) -> str:
    """
    Create a calendar event in Outlook.

    Args:
        subject:   Title of the event
        start:     Start time in ISO format, e.g. '2026-04-27T15:00:00'
        end:       End time in ISO format, e.g. '2026-04-27T16:00:00'
        location:  Optional location or Teams link
        body:      Optional description/agenda
        attendees: Optional comma-separated email addresses to invite
    """
    event = {
        "Subject": subject,
        "Start": {"DateTime": start, "TimeZone": TIMEZONE},
        "End": {"DateTime": end, "TimeZone": TIMEZONE},
    }
    if location:
        event["Location"] = {"DisplayName": location}
    if body:
        event["Body"] = {"ContentType": "Text", "Content": body}
    if attendees:
        event["Attendees"] = [
            {"EmailAddress": {"Address": email.strip()}, "Type": "Required"}
            for email in attendees.split(",")
            if email.strip()
        ]

    resp = api("POST", "/events", json=event)
    created = resp.json()
    start_time = created["Start"]["DateTime"][11:16]
    end_time = created["End"]["DateTime"][11:16]
    date = created["Start"]["DateTime"][:10]
    return (
        f"Created: {created['Subject']}\n"
        f"Date: {date}\n"
        f"Time: {start_time} - {end_time}\n"
        f"ID: {created['Id']}"
    )


@mcp.tool()
def update_event(
    event_id: str,
    subject: str = "",
    start: str = "",
    end: str = "",
    location: str = "",
    body: str = "",
) -> str:
    """
    Update an existing calendar event.

    Args:
        event_id: The event ID to update
        subject:  New title (optional)
        start:    New start time ISO format (optional)
        end:      New end time ISO format (optional)
        location: New location (optional)
        body:     New description (optional)
    """
    patch = {}
    if subject:
        patch["Subject"] = subject
    if start:
        patch["Start"] = {"DateTime": start, "TimeZone": TIMEZONE}
    if end:
        patch["End"] = {"DateTime": end, "TimeZone": TIMEZONE}
    if location:
        patch["Location"] = {"DisplayName": location}
    if body:
        patch["Body"] = {"ContentType": "Text", "Content": body}

    if not patch:
        return "Nothing to update — no fields provided."

    resp = api("PATCH", f"/events/{event_id}", json=patch)
    updated = resp.json()
    return (
        f"Updated: {updated['Subject']}\n"
        f"Date: {updated['Start']['DateTime'][:10]}\n"
        f"Time: {updated['Start']['DateTime'][11:16]} - {updated['End']['DateTime'][11:16]}"
    )


if __name__ == "__main__":
    mcp.run()
