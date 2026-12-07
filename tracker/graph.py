"""Read-only Outlook access through Microsoft Graph (delegated Mail.Read)."""
import os
from datetime import timezone

import msal
import requests
from django.conf import settings

SCOPES = ["Mail.Read"]
GRAPH = "https://graph.microsoft.com/v1.0"


def _app():
    cache = msal.SerializableTokenCache()
    path = settings.TOKEN_CACHE_PATH
    if os.path.exists(path):
        cache.deserialize(open(path).read())
    app = msal.PublicClientApplication(
        settings.MS_CLIENT_ID, authority=f"https://login.microsoftonline.com/{settings.MS_TENANT_ID}", token_cache=cache)
    return app, cache


def _save(cache):
    if cache.has_state_changed:
        path = settings.TOKEN_CACHE_PATH
        fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w") as fh:
            fh.write(cache.serialize())


def login_device_flow():
    app, cache = _app()
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "message" not in flow:
        raise RuntimeError(f"Could not start sign-in: {flow}")
    print(flow["message"])
    result = app.acquire_token_by_device_flow(flow)
    _save(cache)
    if "access_token" not in result:
        raise RuntimeError(result.get("error_description", "Sign-in failed"))


def _token():
    app, cache = _app()
    accounts = app.get_accounts()
    result = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None
    _save(cache)
    if not result or "access_token" not in result:
        raise RuntimeError("Not signed in to Outlook. Run: python manage.py outlook_login")
    return result["access_token"]


def _folder_id(headers):
    name = settings.OUTLOOK_FOLDER
    if name.lower() in ("inbox", "archive", "sentitems"):
        return name.lower()
    r = requests.get(f"{GRAPH}/me/mailFolders", headers=headers, params={"$top": 100}, timeout=30)
    r.raise_for_status()
    for f in r.json().get("value", []):
        if f["displayName"].lower() == name.lower():
            return f["id"]
    raise RuntimeError(f"Outlook folder {name!r} not found (top-level folders only).")


def fetch_since(since):
    """Yield dicts for messages received at or after `since` (aware datetime)."""
    headers = {"Authorization": f"Bearer {_token()}", "Prefer": 'outlook.body-content-type="text"'}
    url = f"{GRAPH}/me/mailFolders/{_folder_id(headers)}/messages"
    params = {
        "$filter": f"receivedDateTime ge {since.astimezone(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')}",
        "$orderby": "receivedDateTime asc", "$top": 50,
        "$select": "id,internetMessageId,subject,from,receivedDateTime,body,webLink",
    }
    while url:
        r = requests.get(url, headers=headers, params=params, timeout=60)
        r.raise_for_status()
        data = r.json()
        for m in data.get("value", []):
            yield {
                "message_id": m.get("internetMessageId") or m["id"],
                "sender": ((m.get("from") or {}).get("emailAddress") or {}).get("address", ""),
                "subject": m.get("subject") or "",
                "received_at": m["receivedDateTime"],
                "body": (m.get("body") or {}).get("content", ""),
                "web_link": m.get("webLink") or "",
            }
        url, params = data.get("@odata.nextLink"), None
