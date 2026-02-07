import os
import re
import json
import html
import asyncio
from datetime import datetime, timedelta, timezone
from typing import Optional

import httpx
import msal
from fastapi import FastAPI, Request
from fastapi.responses import PlainTextResponse, JSONResponse
from dotenv import load_dotenv

load_dotenv()

TENANT_ID = os.environ["TENANT_ID"]
CLIENT_ID = os.environ["CLIENT_ID"]
CLIENT_SECRET = os.environ["CLIENT_SECRET"]
NOTIFICATION_URL = os.environ["NOTIFICATION_URL"].rstrip("/")
CLIENT_STATE = os.getenv("CLIENT_STATE", "change-me")

AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["User.Read", "Mail.Read", "offline_access"]

TOKEN_CACHE_FILE = "msal_token_cache.json"

GRAPH_BASE = "https://graph.microsoft.com/v1.0"

app = FastAPI()

def _load_cache() -> msal.SerializableTokenCache:
    cache = msal.SerializableTokenCache()
    if os.path.exists(TOKEN_CACHE_FILE):
        cache.deserialize(open(TOKEN_CACHE_FILE, "r", encoding="utf-8").read())
    return cache


def _save_cache(cache: msal.SerializableTokenCache) -> None:
    if cache.has_state_changed:
        with open(TOKEN_CACHE_FILE, "w", encoding="utf-8") as f:
            f.write(cache.serialize())


cache = _load_cache()
msal_app = msal.ConfidentialClientApplication(
    client_id=CLIENT_ID,
    client_credential=CLIENT_SECRET,
    authority=AUTHORITY,
    token_cache=cache,
)

public_msal_app = msal.PublicClientApplication(
    client_id=CLIENT_ID,
    authority=AUTHORITY,
    token_cache=cache,
)


def get_access_token_delegated() -> str:
    accounts = public_msal_app.get_accounts()
    result = None
    if accounts:
        result = public_msal_app.acquire_token_silent(SCOPES, account=accounts[0])

    if not result:
        flow = public_msal_app.initiate_device_flow(scopes=SCOPES)
        result = public_msal_app.acquire_token_by_device_flow(flow)

    _save_cache(cache)
    return result["access_token"]


async def create_or_renew_subscription(access_token: str) -> None:
    expiration = (datetime.now(timezone.utc) + timedelta(hours=1)).replace(microsecond=0).isoformat()

    body = {
        "changeType": "created",
        "notificationUrl": f"{NOTIFICATION_URL}/notifications",
        "resource": "me/mailFolders('inbox')/messages",
        "expirationDateTime": expiration,
        "clientState": CLIENT_STATE,
    }

    headers = {"Authorization": f"Bearer {access_token}", "Content-Type": "application/json"}

    async with httpx.AsyncClient(timeout=20) as client:
        r = await client.post(f"{GRAPH_BASE}/subscriptions", headers=headers, json=body)
        data = r.json()
        print("\nSUBSCRIPTION CREATED:")
        print(json.dumps({"id": data.get("id"), "expires": data.get("expirationDateTime")}, indent=2))


def html_to_text(s: str) -> str:
    s = re.sub(r"(?is)<(script|style).*?>.*?</\1>", "", s)
    s = re.sub(r"(?is)<br\s*/?>", "\n", s)
    s = re.sub(r"(?is)</p>", "\n\n", s)
    s = re.sub(r"(?is)<.*?>", "", s)
    s = html.unescape(s)
    s = re.sub(r"\n{3,}", "\n\n", s).strip()
    return s


async def fetch_message(access_token: str, message_id: str) -> dict:
    url = f"{GRAPH_BASE}/me/messages/{message_id}"
    params = {"$select": "id,subject,from,receivedDateTime,body,bodyPreview"}
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Prefer": 'outlook.body-content-type="text"',
    }

    async with httpx.AsyncClient(timeout=20) as client:
        r = await client.get(url, headers=headers, params=params)
        return r.json()


def prepare_for_gemini(message: dict) -> dict:
    sender = None
    try:
        sender = message["from"]["emailAddress"]["address"]
    except Exception:
        sender = None

    body = message.get("body", {})
    content = body.get("content", "") or ""
    content_type = body.get("contentType", "")

    if content_type.lower() == "html":
        body_text = html_to_text(content)
    else:
        body_text = content.strip()

    payload = {
        "source": "microsoft_graph",
        "message_id": message.get("id"),
        "receivedDateTime": message.get("receivedDateTime"),
        "from": sender,
        "subject": message.get("subject", ""),
        "body_text": body_text,
        "body_preview": message.get("bodyPreview", ""),
        "gemini_input": f"Subject: {message.get('subject','')}\nFrom: {sender}\n\n{body_text}",
    }
    return payload

@app.post("/notifications")
async def notifications(request: Request, validationToken: Optional[str] = None):
    if validationToken:
        return PlainTextResponse(validationToken)

    data = await request.json()
    asyncio.create_task(handle_notifications(data))
    return JSONResponse({"ok": True})


async def handle_notifications(data: dict):
    notifs = data.get("value", [])
    for n in notifs:

        msg_id = None
        resource_data = n.get("resourceData") or {}
        if "id" in resource_data:
            msg_id = resource_data["id"]
        else:
            resource = n.get("resource", "")
            m = re.search(r"messages\('([^']+)'\)", resource)
            if m:
                msg_id = m.group(1)

        try:
            token = get_access_token_delegated()
            msg = await fetch_message(token, msg_id)
            prepared = prepare_for_gemini(msg)
            print(json.dumps(prepared, indent=2)[:4000])

        except Exception as e:
            print("Error processing notification:", e)


@app.on_event("startup")
async def on_startup():
    token = get_access_token_delegated()
    await create_or_renew_subscription(token)
    print("\nListening for new emails...")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("graph_mail_webhook:app", host="0.0.0.0", port=8000, reload=False)