"""
SharePoint client for Python — uses Azure AD client credentials flow.

No user interaction needed. Reads the same .env config as the Node.js client.
Used by SAP_automation.py to read/write QHUB DATA.xlsx from SharePoint.
"""

import json
import os
import requests
from dotenv import load_dotenv

# Load .env from the project root (one level up from src/)
load_dotenv(os.path.join(os.path.dirname(__file__), "..", ".env"))

# ─── Constants from .env ────────────────────────────────────────────────────

GRAPH = "https://graph.microsoft.com/v1.0"

TENANT_ID     = os.getenv("AZURE_TENANT_ID")
CLIENT_ID     = os.getenv("AZURE_CLIENT_ID")
CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET")

SP_HOSTNAME  = os.getenv("SP_HOSTNAME",  "danfoss.sharepoint.com")
SP_SITE_PATH = os.getenv("SP_SITE_PATH", "/sites/FCRHHFPune")
SP_DRIVE     = os.getenv("SP_DRIVE_NAME", "Documents")
QHUB_PATH    = os.getenv("QHUB_DATA_PATH",    "General/QHub/QHUB DATA.xlsx")

# ─── Internal state ─────────────────────────────────────────────────────────

_access_token = None
_token_expires = 0
_site_id = None
_drive_id = None


def _get_token():
    """Get an access token using client credentials (no user login)."""
    global _access_token, _token_expires
    import time
    if _access_token and time.time() < _token_expires:
        return _access_token

    r = requests.post(
        f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token",
        data={
            "client_id": CLIENT_ID,
            "client_secret": CLIENT_SECRET,
            "scope": "https://graph.microsoft.com/.default",
            "grant_type": "client_credentials",
        },
    )
    data = r.json()
    if "error" in data:
        raise RuntimeError(f"Token error: {data.get('error_description', data['error'])}")

    _access_token = data["access_token"]
    _token_expires = time.time() + data.get("expires_in", 3600) - 60
    print("[SP-Python] Token acquired (client credentials)")
    return _access_token


def _headers():
    return {"Authorization": f"Bearer {_get_token()}"}


def _get_drive_id():
    """Resolve the SharePoint site → drive ID (cached)."""
    global _site_id, _drive_id
    if _drive_id:
        return _drive_id

    if not _site_id:
        r = requests.get(f"{GRAPH}/sites/{SP_HOSTNAME}:{SP_SITE_PATH}?$select=id", headers=_headers())
        r.raise_for_status()
        _site_id = r.json()["id"]
        print(f"[SP-Python] Site: {_site_id}")

    r = requests.get(f"{GRAPH}/sites/{_site_id}/drives?$select=id,name", headers=_headers())
    r.raise_for_status()
    drives = r.json()["value"]
    match = next((d for d in drives if d["name"].lower() == SP_DRIVE.lower()), None)
    if not match:
        raise RuntimeError(f'Drive "{SP_DRIVE}" not found. Available: {[d["name"] for d in drives]}')
    _drive_id = match["id"]
    print(f"[SP-Python] Drive: {_drive_id}")
    return _drive_id


# ─── Public API ──────────────────────────────────────────────────────────────


def download_qhub_data() -> bytes:
    """Download QHUB DATA.xlsx from SharePoint. Returns raw bytes."""
    drive_id = _get_drive_id()
    encoded_path = QHUB_PATH.replace(" ", "%20")
    url = f"{GRAPH}/drives/{drive_id}/root:/{encoded_path}:/content"
    print(f"[SP-Python] Downloading: {QHUB_PATH}")
    r = requests.get(url, headers=_headers())
    r.raise_for_status()
    print(f"[SP-Python] Downloaded {len(r.content)} bytes")
    return r.content


def upload_qhub_data(data: bytes):
    """Upload QHUB DATA.xlsx back to SharePoint."""
    drive_id = _get_drive_id()
    encoded_path = QHUB_PATH.replace(" ", "%20")

    if len(data) <= 4 * 1024 * 1024:
        url = f"{GRAPH}/drives/{drive_id}/root:/{encoded_path}:/content"
        print(f"[SP-Python] Uploading: {QHUB_PATH} ({len(data)} bytes)")
        r = requests.put(url, headers={**_headers(), "Content-Type": "application/octet-stream"}, data=data)
        r.raise_for_status()
    else:
        url = f"{GRAPH}/drives/{drive_id}/root:/{encoded_path}:/createUploadSession"
        print(f"[SP-Python] Uploading (large): {QHUB_PATH} ({len(data)} bytes)")
        sess = requests.post(url, headers={**_headers(), "Content-Type": "application/json"},
                             json={"item": {"@microsoft.graph.conflictBehavior": "replace"}})
        sess.raise_for_status()
        upload_url = sess.json()["uploadUrl"]
        chunk_size = 10 * 1024 * 1024
        offset = 0
        while offset < len(data):
            end = min(offset + chunk_size, len(data))
            chunk = data[offset:end]
            requests.put(upload_url, headers={
                "Content-Length": str(len(chunk)),
                "Content-Range": f"bytes {offset}-{end - 1}/{len(data)}",
            }, data=chunk).raise_for_status()
            offset = end

    print(f"[SP-Python] Upload done: {QHUB_PATH}")
