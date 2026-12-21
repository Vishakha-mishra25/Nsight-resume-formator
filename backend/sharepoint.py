import os
import io
import requests
import msal
from urllib.parse import quote
from dotenv import load_dotenv

load_dotenv()

TENANT_ID     = os.environ["TENANT_ID"]
CLIENT_ID     = os.environ["CLIENT_ID"]
CLIENT_SECRET = os.environ["CLIENT_SECRET"]
SP_HOSTNAME   = os.environ.get("SP_HOSTNAME", "nsightincl.sharepoint.com")
SP_SITE_PATH  = os.environ.get("SP_SITE_PATH", "/sites/Nsight_docs")
SP_LIBRARY    = os.environ.get("SP_LIBRARY", "Resource Management")
SP_SOURCE     = os.environ.get("SP_SOURCE_FOLDER", "Candidate_Resume_Database")
SP_OUTPUT     = os.environ.get("SP_OUTPUT_FOLDER", "Candidate_Resume_Database/Formatted_Resumes")
SP_DB_FOLDER  = os.environ.get("SP_DB_FOLDER", "Candidate_Database")
SP_DB_FILE    = os.environ.get("SP_DB_FILE", "Candidate_Master_List.xlsx")

GRAPH = "https://graph.microsoft.com/v1.0"
_msal_app = None
_cache = {"drive_id": None}


def _headers():
    global _msal_app
    if _msal_app is None:
        _msal_app = msal.ConfidentialClientApplication(
            CLIENT_ID,
            authority=f"https://login.microsoftonline.com/{TENANT_ID}",
            client_credential=CLIENT_SECRET,
        )
    res = _msal_app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in res:
        raise RuntimeError(f"Graph auth failed: {res.get('error_description', res)}")
    return {"Authorization": f"Bearer {res['access_token']}"}


def _check(r):
    if not r.ok:
        raise RuntimeError(f"Graph {r.status_code}: {r.text[:300]}")
    return r


def get_drive_id():
    """Finds the 'Resource Management' document library and caches its id."""
    if _cache["drive_id"]:
        return _cache["drive_id"]
    site = _check(requests.get(
        f"{GRAPH}/sites/{SP_HOSTNAME}:{SP_SITE_PATH}", headers=_headers(), timeout=60)).json()
    drives = _check(requests.get(
        f"{GRAPH}/sites/{site['id']}/drives", headers=_headers(), timeout=60)).json()["value"]
    for d in drives:
        if d["name"].strip().lower() == SP_LIBRARY.strip().lower():
            _cache["drive_id"] = d["id"]
            return d["id"]
    raise RuntimeError(f"Library '{SP_LIBRARY}' not found. Available: {[d['name'] for d in drives]}")


def list_resumes():
    """PDF/DOCX files in the source folder, newest first."""
    drive = get_drive_id()
    url = (f"{GRAPH}/drives/{drive}/root:/{quote(SP_SOURCE)}:/children"
           f"?$top=200&$select=id,name,size,lastModifiedDateTime,file,webUrl")
    items = []
    while url:
        data = _check(requests.get(url, headers=_headers(), timeout=60)).json()
        for it in data.get("value", []):
            if "file" in it and it["name"].lower().endswith((".pdf", ".docx")):
                items.append({
                    "id": it["id"],
                    "name": it["name"],
                    "size": it.get("size", 0),
                    "modified": it.get("lastModifiedDateTime", ""),
                    "webUrl": it.get("webUrl", ""),
                })
        url = data.get("@odata.nextLink")
    items.sort(key=lambda x: x["modified"], reverse=True)
    return items


def download_file(item_id):
    drive = get_drive_id()
    r = requests.get(f"{GRAPH}/drives/{drive}/items/{item_id}/content",
                     headers=_headers(), timeout=120)   # follows the redirect automatically
    return _check(r).content


def upload_file(file_bytes, filename):
    """Uploads to SP_OUTPUT (files under ~4 MB, fine for resumes). Replaces same-name files."""
    drive = get_drive_id()
    path = quote(f"{SP_OUTPUT}/{filename}")
    url = f"{GRAPH}/drives/{drive}/root:/{path}:/content?@microsoft.graph.conflictBehavior=replace"
    r = _check(requests.put(url, headers=_headers(), data=file_bytes, timeout=120))
    item = r.json()
    return {"name": item["name"], "webUrl": item.get("webUrl", "")}



#New addition
DB_HEADERS = ["Name", "Role", "Email", "Phone", "Location", "Technical Skills", "Date Added"]


def _get_file_bytes(path):
    """Returns file bytes, or None if it doesn't exist yet."""
    drive = get_drive_id()
    url = f"{GRAPH}/drives/{drive}/root:/{quote(path)}:/content"
    r = requests.get(url, headers=_headers(), timeout=60)
    if r.status_code == 404:
        return None
    return _check(r).content


def _put_file_bytes(path, data_bytes):
    drive = get_drive_id()
    url = f"{GRAPH}/drives/{drive}/root:/{quote(path)}:/content?@microsoft.graph.conflictBehavior=replace"
    _check(requests.put(url, headers=_headers(), data=data_bytes, timeout=120))


def append_to_database(row):
    """
    Appends one row to the shared candidate Excel database in SharePoint.
    row: dict with keys Name, Role, Email, Phone, Location, Technical Skills.
    Creates the workbook with headers if it doesn't exist yet.
    """
    from openpyxl import Workbook, load_workbook
    import datetime

    path = f"{SP_DB_FOLDER}/{SP_DB_FILE}"
    existing = _get_file_bytes(path)

    if existing:
        wb = load_workbook(io.BytesIO(existing))
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Candidates"
        ws.append(DB_HEADERS)

    ws.append([
        row.get("Name", ""),
        row.get("Role", ""),
        row.get("Email", ""),
        row.get("Phone", ""),
        row.get("Location", ""),
        row.get("Technical Skills", ""),
        datetime.datetime.now().strftime("%d-%b-%Y %H:%M"),
    ])

    buf = io.BytesIO()
    wb.save(buf)
    _put_file_bytes(path, buf.getvalue())


def upload_raw_file(file_bytes, filename):
    """
    Archives a locally-uploaded resume into SP_SOURCE (Candidate_Resume_Database).
    Uses 'rename' on conflict so an existing file with the same name is never overwritten.
    """
    drive = get_drive_id()
    path = quote(f"{SP_SOURCE}/{filename}")
    url = f"{GRAPH}/drives/{drive}/root:/{path}:/content?@microsoft.graph.conflictBehavior=rename"
    r = _check(requests.put(url, headers=_headers(), data=file_bytes, timeout=120))
    item = r.json()
    return {"name": item["name"], "webUrl": item.get("webUrl", "")}