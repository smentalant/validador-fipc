"""Conector base para OneDrive/SharePoint con Microsoft Graph.
Se usa en una segunda fase, cuando ya esté funcionando la carga manual por ZIP.
"""
from pathlib import Path
import os
import requests
import msal

GRAPH = "https://graph.microsoft.com/v1.0"


def get_token() -> str:
    app = msal.ConfidentialClientApplication(
        client_id=os.environ["CLIENT_ID"],
        client_credential=os.environ["CLIENT_SECRET"],
        authority=f"https://login.microsoftonline.com/{os.environ['TENANT_ID']}",
    )
    result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in result:
        raise RuntimeError(result)
    return result["access_token"]


def list_pdf_files(folder_path: str):
    token = get_token()
    drive_id = os.environ["DRIVE_ID"]
    url = f"{GRAPH}/drives/{drive_id}/root:/{folder_path}:/children"
    headers = {"Authorization": f"Bearer {token}"}
    items = []
    while url:
        resp = requests.get(url, headers=headers, timeout=60)
        resp.raise_for_status()
        data = resp.json()
        items.extend([x for x in data.get("value", []) if x.get("name", "").lower().endswith(".pdf")])
        url = data.get("@odata.nextLink")
    return items


def download_file(item: dict, output_dir: str | Path) -> Path:
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    out = output_dir / item["name"]
    r = requests.get(item["@microsoft.graph.downloadUrl"], timeout=120)
    r.raise_for_status()
    out.write_bytes(r.content)
    return out
