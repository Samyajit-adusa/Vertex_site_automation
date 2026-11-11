import io
import getpass
import os
import re
from pathlib import Path
from urllib.parse import quote

import httpx
from openpyxl import load_workbook

HOST = "aholddelhaize.sharepoint.com"
SITE_PATH = "/sites/ADUSA-Retail-Spine-Vertex-Taxonomy-for-Brick-and-Mortar"
FOLDER_PATH = "General/03 - Executing/01 - QA/Automation"
GRAPH = "https://graph.microsoft.com/v1.0"
FOLDER_URL = f"https://{HOST}{quote(SITE_PATH + '/Shared Documents/' + FOLDER_PATH, safe='/')}"
AUTOMATION_NAME = os.getenv("SHAREPOINT_AUTOMATION_NAME", "Dev-ProductClass")


def checked_json(response, operation):
    if not response.is_success:
        detail = ""
        if operation == "authentication":
            try:
                payload = response.json()
            except ValueError:
                payload = {}
            code = payload.get("error")
            description = payload.get("error_description", "")
            if isinstance(description, str):
                for name in ("TENANT_ID", "CLIENT_ID", "CLIENT_SECRET"):
                    credential = os.getenv(name)
                    if credential:
                        description = description.replace(credential, "[redacted]")
                description = description[:500]
            else:
                description = ""
            detail = ": " + "; ".join(part for part in (code, description) if part)
        suffix = ". Check app permissions and destination access." if operation != "authentication" else ""
        raise RuntimeError(f"SharePoint {operation} failed (HTTP {response.status_code}{detail}){suffix}")
    return response.json()


def excel_values_match(local_path, remote_content):
    local = load_workbook(local_path, read_only=True, data_only=False)
    remote = load_workbook(io.BytesIO(remote_content), read_only=True, data_only=False)
    try:
        if local.sheetnames != remote.sheetnames:
            return False
        for sheet_name in local.sheetnames:
            left, right = local[sheet_name], remote[sheet_name]
            if (left.max_row, left.max_column) != (right.max_row, right.max_column):
                return False
            for left_row, right_row in zip(left.iter_rows(values_only=True), right.iter_rows(values_only=True)):
                if left_row != right_row:
                    return False
        return True
    finally:
        local.close()
        remote.close()


def _lookup_folder(client, headers, drive_id, path):
    url = f"{GRAPH}/drives/{quote(drive_id, safe='')}/root:/{quote(path, safe='/')}"
    response = client.get(url, headers=headers)
    if not response.is_success:
        return None
    folder = checked_json(response, "folder lookup")
    return folder if "folder" in folder else None


def _ensure_folder(client, headers, drive_id, path):
    folder = _lookup_folder(client, headers, drive_id, path)
    if folder:
        return folder
    parent_path, name = path.rsplit("/", 1)
    parent = _lookup_folder(client, headers, drive_id, parent_path)
    if not parent:
        raise RuntimeError(f"SharePoint parent folder not found: {parent_path}")
    response = client.post(
        f"{GRAPH}/drives/{quote(drive_id, safe='')}/items/{quote(parent['id'], safe='')}/children",
        headers=headers,
        json={"name": name, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"},
    )
    if response.is_success:
        created = checked_json(response, "folder creation")
        if "folder" not in created:
            raise RuntimeError(f"SharePoint did not create a folder: {path}")
        return created
    # A parallel run may have created the same folder after our lookup.
    folder = _lookup_folder(client, headers, drive_id, path)
    if folder:
        return folder
    checked_json(response, "folder creation")


def _safe_component(value):
    return re.sub(r"[^A-Za-z0-9._-]+", "-", str(value)).strip(".-") or "unknown"


def upload_run_files(groups, timestamp, manifest, client=None, username=None):
    """Upload generated inputs, Vertex outputs, and comparison results into run folders.

    Each group item contains path, product_class_code, and legacy. Legacy is retained in
    filenames because the generator may produce one workbook per legacy for a code.
    """
    credentials = {name: os.getenv(name) for name in ("TENANT_ID", "CLIENT_ID", "CLIENT_SECRET")}
    missing = [name for name, value in credentials.items() if not value]
    if missing:
        raise RuntimeError(f"SharePoint credentials missing: {', '.join(missing)}. Set them in .env.")
    if any(not Path(item["path"]).is_file() for items in groups.values() for item in items):
        raise RuntimeError("A SharePoint upload file is missing; upload not started.")

    username = _safe_component(username or getpass.getuser())
    automation = _safe_component(AUTOMATION_NAME)
    owned = client is None
    client = client or httpx.Client(timeout=120, follow_redirects=False)
    try:
        token_response = client.post(
            f"https://login.microsoftonline.com/{quote(credentials['TENANT_ID'], safe='')}/oauth2/v2.0/token",
            data={"client_id": credentials["CLIENT_ID"], "client_secret": credentials["CLIENT_SECRET"],
                  "grant_type": "client_credentials", "scope": "https://graph.microsoft.com/.default"},
        )
        token = checked_json(token_response, "authentication")["access_token"]
        headers = {"Authorization": f"Bearer {token}"}
        site = checked_json(client.get(f"{GRAPH}/sites/{HOST}:{SITE_PATH}", headers=headers), "site lookup")
        drive = checked_json(client.get(f"{GRAPH}/sites/{quote(site['id'], safe='')}/drive", headers=headers), "library lookup")
        base = _lookup_folder(client, headers, drive["id"], FOLDER_PATH)
        if not base:
            raise RuntimeError("SharePoint destination is not a folder.")

        state = manifest.setdefault("sharepoint", {"status": "RUNNING", "files": []})
        for category in ("input", "output", "results"):
            items = groups.get(category, [])
            _ensure_folder(client, headers, drive["id"], f"{FOLDER_PATH}/{category.title()}")
            folder_name = f"{automation}-{category}-{username}-{timestamp}"
            folder = _ensure_folder(client, headers, drive["id"],
                                    f"{FOLDER_PATH}/{category.title()}/{folder_name}")
            for item in items:
                path = Path(item["path"])
                filename = f"{automation}-{category}-{_safe_component(item['product_class_code'])}-{_safe_component(item['legacy'])}.xlsx"
                size = path.stat().st_size
                if size > 250 * 1024 * 1024:
                    raise RuntimeError(f"File exceeds Graph simple-upload limit: {path.name}")
                url = f"{GRAPH}/drives/{quote(drive['id'], safe='')}/items/{quote(folder['id'], safe='')}:/{quote(filename, safe='')}:/content"
                with path.open("rb") as handle:
                    response = client.put(url, headers={**headers, "Content-Type": "application/octet-stream"}, content=handle)
                uploaded = checked_json(response, f"upload of {filename}")
                if not uploaded.get("id"):
                    raise RuntimeError(f"SharePoint upload verification failed for {filename}")
                if uploaded.get("size") != size:
                    content_url = uploaded.get("@microsoft.graph.downloadUrl")
                    if not content_url:
                        raise RuntimeError(f"SharePoint reported a different size and supplied no verification link for {filename}")
                    verification = client.get(content_url)
                    if not verification.is_success or not excel_values_match(path, verification.content):
                        raise RuntimeError(f"SharePoint file content does not match the local file: {filename}")
                state["files"].append({"category": category, "local": str(path), "name": filename,
                                       "folder": folder_name, "id": uploaded["id"],
                                       "url": uploaded.get("webUrl"), "size": size})
        state["status"] = "SUCCESS"
        return state
    finally:
        if owned:
            client.close()


def upload_reports(manifest, client=None):
    credentials = {name: os.getenv(name) for name in
                   ("TENANT_ID", "CLIENT_ID", "CLIENT_SECRET")}
    missing = [name for name, value in credentials.items() if not value]
    if missing:
        raise RuntimeError(f"SharePoint credentials missing: {', '.join(missing)}. Set them in .env.")
    reports = [Path(report) for entry in manifest["files"]
               for report in entry.get("comparison", {}).get("reports", [])]
    if not reports or any(not path.is_file() for path in reports):
        raise RuntimeError("Comparison reports are missing; SharePoint upload not started.")
    owned = client is None
    client = client or httpx.Client(timeout=120, follow_redirects=False)
    try:
        token_response = client.post(
            f"https://login.microsoftonline.com/{quote(credentials['TENANT_ID'], safe='')}/oauth2/v2.0/token",
            data={"client_id": credentials["CLIENT_ID"], "client_secret": credentials["CLIENT_SECRET"],
                  "grant_type": "client_credentials", "scope": "https://graph.microsoft.com/.default"},
        )
        token = checked_json(token_response, "authentication")["access_token"]
        headers = {"Authorization": f"Bearer {token}"}
        site = checked_json(client.get(f"{GRAPH}/sites/{HOST}:{SITE_PATH}", headers=headers), "site lookup")
        drive = checked_json(client.get(f"{GRAPH}/sites/{quote(site['id'], safe='')}/drive", headers=headers), "library lookup")
        folder_url = f"{GRAPH}/drives/{quote(drive['id'], safe='')}/root:/{quote(FOLDER_PATH, safe='/')}"
        folder = checked_json(client.get(folder_url, headers=headers), "folder lookup")
        if "folder" not in folder:
            raise RuntimeError("SharePoint destination is not a folder.")
        state = manifest.setdefault("sharepoint", {"status": "RUNNING", "files": []})
        for path in reports:
            size = path.stat().st_size
            if size > 250 * 1024 * 1024:
                raise RuntimeError(f"Report exceeds Graph simple-upload limit: {path.name}")
            url = f"{GRAPH}/drives/{quote(drive['id'], safe='')}/items/{quote(folder['id'], safe='')}:/{quote(path.name, safe='')}:/content"
            with path.open("rb") as handle:
                response = client.put(url, headers={**headers, "Content-Type": "application/octet-stream"}, content=handle)
            item = checked_json(response, f"upload of {path.name}")
            if not item.get("id"):
                raise RuntimeError(f"SharePoint upload verification failed for {path.name}")
            if item.get("size") != size:
                content_url = item.get("@microsoft.graph.downloadUrl")
                if not content_url:
                    raise RuntimeError(f"SharePoint reported a different size and supplied no verification link for {path.name}")
                verification = client.get(content_url)
                if not verification.is_success or not excel_values_match(path, verification.content):
                    raise RuntimeError(f"SharePoint file content does not match the local report: {path.name}")
            state["files"].append({"local": str(path), "id": item["id"], "url": item.get("webUrl"), "size": size})
        state["status"] = "SUCCESS"
        return state
    finally:
        if owned:
            client.close()