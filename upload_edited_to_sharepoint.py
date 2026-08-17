import os
import sys
import shutil
import json
import time
import urllib.parse
from pathlib import Path
from typing import Dict, Optional, Tuple

import requests
from dotenv import load_dotenv
from msal import ConfidentialClientApplication


# -----------------------------
# Utility: parse boolean env
# -----------------------------
def _bool_env(val: Optional[str], default: bool = False) -> bool:
    if val is None:
        return default
    return str(val).strip().lower() in ("1", "true", "t", "yes", "y", "on")


# -----------------------------
# Throttling-aware HTTP helpers
# -----------------------------
def _sleep_backoff(attempt: int, resp: Optional[requests.Response] = None):
    # Respect Retry-After if present; otherwise exp backoff up to 60s
    retry_after = resp.headers.get("Retry-After") if resp is not None else None
    if retry_after and retry_after.isdigit():
        time.sleep(int(retry_after))
    else:
        time.sleep(min(2 ** attempt, 60))


def _http(session: requests.Session, method: str, url: str, headers=None, **kwargs) -> requests.Response:
    max_retries = 6
    attempt = 0
    while True:
        resp = session.request(method, url, headers=headers, **kwargs)
        if resp.status_code in (429, 503):  # throttled or service unavailable
            if attempt >= max_retries:
                return resp
            _sleep_backoff(attempt, resp)
            attempt += 1
            continue
        return resp


# -----------------------------
# Auth & Site/Drive lookups
# -----------------------------
def get_token(tenant_id: str, client_id: str, client_secret: str) -> str:
    if not tenant_id or not client_id or not client_secret:
        raise ValueError("TENANT_ID, CLIENT_ID, CLIENT_SECRET are required (.env).")
    app = ConfidentialClientApplication(
        client_id=client_id,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
        client_credential=client_secret,
    )
    token = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in token:
        raise RuntimeError(f"Failed to acquire token: {token}")
    return token["access_token"]


def site_id_from_url(site_url: str, access_token: str) -> str:
    hostname = urllib.parse.urlparse(site_url).hostname
    site_path = site_url.split(".com")[-1]  # e.g., "/sites/human_resources"
    url = f"https://graph.microsoft.com/v1.0/sites/{hostname}:{site_path}"
    resp = requests.get(url, headers={"Authorization": f"Bearer {access_token}"})
    resp.raise_for_status()
    return resp.json()["id"]


def get_site_drives(site_id: str, access_token: str) -> Dict[str, str]:
    """Return mapping of driveName -> driveId for the site."""
    url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"
    session = requests.Session()
    resp = _http(session, "GET", url, headers={"Authorization": f"Bearer {access_token}"})
    resp.raise_for_status()
    drives = resp.json().get("value", [])
    return {d.get("name"): d.get("id") for d in drives if d.get("name") and d.get("id")}


# -----------------------------
# Upload implementations
# -----------------------------
def upload_small_file(
    session: requests.Session,
    access_token: str,
    drive_id: str,
    rel_path: str,
    local_path: Path,
    conflict_behavior: str = "replace",
) -> Tuple[bool, str]:
    """
    Simple upload (<= 4 MiB): PUT /content
    conflict_behavior: 'replace' | 'fail' | 'rename'
    """
    url = (
        f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:"
        f"/{urllib.parse.quote(rel_path)}:/content"
        f"?@microsoft.graph.conflictBehavior={conflict_behavior}"
    )
    headers = {"Authorization": f"Bearer {access_token}"}
    with open(local_path, "rb") as f:
        resp = _http(session, "PUT", url, headers=headers, data=f)
    if resp.status_code in (200, 201):
        return True, "OK"
    return False, f"{resp.status_code} {resp.text[:300]}"


def upload_large_file(
    session: requests.Session,
    access_token: str,
    drive_id: str,
    rel_path: str,
    local_path: Path,
    conflict_behavior: str = "replace",
    chunk_size: int = 10 * 1024 * 1024,  # 10 MiB chunks
) -> Tuple[bool, str]:
    """
    Large upload via Upload Session (recommended for > 4 MiB).
    """
    # 1) Create upload session
    create_url = (
        f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:"
        f"/{urllib.parse.quote(rel_path)}:/createUploadSession"
    )
    headers = {"Authorization": f"Bearer {access_token}", "Content-Type": "application/json"}
    payload = {"item": {"@microsoft.graph.conflictBehavior": conflict_behavior}}
    resp = _http(session, "POST", create_url, headers=headers, json=payload)
    if resp.status_code not in (200, 201):
        return False, f"CreateSession failed: {resp.status_code} {resp.text[:300]}"
    upload_url = resp.json().get("uploadUrl")
    if not upload_url:
        return False, "Upload session missing uploadUrl"

    # 2) Upload in chunks (uploadUrl does not use auth header)
    file_size = local_path.stat().st_size
    bytes_sent = 0
    with open(local_path, "rb") as f:
        while bytes_sent < file_size:
            remaining = file_size - bytes_sent
            this_chunk = min(chunk_size, remaining)
            chunk = f.read(this_chunk)
            if not chunk:
                break
            start = bytes_sent
            end = bytes_sent + len(chunk) - 1
            content_range = f"bytes {start}-{end}/{file_size}"
            headers = {"Content-Length": str(len(chunk)), "Content-Range": content_range}
            upload_resp = _http(session, "PUT", upload_url, headers=headers, data=chunk)
            # 202 = accepted/continue, 201/200 = completed
            if upload_resp.status_code in (200, 201):
                bytes_sent = file_size
            elif upload_resp.status_code == 202:
                bytes_sent = end + 1
            else:
                return False, f"Chunk upload failed: {upload_resp.status_code} {upload_resp.text[:300]}"

    return True, "OK"


def upload_file(
    access_token: str,
    drive_id: str,
    rel_path: str,
    local_path: Path,
    conflict_behavior: str = "replace",
) -> Tuple[bool, str]:
    """Dispatch to small or large upload based on 4 MiB threshold."""
    session = requests.Session()
    size = local_path.stat().st_size
    if size <= 4 * 1024 * 1024:
        return upload_small_file(session, access_token, drive_id, rel_path, local_path, conflict_behavior)
    else:
        return upload_large_file(session, access_token, drive_id, rel_path, local_path, conflict_behavior)


# -----------------------------
# Discovery: which files to upload
# -----------------------------
def iter_drive_mode_files(edited_root: Path):
    """
    Yields tuples: (drive_name, rel_path, local_path)
    Assumes structure: edited/<DriveName>/<drive-relative-path...>/<filename>
    """
    for drive_dir in edited_root.iterdir():
        if not drive_dir.is_dir():
            continue
        drive_name = drive_dir.name
        for file_path in drive_dir.rglob("*"):
            if file_path.is_file():
                rel_path = str(file_path.relative_to(drive_dir)).replace(os.sep, "/")
                yield drive_name, rel_path, file_path


def iter_index_mode_files(index_path: Path, edited_root: Path):
    """
    Yields tuples: (drive_id, rel_path, local_path) based on download_index.json.
    Expects local edited files at: edited/<DriveName>/<rel_path>
    """
    data = json.loads(index_path.read_text(encoding="utf-8"))
    for entry in data:
        drive_id = entry.get("drive_id")
        drive_name = entry.get("drive_name")
        rel_path = entry.get("rel_path")
        if not (drive_id and drive_name and rel_path):
            continue
        local_path = edited_root / drive_name / rel_path
        if local_path.is_file():
            yield drive_id, rel_path, local_path


# -----------------------------
# Main (env-driven)
# -----------------------------
def main():
    load_dotenv()

    # --- Required env/config ---
    TENANT_ID = os.getenv("TENANT_ID")
    CLIENT_ID = os.getenv("CLIENT_ID")
    CLIENT_SECRET = os.getenv("CLIENT_SECRET")
    SITE_URL = os.getenv("SITE_URL")

    # --- Optional env/config ---
    EDITED_ROOT = Path(os.getenv("EDITED_ROOT", "./edited"))
    INDEX_PATH = os.getenv("INDEX_PATH", None)  # if provided, index mode
    CONFLICT_BEHAVIOR = os.getenv("CONFLICT_BEHAVIOR", "replace").lower()  # replace | fail | rename
    VERBOSE = _bool_env(os.getenv("VERBOSE"), default=False)
    DRY_RUN = _bool_env(os.getenv("DRY_RUN"), default=False)

    if VERBOSE:
        print("[INFO] Using env-configured settings:")
        print(f"  SITE_URL          = {SITE_URL}")
        print(f"  EDITED_ROOT       = {EDITED_ROOT.resolve()}")
        print(f"  INDEX_PATH        = {INDEX_PATH or '(none)'}")
        print(f"  CONFLICT_BEHAVIOR = {CONFLICT_BEHAVIOR}")
        print(f"  VERBOSE           = {VERBOSE}")
        print(f"  DRY_RUN           = {DRY_RUN}")

    if not all([TENANT_ID, CLIENT_ID, CLIENT_SECRET, SITE_URL]):
        print("[ERROR] TENANT_ID, CLIENT_ID, CLIENT_SECRET, SITE_URL must be set in .env", file=sys.stderr)
        sys.exit(1)

    if not EDITED_ROOT.exists():
        print(f"[ERROR] Edited root does not exist: {EDITED_ROOT}", file=sys.stderr)
        sys.exit(1)

    # Auth
    try:
        access_token = get_token(TENANT_ID, CLIENT_ID, CLIENT_SECRET)
        if VERBOSE:
            print("[INFO] Acquired Graph access token.")
    except Exception as e:
        print(f"[ERROR] Failed to get token: {e}", file=sys.stderr)
        sys.exit(1)

    # Resolve site & drives
    try:
        site_id = site_id_from_url(SITE_URL, access_token)
        if VERBOSE:
            print(f"[INFO] Site ID: {site_id}")
    except Exception as e:
        print(f"[ERROR] Failed to resolve site ID: {e}", file=sys.stderr)
        sys.exit(1)

    use_index = bool(INDEX_PATH)
    drive_name_to_id = {}

    if not use_index:
        try:
            drive_name_to_id = get_site_drives(site_id, access_token)
            if VERBOSE:
                print("[INFO] Drives on site:")
                for n, i in drive_name_to_id.items():
                    print(f"  - {n} ({i})")
        except Exception as e:
            print(f"[ERROR] Failed to list drives: {e}", file=sys.stderr)
            sys.exit(1)

    # Build upload targets
    targets = []
    if use_index:
        idx_path = Path(INDEX_PATH)
        if not idx_path.exists():
            print(f"[ERROR] INDEX_PATH not found: {idx_path}", file=sys.stderr)
            sys.exit(1)
        for drive_id, rel_path, local_path in iter_index_mode_files(idx_path, EDITED_ROOT):
            targets.append((drive_id, rel_path, local_path))
    else:
        # Drive-name mode
        for drive_name, rel_path, local_path in iter_drive_mode_files(EDITED_ROOT):
            drive_id = drive_name_to_id.get(drive_name)
            if not drive_id:
                print(f"[WARN] Drive '{drive_name}' not found on site; skipping {local_path}", file=sys.stderr)
                continue
            targets.append((drive_id, rel_path, local_path))

    if VERBOSE:
        print(f"[INFO] Upload candidates: {len(targets)}")

    # Upload loop
    total = len(targets)
    uploaded = 0
    failed = 0
    skipped = 0

    for drive_id, rel_path, local_path in targets:
        if VERBOSE:
            print(f"[UPLOAD] -> drive={drive_id} path=/{rel_path} ({local_path})")
        if DRY_RUN:
            skipped += 1
            continue

        try:
            ok, msg = upload_file(access_token, drive_id, rel_path, local_path, conflict_behavior=CONFLICT_BEHAVIOR)
            if ok:
                uploaded += 1
                if VERBOSE:
                    print(f"  [OK] {local_path.name}")
            else:
                failed += 1
                print(f"  [FAIL] {local_path} -> {msg}", file=sys.stderr)
        except Exception as e:
            failed += 1
            print(f"  [ERROR] {local_path} -> {e}", file=sys.stderr)
    

    map_file_path = "./redirect_map.xlsx"

    
    try:
        rm = Path(map_file_path)
        if rm.exists():
            rm.unlink()
            print(f"Deleted folder: {map_file_path}")
    except Exception as e:
        print("Folder not found:", map_file_path)

    
    downloaded_folder_path = "./downloaded"

    if os.path.exists(downloaded_folder_path):
        shutil.rmtree(downloaded_folder_path)
        print(f"Deleted folder: {downloaded_folder_path}")
    else:
        print("Folder not found:", downloaded_folder_path)
        
    edited_folder_path = EDITED_ROOT.resolve()

    if os.path.exists(edited_folder_path):
        shutil.rmtree(edited_folder_path)
        print(f"Deleted folder: {edited_folder_path}")
    else:
        print("Folder not found:", edited_folder_path)



    # Summary
    print("\n=== SUMMARY ===")
    print(f"Total candidates: {total}")
    print(f"Uploaded:        {uploaded}")
    print(f"Failed:          {failed}")
    print(f"Skipped (dry):   {skipped}")


if __name__ == "__main__":
    main()