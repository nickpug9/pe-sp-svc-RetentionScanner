
import os
import sys
import requests
import time
from dotenv import load_dotenv
from msal import ConfidentialClientApplication
import urllib.parse


# Optional: limit to a specific library or folder
LIBRARY_DRIVE_NAME = None  # set to "Documents" to only scan default library; None scans all drives
START_FOLDER = "/"         # e.g., "/Shared Documents/Collateral"
OUT_DIR = "downloaded"     # base folder for downloaded conte

load_dotenv()


tenant_id = os.getenv("TENANT_ID")
client_id = os.getenv("CLIENT_ID")
client_secret = os.getenv("CLIENT_SECRET")
site_url = os.getenv("SITE_URL")
graph = os.getenv("GRAPH")


# ------------------------------
# 1. Auth: Get Graph Token
# ------------------------------
def get_token() -> str:
    print("Authenticating with Microsoft Graph...")

    authority = f"https://login.microsoftonline.com/{tenant_id}"

    app = ConfidentialClientApplication(
        client_id,
        authority=authority,
        client_credential=client_secret
    )
    
    token = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    
    if "access_token" not in token:
        raise Exception(f"Failed to get token: {token}")
    
    return token["access_token"]

# ------------------------------
# 2. Convert SharePoint URL → Site ID
# ------------------------------
def convert_url_to_id(access_token: str) -> str:
    hostname = urllib.parse.urlparse(site_url).hostname
    site_path = site_url.split(".com")[-1]  # "/sites/<sitename>"

    site_lookup_url = f"https://graph.microsoft.com/v1.0/sites/{hostname}:{site_path}"

    res = requests.get(
        site_lookup_url,
        headers={"Authorization": f"Bearer {access_token}"}
    )
    
    if res.status_code != 200:
        raise Exception(f"Site lookup failed: {res.status_code} {res.text}")

    site_info = res.json()
    site_id = site_info["id"]
    print("Site ID:", site_id)

    return site_id

# ------------------------------
# 3. Get all drives (libraries)
# ------------------------------
def get_site_drives(site_id: str, access_token: str) -> list:
    url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"

    res = requests.get(
        url,
        headers={"Authorization": f"Bearer {access_token}"}
    )
    if res.status_code != 200:
        raise Exception(f"Drive listing failed: {res.status_code} {res.text}")

    drives = res.json()["value"]

    print("\nDocument Libraries Found:")
    for d in drives:
        print(f"- {d['name']} (id={d['id']})")

    return drives

# ------------------------------
# 4. List children of a folder (one level)
# ------------------------------
def list_items(drive_id: str, folder_id: str, access_token: str) -> list:
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{folder_id}/children"

    items = []
    while url:
        res = requests.get(
            url,
            headers={"Authorization": f"Bearer {access_token}"}
        )

        if res.status_code != 200:
            raise Exception(f"List items failed: {res.status_code} {res.text}")

        data = res.json()
        items.extend(data.get("value", []))

        url = data.get("@odata.nextLink")  # pagination

    return items

# ------------------------------
# 5. Recursive folder traversal
# -----------------------------
def walk_drive(drive_id: str, access_token: str) -> list:
    all_files = []

    def recurse(item_id: str ="root"):
        for item in list_items(drive_id, item_id, access_token):
            if "folder" in item:
                recurse(item["id"])
            else:
                all_files.append(item)

    recurse("root")
    return all_files


# ------------------------------
# 6. Download file
# ------------------------------
def download_file(drive_id: str, item: dict, drive_base_dir: str, access_token: str):
    name = item.get("name", "unnamed")
    parent = item.get("parentReference", {})
    path_from_parent = parent.get("path", "")

    # Derive the drive-relative path portion after 'root:'
    rel_dir = ""
    if path_from_parent:
        # Expected format: '/drives/{driveId}/root:/Shared Documents/Sub'
        if "/root:" in path_from_parent:
            rel_dir = path_from_parent.split("/root:", 1)[-1].lstrip("/")  # 'Shared Documents/Sub'
        else:
            # Fallback: not in expected format, skip to just file name
            rel_dir = ""

    #Final destination dir = OUT_DIR/<DriveName>/<rel_dir> (if any)
    dest_dir = os.path.join(drive_base_dir, sanitize_path(rel_dir)) if rel_dir else drive_base_dir
    os.makedirs(dest_dir, exist_ok=True)

    # Final file path
    dest_path = os.path.join(dest_dir, sanitize_filename(name))

    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item['id']}/content"

    res = requests.get(
        url,
        headers={"Authorization": f"Bearer {access_token}"}
    )

    if res.status_code != 200:
        print(f"Failed to download {name}: {res.status_code} {res.text}")
        return

    with open(dest_path, "wb") as f:
        f.write(res.content)

    print("Downloaded:", dest_path)

    
# ------------------------------
# Helpers: basic sanitization for filenames/paths
# ------------------------------
def sanitize_filename(name: str) -> str:
    # Remove characters generally invalid on Windows/SharePoint synced paths
    return "".join(c for c in name if c not in '<>:"\\|?*').strip().rstrip(".")


def sanitize_path(path_str: str) -> str:
    parts = [sanitize_filename(p) for p in path_str.split("/") if p not in ("", ".", "..")]
    return os.path.join(*parts) if parts else ""


def main():   
    # 1. Authenticate
    access_token = get_token()

    # 2. Convert site URL -> site ID
    site_id = convert_url_to_id(access_token)

    # 3. Get all document libraries (drives) on the site
    drives = get_site_drives(site_id, access_token)

    # Optional: Filter to a specific drive name
    if LIBRARY_DRIVE_NAME:
        drives = [d for d in drives if d.get("name") == LIBRARY_DRIVE_NAME]
        if not drives:
            raise SystemExit(f'No drive named "{LIBRARY_DRIVE_NAME}" found on this site.')

    # Process each drive
    for drive in drives:
        drive_id = drive["id"]
        drive_name = drive.get("name", "UnknownDrive")
        print(f"\n=== Step 4/5: Listing & walking drive: {drive_name} ===")
        
        #-------------------------
        # 5. Recursively list all files in the drive
        # ------------------------------
        all_files = walk_drive(drive_id, access_token)
        print(f"Found {len(all_files)} files in '{drive_name}'")

        # Prepare base dir for this drive
        drive_base_dir = os.path.join(OUT_DIR, sanitize_filename(drive_name))
        os.makedirs(drive_base_dir, exist_ok=True)
   
        # ------------------------------
        # 6. Download files, preserve structure
        # ------------------------------

        for item in all_files:
            download_file(drive_id, item, drive_base_dir, access_token)
        
        print("Done")
    

if __name__ == "__main__":
    main()
