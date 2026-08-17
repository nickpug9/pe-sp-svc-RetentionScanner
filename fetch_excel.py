# fetch_excel.py
import base64
from pathlib import Path
import requests


def _is_html(resp):
    return "text/html" in (resp.headers.get("Content-Type") or "").lower()


def _is_xlsx_bytes(b):
    return len(b) >= 4 and b[0:2] == b"PK"


def _share_id_from_url(url: str) -> str:
    """Convert a share link into a Graph shareId"""
    encoded = base64.urlsafe_b64encode(url.encode("utf-8")).decode("ascii").rstrip("=")
    return f"u!{encoded}"


def fetch_excel_from_sharepoint(
        sharepoint_url: str,
        output_path: Path = Path("./redirect_map.xlsx"),
        access_token: str | None = None
) -> Path:

    if not access_token:
        raise RuntimeError(
            "fetch_excel_from_sharepoint() requires access_token for authenticated SharePoint downloads. "
            "Pass in the same token you use for site crawling."
        )

    output_path = output_path.resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # 1) Try Microsoft Graph "shares" API
    share_id = _share_id_from_url(sharepoint_url)
    graph_url = f"https://graph.microsoft.com/v1.0/shares/{share_id}/driveItem/content"

    headers = {
        "Authorization": f"Bearer {access_token}"
    }

    print(f"Fetching Excel via Graph:\n  {graph_url}")

    resp = requests.get(graph_url, headers=headers)

    if resp.status_code == 200 and not _is_html(resp) and _is_xlsx_bytes(resp.content):
        output_path.write_bytes(resp.content)
        print(f"Saved Excel to: {output_path}")
        return output_path

    raise RuntimeError(
        f"Failed to download Excel via Graph.\n"
        f"Status: {resp.status_code}\n"
        f"Response: {resp.text[:500]}"
    )