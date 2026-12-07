"""Read Microsoft Forms response rows from a shared Excel workbook."""

import base64
from urllib.parse import quote, urlparse

import requests


GRAPH_ROOT = "https://graph.microsoft.com/v1.0"
WORKBOOK_SCOPES = ["Files.ReadWrite"]


def _graph_get(url, access_token, *, request_get=requests.get):
    response = request_get(
        url,
        headers={"Authorization": f"Bearer {access_token}"},
        timeout=30,
    )
    if not response.ok:
        detail = response.text[:1000]
        raise RuntimeError(f"Microsoft Graph returned {response.status_code}: {detail}")
    return response.json()


def encode_sharing_url(sharing_url):
    """Convert a OneDrive or SharePoint sharing URL into a Graph share ID."""
    sharing_url = sharing_url.strip()
    parsed = urlparse(sharing_url)
    if parsed.scheme != "https" or not parsed.netloc:
        raise ValueError("Enter a valid HTTPS Microsoft workbook sharing URL.")
    encoded = base64.urlsafe_b64encode(sharing_url.encode("utf-8")).decode("ascii")
    return "u!" + encoded.rstrip("=")


def read_worksheet_rows(sharing_url, access_token, worksheet_name="Sheet2", *, request_get=requests.get):
    """Read a worksheet's used range and return rows keyed by its header row."""
    share_id = quote(encode_sharing_url(sharing_url), safe="!")
    shared_item = _graph_get(
        f"{GRAPH_ROOT}/shares/{share_id}/driveItem",
        access_token,
        request_get=request_get,
    )
    drive_id = (shared_item.get("parentReference") or {}).get("driveId")
    item_id = shared_item.get("id")
    if not drive_id or not item_id:
        raise ValueError("Microsoft Graph could not identify the shared workbook's drive and file.")

    workbook_item = f"{GRAPH_ROOT}/drives/{quote(drive_id, safe='')}/items/{quote(item_id, safe='')}"
    worksheets = _graph_get(f"{workbook_item}/workbook/worksheets", access_token, request_get=request_get)
    worksheet = next(
        (item for item in worksheets.get("value", [])
         if str(item.get("name", "")).casefold() == worksheet_name.casefold()),
        None,
    )
    if worksheet is None:
        names = ", ".join(str(item.get("name", "")) for item in worksheets.get("value", []))
        raise ValueError(f"Worksheet '{worksheet_name}' was not found. Available sheets: {names or 'none'}.")

    used_range = _graph_get(
        f"{workbook_item}/workbook/worksheets/{quote(str(worksheet['id']), safe='')}/usedRange(valuesOnly=true)",
        access_token,
        request_get=request_get,
    )
    values = used_range.get("values", [])
    if not values:
        return []
    headers = [str(value or "").strip() for value in values[0]]
    return [
        {header: value for header, value in zip(headers, row) if header}
        for row in values[1:]
        if any(value not in (None, "") for value in row)
    ]