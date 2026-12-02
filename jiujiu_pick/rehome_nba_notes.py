# -*- coding: utf-8 -*-
"""把 NBA 時段觀察裡對不上隊名的筆記移回原場，再上傳 OneDrive。"""

import inspect
import sys
from io import BytesIO
from pathlib import Path

ROOT = Path("/opt/jiujiu-scraper")
sys.path.insert(0, str(ROOT))

from dotenv import load_dotenv
from openpyxl import load_workbook

load_dotenv(ROOT / ".env")

from excel_store import save_workbook
from onedrive_client import download_bytes, get_access_token, upload_bytes
import nba_pick

REMOTE = "NBA26-27/玖九盤口變化.xlsx"


def _upload(token, data):
    params = list(inspect.signature(upload_bytes).parameters)
    kwargs = {}
    for name in params:
        low = name.lower()
        if "token" in low or low in {"tok", "auth"}:
            kwargs[name] = token
        elif any(word in low for word in ("remote", "path", "url", "name", "dest", "key")):
            kwargs[name] = REMOTE
        elif any(word in low for word in ("data", "content", "body", "raw", "blob", "file", "payload", "buf")):
            kwargs[name] = data
    if len(kwargs) != len(params):
        raise SystemExit("無法對上 upload_bytes 參數: " + ", ".join(params))
    upload_bytes(**kwargs)


def _print_notes(ws):
    title = ""
    for row in range(1, (ws.max_row or 1) + 1):
        marker = str(ws.cell(row, 1).value or "").strip()
        body = " ".join(
            str(ws.cell(row, col).value or "").replace("\n", " ")
            for col in range(2, 6)
        ).strip()
        if "@" in marker and len(marker) > 8:
            title = marker
            print("\n==", title)
        elif marker in ("賽前想法", "比賽結果", "賽後想法") and body:
            print(marker, body)


def main():
    token = get_access_token()
    raw = download_bytes(REMOTE, token)
    if not raw:
        raise SystemExit("OneDrive 沒有下載到檔案")
    Path("/tmp/nba-notes-backup.xlsx").write_bytes(raw)
    wb = load_workbook(BytesIO(raw))
    ws = wb["時段觀察"]
    nba_pick.order_period_sheet(ws)
    data = save_workbook(wb)
    if not isinstance(data, (bytes, bytearray)):
        raise SystemExit("存檔沒有得到 bytes")
    _upload(token, data)
    print("已上傳", REMOTE)
    print("備份 /tmp/nba-notes-backup.xlsx")
    _print_notes(ws)


if __name__ == "__main__":
    main()
