# -*- coding: utf-8 -*-
"""把 NBA 時段觀察和賽事筆記裡對不上隊名的筆記移回原場，再上傳 OneDrive。"""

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


def _print_archive(ws):
    header_row, title_col = nba_pick._archive_layout(ws)
    if not header_row:
        return
    columns = []
    for col in range(1, (ws.max_column or 1) + 1):
        name = str(ws.cell(header_row, col).value or "").strip()
        if name in ("賽前想法", "比賽結果", "賽後想法"):
            columns.append((name, col))
    print("\n# 賽事筆記")
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        if "@" not in title:
            continue
        print("\n==", title)
        for name, col in columns:
            body = str(ws.cell(row, col).value or "").replace("\n", " ").strip()
            if body:
                print(name, body)


def main():
    token = get_access_token()
    raw = download_bytes(REMOTE, token)
    if not raw:
        raise SystemExit("OneDrive 沒有下載到檔案")
    Path("/tmp/nba-notes-backup.xlsx").write_bytes(raw)
    wb = load_workbook(BytesIO(raw))
    nba_pick.present_newest_first(wb)
    if "賽事筆記" in wb.sheetnames:
        nba_pick.fit_note_archive(wb["賽事筆記"])
    data = save_workbook(wb)
    if not isinstance(data, (bytes, bytearray)):
        raise SystemExit("存檔沒有得到 bytes")
    _upload(token, data)
    print("已上傳", REMOTE)
    print("備份 /tmp/nba-notes-backup.xlsx")
    if "時段觀察" in wb.sheetnames:
        _print_notes(wb["時段觀察"])
    if "賽事筆記" in wb.sheetnames:
        _print_archive(wb["賽事筆記"])


if __name__ == "__main__":
    main()
