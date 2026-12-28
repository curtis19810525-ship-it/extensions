# -*- coding: utf-8 -*-
"""把誤寫進賽前想法的每日心得清掉，並把賽事筆記裡還在的賽前想法補回時段觀察。

檔案被 Excel 開著就停止，不上傳。
"""

from __future__ import annotations

import sys
from io import BytesIO
from pathlib import Path

ROOT = Path("/opt/jiujiu-scraper")
REMOTE = "NBA26-27/玖九盤口變化.xlsx"
LOCAL = Path("/tmp/玖九盤口變化-notes.xlsx")
BACKUP = Path("/tmp/玖九盤口變化-notes-before.xlsx")


def _print_notes(wb) -> None:
    period = wb["時段觀察"]
    print("=== 時段觀察有字的賽前想法 ===")
    title = ""
    for row in range(1, (period.max_row or 1) + 1):
        marker = str(period.cell(row, 1).value or "").strip()
        if "@" in marker:
            title = marker.replace("\n", " ")
        if marker == "賽前想法":
            body = str(period.cell(row, 2).value or "").replace("\n", " ").strip()
            if body:
                print(title, "=>", body)
    notes = wb["賽事筆記"]
    print("=== 賽事筆記有字的每日心得或賽前想法 ===")
    for row in range(2, (notes.max_row or 1) + 1):
        diary = notes.cell(row, 2).value
        thought = notes.cell(row, 3).value
        result = notes.cell(row, 5).value
        if diary or thought or result:
            print(row, str(notes.cell(row, 1).value or "").replace("\n", " "))
            print("  每日心得:", diary)
            print("  賽前想法:", thought)
            print("  比賽結果:", result)


def main() -> None:
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))
    from dotenv import load_dotenv
    from onedrive_client import (
        assert_cloud_file_not_open,
        download_bytes,
        get_access_token,
        upload_bytes_or_stop,
    )
    from openpyxl import load_workbook
    import nba_pick

    load_dotenv(ROOT / ".env")
    token = get_access_token()
    assert_cloud_file_not_open(REMOTE, token)
    raw = download_bytes(REMOTE, token)
    if not raw:
        raise SystemExit(f"OneDrive 找不到 {REMOTE}")
    BACKUP.write_bytes(raw)
    LOCAL.write_bytes(raw)
    wb = load_workbook(BytesIO(raw))
    print("修復前")
    _print_notes(wb)
    nba_pick.present_newest_first(wb)
    wb.save(LOCAL)
    print("修復後")
    _print_notes(load_workbook(LOCAL))
    assert_cloud_file_not_open(REMOTE, token)
    upload_bytes_or_stop(REMOTE, token, LOCAL.read_bytes())
    print(f"已寫回 {REMOTE}")
    print(f"修復前備份 {BACKUP}")


if __name__ == "__main__":
    main()
