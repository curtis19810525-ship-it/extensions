# -*- coding: utf-8 -*-
"""把玩運彩已經結束、表上比賽結果還是空的場次補上比分。已有比分的不覆蓋。"""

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

# 12-03 玩運彩完賽比分。讓分過沒過照當時球頭：金塊讓 8 輸 16 沒過，塞爾蒂克讓 12 只贏 6 沒過。
SHOWN = [
    ("金塊", "76人", "（客）金塊103/（主）76人119，（主）76人贏16分，讓分沒過"),
    ("黃蜂", "塞爾蒂克", "（客）黃蜂99/（主）塞爾蒂克105，（主）塞爾蒂克贏6分，讓分沒過"),
    ("尼克", "公鹿", "（客）尼克103/（主）公鹿114，（主）公鹿贏11分，讓分過盤"),
    ("魔術", "獨行俠", "（客）魔術104/（主）獨行俠96，（客）魔術贏8分，讓分沒過"),
]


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


def main():
    token = get_access_token()
    raw = download_bytes(REMOTE, token)
    if not raw:
        raise SystemExit("OneDrive 沒有下載到檔案")
    Path("/tmp/nba-notes-backup.xlsx").write_bytes(raw)
    wb = load_workbook(BytesIO(raw))
    ws = wb["時段觀察"]
    written = nba_pick.fill_empty_results(ws, SHOWN)
    if not written:
        print("沒有空白的比賽結果要補")
        return
    data = save_workbook(wb)
    if not isinstance(data, (bytes, bytearray)):
        raise SystemExit("存檔沒有得到 bytes")
    _upload(token, data)
    print("已上傳", REMOTE)
    print("備份 /tmp/nba-notes-backup.xlsx")
    for title, sentence in written:
        print(title)
        print(sentence)


if __name__ == "__main__":
    main()
