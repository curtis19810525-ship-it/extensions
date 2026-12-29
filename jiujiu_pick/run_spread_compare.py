# -*- coding: utf-8 -*-
"""從 OneDrive 下載玖九盤口變化，寫入盤口累積與盤口比對，再傳回去。

檔案被 Excel 開著就停止，不上傳。
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path("/opt/jiujiu-scraper")
REMOTE = "NBA26-27/玖九盤口變化.xlsx"
LOCAL = Path("/tmp/玖九盤口變化-spread.xlsx")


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
    import spread_compare

    load_dotenv(ROOT / ".env")
    token = get_access_token()
    assert_cloud_file_not_open(REMOTE, token)
    raw = download_bytes(REMOTE, token)
    if not raw:
        raise SystemExit(f"OneDrive 找不到 {REMOTE}")
    LOCAL.write_bytes(raw)
    summary = spread_compare.update_workbook(str(LOCAL))
    assert_cloud_file_not_open(REMOTE, token)
    upload_bytes_or_stop(REMOTE, token, LOCAL.read_bytes())
    print(f"已寫回 {REMOTE}")
    print(f"盤口比對 {summary['games']} 場，盤口累積 {summary['archive']} 列")
    if summary.get("chart_col"):
        print(f"圖表從第 {summary['chart_col']} 欄開始")


if __name__ == "__main__":
    main()
