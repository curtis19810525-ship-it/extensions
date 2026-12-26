# -*- coding: utf-8 -*-
"""下載玖九盤口變化，合併同一天的重複場次，再傳回去。"""

from __future__ import annotations

import os
import sys
from io import BytesIO
from pathlib import Path

ROOT = Path("/opt/jiujiu-scraper")
REMOTE = "NBA26-27/玖九盤口變化.xlsx"


def _python_candidates():
    found = []
    for path in (
        ROOT / "venv" / "bin" / "python",
        ROOT / "venv" / "bin" / "python3",
        ROOT / ".venv" / "bin" / "python",
        ROOT / ".venv" / "bin" / "python3",
    ):
        if path.exists():
            found.append(path)
    return found


def _reexec_venv() -> None:
    current = Path(sys.executable).resolve()
    for candidate in _python_candidates():
        if candidate.resolve() == current:
            return
        os.execv(str(candidate), [str(candidate), *sys.argv])
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        raise SystemExit(
            "這個 Python 沒有 openpyxl。請改用 /opt/jiujiu-scraper/venv/bin/python 再跑一次。"
        )


def _load_env(path: Path) -> None:
    try:
        from dotenv import load_dotenv
    except ImportError:
        load_dotenv = None
    if load_dotenv is not None:
        load_dotenv(path)
        return
    if not path.exists():
        return
    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip("'").strip('"')
        if key and key not in os.environ:
            os.environ[key] = value


def main() -> None:
    _reexec_venv()
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))
    from openpyxl import load_workbook
    from onedrive_client import (
        assert_cloud_file_not_open,
        download_bytes,
        get_access_token,
        upload_bytes_or_stop,
    )
    import nba_pick

    _load_env(ROOT / ".env")
    token = get_access_token()
    assert_cloud_file_not_open(REMOTE, token)
    raw = download_bytes(REMOTE, token)
    if not raw:
        raise SystemExit(f"OneDrive 找不到 {REMOTE}")
    wb = load_workbook(BytesIO(raw))
    if "賽事筆記" not in wb.sheetnames:
        raise SystemExit("找不到賽事筆記")
    if "時段觀察" not in wb.sheetnames:
        raise SystemExit("找不到時段觀察")
    merged_games = nba_pick.merge_period_games(wb["時段觀察"])
    nba_pick.order_period_sheet(wb["時段觀察"])
    nba_pick.repair_period_layout(wb["時段觀察"])
    removed = nba_pick.dedupe_note_archive(wb["賽事筆記"])
    nba_pick.order_note_archive(wb["賽事筆記"])
    nba_pick.repair_note_lines(wb["賽事筆記"])
    nba_pick.fit_note_archive(wb["賽事筆記"])
    out = BytesIO()
    wb.save(out)
    assert_cloud_file_not_open(REMOTE, token)
    upload_bytes_or_stop(REMOTE, token, out.getvalue())
    print(f"已寫回 {REMOTE}")
    print(f"時段觀察合併 {merged_games} 場")
    print(f"賽事筆記合併刪除 {removed} 列")


if __name__ == "__main__":
    main()
