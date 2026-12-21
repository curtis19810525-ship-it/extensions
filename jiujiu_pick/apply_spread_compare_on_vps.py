# -*- coding: utf-8 -*-
"""讓每次 NBA 抓盤在上傳前自動更新盤口累積與盤口比對。"""

from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path

ROOT = Path("/opt/jiujiu-scraper")
MARKER = "spread_compare_hook"
ANCHOR = '        print("4/4 上傳 OneDrive（檔案開著則停止）...")'
HOOK = '''        try:
            import spread_compare
            spread_summary = spread_compare.update_wb(wb)
            print(
                f"     盤口比對 {spread_summary['games']} 場，"
                f"盤口累積 {spread_summary['archive']} 列"
            )
        except Exception as exc:
            print(f"     盤口比對未更新：{exc}")
        # spread_compare_hook
'''


def patch_fetch(text: str) -> str:
    if MARKER in text:
        return text
    if ANCHOR not in text:
        raise SystemExit("run_fetch_nba.py 找不到上傳前的位置，沒有改檔")
    if text.count(ANCHOR) != 1:
        raise SystemExit("run_fetch_nba.py 的上傳位置不只一處，沒有改檔")
    return text.replace(ANCHOR, HOOK + ANCHOR, 1)


def main() -> None:
    source = Path(__file__).resolve().parent / "spread_compare.py"
    if not source.exists():
        source = ROOT / "spread_compare.py"
    target = ROOT / "spread_compare.py"
    fetch = ROOT / "run_fetch_nba.py"
    if not fetch.exists():
        raise SystemExit(f"找不到 {fetch}")
    if source.resolve() != target.resolve():
        shutil.copy2(source, target)
    text = fetch.read_text(encoding="utf-8")
    updated = patch_fetch(text)
    if updated != text:
        stamp = datetime.now().strftime("%Y%m%d%H%M%S")
        backup = fetch.with_name(f"run_fetch_nba.py.bak-spread-{stamp}")
        shutil.copy2(fetch, backup)
        fetch.write_text(updated, encoding="utf-8")
        print(f"已接上自動更新，備份 {backup.name}")
    else:
        print("抓盤已經會自動更新盤口比對")
    compile(target.read_text(encoding="utf-8"), str(target), "exec")
    compile(fetch.read_text(encoding="utf-8"), str(fetch), "exec")
    print("下次抓盤就會一起更新盤口累積和盤口比對")


if __name__ == "__main__":
    main()
