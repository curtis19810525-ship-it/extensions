# -*- coding: utf-8 -*-
"""把賽事筆記的同一場判斷改成：同一天、同一組對戰只留一列。"""

from __future__ import annotations

import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

ROOT = Path("/opt/jiujiu-scraper")
TARGET = ROOT / "nba_pick.py"


def python_for(root: Path) -> str:
    venv = root / "venv" / "bin" / "python"
    if venv.exists():
        return str(venv)
    return sys.executable


def main() -> None:
    source = Path(__file__).resolve().parent / "nba_pick.py"
    if not TARGET.exists():
        raise SystemExit(f"找不到 {TARGET}")
    if not source.exists():
        raise SystemExit(f"找不到 {source}")
    stamp = datetime.now().strftime("%Y%m%d%H%M%S")
    backup = TARGET.with_name(f"nba_pick.py.bak-dedupe-{stamp}")
    shutil.copy2(TARGET, backup)
    shutil.copy2(source, TARGET)
    text = TARGET.read_text(encoding="utf-8")
    if "開賽時間改了仍算同一場" not in text or "版面恢復成合併前" not in text or "def restore_period_menus" not in text:
        shutil.copy2(backup, TARGET)
        raise SystemExit("覆蓋後沒有新的同一場規則或版面修復")
    py = python_for(ROOT)
    try:
        subprocess.check_call([py, "-m", "py_compile", str(TARGET)])
        subprocess.check_call([py, "-c", "import nba_pick; nba_pick.selftest()"], cwd=str(ROOT))
    except Exception:
        shutil.copy2(backup, TARGET)
        raise
    print(f"已更新同一場規則，備份 {backup.name}")


if __name__ == "__main__":
    main()
