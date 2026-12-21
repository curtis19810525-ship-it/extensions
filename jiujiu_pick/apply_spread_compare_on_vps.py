# -*- coding: utf-8 -*-
"""把盤口累積、盤口比對放到 VPS。抓盤存檔後再跑這支，就會更新兩個分頁。"""

from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path("/opt/jiujiu-scraper")
RUNNER = '''# -*- coding: utf-8 -*-
"""抓盤之後更新盤口累積與盤口比對。"""
import sys
from pathlib import Path

import spread_compare

path = sys.argv[1] if len(sys.argv) > 1 else ""
if not path:
    for candidate in (
        Path("/opt/jiujiu-scraper/玖九盤口變化.xlsx"),
        Path("/opt/jiujiu-scraper/data/玖九盤口變化.xlsx"),
    ):
        if candidate.exists():
            path = str(candidate)
            break
if not path:
    raise SystemExit("找不到玖九盤口變化.xlsx")
summary = spread_compare.update_workbook(path)
print(f"盤口比對 {summary['games']} 場，盤口累積 {summary['archive']} 列")
'''


def main() -> None:
    source = Path(__file__).with_name("spread_compare.py")
    if not source.exists():
        raise SystemExit(f"找不到 {source}")
    if not ROOT.exists():
        raise SystemExit(f"找不到 {ROOT}")
    target = ROOT / "spread_compare.py"
    runner = ROOT / "run_spread_compare.py"
    shutil.copy2(source, target)
    runner.write_text(RUNNER, encoding="utf-8")
    py = ROOT / "venv" / "bin" / "python"
    if not py.exists():
        py = Path(sys.executable)
    subprocess.check_call([str(py), "-m", "py_compile", str(target), str(runner)])
    print(f"已放上 {target}")
    print(f"抓盤存檔後執行：{py} {runner}")


if __name__ == "__main__":
    main()
