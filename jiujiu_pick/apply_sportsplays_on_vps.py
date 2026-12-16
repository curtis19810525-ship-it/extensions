# -*- coding: utf-8 -*-
"""把 VPS 的支持度來源從玩運彩改成 SportsPlays。

只替換 playsport_flow.attach_playsport_spread。讓分和賠率的抓取不動。
"""

from __future__ import annotations

import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

ROOT = Path("/opt/jiujiu-scraper")
MARKER = "sportsplays_flow_installed"
REPLACEMENT = '''def attach_playsport_spread(
    games: list[dict],
    *,
    html_by_date: dict[str, str] | None = None,
    now: datetime | None = None,
) -> list[dict]:
    """支持度直接讀 SportsPlays 注單，不再向玩運彩要百分比和人數。"""
    # sportsplays_flow_installed
    del html_by_date, now
    import sportsplays_flow

    result = sportsplays_flow.attach_sportsplays_spread(games)
    global LAST_FLOW_NOTE
    LAST_FLOW_NOTE = sportsplays_flow.LAST_FLOW_NOTE
    return result
'''


def replace_attach(text: str) -> str:
    start = text.find("def attach_playsport_spread")
    if start < 0:
        raise SystemExit("找不到 attach_playsport_spread")
    if MARKER in text:
        return text
    next_def = text.find("\ndef ", start + 1)
    if next_def < 0:
        raise SystemExit("找不到 attach_playsport_spread 的結尾")
    return text[:start] + REPLACEMENT + "\n\n" + text[next_def + 1 :]


def main() -> None:
    notes = ROOT / "playsport_flow.py"
    module = ROOT / "sportsplays_flow.py"
    if not notes.exists():
        raise SystemExit(f"找不到 {notes}")
    if not module.exists():
        raise SystemExit(f"找不到 {module}，請先把 sportsplays_flow.py 放到 {ROOT}")
    text = notes.read_text(encoding="utf-8")
    updated = replace_attach(text)
    if updated != text:
        stamp = datetime.now().strftime("%Y%m%d%H%M%S")
        backup = notes.with_name(f"playsport_flow.py.bak-sportsplays-{stamp}")
        shutil.copy2(notes, backup)
        notes.write_text(updated, encoding="utf-8")
        print(f"已改為直接讀 SportsPlays，備份 {backup.name}")
    else:
        print("支持度已經改為 SportsPlays")
    py = ROOT / "venv" / "bin" / "python"
    if not py.exists():
        py = Path(sys.executable)
    subprocess.check_call([str(py), "-m", "py_compile", str(notes), str(module)])
    probe = (
        "import sportsplays_flow as s; "
        "html = s.fetch_consensus_html(); "
        "rows = s.parse_consensus_games(html); "
        "print('SportsPlays', len(rows), '場')"
    )
    subprocess.check_call([str(py), "-c", probe], cwd=str(ROOT))


if __name__ == "__main__":
    main()
