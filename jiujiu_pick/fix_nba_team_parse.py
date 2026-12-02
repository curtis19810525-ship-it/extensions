# -*- coding: utf-8 -*-
"""讓 NBA 未開賽的新版面能解析出場次。

玖九現在一場常只有一個隊名區塊，主隊寫成「76人(主)」，客隊在下一行。
舊解析只認 .teamRow 裡的 .team-name，對不到客隊就整場丟掉。
分組標題若不在舊的摺疊列，整張表也會被跳過。
"""

from __future__ import annotations

import sys
from datetime import datetime
from pathlib import Path

TARGET = Path("/opt/jiujiu-scraper/jiujiu_scraper.py")
MARKER = "nba-team-parse-2"

OLD_PARSE_TEAMS = """  function parseTeams(tr) {
    const rows = tr.querySelectorAll(
      ".centerTeamBlock .teamRow, .FirstCatNameBlock .teamRow, .teamRow"
    );
    let away = "";
    let home = "";
    for (const el of rows) {
      const nameEl = el.querySelector(
        ".team-name, [class*='team-name']"
      );
      let name = nameEl
        ? norm(nameEl.innerText)
        : teamFromTitle(el.getAttribute("title") || "");
      if (!name) continue;
      const title = el.getAttribute("title") || "";
      /* emphasized = 讓分方高亮，不是主隊；主隊只看 (主) */
      if (isHomeTeamRow(name, title)) {
        home = name.includes("(主)") ? name : name + "(主)";
      } else if (!away) {
        away = name;
      }
    }
    return { away, home };
  }
"""

NEW_PARSE_TEAMS = """  function parseTeams(tr) {
    /* nba-team-parse-2：隊名可能不在 .team-name，主客也可能分兩行。 */
    const rows = tr.querySelectorAll(
      ".centerTeamBlock .teamRow, .FirstCatNameBlock .teamRow, .teamRow," +
      " .team-name, [class*='team-name']"
    );
    const names = [];
    const pushName = (raw) => {
      const name = norm(raw);
      if (!name || name.length < 2 || name.length > 24) return;
      if (/\\d{2}-\\d{2}/.test(name) || /\\d{1,2}:\\d{2}/.test(name)) return;
      if (/^\\d/.test(name)) return;
      if (!/[\\u4e00-\\u9fff]/.test(name)) return;
      if (!names.includes(name)) names.push(name);
    };
    const absorb = (raw) => {
      String(raw || "").split(/\\n+/).forEach((line) => {
        const text = norm(line);
        if (!text) return;
        const homeFirst = text.match(/^(.+?\\(主\\))\\s+(.+)$/);
        if (homeFirst) {
          pushName(homeFirst[1]);
          pushName(homeFirst[2]);
          return;
        }
        const awayFirst = text.match(/^(.+?)\\s+(.+?\\(主\\))$/);
        if (awayFirst) {
          pushName(awayFirst[1]);
          pushName(awayFirst[2]);
          return;
        }
        pushName(text);
      });
    };
    const seen = new Set();
    for (const el of rows) {
      if (seen.has(el)) continue;
      seen.add(el);
      const self = el.matches && el.matches(".team-name, [class*='team-name']");
      const nameEl = self ? el : el.querySelector(".team-name, [class*='team-name']");
      const title = el.getAttribute("title") || "";
      absorb(nameEl ? nameEl.innerText : "");
      absorb(teamFromTitle(title));
      if (!nameEl) absorb(el.innerText || "");
    }
    if (!names.length) {
      const block = tr.querySelector(
        ".centerTeamBlock, .FirstCatNameBlock, [class*='TeamBlock']"
      );
      if (block) absorb(block.innerText || "");
    }
    let away = "";
    let home = "";
    for (const name of names) {
      if (isHomeTeamRow(name, "")) {
        home = name.includes("(主)") ? name : name + "(主)";
      } else if (!away) {
        away = name;
      }
    }
    return { away, home };
  }
"""

OLD_LEAGUE = """  function nbaLeagueTitle(table) {
    const c = table.closest(".GameCollapse");
    if (!c) return "";
    const titleEl = c.querySelector(
      ".collapseTitleBlock, .el-collapse-item__header"
    );
    let t = norm(titleEl ? titleEl.innerText : "");
    if (t.length > 24) t = t.slice(0, 24);
    return t;
  }
"""

NEW_LEAGUE = """  function nbaLeagueTitle(table) {
    /* nba-team-parse-2：新版面的 NBA美國職籃 不一定在摺疊標題。 */
    const c = table.closest(".GameCollapse");
    let t = "";
    if (c) {
      const titleEl = c.querySelector(
        ".collapseTitleBlock, .el-collapse-item__header"
      );
      t = norm(titleEl ? titleEl.innerText : "");
    }
    if (/NBA|美國職籃|美國職業籃球|美職籃/.test(t)) return t.slice(0, 24);
    const list = table.closest("#GameTableList") || document.querySelector("#GameTableList");
    const around = norm(list ? list.innerText : "").slice(0, 800);
    if (/NBA|美國職籃|美國職業籃球|美職籃/.test(around)) return "NBA美國職籃";
    return t.slice(0, 24);
  }
"""

OLD_ODDS = """        const fromText = groupsFromQuotes(quotesFromText(chunks.join(" ")), sideIdx);
        if (groupScore(fromText) > groupScore(hcGroups)) hcGroups = fromText;
        const g0 = hcGroups[0] || {};
"""

NEW_ODDS = """        const fromText = groupsFromQuotes(quotesFromText(chunks.join(" ")), sideIdx);
        if (groupScore(fromText) > groupScore(hcGroups)) hcGroups = fromText;
        if (!hcGroups.length) {
          const spreadText = norm(tr.innerText || "")
            .replace(/\\d{3}(?:\\.\\d+)?[+\\-]\\d{1,3}\\s+\\d+\\.\\d{2,3}/g, " ")
            .replace(/\\b\\d{3}(?:\\.\\d+)?\\s+\\d+\\.\\d{2,3}/g, " ")
            .replace(/[大小]\\s*\\d+\\.\\d{2,3}/g, " ");
          const fromRow = groupsFromQuotes(quotesFromText(spreadText), sideIdx);
          if (groupScore(fromRow) > 0) hcGroups = fromRow;
        }
        const g0 = hcGroups[0] || {};
"""


def main() -> None:
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else TARGET
    text = path.read_text(encoding="utf-8")
    if MARKER in text and OLD_PARSE_TEAMS not in text:
        print(f"已經套用過，略過 {path}")
        return
    missing = [
        name
        for name, old in (
            ("parseTeams", OLD_PARSE_TEAMS),
            ("nbaLeagueTitle", OLD_LEAGUE),
            ("讓分文字", OLD_ODDS),
        )
        if old not in text
    ]
    if missing:
        raise SystemExit("找不到原本的程式，無法套用：" + "、".join(missing))
    stamp = datetime.now().strftime("%Y%m%d%H%M%S")
    backup = path.with_name(f"{path.name}.bak-nba-parse-{stamp}")
    backup.write_text(text, encoding="utf-8")
    updated = text.replace(OLD_PARSE_TEAMS, NEW_PARSE_TEAMS, 1)
    updated = updated.replace(OLD_LEAGUE, NEW_LEAGUE, 1)
    updated = updated.replace(OLD_ODDS, NEW_ODDS, 1)
    path.write_text(updated, encoding="utf-8")
    print(f"已更新 {path}")
    print(f"備份 {backup}")


if __name__ == "__main__":
    main()
