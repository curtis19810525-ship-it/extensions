# -*- coding: utf-8 -*-
"""NBA 支持度改讀 SportsPlays 注單頁。不再向玩運彩要百分比和人數。

寫進既有欄位：國際盤讓分_客百分比、客人數、主百分比、主人數。
B 欄是主隊、C 欄是客隊，沿用原本的「71% 1127人」組法。
兩邊人數合計少於 30 就不寫，避免剛開盤的 100% 對 0%。
"""

from __future__ import annotations

import re
import urllib.request
from datetime import datetime, timedelta, timezone

SOURCE_URL = "https://www.sportsplays.com/nba/consensus-picks"
MIN_TICKETS = 30
LAST_FLOW_NOTE = ""
TZ = timezone(timedelta(hours=8))

FLOW_KEYS = (
    "國際盤讓分_客人數",
    "國際盤讓分_客百分比",
    "國際盤讓分_主人數",
    "國際盤讓分_主百分比",
)

# SportsPlays 隊名 → 玖九場次裡會出現的簡稱
TEAM_NICKS = {
    "Atlanta Hawks": ("老鷹",),
    "Boston Celtics": ("塞爾提克", "塞爾蒂克", "凱爾特人"),
    "Brooklyn Nets": ("籃網",),
    "Charlotte Hornets": ("黃蜂",),
    "Chicago Bulls": ("公牛",),
    "Cleveland Cavaliers": ("騎士",),
    "Dallas Mavericks": ("獨行俠",),
    "Denver Nuggets": ("金塊",),
    "Detroit Pistons": ("活塞",),
    "Golden State Warriors": ("勇士",),
    "Houston Rockets": ("火箭",),
    "Indiana Pacers": ("溜馬",),
    "Los Angeles Clippers": ("快艇",),
    "Los Angeles Lakers": ("湖人",),
    "Memphis Grizzlies": ("灰熊",),
    "Miami Heat": ("熱火",),
    "Milwaukee Bucks": ("公鹿",),
    "Minnesota Timberwolves": ("灰狼", "木狼"),
    "New Orleans Pelicans": ("鵜鶘", "鵜鶘隊"),
    "New York Knicks": ("尼克",),
    "Oklahoma City Thunder": ("雷霆",),
    "Orlando Magic": ("魔術",),
    "Philadelphia 76ers": ("76人", "七六人"),
    "Phoenix Suns": ("太陽",),
    "Portland Trail Blazers": ("拓荒者",),
    "Sacramento Kings": ("國王",),
    "San Antonio Spurs": ("馬刺",),
    "Toronto Raptors": ("暴龍",),
    "Utah Jazz": ("爵士",),
    "Washington Wizards": ("巫師",),
}


def fetch_consensus_html(timeout: int = 25) -> str:
    request = urllib.request.Request(
        SOURCE_URL,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            "Accept": "text/html",
            "Accept-Language": "en-US,en;q=0.9",
        },
    )
    with urllib.request.urlopen(request, timeout=timeout) as response:
        text = response.read().decode("utf-8", "replace")
    if 'title="Picks"' not in text or "csgm" not in text:
        raise RuntimeError(f"SportsPlays 沒有注單表（{len(text)} 字）")
    return text


def _side(fragment: str) -> tuple[str, str]:
    percent_match = re.search(r"(\d{1,3})\s*%", fragment or "")
    count_match = re.search(r"<small>\s*([\d,]+)\s*</small>", fragment or "")
    percent = f"{percent_match.group(1)}%" if percent_match else ""
    if count_match:
        count = count_match.group(1).replace(",", "")
    elif percent == "0%":
        count = "0"
    else:
        count = ""
    return percent, count


def _spread_picks(card: str) -> tuple[tuple[str, str], tuple[str, str]]:
    if "csk-spread" not in card:
        return ("", ""), ("", "")
    spread = card.split("csk-spread", 1)[1].split("csk-total", 1)[0]
    picked = spread.split('title="Picks"', 1)
    block = picked[1] if len(picked) > 1 else ""
    block = block.split("</div>", 1)[0]
    away = re.search(r'<i class="a\b[^>]*>(.*?)</i>', block, re.S)
    home = re.search(r'<i class="h\b[^>]*>(.*?)</i>', block, re.S)
    return _side(away.group(1) if away else ""), _side(home.group(1) if home else "")


def parse_consensus_games(html: str) -> list[dict]:
    """每場讓分的注單百分比和人數。客隊在前，主隊在後。"""
    games = []
    for card in html.split('<details class="csgm')[1:]:
        teams = re.findall(r'class="cstm" title="([^"]+)"', card)
        if len(teams) < 2:
            continue
        stamp = re.search(r'datetime="([^"]+)"', card)
        when = None
        if stamp:
            when = datetime.fromisoformat(stamp.group(1).replace("Z", "+00:00")).astimezone(TZ)
        away_pct, away_count = _spread_picks(card)[0]
        home_pct, home_count = _spread_picks(card)[1]
        games.append(
            {
                "客隊": teams[0],
                "主隊": teams[1],
                "時間": when,
                "國際盤讓分_客百分比": away_pct,
                "國際盤讓分_客人數": away_count,
                "國際盤讓分_主百分比": home_pct,
                "國際盤讓分_主人數": home_count,
            }
        )
    return games


def _nicks(english: str) -> tuple[str, ...]:
    return TEAM_NICKS.get(english, ())


def _same_side(sheet_name: str, english: str) -> bool:
    text = re.sub(r"\s+", "", str(sheet_name or ""))
    return any(nick and nick in text for nick in _nicks(english))


def _sheet_day(start: str) -> tuple[int, int] | None:
    text = str(start or "")
    full = re.search(r"20\d{2}-(\d{1,2})-(\d{1,2})", text)
    if full:
        return int(full.group(1)), int(full.group(2))
    short = re.search(r"(?<!\d)(\d{1,2})-(\d{1,2})(?!\d)", text)
    if short:
        return int(short.group(1)), int(short.group(2))
    return None


def _ticket_total(row: dict) -> int:
    total = 0
    for key in ("國際盤讓分_客人數", "國際盤讓分_主人數"):
        try:
            total += int(row.get(key) or 0)
        except ValueError:
            continue
    return total


def _usable(row: dict) -> bool:
    if not row.get("國際盤讓分_客百分比") or not row.get("國際盤讓分_主百分比"):
        return False
    return _ticket_total(row) >= MIN_TICKETS


def attach_sportsplays_spread(
    games: list[dict],
    *,
    html: str | None = None,
    now: datetime | None = None,
) -> list[dict]:
    """把 SportsPlays 讓分注單寫進既有場次。失敗或人數不足就留白。"""
    global LAST_FLOW_NOTE
    del now
    if not isinstance(games, list):
        return games
    for game in games:
        if isinstance(game, dict):
            for key in FLOW_KEYS:
                game.setdefault(key, "")
    notes: list[str] = []
    try:
        page = html if html is not None else fetch_consensus_html()
        rows = parse_consensus_games(page)
    except Exception as exc:
        LAST_FLOW_NOTE = f"SportsPlays {exc}"[:160]
        print(f"     {LAST_FLOW_NOTE}")
        return games
    filled = 0
    skipped = 0
    for game in games:
        if not isinstance(game, dict):
            continue
        day = _sheet_day(str(game.get("開賽時間") or ""))
        matched = []
        for row in rows:
            if not _same_side(str(game.get("客隊") or ""), row["客隊"]):
                continue
            if not _same_side(str(game.get("主隊") or ""), row["主隊"]):
                continue
            when = row.get("時間")
            if day and isinstance(when, datetime) and (when.month, when.day) != day:
                continue
            matched.append(row)
        if len(matched) != 1:
            continue
        row = matched[0]
        if not _usable(row):
            skipped += 1
            continue
        for key in FLOW_KEYS:
            game[key] = row.get(key, "")
        filled += 1
    notes.append(f"SportsPlays 注單 {len(rows)} 場，寫入 {filled} 場")
    if skipped:
        notes.append(f"{skipped} 場人數少於 {MIN_TICKETS}，留白")
    LAST_FLOW_NOTE = "；".join(notes)[:160]
    print(f"     {LAST_FLOW_NOTE}")
    return games
