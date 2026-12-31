"""NBA 場次篩選：30 隊白名單，且開賽時間仍在未來。"""

from __future__ import annotations

import re
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

from mlb_filter import parse_start_time

TZ = ZoneInfo("Asia/Taipei")

# 對應 C:\Users\curti\OneDrive\NBA26-27\玖九盤口變化.xlsx
NBA_REMOTE = "NBA26-27/玖九盤口變化.xlsx"
_BLOCKED_REMOTES = (
    "MLB26/玖九盤口變化.xlsx",
    "NBA26-27/NBA26-27爬蟲數據.xlsx",
)


def assert_nba_remote(remote: str) -> str:
    norm = remote.replace("\\", "/").strip().lstrip("/")
    if norm.endswith("NBA26-27爬蟲數據.xlsx") or norm.endswith("MLB26/玖九盤口變化.xlsx"):
        raise RuntimeError(f"禁止寫入 {norm}")
    for blocked in _BLOCKED_REMOTES:
        if norm == blocked:
            raise RuntimeError(f"禁止寫入 {norm}")
    if norm != NBA_REMOTE:
        raise RuntimeError(f"NBA 只寫入 {NBA_REMOTE}，目前是 {norm}")
    return norm

# 暱稱 → 隊代碼。同一隊的異名共用代碼，避免快艇/快船被當成兩隊。
_NBA_ALIASES: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("BOS", ("塞爾提克", "塞爾蒂克", "凱爾特人", "塞爾提")),
    ("BKN", ("籃網",)),
    ("NYK", ("尼克",)),
    ("PHI", ("76人", "七六人")),
    ("TOR", ("暴龍", "猛龍")),
    ("CHI", ("公牛",)),
    ("CLE", ("騎士",)),
    ("DET", ("活塞",)),
    ("IND", ("溜馬", "步行者")),
    ("MIL", ("公鹿",)),
    ("ATL", ("老鷹",)),
    ("CHA", ("黃蜂",)),
    ("MIA", ("熱火",)),
    ("ORL", ("魔術",)),
    ("WAS", ("巫師",)),
    ("GSW", ("勇士", "戰士")),
    ("LAC", ("快艇", "快船")),
    ("LAL", ("湖人",)),
    ("PHX", ("太陽",)),
    ("SAC", ("國王",)),
    ("DEN", ("金塊",)),
    ("MIN", ("灰狼", "木狼", "森林狼")),
    ("OKC", ("雷霆",)),
    ("POR", ("拓荒者", "開拓者")),
    ("UTA", ("爵士",)),
    ("DAL", ("獨行俠", "小牛")),
    ("HOU", ("火箭",)),
    ("MEM", ("灰熊",)),
    ("NOP", ("鵜鶘", "鵜鹕")),
    ("SAS", ("馬刺",)),
)

_ALIAS_TO_ID: dict[str, str] = {}
for _team_id, _aliases in _NBA_ALIASES:
    for _alias in _aliases:
        _ALIAS_TO_ID[_alias] = _team_id

_ALIASES_BY_LEN: tuple[str, ...] = tuple(
    sorted(_ALIAS_TO_ID, key=len, reverse=True)
)

NON_NBA_HINTS: tuple[str, ...] = (
    "WNBA",
    "女籃",
    "CBA",
    "中國職籃",
    "NCAA",
    "夏季聯賽",
    "Euroleague",
    "歐洲籃球",
    "B聯賽",
    "KBL",
    "澳洲籃球",
)


def resolve_nba_team(name: str) -> str | None:
    t = re.sub(r"\(主\)", "", str(name or ""))
    t = re.sub(r"\s+", "", t)
    if not t:
        return None
    for alias in _ALIASES_BY_LEN:
        if alias in t:
            return _ALIAS_TO_ID[alias]
    return None


_HAS_DATE = re.compile(r"\d{1,2}[-/]\d{1,2}|\d{4}")
_CLOCK = re.compile(r"(\d{1,2}):(\d{2})")
_MMDD = re.compile(r"(\d{2})-(\d{2})")
_FUTURE_TABS = {"早盤", "未開賽", "明日"}
# 玖九只寫月日。補上的年份若離現在超過半年，就是跨年被補錯年。
_YEAR_GAP = timedelta(days=180)


def assign_nba_kickoff(
    game: dict, *, tab: str, now: datetime | None = None
) -> dict:
    """早盤若只有幾點幾分、沒有日期，改成下一次開打，避免被當成今天已結束。

    「今日」不往後推，所以 2026-10-22 已開打的場次仍會被排除。
    """
    now = now or datetime.now(TZ)
    if now.tzinfo is None:
        now = now.replace(tzinfo=TZ)
    g = dict(game)
    start = str(g.get("開賽時間") or "").strip()
    if _HAS_DATE.search(start):
        return g
    clock = _CLOCK.search(start)
    if not clock:
        return g
    hour, minute = int(clock.group(1)), int(clock.group(2))
    blob = str(g.get("原始區塊") or "")
    dates = list(dict.fromkeys(_MMDD.findall(blob)))
    if len(dates) == 1:
        mm, dd = dates[0]
        g["開賽時間"] = f"{mm}-{dd} {hour:02d}:{minute:02d}"
        return g
    if tab not in _FUTURE_TABS:
        return g
    candidate = now.replace(hour=hour, minute=minute, second=0, microsecond=0)
    if candidate <= now:
        candidate = candidate + timedelta(days=1)
    g["開賽時間"] = candidate.strftime("%m-%d %H:%M")
    return g


def _shift_year(start: datetime, years: int) -> datetime:
    try:
        return start.replace(year=start.year + years)
    except ValueError:
        return start.replace(year=start.year + years, month=2, day=28)


def correct_nba_start(start: datetime, now: datetime) -> datetime:
    """把只含月日的開賽時間改回正確年份。

    parse_start_time 會用現在的年份補 `01-01 02:00`。
    12 月 31 日看到這串，會被補成當年 1 月 1 日，於是被當成已開打。
    1 月看到 `12-31`，則會被補成當年 12 月 31 日，已結束的場次又會被留下。
    只改 NBA 判斷，不改 mlb_filter.parse_start_time。
    """
    if start.tzinfo is None and now.tzinfo is not None:
        start = start.replace(tzinfo=now.tzinfo)
    elif now.tzinfo is None and start.tzinfo is not None:
        now = now.replace(tzinfo=start.tzinfo)
    if start <= now and now - start > _YEAR_GAP:
        return _shift_year(start, 1)
    if start > now and start - now > _YEAR_GAP:
        return _shift_year(start, -1)
    return start


def passes_nba_game(
    game: dict, now: datetime | None = None
) -> tuple[bool, str]:
    """通過：兩隊都是 NBA、不是同一隊、開賽時間晚於 now。"""
    now = now or datetime.now(TZ)
    if now.tzinfo is None:
        now = now.replace(tzinfo=TZ)
    away = str(game.get("客隊", "") or "")
    home = str(game.get("主隊", "") or "")
    blob = f"{away} {home} {game.get('原始區塊', '') or ''}"
    for hint in NON_NBA_HINTS:
        if hint in blob:
            return False, f"非NBA:{hint}"
    away_id = resolve_nba_team(away)
    home_id = resolve_nba_team(home)
    if not away_id or not home_id:
        return False, "非NBA"
    if away_id == home_id:
        return False, "同隊"
    start = parse_start_time(str(game.get("開賽時間", "") or ""), now.date())
    if start is None:
        return False, "缺開賽時間"
    start = correct_nba_start(start, now)
    if start <= now:
        return False, "已開打"
    return True, "OK"


def filter_upcoming_nba_games(
    games: list[dict], now: datetime | None = None
) -> list[dict]:
    return [g for g in games if passes_nba_game(g, now=now)[0]]
