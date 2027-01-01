# -*- coding: utf-8 -*-
"""盤口累積與盤口比對。

每次抓盤後讀「時段觀察」裡出現過的讓分 A、B、C 和獨贏，寫進「盤口累積」。
同一場、同一組盤口只留一列。比賽結束後補上比分，並依過、倒、走與成數結算。
「盤口比對」只放時段觀察目前的場次，用累積表查出 B、C、獨贏的歷史結果。
"""

from __future__ import annotations

import math
import os
import re
import statistics
import sys
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.views import Selection

SHEET_PERIOD = "時段觀察"
SHEET_NOTES = "賽事筆記"
SHEET_ARCHIVE = "盤口累積"
SHEET_COMPARE = "盤口比對"
SHEET_SNAPSHOT = "NBA快照"
PERIOD_COMPARE_HEADER = "盤口比對"
PERIOD_FAVORITE_HEADER = "讓分方"
PERIOD_DOG_HEADER = "受讓方"
PERIOD_SPLIT_HEADERS = (
    "B讓分方",
    "B受讓方",
    "C讓分方",
    "C受讓方",
    "獨贏讓分方",
    "獨贏受讓方",
)
PERIOD_COMPARE_HEADERS = (
    PERIOD_COMPARE_HEADER,
    PERIOD_FAVORITE_HEADER,
    PERIOD_DOG_HEADER,
) + PERIOD_SPLIT_HEADERS
PERIOD_COMPARE_WIDTH = 48
PERIOD_COMPARE_HEIGHT = 96
PERIOD_COMPARE_FONT_SIZE = 16
PERIOD_BOOK_WIDTH = 38
PERIOD_BOOK_HEIGHT = 84
PERIOD_CHART_GAP = 6
COVER_RANGE_MIN_DECIDED = 3

ARCHIVE_HEADERS = (
    "開賽",
    "客隊",
    "主隊",
    "讓分方",
    "第一次出現",
    "最後出現",
    "讓分A",
    "讓分B",
    "讓分C",
    "A受讓",
    "B受讓",
    "C受讓",
    "受讓方獨贏",
    "獨贏客",
    "獨贏主",
    "客分",
    "主分",
    "A結算",
    "B結算",
    "C結算",
    "獨贏",
)
RECEIVE_FIELDS = ("A受讓", "B受讓", "C受讓", "受讓方獨贏")
COMPARE_HEADERS = (
    "開賽",
    "客隊",
    "主隊",
    "讓分方",
    "讓分A",
    "讓分B",
    "B比對",
    "讓分C",
    "C比對",
    "獨贏客",
    "獨贏主",
    "獨贏比對",
)

QUOTE_RE = re.compile(
    r"[(\uff08]\s*([+-]?\d+(?:\.\d+)?)\s*([+-](?:25|50|75))?\s*[)\uff09]\s*(\d+(?:\.\d+)?)?"
)
TITLE_RE = re.compile(
    r"(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{2})"
)
STAMP_RE = re.compile(
    r"(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{2})"
)
STOP_LABELS = {
    "賽前預測",
    "賽前想法",
    "比賽結果",
    "賽後想法",
    "AI推薦",
    "我的推薦",
    "預測結果",
}

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Microsoft JhengHei", bold=True, color="FFFFFF", size=11)
BODY_FONT = Font(name="Microsoft JhengHei", size=11)
COMPARE_FONT = Font(name="Microsoft JhengHei", size=PERIOD_COMPARE_FONT_SIZE)
COMPARE_HEADER_FONT = Font(name="Microsoft JhengHei", bold=True, size=PERIOD_COMPARE_FONT_SIZE)
THIN = Border(
    left=Side(style="thin", color="B0B0B0"),
    right=Side(style="thin", color="B0B0B0"),
    top=Side(style="thin", color="B0B0B0"),
    bottom=Side(style="thin", color="B0B0B0"),
)
SLOT_BOTTOM = Side(style="medium", color="1F4E3D")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%m-%d %H:%M")
    return str(value).strip()


def quote_first_line(value) -> str:
    """三行盤口只把第一行當成原本賠率。歷史判讀與抓取後的累積都只讀這一行。"""
    if value is None or value == "":
        return ""
    if isinstance(value, bool):
        return str(value).strip()
    if isinstance(value, (int, float)):
        return show_odds(value) or str(value).strip()
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    return text.split("\n", 1)[0].strip()


def normalize_quote(value) -> str:
    text = quote_first_line(value)
    text = text.replace("（", "(").replace("）", ")").replace(" ", "")
    return text


def parse_quote(value):
    """(4-75)0.95 → 球頭 4、成數 -75、水位 0.95。括號裡的加減是剛好打平時的輸贏，不是再加減分數。"""
    text = normalize_quote(value)
    if not text:
        return None
    matched = QUOTE_RE.search(text)
    if not matched:
        return None
    points = float(matched.group(1))
    suffix = matched.group(2) or ""
    odds = float(matched.group(3)) if matched.group(3) else None
    return {
        "raw": text,
        "points": abs(points),
        "suffix": suffix,
        "odds": odds,
        "spread_key": f"({_fmt_points(abs(points))}{suffix})",
    }


def _fmt_points(points: float) -> str:
    if abs(points - round(points)) < 1e-9:
        return str(int(round(points)))
    return f"{points:.2f}".rstrip("0").rstrip(".")


def parse_odds(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    text = normalize_quote(value)
    matched = re.search(r"(\d+(?:\.\d+)?)\s*$", text)
    if not matched:
        return None
    return float(matched.group(1))


def odds_key(value) -> str:
    number = parse_odds(value)
    if number is None:
        return ""
    return f"{number:.3f}".rstrip("0").rstrip(".")


def reverse_suffix(suffix: str) -> str:
    if suffix.startswith("+"):
        return "-" + suffix[1:]
    if suffix.startswith("-"):
        return "+" + suffix[1:]
    return ""


def reverse_spread_key(value) -> str:
    """讓分 (7+75) 的受讓盤是 (+7-75)。分數與成數都要反過來。"""
    parsed = parse_quote(value)
    if not parsed:
        text = normalize_quote(value)
        if text and not text.startswith("("):
            parsed = parse_quote(f"({text})")
    if not parsed:
        return ""
    return f"(+{_fmt_points(parsed['points'])}{reverse_suffix(parsed['suffix'])})"


def dog_quote(favorite_quote, dog_odds) -> str:
    key = reverse_spread_key(favorite_quote)
    if not key:
        return ""
    odds = odds_key(dog_odds)
    return f"{key}{odds}" if odds else key


def dog_spread_key(value) -> str:
    parsed = parse_quote(value)
    if parsed:
        return parsed["spread_key"]
    return reverse_spread_key(value)


def settle_spread(quote, favorite_margin) -> str:
    """讓分方淨勝 favorite_margin 分時，這個讓分是過、倒、走，或剛好打平的成數。"""
    parsed = parse_quote(quote) if not isinstance(quote, dict) else quote
    if not parsed or favorite_margin is None:
        return ""
    margin = float(favorite_margin)
    points = float(parsed["points"])
    suffix = parsed["suffix"]
    # 盤口寫在讓分方那一欄。贏超過球頭全贏，贏得比較少全輸。
    # 剛好贏到球頭時，+25 是過25%，-25 是倒25%；+50、-50、+75、-75 同樣處理。
    if margin > points + 1e-9:
        return "過"
    if margin < points - 1e-9:
        return "倒"
    if suffix.startswith("+"):
        return f"過{suffix[1:]}%"
    if suffix.startswith("-"):
        return f"倒{suffix[1:]}%"
    if abs(points - round(points)) < 1e-9:
        return "走"
    return "倒"


def is_cover(result) -> bool:
    text = _text(result)
    return text == "過" or text.startswith("過")


def is_miss(result) -> bool:
    text = _text(result)
    return text == "倒" or text.startswith("倒")


def favorite_margin(away_score, home_score, favorite_side: str):
    if away_score is None or home_score is None or favorite_side not in ("客", "主"):
        return None
    if favorite_side == "客":
        return int(away_score) - int(home_score)
    return int(home_score) - int(away_score)


def moneyline_result(away_score, home_score, favorite_side: str) -> str:
    margin = favorite_margin(away_score, home_score, favorite_side)
    if margin is None or margin == 0:
        return ""
    return "贏" if margin > 0 else "輸"


def breakeven(odds) -> float | None:
    number = parse_odds(odds)
    if number is None or number <= 0:
        return None
    return 1.0 / (1.0 + number)


def format_spread_compare(covers: int, misses: int, odds) -> str:
    decided = covers + misses
    if decided <= 0:
        return "尚無紀錄"
    rate = covers / decided
    percent = int(round(rate * 100))
    line = breakeven(odds)
    if line is None:
        verdict = ""
    elif rate > line + 1e-9:
        verdict = "，推薦"
    elif rate < line - 1e-9:
        verdict = "，不推薦"
    else:
        verdict = "，打平"
    return f"{covers}過/{misses}倒，{percent}%{verdict}"


def format_moneyline_compare(a_covers, a_misses, wins, losses) -> str:
    if a_covers + a_misses + wins + losses <= 0:
        return "尚無紀錄"
    return f"A {a_covers}過/{a_misses}倒，獨贏 {wins}贏/{losses}輸"


def format_period_compare(result: dict) -> str:
    """時段觀察右側那一欄：每一列用自己的盤，三行分別寫 B、C、獨贏。"""
    return (
        f"B {result.get('B比對') or '尚無紀錄'}\n"
        f"C {result.get('C比對') or '尚無紀錄'}\n"
        f"獨贏 {result.get('獨贏比對') or '尚無紀錄'}"
    )


def _named_verdict(text: str, team: str, moneyline=False) -> str:
    if not text or text == "尚無紀錄" or not team:
        return text or "尚無紀錄"
    for word in ("不推薦", "推薦", "打平"):
        suffix = "，" + word
        if text.endswith(suffix):
            label = f"{word}{team}獨贏" if moneyline else f"{word}{team}"
            return text[: -len(suffix)] + "，" + label
    return text


def format_period_side(result: dict, team: str, ml_odds=None) -> str:
    """舊的三行比對。時段觀察改寫過盤區間後，測試仍用這個核對歷史紀錄。"""
    moneyline = result.get("獨贏比對") or "尚無紀錄"
    wins = result.get("獨贏勝")
    losses = result.get("獨贏敗")
    if moneyline != "尚無紀錄" and wins is not None and losses is not None:
        decided = int(wins) + int(losses)
        line = breakeven(ml_odds)
        if decided > 0 and line is not None:
            rate = int(wins) / decided
            if rate > line + 1e-9:
                verdict = "推薦"
            elif rate < line - 1e-9:
                verdict = "不推薦"
            else:
                verdict = "打平"
            moneyline = f"{moneyline}，{verdict}"
    return format_period_compare(
        {
            "B比對": _named_verdict(result.get("B比對") or "尚無紀錄", team),
            "C比對": _named_verdict(result.get("C比對") or "尚無紀錄", team),
            "獨贏比對": _named_verdict(moneyline, team, moneyline=True),
        }
    )


def show_odds(value) -> str:
    number = parse_odds(value)
    if number is None:
        return ""
    text = f"{number:.3f}".rstrip("0").rstrip(".")
    if "." not in text:
        return text + ".00" if number >= 1 or number == 0 else text
    whole, frac = text.split(".", 1)
    if len(frac) < 2:
        frac = frac + "0"
    return f"{whole}.{frac}"


def _spread_label(value) -> str:
    parsed = parse_quote(value)
    if not parsed:
        return ""
    return f"{_fmt_points(parsed['points'])}{parsed['suffix']}"


def _flow_label(value) -> str:
    text = _text(value)
    if "%" in text and "人" in text:
        return f"金流{text}"
    return "金流尚無"


def _side_flow(game, quote, dog=False) -> str:
    favorite_home = game.get("讓分方") == "主"
    home_flow = quote.get("主金流")
    away_flow = quote.get("客金流")
    if dog:
        return _flow_label(away_flow if favorite_home else home_flow)
    return _flow_label(home_flow if favorite_home else away_flow)


def _usable_archive_row(item) -> bool:
    if _text(item.get("客隊")) == "主A" or _text(item.get("主隊")) == "主A":
        return False
    if item.get("客分") in ("", None) or item.get("主分") in ("", None):
        return False
    return _text(item.get("讓分方")) in ("主", "客")


def _same_spread(left, right) -> bool:
    left_key = parse_quote(left)
    right_key = parse_quote(right)
    return bool(left_key and right_key and left_key["spread_key"] == right_key["spread_key"])


def _range_rows(archive, game, predicate) -> list:
    current = game_key(game["開賽"], game["客隊"], game["主隊"])
    rows = []
    for item in archive:
        if not _usable_archive_row(item):
            continue
        if game_key(_text(item.get("開賽")), _text(item.get("客隊")), _text(item.get("主隊"))) == current:
            continue
        if predicate(item):
            rows.append(item)
    return rows


def cover_odds_groups(rows, odds_of, covered, missed) -> list:
    """同一個水位至少 3 筆已分出勝負，且過盤率高過打平線，才算過盤水位。"""
    buckets = {}
    for item in rows:
        odds = parse_odds(odds_of(item))
        if odds is None:
            continue
        key = round(odds, 3)
        bucket = buckets.setdefault(key, {"covers": 0, "misses": 0, "games": set()})
        marker = game_key(_text(item.get("開賽")), _text(item.get("客隊")), _text(item.get("主隊")))
        if marker in bucket["games"]:
            continue
        bucket["games"].add(marker)
        if covered(item):
            bucket["covers"] += 1
        elif missed(item):
            bucket["misses"] += 1
    groups = []
    current = []
    for odds in sorted(buckets):
        covers = buckets[odds]["covers"]
        misses = buckets[odds]["misses"]
        decided = covers + misses
        line = breakeven(odds)
        high = (
            decided >= COVER_RANGE_MIN_DECIDED
            and line is not None
            and (covers / decided) > line + 1e-9
        )
        if high:
            current.append(odds)
        elif current:
            groups.append(current)
            current = []
    if current:
        groups.append(current)
    return groups


def format_cover_range(groups) -> str:
    if not groups:
        return "尚無過盤區間"
    parts = []
    for group in groups:
        if len(group) == 1 or abs(group[0] - group[-1]) < 1e-9:
            parts.append(show_odds(group[0]))
        else:
            parts.append(f"{show_odds(group[0])}～{show_odds(group[-1])}")
    return "、".join(parts)


def cover_range_position(odds, groups) -> str:
    number = parse_odds(odds)
    if number is None or not groups:
        return ""
    for group in groups:
        if group[0] - 1e-9 <= number <= group[-1] + 1e-9:
            return "區間內"
    if number < groups[0][0] - 1e-9:
        return "低於區間"
    if number > groups[-1][-1] + 1e-9:
        return "高於區間"
    return "不在區間"


def _book_range_text(current_odds, groups) -> str:
    label = format_cover_range(groups)
    position = cover_range_position(current_odds, groups)
    if position:
        return f"{label} {position}"
    return label


def favorite_book_rows(game, quote, archive, book: str) -> list:
    a_line = quote.get("讓分A")
    if not parse_quote(a_line):
        return []
    if book == "B":
        line = quote.get("讓分B")
        if not parse_quote(line):
            return []
        return _range_rows(
            archive,
            game,
            lambda item: _same_spread(item.get("讓分A"), a_line) and _same_spread(item.get("讓分B"), line),
        )
    if book == "C":
        line = quote.get("讓分C")
        if not parse_quote(line):
            return []
        return _range_rows(
            archive,
            game,
            lambda item: _same_spread(item.get("讓分A"), a_line) and _same_spread(item.get("讓分C"), line),
        )
    return _range_rows(archive, game, lambda item: _same_spread(item.get("讓分A"), a_line))


def dog_book_rows(game, quote, archive, book: str) -> list:
    a_line = quote.get("A受讓") or reverse_spread_key(quote.get("讓分A"))
    if not dog_spread_key(a_line) and not parse_quote(quote.get("讓分A")):
        return []
    a_key = dog_spread_key(a_line) or reverse_spread_key(quote.get("讓分A"))
    if book == "B":
        line = quote.get("B受讓") or dog_quote(quote.get("讓分B"), None)
        line_key = dog_spread_key(line) or reverse_spread_key(quote.get("讓分B"))
        if not line_key:
            return []
        return _range_rows(
            archive,
            game,
            lambda item: (dog_spread_key(item.get("A受讓")) or reverse_spread_key(item.get("讓分A"))) == a_key
            and (dog_spread_key(item.get("B受讓")) or reverse_spread_key(item.get("讓分B"))) == line_key,
        )
    if book == "C":
        line = quote.get("C受讓") or dog_quote(quote.get("讓分C"), None)
        line_key = dog_spread_key(line) or reverse_spread_key(quote.get("讓分C"))
        if not line_key:
            return []
        return _range_rows(
            archive,
            game,
            lambda item: (dog_spread_key(item.get("A受讓")) or reverse_spread_key(item.get("讓分A"))) == a_key
            and (dog_spread_key(item.get("C受讓")) or reverse_spread_key(item.get("讓分C"))) == line_key,
        )
    return _range_rows(
        archive,
        game,
        lambda item: (dog_spread_key(item.get("A受讓")) or reverse_spread_key(item.get("讓分A"))) == a_key,
    )


def favorite_cover_groups(game, quote, archive, book: str) -> list:
    rows = favorite_book_rows(game, quote, archive, book)
    if book == "B":
        return cover_odds_groups(
            rows,
            lambda item: _quote_odds(item.get("讓分B")),
            lambda item: is_cover(item.get("B結算")),
            lambda item: is_miss(item.get("B結算")),
        )
    if book == "C":
        return cover_odds_groups(
            rows,
            lambda item: _quote_odds(item.get("讓分C")),
            lambda item: is_cover(item.get("C結算")),
            lambda item: is_miss(item.get("C結算")),
        )
    favorite_home = game.get("讓分方") == "主"
    return cover_odds_groups(
        rows,
        lambda item: item.get("獨贏主") if favorite_home else item.get("獨贏客"),
        lambda item: item.get("獨贏") == "贏",
        lambda item: item.get("獨贏") == "輸",
    )


def dog_cover_groups(game, quote, archive, book: str) -> list:
    rows = dog_book_rows(game, quote, archive, book)
    if book == "B":
        return cover_odds_groups(
            rows,
            lambda item: parse_odds(item.get("B受讓")),
            lambda item: is_miss(item.get("B結算")),
            lambda item: is_cover(item.get("B結算")),
        )
    if book == "C":
        return cover_odds_groups(
            rows,
            lambda item: parse_odds(item.get("C受讓")),
            lambda item: is_miss(item.get("C結算")),
            lambda item: is_cover(item.get("C結算")),
        )
    return cover_odds_groups(
        rows,
        lambda item: item.get("受讓方獨贏") or (
            item.get("獨贏客") if game.get("讓分方") == "主" else item.get("獨贏主")
        ),
        lambda item: item.get("獨贏") == "輸",
        lambda item: item.get("獨贏") == "贏",
    )


def cover_sample(rows, odds_of, covered) -> tuple[int, float | None]:
    """過盤場數與這些場次的賠率中位數。倒和走不算。同一場只算一次。"""
    seen = set()
    odds = []
    for item in rows:
        if not covered(item):
            continue
        marker = game_key(_text(item.get("開賽")), _text(item.get("客隊")), _text(item.get("主隊")))
        if marker in seen:
            continue
        seen.add(marker)
        number = parse_odds(odds_of(item))
        if number is None:
            continue
        odds.append(number)
    if not odds:
        return 0, None
    return len(odds), float(statistics.median(odds))


def format_book_lines(first, rows, odds_of, covered, groups, current_odds, record) -> str:
    count, median = cover_sample(rows, odds_of, covered)
    if count and median is not None:
        middle = f"（{count}場）中間值{show_odds(median)}"
    else:
        middle = "尚無過盤場次"
    position = cover_range_position(current_odds, groups)
    if position:
        middle = f"{middle}｜{position}"
    elif groups:
        middle = f"{middle}｜{format_cover_range(groups)}"
    else:
        middle = f"{middle}｜尚無過盤區間"
    return f"{first}\n{middle}\n{record or '尚無紀錄'}"


def _quote_odds(value):
    parsed = parse_quote(value)
    if parsed and parsed.get("odds") is not None:
        return parsed["odds"]
    return parse_odds(value)


def _book_cell(label, odds, groups, record) -> str:
    return (
        f"{label}\n"
        f"{show_odds(odds) or '尚無'}｜{_book_range_text(odds, groups)}\n"
        f"{record or '尚無紀錄'}"
    )


def _favorite_book_label(team, line, book) -> str:
    if book == "ML":
        return f"{team}獨贏"
    parsed = parse_quote(line)
    shown = _show_quote(parsed["spread_key"]) if parsed else ""
    return f"{team}讓{shown}" if shown else f"{team}讓"


def _dog_line_label(value) -> str:
    text = normalize_quote(value)
    matched = re.match(r"\(([+-]?\d+(?:\.\d+)?)([+-](?:25|50|75))?\)", text)
    if matched:
        points = matched.group(1)
        suffix = matched.group(2) or ""
        if not points.startswith(("+", "-")) and reverse_spread_key(value).startswith("(+"):
            points = "+" + points.lstrip("+")
        elif not points.startswith(("+", "-")):
            reversed_key = reverse_spread_key(value)
            if reversed_key:
                return _show_quote(reversed_key)
        return f"（{points}{suffix}）"
    reversed_key = reverse_spread_key(value)
    return _show_quote(reversed_key) if reversed_key else ""


def _dog_book_label(team, line, book) -> str:
    if book == "ML":
        return f"{team}獨贏"
    shown = _dog_line_label(line)
    return f"{team}受讓{shown}" if shown else f"{team}受讓"


def format_period_range_books(game, quote, archive) -> list:
    """盤口右側六欄：讓分方與受讓方的 B、C、獨贏各自一欄。"""
    favorite = compare_game(game, quote, archive)
    dog = compare_dog_game(game, quote, archive)
    favorite_team = _period_team(game)
    dog_team = _period_team(game, dog=True)
    favorite_b = _quote_odds(quote.get("讓分B"))
    favorite_c = _quote_odds(quote.get("讓分C"))
    favorite_ml = _period_ml_odds(game, quote)
    dog_b_line = quote.get("B受讓") or dog_quote(quote.get("讓分B"), None) or reverse_spread_key(quote.get("讓分B"))
    dog_c_line = quote.get("C受讓") or dog_quote(quote.get("讓分C"), None) or reverse_spread_key(quote.get("讓分C"))
    dog_b = _quote_odds(quote.get("B受讓"))
    dog_c = _quote_odds(quote.get("C受讓"))
    dog_ml = _period_ml_odds(game, quote, dog=True)
    return [
        _book_cell(
            _favorite_book_label(favorite_team, quote.get("讓分B"), "B"),
            favorite_b,
            favorite_cover_groups(game, quote, archive, "B"),
            favorite.get("B比對"),
        ),
        _book_cell(
            _dog_book_label(dog_team, dog_b_line, "B"),
            dog_b,
            dog_cover_groups(game, quote, archive, "B"),
            dog.get("B比對"),
        ),
        _book_cell(
            _favorite_book_label(favorite_team, quote.get("讓分C"), "C"),
            favorite_c,
            favorite_cover_groups(game, quote, archive, "C"),
            favorite.get("C比對"),
        ),
        _book_cell(
            _dog_book_label(dog_team, dog_c_line, "C"),
            dog_c,
            dog_cover_groups(game, quote, archive, "C"),
            dog.get("C比對"),
        ),
        _book_cell(
            _favorite_book_label(favorite_team, None, "ML"),
            favorite_ml,
            favorite_cover_groups(game, quote, archive, "ML"),
            favorite.get("獨贏比對"),
        ),
        _book_cell(
            _dog_book_label(dog_team, None, "ML"),
            dog_ml,
            dog_cover_groups(game, quote, archive, "ML"),
            dog.get("獨贏比對"),
        ),
    ]


def format_period_range_side(game, quote, archive, dog=False) -> str:
    """保留舊的單欄文字，方便對照 B、C、獨贏是否仍各自判定。"""
    books = format_period_range_books(game, quote, archive)
    chosen = books[1::2] if dog else books[0::2]
    return "\n".join(chosen)


def compare_row_height(*texts) -> int:
    lines = 1
    width = max(4.0, float(PERIOD_COMPARE_WIDTH) - 1.0) * 11.0 / float(PERIOD_COMPARE_FONT_SIZE)
    for text in texts:
        lines = max(lines, _wrapped_lines(text, width))
    return max(PERIOD_COMPARE_HEIGHT, lines * 22 + 12)


def _period_team(game, dog=False) -> str:
    favorite_home = game.get("讓分方") == "主"
    if dog:
        return _text(game.get("客隊") if favorite_home else game.get("主隊"))
    return _text(game.get("主隊") if favorite_home else game.get("客隊"))


def _period_ml_odds(game, quote, dog=False):
    if dog:
        return quote.get("受讓方獨贏")
    if game.get("讓分方") == "主":
        return quote.get("獨贏主")
    return quote.get("獨贏客")


def game_key(start: str, away: str, home: str) -> str:
    return f"{start}|{away}|{home}"


def line_key(row: dict) -> tuple:
    return (
        normalize_quote(row.get("讓分A")),
        normalize_quote(row.get("讓分B")),
        normalize_quote(row.get("讓分C")),
        odds_key(row.get("獨贏客")),
        odds_key(row.get("獨贏主")),
    )


def dog_line_key(row: dict) -> tuple:
    return tuple(normalize_quote(row.get(field)) for field in RECEIVE_FIELDS)


def favorite_line_key(row: dict) -> tuple:
    return line_key(row)


def _header_book(header: str):
    text = _text(header)
    if "獨贏" in text:
        return "ml"
    if "受讓" in text:
        return None
    if "讓分C" in text:
        return "C"
    if "讓分B" in text:
        return "B"
    if "讓分" in text:
        return "A"
    return None


def _team_from_header(header: str) -> str:
    text = _text(header)
    if not any(token in text for token in ("讓分", "受讓", "獨贏")):
        return ""
    for token in ("讓分C", "讓分B", "受讓C", "受讓B", "讓分", "受讓", "獨贏"):
        text = text.replace(token, "")
    return text.replace("（主）", "").replace("(主)", "").strip()


def _is_title(value) -> bool:
    text = _text(value)
    if not text or text.startswith("賽") or text in STOP_LABELS or text == "時間":
        return False
    if not TITLE_RE.search(text):
        return False
    return "@" in text or "(主)" in text or "（主）" in text or "主" in text


def _stamp(value) -> str:
    if isinstance(value, datetime):
        return value.strftime("%m-%d %H:%M")
    text = _text(value)
    matched = STAMP_RE.search(text)
    if not matched:
        return text
    month, day, hour, minute = matched.groups()
    return f"{int(month):02d}-{int(day):02d} {int(hour):02d}:{minute}"


def _start_stamp(title: str) -> str:
    matched = TITLE_RE.search(title)
    if not matched:
        return ""
    month, day, hour, minute = matched.groups()
    return f"{int(month):02d}-{int(day):02d} {int(hour):02d}:{minute}"


def _teams_from_block(title: str, headers: dict) -> tuple[str, str, str]:
    names = []
    for header in headers.values():
        name = _team_from_header(header)
        if name and name not in names:
            names.append(name)
    home = ""
    away = ""
    text = title.replace("（主）", "(主)")
    if "(主)" in text:
        before = text.split("(主)", 1)[0]
        for name in sorted(names, key=len, reverse=True):
            if before.endswith(name) or name in before:
                home = name
                break
        for name in names:
            if name != home:
                away = name
                break
    if (not home or not away) and "@" in title:
        left, right = title.split("@", 1)
        away = re.sub(r"^.*?\d{1,2}:\d{2}\s*", "", left).strip() or away
        home = right.replace("（主）", "").replace("(主)", "").strip() or home
    favorite = ""
    for header in headers.values():
        if _header_book(header) == "A":
            favorite = _team_from_header(header)
            break
    side = ""
    if favorite and favorite == home:
        side = "主"
    elif favorite and favorite == away:
        side = "客"
    elif favorite and home and favorite in home:
        side = "主"
    elif favorite:
        side = "客"
    return away, home, side


def _receiving_book(header: str):
    text = _text(header)
    if "受讓C" in text:
        return "C"
    if "受讓B" in text:
        return "B"
    if "受讓" in text:
        return "A"
    return None


def _quote_from_row(ws, row, columns) -> dict:
    found = {
        "讓分A": "",
        "讓分B": "",
        "讓分C": "",
        "獨贏客": "",
        "獨贏主": "",
        "A受讓": "",
        "B受讓": "",
        "C受讓": "",
        "受讓方獨贏": "",
    }
    for book, col in columns.get("spread", {}).items():
        raw = ws.cell(row, col).value
        if parse_quote(raw):
            found[{"A": "讓分A", "B": "讓分B", "C": "讓分C"}[book]] = normalize_quote(raw)
    ml_cols = columns.get("ml") or []
    # ml_cols: list of (side, col) side 客/主
    for side, col in ml_cols:
        raw = ws.cell(row, col).value
        odds = parse_odds(raw)
        if odds is None:
            continue
        found["獨贏客" if side == "客" else "獨贏主"] = odds_key(odds)
    dog_odds = {}
    for book, col in columns.get("recv", {}).items():
        odds = parse_odds(ws.cell(row, col).value)
        if odds is not None:
            dog_odds[book] = odds
    found["A受讓"] = dog_quote(found["讓分A"], dog_odds.get("A"))
    found["B受讓"] = dog_quote(found["讓分B"], dog_odds.get("B"))
    found["C受讓"] = dog_quote(found["讓分C"], dog_odds.get("C"))
    side = columns.get("favorite_side") or ""
    if side == "客":
        found["受讓方獨贏"] = found["獨贏主"]
    elif side == "主":
        found["受讓方獨贏"] = found["獨贏客"]
    return found


def _columns_from_header(ws, header_row, away, home, favorite_side="") -> dict:
    spread = {}
    recv = {}
    ml = []
    last_col = ws.max_column or 1
    for col in range(1, last_col + 1):
        header = _text(ws.cell(header_row, col).value)
        recv_book = _receiving_book(header)
        if recv_book and recv_book not in recv:
            recv[recv_book] = col
            continue
        book = _header_book(header)
        if book in ("A", "B", "C") and book not in spread:
            spread[book] = col
        elif book == "ml":
            team = _team_from_header(header)
            if team and home and (team == home or team in home or home in team):
                ml.append(("主", col))
            else:
                ml.append(("客", col))
    return {"spread": spread, "recv": recv, "ml": ml, "favorite_side": favorite_side}


def read_period_games(ws) -> list[dict]:
    games = []
    last = ws.max_row or 1
    row = 1
    while row <= last:
        title = _text(ws.cell(row, 1).value)
        if not _is_title(title):
            row += 1
            continue
        header_row = row + 1
        headers = {
            col: ws.cell(header_row, col).value
            for col in range(1, (ws.max_column or 1) + 1)
            if _text(ws.cell(header_row, col).value)
        }
        away, home, favorite_side = _teams_from_block(title, headers)
        columns = _columns_from_header(ws, header_row, away, home, favorite_side)
        quotes = []
        result = ""
        cursor = header_row + 1
        while cursor <= last:
            marker = _text(ws.cell(cursor, 1).value)
            if _is_title(marker):
                break
            if marker == "比賽結果":
                result = _text(ws.cell(cursor, 2).value)
            if marker in STOP_LABELS:
                cursor += 1
                continue
            quote = _quote_from_row(ws, cursor, columns)
            if quote["讓分A"] or quote["讓分B"] or quote["讓分C"]:
                quote["時間"] = _stamp(ws.cell(cursor, 1).value)
                quote["列"] = cursor
                quote["主金流"] = _text(ws.cell(cursor, 2).value)
                quote["客金流"] = _text(ws.cell(cursor, 3).value)
                quotes.append(quote)
            cursor += 1
        games.append(
            {
                "開賽": _start_stamp(title),
                "客隊": away,
                "主隊": home,
                "讓分方": favorite_side,
                "quotes": quotes,
                "比賽結果": result,
                "title": title,
                "標題列": row,
                "欄名列": header_row,
            }
        )
        row = cursor
    return games


def _score_after(name: str, text: str):
    if not name or not text:
        return None
    matched = re.search(re.escape(name) + r"\s*(\d{2,3})(?!\d)", text)
    if matched:
        return int(matched.group(1))
    return None


def parse_score(result, away: str, home: str):
    text = _text(result)
    if not text:
        return None, None
    away_score = _score_after(away, text)
    home_score = _score_after(home, text)
    if away_score is not None and home_score is not None:
        return away_score, home_score
    matched = re.search(r"客\s*(\d{2,3})\s*[-:：]\s*主\s*(\d{2,3})", text)
    if matched:
        return int(matched.group(1)), int(matched.group(2))
    matched = re.search(r"(\d{2,3})\s*[-:：]\s*(\d{2,3})", text)
    if matched and away and home:
        # 比賽結果常見寫法是客分在前。只有在找不到隊名時才用。
        return None, None
    return away_score, home_score


def read_note_scores(ws) -> dict:
    scores = {}
    header_row = None
    title_col = 1
    result_col = None
    for row in range(1, 8):
        for col in range(1, (ws.max_column or 1) + 1):
            value = _text(ws.cell(row, col).value)
            if value in ("場次", "比賽", "標題"):
                title_col = col
                header_row = row
            if value == "比賽結果":
                result_col = col
                header_row = row
        if header_row:
            break
    if not header_row or not result_col:
        return scores
    for row in range(header_row + 1, (ws.max_row or 1) + 1):
        title = _text(ws.cell(row, title_col).value)
        result = ws.cell(row, result_col).value
        if not title or not _text(result):
            continue
        scores[title] = _text(result)
    return scores


def _match_note_score(game, note_scores: dict):
    away, home = game["客隊"], game["主隊"]
    start = game["開賽"]
    for title, result in note_scores.items():
        if away and away not in title:
            continue
        if home and home not in title:
            continue
        if start and start[0:5] not in title and start not in title:
            # 場次可能寫 12-21 或 12-21 05:00
            day = start[0:5].lstrip("0").replace("-0", "-")
            if start[0:5] not in title and day not in title:
                continue
        parsed = parse_score(result, away, home)
        if parsed[0] is not None and parsed[1] is not None:
            return parsed
    return None, None


ARCHIVE_HEADER_ALIASES = {
    "讓分方": ("讓分方", "讓分客"),
    "A結算": ("A結算", "A結果"),
    "B結算": ("B結算", "B結果"),
    "C結算": ("C結算", "C結果"),
}


def _sheet_headers(ws, headers):
    """重算時保留活頁簿上已在用的欄名，例如讓分客、A結果。"""
    if ws is None:
        return list(headers)
    present = {
        _text(ws.cell(1, col).value)
        for col in range(1, (ws.max_column or 1) + 1)
        if _text(ws.cell(1, col).value)
    }
    kept = []
    for header in headers:
        aliases = ARCHIVE_HEADER_ALIASES.get(header, (header,))
        kept.append(next((alias for alias in aliases if alias in present), header))
    return kept


def _ensure_sheet(wb, name, headers):
    if name in wb.sheetnames:
        ws = wb[name]
    else:
        ws = wb.create_sheet(name)
    labels = _sheet_headers(ws, headers)
    for col, header in enumerate(labels, 1):
        cell = ws.cell(1, col, header)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = THIN
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    ws.row_dimensions[1].height = 22
    return ws


def _archive_alias_map():
    mapping = {}
    for canon, aliases in ARCHIVE_HEADER_ALIASES.items():
        for alias in aliases:
            mapping[alias] = canon
    return mapping


def _read_archive(ws) -> list[dict]:
    rows = []
    alias_map = _archive_alias_map()
    header_map = {}
    for col in range(1, (ws.max_column or 1) + 1):
        name = _text(ws.cell(1, col).value)
        if name:
            header_map[col] = alias_map.get(name, name)
    names = set(header_map.values())
    if not {"開賽", "客隊", "主隊"} <= names:
        return rows
    for row in range(2, (ws.max_row or 1) + 1):
        item = {header: "" for header in ARCHIVE_HEADERS}
        empty = True
        for col, header in header_map.items():
            if header not in item:
                continue
            value = ws.cell(row, col).value
            item[header] = value if value is not None else ""
            if value not in (None, ""):
                empty = False
        if not empty:
            rows.append(item)
    return rows


def _write_row(ws, row, headers, item):
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row, col, item.get(header, ""))
        cell.font = BODY_FONT
        cell.alignment = CENTER
        cell.border = THIN
    ws.row_dimensions[row].height = 20


def _settle_row(item):
    away_score = item.get("客分")
    home_score = item.get("主分")
    if away_score in ("", None) or home_score in ("", None):
        return
    side = item.get("讓分方")
    margin = favorite_margin(away_score, home_score, side)
    item["A結算"] = settle_spread(item.get("讓分A"), margin) if item.get("讓分A") else ""
    item["B結算"] = settle_spread(item.get("讓分B"), margin) if item.get("讓分B") else ""
    item["C結算"] = settle_spread(item.get("讓分C"), margin) if item.get("讓分C") else ""
    item["獨贏"] = moneyline_result(away_score, home_score, side)


def _fill_receive(target, source):
    for field in RECEIVE_FIELDS:
        incoming = source.get(field)
        if not incoming:
            continue
        current = target.get(field)
        if not current or (not odds_key(current) and odds_key(incoming)):
            target[field] = incoming


def _same_receive(left, right) -> bool:
    for field in RECEIVE_FIELDS:
        left_odds = odds_key(left.get(field))
        right_odds = odds_key(right.get(field))
        if left_odds and right_odds and left_odds != right_odds:
            return False
        if field == "受讓方獨贏":
            continue
        left_key = dog_spread_key(left.get(field))
        right_key = dog_spread_key(right.get(field))
        if left_key and right_key and left_key != right_key:
            return False
    return True


def accumulate(existing: list[dict], games: list[dict], note_scores: dict) -> list[dict]:
    index = {}
    rows = []
    for item in existing:
        key = (
            game_key(_text(item.get("開賽")), _text(item.get("客隊")), _text(item.get("主隊"))),
            line_key(item),
            dog_line_key(item),
        )
        index[key] = item
        rows.append(item)

    for game in games:
        gkey = game_key(game["開賽"], game["客隊"], game["主隊"])
        for quote in game["quotes"]:
            if not quote.get("讓分A"):
                continue
            seen = quote.get("時間") or game["開賽"]
            item_key = (gkey, line_key(quote), dog_line_key(quote))
            current = index.get(item_key)
            if current is None:
                for item in rows:
                    if game_key(_text(item.get("開賽")), _text(item.get("客隊")), _text(item.get("主隊"))) != gkey:
                        continue
                    if line_key(item) != line_key(quote):
                        continue
                    if _same_receive(item, quote):
                        current = item
                        break
            if current is not None:
                current["最後出現"] = seen
                if not current.get("第一次出現"):
                    current["第一次出現"] = seen
                _fill_receive(current, quote)
                index[(gkey, line_key(current), dog_line_key(current))] = current
                continue
            item = {
                "開賽": game["開賽"],
                "客隊": game["客隊"],
                "主隊": game["主隊"],
                "讓分方": game["讓分方"],
                "第一次出現": seen,
                "最後出現": seen,
                "讓分A": quote.get("讓分A", ""),
                "讓分B": quote.get("讓分B", ""),
                "讓分C": quote.get("讓分C", ""),
                "A受讓": quote.get("A受讓", ""),
                "B受讓": quote.get("B受讓", ""),
                "C受讓": quote.get("C受讓", ""),
                "受讓方獨贏": quote.get("受讓方獨贏", ""),
                "獨贏客": quote.get("獨贏客", ""),
                "獨贏主": quote.get("獨贏主", ""),
                "客分": "",
                "主分": "",
                "A結算": "",
                "B結算": "",
                "C結算": "",
                "獨贏": "",
            }
            index[item_key] = item
            rows.append(item)

    scores = {}
    for game in games:
        parsed = parse_score(game.get("比賽結果"), game["客隊"], game["主隊"])
        if parsed[0] is None:
            parsed = _match_note_score(game, note_scores)
        if parsed[0] is not None:
            scores[game_key(game["開賽"], game["客隊"], game["主隊"])] = parsed
    for item in rows:
        key = game_key(_text(item.get("開賽")), _text(item.get("客隊")), _text(item.get("主隊")))
        if key in scores and item.get("客分") in ("", None):
            item["客分"], item["主分"] = scores[key]
        # 筆記裡已離開時段觀察的場次，用隊名和日期補比分
        if item.get("客分") in ("", None):
            fake = {"開賽": _text(item.get("開賽")), "客隊": _text(item.get("客隊")), "主隊": _text(item.get("主隊"))}
            parsed = _match_note_score(fake, note_scores)
            if parsed[0] is not None:
                item["客分"], item["主分"] = parsed
        _settle_row(item)
    return rows


def _settled_games(archive, predicate):
    seen = set()
    chosen = []
    for item in archive:
        if item.get("客分") in ("", None) or item.get("主分") in ("", None):
            continue
        if not predicate(item):
            continue
        key = game_key(_text(item.get("開賽")), _text(item.get("客隊")), _text(item.get("主隊")))
        if key in seen:
            continue
        seen.add(key)
        chosen.append(item)
    return chosen


def _show_quote(value) -> str:
    return normalize_quote(value).replace("(", "（").replace(")", "）")


def _favorite_name(item) -> str:
    return _text(item.get("客隊")) if _text(item.get("讓分方")) == "客" else _text(item.get("主隊"))


def _other_name(item) -> str:
    return _text(item.get("主隊")) if _text(item.get("讓分方")) == "客" else _text(item.get("客隊"))


def _cover_text(item, field: str) -> str:
    result = _text(item.get(field))
    if result == "走":
        return "走盤"
    if result == "過":
        return f"{_favorite_name(item)}過盤"
    if result == "倒":
        return f"{_other_name(item)}過盤"
    if is_cover(result) or is_miss(result):
        return f"{_favorite_name(item)}{result}"
    return ""


def _moneyline_winner(item) -> str:
    result = _text(item.get("獨贏"))
    if result == "贏":
        return f"{_favorite_name(item)}獨贏"
    if result == "輸":
        return f"{_other_name(item)}獨贏"
    return ""


def format_source_line(item, book: str, dog=False) -> str:
    """一場歷史比賽：時間、比分、A 盤、該組盤口、誰過盤、誰獨贏。"""
    favorite = _favorite_name(item)
    dog_name = _other_name(item)
    if dog:
        parts = [
            _text(item.get("開賽")),
            f"{_text(item.get('客隊'))}{item.get('客分')}",
            f"{_text(item.get('主隊'))}{item.get('主分')}",
            f"a盤{dog_name}受{_show_quote(item.get('A受讓'))}",
        ]
    else:
        parts = [
            _text(item.get("開賽")),
            f"{_text(item.get('客隊'))}{item.get('客分')}",
            f"{_text(item.get('主隊'))}{item.get('主分')}",
            f"a盤{favorite}讓{_show_quote(item.get('讓分A'))}",
        ]
    if book == "B":
        parts.append(f"b盤{_show_quote(item.get('B受讓') if dog else item.get('讓分B'))}")
        cover_field = "B結算"
    elif book == "C":
        parts.append(f"c盤{_show_quote(item.get('C受讓') if dog else item.get('讓分C'))}")
        cover_field = "C結算"
    else:
        if dog:
            parts.append(f"獨贏 {dog_name}{odds_key(item.get('受讓方獨贏'))}")
        else:
            away = _text(item.get("客隊"))
            home = _text(item.get("主隊"))
            parts.append(f"獨贏 {away}{odds_key(item.get('獨贏客'))}/{home}{odds_key(item.get('獨贏主'))}")
        cover_field = "A結算"
    head = " ".join(parts[:3]) + " " + ",".join(parts[3:])
    if dog:
        cover = _dog_cover_text(item, cover_field)
        winner = _dog_moneyline_winner(item)
    else:
        cover = _cover_text(item, cover_field)
        winner = _moneyline_winner(item)
    tail = " ".join(piece for piece in (cover, winner) if piece)
    return f"{head} {tail}".strip()


def _dog_cover_text(item, field: str) -> str:
    result = _dog_result(item.get(field))
    if result == "走":
        return "走盤"
    if result == "過":
        return f"{_other_name(item)}過盤"
    if result == "倒":
        return f"{_favorite_name(item)}過盤"
    if is_cover(result) or is_miss(result):
        return f"{_other_name(item)}{result}"
    return ""


def _dog_moneyline_winner(item) -> str:
    result = _text(item.get("獨贏"))
    if result == "輸":
        return f"{_other_name(item)}獨贏"
    if result == "贏":
        return f"{_favorite_name(item)}獨贏"
    return ""


def format_source_comment(b_rows, c_rows, ml_rows, dog=False) -> str:
    sections = []
    for title, rows, book in (
        ("B 來源", b_rows, "B"),
        ("C 來源", c_rows, "C"),
        ("獨贏來源", ml_rows, "ML"),
    ):
        lines = [title]
        if not rows:
            lines.append("尚無歷史比賽")
        else:
            ordered = sorted(rows, key=lambda item: _text(item.get("開賽")))
            lines.extend(format_source_line(item, book, dog=dog) for item in ordered)
        sections.append("\n".join(lines))
    return "\n\n".join(sections)


def compare_sources(game, latest, archive) -> tuple:
    current = game_key(game["開賽"], game["客隊"], game["主隊"])

    def not_self(item):
        return game_key(_text(item.get("開賽")), _text(item.get("客隊")), _text(item.get("主隊"))) != current

    b_rows = _settled_games(
        archive,
        lambda item: not_self(item)
        and normalize_quote(item.get("讓分A")) == normalize_quote(latest.get("讓分A"))
        and normalize_quote(item.get("讓分B")) == normalize_quote(latest.get("讓分B"))
        and latest.get("讓分B"),
    )
    c_rows = _settled_games(
        archive,
        lambda item: not_self(item)
        and normalize_quote(item.get("讓分A")) == normalize_quote(latest.get("讓分A"))
        and normalize_quote(item.get("讓分C")) == normalize_quote(latest.get("讓分C"))
        and latest.get("讓分C"),
    )
    a_spread = parse_quote(latest.get("讓分A"))
    ml_rows = _settled_games(
        archive,
        lambda item: not_self(item)
        and parse_quote(item.get("讓分A"))
        and a_spread
        and parse_quote(item.get("讓分A"))["spread_key"] == a_spread["spread_key"]
        and odds_key(item.get("獨贏客")) == odds_key(latest.get("獨贏客"))
        and odds_key(item.get("獨贏主")) == odds_key(latest.get("獨贏主"))
        and latest.get("獨贏客")
        and latest.get("獨贏主"),
    )
    return b_rows, c_rows, ml_rows


def _dog_result(favorite_result) -> str:
    text = _text(favorite_result)
    if text == "走":
        return "走"
    if text.startswith("過"):
        return "倒" + text[1:]
    if text.startswith("倒"):
        return "過" + text[1:]
    return ""


def compare_dog_sources(game, latest, archive) -> tuple:
    current = game_key(game["開賽"], game["客隊"], game["主隊"])

    def not_self(item):
        return game_key(_text(item.get("開賽")), _text(item.get("客隊")), _text(item.get("主隊"))) != current

    def same_dog_a(item):
        return (
            dog_spread_key(item.get("A受讓"))
            and dog_spread_key(item.get("A受讓")) == dog_spread_key(latest.get("A受讓"))
            and odds_key(item.get("A受讓"))
            and odds_key(item.get("A受讓")) == odds_key(latest.get("A受讓"))
        )

    b_rows = _settled_games(
        archive,
        lambda item: not_self(item)
        and same_dog_a(item)
        and normalize_quote(item.get("B受讓")) == normalize_quote(latest.get("B受讓"))
        and latest.get("B受讓")
        and odds_key(latest.get("B受讓")),
    )
    c_rows = _settled_games(
        archive,
        lambda item: not_self(item)
        and same_dog_a(item)
        and normalize_quote(item.get("C受讓")) == normalize_quote(latest.get("C受讓"))
        and latest.get("C受讓")
        and odds_key(latest.get("C受讓")),
    )
    ml_rows = _settled_games(
        archive,
        lambda item: not_self(item)
        and same_dog_a(item)
        and odds_key(item.get("受讓方獨贏")) == odds_key(latest.get("受讓方獨贏"))
        and latest.get("受讓方獨贏"),
    )
    return b_rows, c_rows, ml_rows


def compare_dog_game(game, latest, archive) -> dict:
    b_rows, c_rows, ml_rows = compare_dog_sources(game, latest, archive)

    def count_dog(rows, field):
        covers = sum(1 for item in rows if is_miss(item.get(field)))
        misses = sum(1 for item in rows if is_cover(item.get(field)))
        return covers, misses

    b_covers, b_misses = count_dog(b_rows, "B結算")
    c_covers, c_misses = count_dog(c_rows, "C結算")
    a_covers, a_misses = count_dog(ml_rows, "A結算")
    wins = sum(1 for item in ml_rows if item.get("獨贏") == "輸")
    losses = sum(1 for item in ml_rows if item.get("獨贏") == "贏")
    return {
        "B比對": format_spread_compare(b_covers, b_misses, parse_odds(latest.get("B受讓"))),
        "C比對": format_spread_compare(c_covers, c_misses, parse_odds(latest.get("C受讓"))),
        "獨贏比對": format_moneyline_compare(a_covers, a_misses, wins, losses),
        "獨贏勝": wins,
        "獨贏敗": losses,
    }


def compare_game(game, latest, archive) -> dict:
    b_rows, c_rows, ml_rows = compare_sources(game, latest, archive)

    def count_spread(rows, field):
        covers = sum(1 for item in rows if is_cover(item.get(field)))
        misses = sum(1 for item in rows if is_miss(item.get(field)))
        return covers, misses

    b_covers, b_misses = count_spread(b_rows, "B結算")
    c_covers, c_misses = count_spread(c_rows, "C結算")
    a_covers, a_misses = count_spread(ml_rows, "A結算")
    wins = sum(1 for item in ml_rows if item.get("獨贏") == "贏")
    losses = sum(1 for item in ml_rows if item.get("獨贏") == "輸")
    b_odds = parse_quote(latest.get("讓分B"))
    c_odds = parse_quote(latest.get("讓分C"))
    return {
        "開賽": game["開賽"],
        "客隊": game["客隊"],
        "主隊": game["主隊"],
        "讓分方": game["讓分方"],
        "讓分A": latest.get("讓分A", ""),
        "讓分B": latest.get("讓分B", ""),
        "B比對": format_spread_compare(b_covers, b_misses, None if not b_odds else b_odds.get("odds")),
        "讓分C": latest.get("讓分C", ""),
        "C比對": format_spread_compare(c_covers, c_misses, None if not c_odds else c_odds.get("odds")),
        "獨贏客": latest.get("獨贏客", ""),
        "獨贏主": latest.get("獨贏主", ""),
        "獨贏比對": format_moneyline_compare(a_covers, a_misses, wins, losses),
        "獨贏勝": wins,
        "獨贏敗": losses,
    }


def _widths(ws, headers, widths):
    for col, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(ws.max_row or 1, 1)}"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 110
    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"


def _club(value) -> str:
    return _text(value).replace("（主）", "").replace("(主)", "").strip()


def _same_club(short, full) -> bool:
    left = _club(short)
    right = _club(full)
    if not left or not right:
        return False
    return left == right or right.endswith(left) or left.endswith(right)


def _day(value) -> str:
    text = _stamp(value)
    matched = STAMP_RE.search(text)
    if not matched:
        return text[:5]
    month, day, _hour, _minute = matched.groups()
    return f"{int(month):02d}-{int(day):02d}"


def _snapshot_line(home_line, away_line, favorite_side: str) -> str:
    raw = home_line if favorite_side == "主" else away_line
    text = normalize_quote(raw)
    if not text:
        return ""
    if not text.startswith("("):
        text = f"({text})"
    parsed = parse_quote(text)
    return parsed["spread_key"] if parsed else ""


def read_snapshot_rows(ws) -> list[dict]:
    if ws is None:
        return []
    headers = {_text(ws.cell(1, col).value): col for col in range(1, (ws.max_column or 1) + 1)}
    needed = ("抓取時間", "開賽時間", "客隊", "主隊")
    if any(name not in headers for name in needed):
        return []
    rows = []
    for row in range(2, (ws.max_row or 1) + 1):
        item = {name: ws.cell(row, col).value for name, col in headers.items()}
        if not _text(item.get("客隊")) or not _text(item.get("主隊")):
            continue
        rows.append(item)
    return rows


def _snapshot_receive(snapshot, favorite_side: str) -> dict:
    dog_side = "客" if favorite_side == "主" else "主"
    found = {}
    for book, prefix in (("A", "讓球1"), ("B", "讓球2"), ("C", "讓球3")):
        favorite_line = _snapshot_line(
            snapshot.get(f"{prefix}_主盤"),
            snapshot.get(f"{prefix}_客盤"),
            favorite_side,
        )
        dog_odds = snapshot.get(f"{prefix}_{dog_side}賠率")
        found[{"A": "A受讓", "B": "B受讓", "C": "C受讓"}[book]] = dog_quote(favorite_line, dog_odds)
        found[{"A": "A線", "B": "B線", "C": "C線"}[book]] = favorite_line
    found["受讓方獨贏"] = odds_key(snapshot.get("獨贏_客" if dog_side == "客" else "獨贏_主"))
    return found


def _snapshot_favorite_side(snapshot) -> str:
    if _text(snapshot.get("讓球1_主盤")):
        return "主"
    if _text(snapshot.get("讓球1_客盤")):
        return "客"
    return ""


def _pair_match(item, snapshot) -> bool:
    clubs = (_club(snapshot.get("客隊")), _club(snapshot.get("主隊")))
    return (
        any(_same_club(item.get("客隊"), club) for club in clubs)
        and any(_same_club(item.get("主隊"), club) for club in clubs)
    )


def fill_receive_from_snapshot(archive: list[dict], snapshots: list[dict]) -> int:
    """舊的累積列沒有受讓水位。用 NBA快照裡同一天、同一組讓分 A 補回來。"""
    filled = 0
    by_day = {}
    for snapshot in snapshots:
        by_day.setdefault(_day(snapshot.get("開賽時間")), []).append(snapshot)
    for item in archive:
        if all(odds_key(item.get(field)) for field in RECEIVE_FIELDS):
            continue
        wanted_a = parse_quote(item.get("讓分A"))
        if not wanted_a:
            continue
        stamps = {_stamp(item.get("第一次出現")), _stamp(item.get("最後出現"))}
        candidates = [
            snapshot
            for snapshot in by_day.get(_day(item.get("開賽")), [])
            if _pair_match(item, snapshot)
        ]
        chosen = None
        fallback = None
        for snapshot in candidates:
            side = _snapshot_favorite_side(snapshot)
            if side not in ("客", "主"):
                continue
            receive = _snapshot_receive(snapshot, side)
            if receive.get("A線") != wanted_a["spread_key"]:
                continue
            if fallback is None:
                fallback = receive
            if _stamp(snapshot.get("抓取時間")) in stamps:
                chosen = receive
                break
        chosen = chosen or fallback
        if not chosen:
            continue
        before = tuple(item.get(field) for field in RECEIVE_FIELDS)
        _fill_receive(item, chosen)
        if tuple(item.get(field) for field in RECEIVE_FIELDS) != before:
            filled += 1
    return filled


def _odds_block_end(ws, header_row) -> int:
    """盤口區從 A 欄開始。碰到空白欄或金流欄就停，後面的輔助欄不算。"""
    end = 1
    seen_odds = False
    for col in range(1, (ws.max_column or 1) + 1):
        header = _text(ws.cell(header_row, col).value)
        if header in PERIOD_COMPARE_HEADERS:
            continue
        if not header:
            if seen_odds:
                break
            continue
        if "金流" in header:
            break
        end = col
        if any(token in header for token in ("讓分", "受讓", "獨贏")):
            seen_odds = True
    return end


def _period_compare_column(ws) -> int:
    end = 1
    for row in range(1, (ws.max_row or 1) + 1):
        if _text(ws.cell(row, 1).value) != "時間":
            continue
        end = max(end, _odds_block_end(ws, row))
    return end + 1


def _clear_misplaced_compare(ws, target_col) -> None:
    last_row = ws.max_row or 1
    for row in range(1, last_row + 1):
        if _text(ws.cell(row, 1).value) != "時間":
            continue
        for col in range(1, (ws.max_column or 1) + 1):
            if col == target_col:
                continue
            if _text(ws.cell(row, col).value) not in PERIOD_COMPARE_HEADERS:
                continue
            cursor = row
            while cursor <= last_row:
                marker = _text(ws.cell(cursor, 1).value)
                if cursor > row and (_is_title(marker) or marker == "時間"):
                    break
                ws.cell(cursor, col).value = None
                ws.cell(cursor, col).comment = None
                cursor += 1


def _chart_anchor_col(chart):
    anchor = getattr(chart, "anchor", None)
    if isinstance(anchor, str):
        matched = re.match(r"([A-Z]+)", anchor)
        if not matched:
            return None
        col = 0
        for char in matched.group(1):
            col = col * 26 + (ord(char) - 64)
        return col - 1
    marker = getattr(anchor, "_from", None)
    if marker is None:
        return None
    return int(marker.col)


def _set_chart_anchor_col(chart, col) -> None:
    anchor = getattr(chart, "anchor", None)
    if isinstance(anchor, str):
        matched = re.match(r"[A-Z]+(\d+)$", anchor)
        if matched:
            chart.anchor = f"{get_column_letter(col + 1)}{matched.group(1)}"
        return
    marker = getattr(anchor, "_from", None)
    if marker is None:
        return
    delta = col - int(marker.col)
    marker.col = col
    marker.colOff = 0
    end = getattr(anchor, "to", None)
    if end is not None:
        end.col = int(end.col) + delta


def _shift_charts_after(ws, first_col) -> int:
    """把五張圖整組放到受讓方右側，避免蓋住讓分方與受讓方。"""
    charts = getattr(ws, "_charts", None) or []
    placed = []
    for chart in charts:
        col = _chart_anchor_col(chart)
        if col is not None:
            placed.append((chart, col))
    if not placed:
        return 0
    delta = (first_col - 1) - min(col for _chart, col in placed)
    if delta == 0:
        return first_col
    for chart, col in placed:
        _set_chart_anchor_col(chart, col + delta)
    return first_col


def _write_compare_cell(ws, row, col, text, comment_text, author):
    body_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    cell = ws.cell(row, col, text)
    cell.font = COMPARE_FONT
    cell.alignment = body_align
    cell.border = THIN
    comment = Comment(comment_text, author)
    comment.width = 280
    comment.height = 160
    cell.comment = comment


def _text_units(text) -> int:
    units = 0
    for char in str(text or ""):
        units += 2 if ord(char) > 0x2E80 else 1
    return units


def _wrapped_lines(text, width: float) -> int:
    usable = max(4.0, float(width) - 1.0)
    raw = "" if text is None else str(text).replace("\r\n", "\n")
    if not raw.strip():
        return 1
    lines = 0
    for para in raw.split("\n"):
        units = _text_units(para)
        lines += 1 if units == 0 else max(1, math.ceil(units / usable))
    return lines


def fit_thought_rows(ws) -> int:
    """賽前想法是 18 級字。列高不夠時，手機上會裁掉最後一行。"""
    fitted = 0
    width = 0.0
    for col in range(2, 6):
        letter = get_column_letter(col)
        current = ws.column_dimensions[letter].width
        width += float(current) if isinstance(current, (int, float)) and current > 0 else 8.43
    view_width = max(width, 12.0) * 11.0 / 18.0
    for row in range(1, (ws.max_row or 1) + 1):
        if _text(ws.cell(row, 1).value) != "賽前想法":
            continue
        body = ws.cell(row, 2)
        text = _text(body.value)
        if not text:
            continue
        body.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        body.font = Font(name="Microsoft JhengHei", size=18)
        lines = _wrapped_lines(text, view_width)
        if lines >= 2:
            lines += 1
        height = max(36, min(409, lines * 22 + 4))
        current = ws.row_dimensions[row].height
        if not isinstance(current, (int, float)) or current < height:
            ws.row_dimensions[row].height = height
            fitted += 1
    return fitted


def _book_comment(rows, book, dog=False) -> str:
    title = {"B": "B 來源", "C": "C 來源", "ML": "獨贏來源"}[book]
    lines = [title]
    if not rows:
        lines.append("尚無歷史比賽")
    else:
        ordered = sorted(rows, key=lambda item: _text(item.get("開賽")))
        lines.extend(format_source_line(item, book, dog=dog) for item in ordered)
    return "\n".join(lines)


def _clear_compare_columns(ws) -> None:
    """右側舊的讓分方、受讓方欄清掉。圖表輔助欄從第 40 欄開始，不清。"""
    last_row = ws.max_row or 1
    last_col = ws.max_column or 1
    for row in range(1, last_row + 1):
        if _text(ws.cell(row, 1).value) != "時間":
            continue
        for col in range(1, last_col + 1):
            if _text(ws.cell(row, col).value) not in PERIOD_COMPARE_HEADERS:
                continue
            cursor = row
            while cursor <= last_row:
                marker = _text(ws.cell(cursor, 1).value)
                if cursor > row and (_is_title(marker) or marker == "時間"):
                    break
                cell = ws.cell(cursor, col)
                cell.value = None
                cell.comment = None
                cursor += 1


def _book_columns(game, columns) -> list[tuple[int, str, str]]:
    found = []
    for book in ("B", "C"):
        favorite_col = (columns.get("spread") or {}).get(book)
        if favorite_col:
            found.append((favorite_col, "favorite", book))
        dog_col = (columns.get("recv") or {}).get(book)
        if dog_col:
            found.append((dog_col, "dog", book))
    favorite_side = game.get("讓分方") or ""
    for side, col in columns.get("ml") or []:
        role = "favorite" if side == favorite_side else "dog"
        found.append((col, role, "ML"))
    return found


def _write_book_cell(ws, row, col, text, comment_text, author) -> None:
    cell = ws.cell(row, col)
    bold = bool(cell.font and cell.font.bold)
    cell.value = text
    cell.font = Font(name="Microsoft JhengHei", size=PERIOD_COMPARE_FONT_SIZE, bold=bold)
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    comment = Comment(comment_text, author)
    comment.width = 280
    comment.height = 160
    cell.comment = comment


def _favorite_book_odds(game, quote, book):
    if book == "B":
        return _quote_odds(quote.get("讓分B"))
    if book == "C":
        return _quote_odds(quote.get("讓分C"))
    return _period_ml_odds(game, quote)


def _dog_book_odds(game, quote, book):
    if book == "B":
        return parse_odds(quote.get("B受讓"))
    if book == "C":
        return parse_odds(quote.get("C受讓"))
    return _period_ml_odds(game, quote, dog=True)


def _book_line_text(game, quote, archive, role, book, first) -> tuple[str, str]:
    if role == "favorite":
        rows = favorite_book_rows(game, quote, archive, book)
        groups = favorite_cover_groups(game, quote, archive, book)
        current = _favorite_book_odds(game, quote, book)
        if book == "B":
            odds_of = lambda item: _quote_odds(item.get("讓分B"))
            covered = lambda item: is_cover(item.get("B結算"))
            record = compare_game(game, quote, archive).get("B比對")
            comment = _book_comment(compare_sources(game, quote, archive)[0], "B")
        elif book == "C":
            odds_of = lambda item: _quote_odds(item.get("讓分C"))
            covered = lambda item: is_cover(item.get("C結算"))
            record = compare_game(game, quote, archive).get("C比對")
            comment = _book_comment(compare_sources(game, quote, archive)[1], "C")
        else:
            favorite_home = game.get("讓分方") == "主"
            odds_of = lambda item: item.get("獨贏主") if favorite_home else item.get("獨贏客")
            covered = lambda item: item.get("獨贏") == "贏"
            result = compare_game(game, quote, archive)
            record = format_spread_compare(int(result.get("獨贏勝") or 0), int(result.get("獨贏敗") or 0), current)
            comment = _book_comment(compare_sources(game, quote, archive)[2], "ML")
    else:
        rows = dog_book_rows(game, quote, archive, book)
        groups = dog_cover_groups(game, quote, archive, book)
        current = _dog_book_odds(game, quote, book)
        if book == "B":
            odds_of = lambda item: parse_odds(item.get("B受讓"))
            covered = lambda item: is_miss(item.get("B結算"))
            record = compare_dog_game(game, quote, archive).get("B比對")
            comment = _book_comment(compare_dog_sources(game, quote, archive)[0], "B", dog=True)
        elif book == "C":
            odds_of = lambda item: parse_odds(item.get("C受讓"))
            covered = lambda item: is_miss(item.get("C結算"))
            record = compare_dog_game(game, quote, archive).get("C比對")
            comment = _book_comment(compare_dog_sources(game, quote, archive)[1], "C", dog=True)
        else:
            odds_of = lambda item: item.get("受讓方獨贏") or (
                item.get("獨贏客") if game.get("讓分方") == "主" else item.get("獨贏主")
            )
            covered = lambda item: item.get("獨贏") == "輸"
            result = compare_dog_game(game, quote, archive)
            record = format_spread_compare(int(result.get("獨贏勝") or 0), int(result.get("獨贏敗") or 0), current)
            comment = _book_comment(compare_dog_sources(game, quote, archive)[2], "ML", dog=True)
    return format_book_lines(first, rows, odds_of, covered, groups, current, record), comment


def _mark_slot_bottom(cell) -> None:
    border = cell.border
    cell.border = Border(
        left=border.left,
        right=border.right,
        top=border.top,
        bottom=SLOT_BOTTOM,
    )


def mark_period_slots(ws, games) -> None:
    """每個抓取時段底下加一條分隔線，避免相鄰時間黏在一起。"""
    for game in games:
        header_row = game.get("欄名列")
        if not header_row:
            continue
        last_col = _odds_block_end(ws, header_row)
        for quote in game.get("quotes") or []:
            row = quote.get("列")
            if not row:
                continue
            for col in range(1, last_col + 1):
                _mark_slot_bottom(ws.cell(row, col))


def write_period_compares(ws, games, archive) -> int:
    """每一列盤口用自己的球頭查歷史。B、C、獨贏寫回原本的盤口格，第一行保留賠率。"""
    _clear_compare_columns(ws)
    _shift_charts_after(ws, _period_compare_column(ws) + PERIOD_CHART_GAP)
    written = 0
    for game in games:
        header_row = game.get("欄名列")
        if not header_row:
            continue
        columns = _columns_from_header(
            ws,
            header_row,
            game.get("客隊") or "",
            game.get("主隊") or "",
            game.get("讓分方") or "",
        )
        targets = _book_columns(game, columns)
        for col, _role, _book in targets:
            ws.column_dimensions[get_column_letter(col)].width = PERIOD_BOOK_WIDTH
        for quote in game.get("quotes") or []:
            row = quote.get("列")
            if not row:
                continue
            wrote = False
            for col, role, book in targets:
                first = quote_first_line(ws.cell(row, col).value)
                if not first:
                    continue
                text, comment = _book_line_text(game, quote, archive, role, book, first)
                author = {"B": "B盤", "C": "C盤", "ML": "獨贏"}[book]
                _write_book_cell(ws, row, col, text, comment, author)
                wrote = True
            if wrote:
                ws.row_dimensions[row].height = PERIOD_BOOK_HEIGHT
                written += 1
    mark_period_slots(ws, games)
    return written


MENU_MARK = "場次目錄"
BACK_MARK = "回目錄"
MENU_FONT = Font(name="Microsoft JhengHei", size=16, color="0563C1", underline="single")
MENU_DATE_FONT = Font(name="Microsoft JhengHei", size=16, bold=True, color="1F4E79")
BACK_FONT = Font(name="Microsoft JhengHei", size=14, color="0563C1", underline="single")


def _chart_anchor_row(chart):
    anchor = getattr(chart, "anchor", None)
    if isinstance(anchor, str):
        matched = re.search(r"(\d+)$", anchor)
        return int(matched.group(1)) if matched else None
    marker = getattr(anchor, "_from", None)
    if marker is None:
        return None
    return int(marker.row) + 1


def _shift_chart_rows(ws, start_row: int, delta: int) -> None:
    if not delta:
        return
    for chart in getattr(ws, "_charts", None) or []:
        row = _chart_anchor_row(chart)
        if row is None or row < start_row:
            continue
        anchor = getattr(chart, "anchor", None)
        if isinstance(anchor, str):
            matched = re.match(r"([A-Z]+)(\d+)$", anchor)
            if matched:
                chart.anchor = f"{matched.group(1)}{int(matched.group(2)) + delta}"
            continue
        marker = getattr(anchor, "_from", None)
        if marker is None:
            continue
        marker.row = int(marker.row) + delta
        end = getattr(anchor, "to", None)
        if end is not None:
            end.row = int(end.row) + delta


def _unmerge_rows(ws, start: int, end: int) -> None:
    for merged in list(ws.merged_cells.ranges):
        if merged.max_row < start or merged.min_row > end:
            continue
        ws.unmerge_cells(str(merged))


def _snapshot_merges(ws) -> list[tuple[int, int, int, int]]:
    found = []
    for merged in list(ws.merged_cells.ranges):
        found.append((merged.min_row, merged.max_row, merged.min_col, merged.max_col))
        try:
            ws.unmerge_cells(str(merged))
        except KeyError:
            ws.merged_cells.ranges.discard(merged)
    return found


def _snapshot_row_heights(ws) -> dict[int, float]:
    found = {}
    for row in range(1, (ws.max_row or 1) + 1):
        height = ws.row_dimensions[row].height
        if height is not None:
            found[row] = height
    return found


def _shift_row_heights(ws, heights: dict[int, float], start_row: int, delta: int, deleted: int = 0) -> None:
    """insert_rows / delete_rows 會移動內容，但列高留在原列號。"""
    moved = {}
    drop_end = start_row + deleted - 1
    for row, height in heights.items():
        if deleted and start_row <= row <= drop_end:
            continue
        target = row + delta if row >= start_row else row
        if target >= 1:
            moved[target] = height
    last = max([ws.max_row or 1, *heights.keys(), *moved.keys(), 1])
    for row in range(1, last + 1):
        ws.row_dimensions[row].height = moved.get(row)


def _restore_book_row_heights(ws) -> None:
    for row in range(1, (ws.max_row or 1) + 1):
        stamp = _text(ws.cell(row, 1).value)
        if not STAMP_RE.search(stamp) or _is_title(stamp):
            continue
        if any("\n" in str(ws.cell(row, col).value or "") for col in range(1, 16)):
            ws.row_dimensions[row].height = PERIOD_BOOK_HEIGHT


def _nba_pick():
    try:
        from jiujiu_pick import nba_pick
    except ImportError:
        import nba_pick
    return nba_pick


def _shift_data_validations(ws, start_row: int, delta: int, deleted: int = 0) -> None:
    """insert_rows / delete_rows 會移動內容，但下拉選單留在原列號。"""
    from openpyxl.worksheet.cell_range import CellRange

    drop_end = start_row + deleted - 1
    kept = []
    for item in list(ws.data_validations.dataValidation):
        ranges = list(getattr(item.sqref, "ranges", None) or [CellRange(str(item.sqref))])
        pieces = []
        for ref in ranges:
            current = ref if isinstance(ref, CellRange) else CellRange(str(ref))
            rows = []
            for row in range(current.min_row, current.max_row + 1):
                if deleted and start_row <= row <= drop_end:
                    continue
                target = row + delta if row >= start_row else row
                if target >= 1:
                    rows.append(target)
            if not rows:
                continue
            if max(rows) - min(rows) + 1 == len(rows):
                start = f"{get_column_letter(current.min_col)}{min(rows)}"
                end = f"{get_column_letter(current.max_col)}{max(rows)}"
                pieces.append(start if start == end else f"{start}:{end}")
                continue
            for row in rows:
                start = f"{get_column_letter(current.min_col)}{row}"
                end = f"{get_column_letter(current.max_col)}{row}"
                pieces.append(start if current.min_col == current.max_col else f"{start}:{end}")
        if not pieces:
            continue
        item.sqref = " ".join(pieces)
        kept.append(item)
    ws.data_validations.dataValidation = kept


def _restore_note_row_heights(ws) -> None:
    pick = _nba_pick()
    last_col = pick._period_last_col(ws)
    note_end = min(last_col, pick.PHONE_NOTE_LAST_COL)
    for row in range(1, (ws.max_row or 1) + 1):
        label = _text(ws.cell(row, 1).value)
        if label in ("賽前想法", "比賽結果", "賽後想法"):
            body = ws.cell(row, 2)
            if label == "賽前想法" and _text(body.value):
                body.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                body.font = Font(name="Microsoft JhengHei", size=18)
            view_width = (
                pick._thought_view_width(ws, note_end)
                if label == "賽前想法"
                else pick._note_view_width(ws, note_end)
            )
            ws.row_dimensions[row].height = max(36, pick._needed_height(body, view_width))
        elif row > 1 and not label and _text(ws.cell(row - 1, 1).value) == "賽前預測":
            ws.row_dimensions[row].height = 48


def _shift_row_merges(ws, start_row: int, delta: int, deleted: int = 0, merges=None) -> None:
    """insert_rows / delete_rows 不會移動合併範圍。delta 為正是往下，deleted 是刪掉的列數。"""
    kept = list(merges) if merges is not None else _snapshot_merges(ws)
    drop_end = start_row + deleted - 1
    for min_row, max_row, min_col, max_col in kept:
        if deleted and min_row >= start_row and max_row <= drop_end:
            continue
        if min_row >= start_row:
            min_row += delta
            max_row += delta
        elif deleted and max_row >= start_row:
            continue
        if min_row < 1 or max_row < min_row:
            continue
        ws.merge_cells(
            start_row=min_row,
            start_column=min_col,
            end_row=max_row,
            end_column=max_col,
        )


def _internal_link(cell, location: str, display: str) -> None:
    """寫成活頁簿內部位置。字串 #'工作表'!A1 會被存成外部網址，手機 Excel 開不起來。"""
    cell.hyperlink = Hyperlink(
        ref=cell.coordinate,
        location=location,
        display=display,
    )


def _menu_label(title: str) -> str:
    """目錄列不寫成比賽標題。開頭若是 01-02 08:30 且含 @，會被當成一場比賽。"""
    text = _text(title)
    matched = TITLE_RE.search(text)
    if not matched:
        return text
    hour, minute = matched.group(3), matched.group(4)
    rest = text[matched.end():].strip()
    return f"{int(hour):02d}:{minute}  {rest}".strip()


def _menu_day(title: str) -> str:
    matched = TITLE_RE.search(_text(title))
    if not matched:
        return ""
    return f"{int(matched.group(1))}/{int(matched.group(2))}"


def _period_titles(ws) -> list[tuple[int, str]]:
    found = []
    for row in range(1, (ws.max_row or 1) + 1):
        title = _text(ws.cell(row, 1).value)
        if _is_title(title):
            found.append((row, title))
    return found


def _odds_end_for_menu(ws) -> int:
    end = 1
    for row in range(1, (ws.max_row or 1) + 1):
        if _text(ws.cell(row, 1).value) == "時間":
            end = max(end, _odds_block_end(ws, row))
    return max(end, 2)


def _clear_back_links(ws) -> None:
    for row, _title in _period_titles(ws):
        for col in range(1, min(ws.max_column or 1, 39) + 1):
            if _text(ws.cell(row, col).value) == BACK_MARK:
                ws.cell(row, col).value = None
                ws.cell(row, col).hyperlink = None


def remove_period_menu(ws) -> int:
    if _text(ws.cell(2, 1).value) != MENU_MARK:
        return 0
    titles = _period_titles(ws)
    if not titles:
        return 0
    first_title = titles[0][0]
    count = first_title - 2
    if count <= 0:
        return 0
    _clear_back_links(ws)
    merges = _snapshot_merges(ws)
    heights = _snapshot_row_heights(ws)
    ws.delete_rows(2, count)
    _shift_row_merges(ws, 2, -count, deleted=count, merges=merges)
    _shift_row_heights(ws, heights, 2, -count, deleted=count)
    _shift_data_validations(ws, 2, -count, deleted=count)
    _shift_chart_rows(ws, 2, -count)
    if _is_title(_text(ws.cell(2, 1).value)):
        merges = _snapshot_merges(ws)
        heights = _snapshot_row_heights(ws)
        ws.insert_rows(2, 1)
        _shift_row_merges(ws, 2, 1, merges=merges)
        _shift_row_heights(ws, heights, 2, 1)
        _shift_data_validations(ws, 2, 1)
        _shift_chart_rows(ws, 2, 1)
    return count


def write_period_menu(ws) -> int:
    """時段觀察上方依日期列出場次。只在第 1 列是最近三天說明時寫入。"""
    banner = _text(ws.cell(1, 1).value)
    if "最近三天" not in banner:
        return 0
    remove_period_menu(ws)
    titles = _period_titles(ws)
    if not titles:
        return 0
    rows = [(MENU_MARK, None, True)]
    last_day = None
    for _row, title in titles:
        day = _menu_day(title)
        if day and day != last_day:
            rows.append((day, None, True))
            last_day = day
        rows.append((_menu_label(title), title, False))
    title_rows = [row for row, _title in titles]
    merges = _snapshot_merges(ws)
    heights = _snapshot_row_heights(ws)
    ws.insert_rows(2, len(rows))
    _shift_row_merges(ws, 2, len(rows), merges=merges)
    _shift_row_heights(ws, heights, 2, len(rows))
    _shift_data_validations(ws, 2, len(rows))
    _shift_chart_rows(ws, 2, len(rows))
    odds_end = _odds_end_for_menu(ws)
    link_font = MENU_FONT
    game_index = 0
    for offset, (label, title, heading) in enumerate(rows):
        row = 2 + offset
        cell = ws.cell(row, 1, label)
        cell.font = MENU_DATE_FONT if heading else link_font
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[row].height = 24
        if odds_end > 1:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=odds_end)
        if title:
            target = title_rows[game_index] + len(rows)
            game_index += 1
            _internal_link(cell, f"'{SHEET_PERIOD}'!A{target}", label)
    back_col = odds_end + 1
    ws.column_dimensions[get_column_letter(back_col)].width = 12
    for title_row, title in _period_titles(ws):
        _unmerge_rows(ws, title_row, title_row)
        if odds_end > 1:
            ws.merge_cells(start_row=title_row, start_column=1, end_row=title_row, end_column=odds_end)
        back = ws.cell(title_row, back_col, BACK_MARK)
        back.font = BACK_FONT
        back.alignment = Alignment(horizontal="center", vertical="center")
        _internal_link(back, f"'{SHEET_PERIOD}'!A3", BACK_MARK)
    _restore_book_row_heights(ws)
    _restore_note_row_heights(ws)
    _nba_pick().restore_period_menus(ws)
    return len(titles)


def update_wb(wb) -> dict:
    if SHEET_PERIOD not in wb.sheetnames:
        raise RuntimeError(f"找不到「{SHEET_PERIOD}」")
    games = read_period_games(wb[SHEET_PERIOD])
    note_scores = read_note_scores(wb[SHEET_NOTES]) if SHEET_NOTES in wb.sheetnames else {}
    archive_ws = wb[SHEET_ARCHIVE] if SHEET_ARCHIVE in wb.sheetnames else None
    existing = _read_archive(archive_ws) if archive_ws is not None else []
    archive = accumulate(existing, games, note_scores)
    snapshots = read_snapshot_rows(wb[SHEET_SNAPSHOT]) if SHEET_SNAPSHOT in wb.sheetnames else []
    fill_receive_from_snapshot(archive, snapshots)

    archive_ws = _ensure_sheet(wb, SHEET_ARCHIVE, ARCHIVE_HEADERS)
    if archive_ws.max_row > 1:
        archive_ws.delete_rows(2, archive_ws.max_row - 1)
    for offset, item in enumerate(archive, 2):
        _write_row(archive_ws, offset, ARCHIVE_HEADERS, item)
    _widths(
        archive_ws,
        ARCHIVE_HEADERS,
        (16, 10, 10, 8, 16, 16, 16, 16, 16, 16, 16, 16, 12, 10, 10, 8, 8, 10, 10, 10, 8),
    )

    compare_ws = _ensure_sheet(wb, SHEET_COMPARE, COMPARE_HEADERS)
    if compare_ws.max_row > 1:
        compare_ws.delete_rows(2, compare_ws.max_row - 1)
    compare_rows = []
    for game in games:
        if not game["quotes"]:
            continue
        latest = game["quotes"][-1]
        compare_rows.append(compare_game(game, latest, archive))
    compare_rows.sort(key=lambda item: item["開賽"], reverse=True)
    for offset, item in enumerate(compare_rows, 2):
        _write_row(compare_ws, offset, COMPARE_HEADERS, item)
    _widths(
        compare_ws,
        COMPARE_HEADERS,
        (16, 10, 10, 8, 16, 16, 28, 16, 28, 10, 10, 32),
    )

    # 比對頁放在累積頁前面，打開活頁簿先看到今天的結果。
    names = wb.sheetnames
    if names.index(SHEET_COMPARE) > names.index(SHEET_ARCHIVE):
        wb.move_sheet(SHEET_COMPARE, offset=names.index(SHEET_ARCHIVE) - names.index(SHEET_COMPARE))

    fit_thought_rows(wb[SHEET_PERIOD])
    period_rows = write_period_compares(wb[SHEET_PERIOD], games, archive)
    write_period_menu(wb[SHEET_PERIOD])
    # 凍結時手機 Excel 只移動游標，畫面不會捲回目錄。
    period_ws = wb[SHEET_PERIOD]
    period_ws.freeze_panes = None
    period_ws.sheet_view.pane = None
    period_ws.sheet_view.selection = [Selection(activeCell="A1", sqref="A1")]
    chart_cols = sorted({
        _chart_anchor_col(chart)
        for chart in wb[SHEET_PERIOD]._charts
        if _chart_anchor_col(chart) is not None
    })
    return {
        "games": len(compare_rows),
        "archive": len(archive),
        "period_rows": period_rows,
        "chart_col": (chart_cols[0] + 1) if chart_cols else 0,
    }


def update_workbook(path: str) -> dict:
    wb = load_workbook(path)
    summary = update_wb(wb)
    wb.save(path)
    return summary


def default_workbook() -> str:
    env = os.environ.get("JIUJIU_XLSX_FILE")
    if env:
        return env
    candidates = [
        "/opt/jiujiu-scraper/玖九盤口變化.xlsx",
        os.path.expanduser("~/OneDrive/MLB26/玖九盤口變化.xlsx"),
        r"C:\Users\curti\OneDrive\MLB26\玖九盤口變化.xlsx",
    ]
    for path in candidates:
        if os.path.exists(path):
            return path
    return candidates[0]


def main(argv=None) -> None:
    argv = list(sys.argv[1:] if argv is None else argv)
    path = argv[0] if argv else default_workbook()
    if not os.path.exists(path):
        raise SystemExit(f"找不到活頁簿：{path}")
    summary = update_workbook(path)
    print(f"盤口比對 {summary['games']} 場，盤口累積 {summary['archive']} 列")
    if summary.get("chart_col"):
        print(f"圖表從第 {summary['chart_col']} 欄開始")


if __name__ == "__main__":
    main()
