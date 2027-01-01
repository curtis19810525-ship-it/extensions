# -*- coding: utf-8 -*-
"""賽前預測：AI 與我的推薦各一組選單，賽後分別寫出分差與顏色。"""

from __future__ import annotations

import json
import math
import os
import re
import time
import urllib.request
from copy import copy
from datetime import date, datetime, timedelta

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.datavalidation import DataValidation

PICK_LABEL = "賽前預測"
AI_KEY = "AI推薦"
MINE_KEY = "我的推薦"
LEGACY_KEY = "賽前預測"
NOTE_LABELS = ("賽前想法", "比賽結果", "賽後想法")
SUCCESS = "預測正確"
FAIL = "預測失敗"
PUSH = "預測走盤"
HEADER_LABELS = (
    (2, "AI推薦"),
    (3, "賽後結果"),
    (4, "預測結果"),
    (5, "我的推薦"),
    (6, "賽後結果"),
    (7, "預測結果"),
)

LABEL_FONT = Font(bold=True, size=14, color="1F4E79")
VALUE_FONT = Font(size=16, color="000000")
MINE_LABEL_FONT = Font(bold=True, size=16, color="1F4E79")
MINE_VALUE_FONT = Font(size=18, color="000000")
MINE_PICK_COL = 5
LABEL_FILL = PatternFill(fill_type="solid", fgColor="DDEBF7")
SUCCESS_FILL = PatternFill(fill_type="solid", fgColor="C6EFCE")
SUCCESS_FONT = Font(bold=True, size=16, color="006100")
FAIL_FILL = PatternFill(fill_type="solid", fgColor="FFC7CE")
FAIL_FONT = Font(bold=True, size=16, color="9C0006")
PUSH_FILL = PatternFill(fill_type="solid", fgColor="D9D9D9")
PUSH_FONT = Font(bold=True, size=16, color="595959")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
NOTE_ALIGN = Alignment(horizontal="left", vertical="top", wrap_text=True)
THOUGHT_FONT = Font(size=18, color="000000")
THOUGHT_LABEL_FONT = Font(bold=True, size=18, color="000000")
TITLE_FONT = Font(size=15, color="000000")
TITLE_ALIGN = Alignment(horizontal="center", vertical="top", wrap_text=True)
TITLE_WIDTH = 16
THOUGHT_WIDTH = 48
PICK_FONT = Font(size=18, color="000000")
PICK_WIDTH = 12
VERDICT_WIDTH = 14
DIARY_FONT = Font(size=16, color="000000")
DIARY_HEADER = "每日心得"
DIARY_FILL = PatternFill(fill_type="solid", fgColor="D6EAF8")
DIARY_ALIGN = Alignment(horizontal="left", vertical="center", wrap_text=True)
THICK_BOTTOM = Side(style="thick", color="000000")
SLOT_BOTTOM = Side(style="medium", color="1F4E3D")
NOTE_HEADERS = ("每日心得", "賽前想法", "賽前預測", "比賽結果", "預測結果", "賽後想法")
ARCHIVE_HEADERS = ("場次", "每日心得", "賽前想法", "賽前預測", "比賽結果", "預測結果", "賽後想法")
DATE_AT_START = re.compile(r"^\s*(\d{1,2})-(\d{1,2})")
TITLE_STAMP = re.compile(r"^\s*(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{2})\s+.+@")
QUOTE_STAMP = re.compile(r"^\s*(?:(\d{1,2})-(\d{1,2})\s+)?(\d{1,2}):(\d{2})\s*$")
QUOTE_STOPS = {"賽前預測", "賽前想法", "比賽結果", "賽後想法", "AI推薦", "我的推薦"}
THIN = Border(
    left=Side(style="thin", color="B0B0B0"),
    right=Side(style="thin", color="B0B0B0"),
    top=Side(style="thin", color="B0B0B0"),
    bottom=Side(style="thin", color="B0B0B0"),
)
STATUS_STYLE = {
    SUCCESS: (SUCCESS_FILL, SUCCESS_FONT),
    FAIL: (FAIL_FILL, FAIL_FONT),
    PUSH: (PUSH_FILL, PUSH_FONT),
}
PICK_RE = re.compile(
    r"^(?P<team>.+?)(?P<side>受讓|讓)(?P<pts>\d+(?:\.\d+)?)分"
    r"(?P<tail>(?:[+-](?:25|50|75)|贏(?:25|50|75)|輸(?:25|50|75)))?"
    r"(?P<mark>贏|輸|走)?$"
)
SPREAD_HEADER_RE = re.compile(r"^(主|客)(?:讓分|受讓)([A-C])?$")
MONEYLINE_HEADER_RE = re.compile(r"^(主|客).*獨贏")


def format_points(value: float) -> str:
    number = abs(float(value))
    if abs(number - round(number)) < 1e-6:
        return str(int(round(number)))
    return f"{number:.2f}".rstrip("0").rstrip(".")


def _is_quarter_line(number: float) -> bool:
    quarters = abs(float(number)) * 4
    return abs(quarters - round(quarters)) < 1e-6


def parse_spread_token(token):
    """取出球頭。括號裡的 +50、-25 是剛好贏到該分時的輸贏成數，不是再加減分數。

    (2-25)0.95 的球頭是 2，0.95 是水位。(2.5) 的球頭是 2.5。
    單獨的 0.95 是水位，不當成讓分。
    """
    if isinstance(token, bool) or token is None:
        return None
    if isinstance(token, (int, float)):
        number = float(token)
        if _is_quarter_line(number):
            return number
        return None
    text = str(token).strip()
    matched = re.search(r"\(([+-]?\d+(?:\.\d+)?)(?:[+-]\d+)?\)", text)
    if not matched:
        return None
    return float(matched.group(1))


def parse_pick(value):
    if value is None:
        return None
    matched = PICK_RE.match(str(value).strip())
    if not matched:
        return None
    return matched.groupdict()


def base_pick(value) -> str:
    parsed = parse_pick(value)
    if not parsed:
        return ""
    return f"{parsed['team']}{parsed['side']}{parsed['pts']}分{parsed.get('tail') or ''}"


def settlement_suffix(token) -> str:
    matched = re.search(r"\([+-]?\d+(?:\.\d+)?([+-])(25|50|75)\)", str(token or ""))
    if not matched:
        return ""
    return matched.group(1) + matched.group(2)


def flip_suffix(suffix: str) -> str:
    if not suffix:
        return ""
    number = suffix[1:]
    if suffix[0] == "-":
        return f"贏{number}"
    if suffix[0] == "+":
        return f"輸{number}"
    return ""


def strip_role(value) -> str:
    text = str(value or "").strip()
    return text.replace("（主）", "").replace("(主)", "").strip()


def menu_options(home: str, away: str, signed_home, suffix="", suffix_on_home=True):
    if signed_home is None or not home or not away:
        return []
    points = format_points(signed_home)
    home_lays = float(signed_home) > 0 or float(signed_home) == 0
    if home_lays:
        lay_team, dog_team = home, away
        raw_on_lay = bool(suffix_on_home)
    else:
        lay_team, dog_team = away, home
        raw_on_lay = not bool(suffix_on_home)
    lay_tail = suffix if raw_on_lay else flip_suffix(suffix)
    dog_tail = flip_suffix(suffix) if raw_on_lay else suffix
    return [f"{lay_team}讓{points}分{lay_tail}", f"{dog_team}受讓{points}分{dog_tail}"]


def judge(margin: float, side: str, points: float) -> str:
    diff = margin - points if side == "讓" else margin + points
    if diff > 0.01:
        return "贏"
    if diff < -0.01:
        return "輸"
    return "走"


def margin_text(team: str, margin: float) -> str:
    if abs(margin) < 0.01:
        return f"{team}平手"
    number = format_points(margin)
    if margin > 0:
        return f"{team}贏{number}分"
    return f"{team}輸{number}分"


def _score_aliases(name: str):
    text = strip_role(name)
    aliases = []
    for alias in (text, text[-3:] if len(text) >= 3 else "", text[-2:] if len(text) >= 2 else ""):
        if alias and alias not in aliases:
            aliases.append(alias)
    return aliases


def score_after(name: str, text: str):
    if not name:
        return None
    for alias in _score_aliases(name):
        matched = re.search(re.escape(alias) + r"\s*(\d{2,3})(?!\d)", text)
        if matched:
            return int(matched.group(1))
    return None


def resolve_home_margin(result, home: str, away: str):
    if result is None:
        return None
    text = str(result).strip()
    if not text:
        return None
    home_score = score_after(home, text)
    away_score = score_after(away, text)
    if home_score is not None and away_score is not None:
        return float(home_score - away_score)
    matched = re.search(r"客\s*(\d{2,3})\s*[-:：]\s*主\s*(\d{2,3})", text)
    if matched:
        return float(int(matched.group(2)) - int(matched.group(1)))
    matched = re.search(r"主\s*(\d{2,3})\s*[-:：]\s*客\s*(\d{2,3})", text)
    if matched:
        return float(int(matched.group(1)) - int(matched.group(2)))
    matched = re.search(r"主隊贏\s*(\d+(?:\.\d+)?)", text)
    if matched:
        return float(matched.group(1))
    matched = re.search(r"客隊贏\s*(\d+(?:\.\d+)?)", text)
    if matched:
        return -float(matched.group(1))
    matched = re.search(
        rf"[（(]客[)）]\s*(?:{_TEAM_TOKEN})?\s*(\d{{2,3}})"
        rf"\s*[/／]\s*[（(]主[)）]\s*(?:{_TEAM_TOKEN})?\s*(\d{{2,3}})",
        text,
    )
    if matched:
        return float(int(matched.group(2)) - int(matched.group(1)))
    matched = re.search(r"[（(]主[)）][^，,\n]{0,16}贏\s*(\d+(?:\.\d+)?)\s*分", text)
    if matched:
        return float(matched.group(1))
    matched = re.search(r"[（(]客[)）][^，,\n]{0,16}贏\s*(\d+(?:\.\d+)?)\s*分", text)
    if matched:
        return -float(matched.group(1))
    if "平手" in text or "打平" in text:
        return 0.0
    return None


def _canon_club(name) -> str:
    """塞爾蒂克、賽爾蒂克、塞爾提克視為同一隊。"""
    text = strip_role(name)
    for old in ("賽爾提克", "賽爾蒂克", "塞爾提克"):
        text = text.replace(old, "塞爾蒂克")
    return text


def same_team(left, right) -> bool:
    """黃蜂與夏洛特黃蜂、巫師與華盛頓巫師視為同一隊。"""
    a = _canon_club(left)
    b = _canon_club(right)
    if not a or not b:
        return False
    if a == b:
        return True
    short, full = (a, b) if len(a) <= len(b) else (b, a)
    return len(short) >= 2 and full.endswith(short)


def teams_from_title(title):
    text = str(title or "").strip()
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    if len(lines) >= 2 and lines[-2].endswith("@") and "@" not in lines[0]:
        return strip_role(lines[-1]), lines[-2][:-1].strip()
    if "@" not in text:
        return "", ""
    left, right = text.split("@", 1)
    away = re.sub(r"^.*?\d{1,2}:\d{2}\s*", "", left).strip()
    away = re.sub(r"^\d{1,2}-\d{1,2}\s*", "", away).strip()
    return strip_role(right), strip_role(away)


PERIOD_NICKNAMES = (
    "塞爾蒂克", "賽爾蒂克", "賽爾提克", "塞爾提克", "籃網", "尼克", "76人", "暴龍", "公牛", "騎士", "活塞", "溜馬", "公鹿",
    "老鷹", "黃蜂", "熱火", "魔術", "巫師", "勇士", "快艇", "湖人", "太陽", "國王",
    "金塊", "灰狼", "雷霆", "拓荒者", "爵士", "獨行俠", "火箭", "灰熊", "鵜鶘", "馬刺",
)
PERIOD_HELPER_COL = 40
PERIOD_TITLE_HEIGHT = 36
PERIOD_HEADER_HEIGHT = 24
PERIOD_QUOTE_HEIGHT = 28
PERIOD_BOOK_HEIGHT = 84
PERIOD_CHART_POINTS = 7.5 / 2.54 * 72
PERIOD_COMPARE_HEADERS = (
    "盤口比對",
    "讓分方",
    "受讓方",
    "B讓分方",
    "B受讓方",
    "C讓分方",
    "C受讓方",
    "獨贏讓分方",
    "獨贏受讓方",
)


def display_club(name) -> str:
    """欄寬放得下的隊名。丹佛金塊維持原名，費城76人顯示成 76人。"""
    text = strip_role(name)
    if "76人" in text:
        return "76人"
    for nick in ("塞爾蒂克", "獨行俠", "拓荒者"):
        if text.endswith(nick):
            return nick
    if len(text) <= 4:
        return text
    return text[-2:] if len(text) >= 2 else text


def header_club(name) -> str:
    """時段觀察表頭用的簡稱，和重畫時寫入的寫法一致。"""
    text = strip_role(name)
    for nick in sorted(PERIOD_NICKNAMES, key=len, reverse=True):
        if text.endswith(nick):
            return nick
    return text


def format_archive_title(title) -> str:
    """12-3 08:00、丹佛金塊@、76人（主）由上到下三行。"""
    text = str(title or "").strip()
    key = _title_key(text)
    home, away = teams_from_title(text)
    if not key or not home or not away:
        return text
    _year, month, day, hour, minute = key
    stamp = f"{int(month)}-{int(day)} {int(hour):02d}:{int(minute):02d}"
    return f"{stamp}\n{display_club(away)}@\n{display_club(home)}（主）"


def grade_pick(pick, home: str, away: str, home_margin: float):
    parsed = parse_pick(pick)
    if not parsed or home_margin is None:
        return None
    team = parsed["team"]
    if same_team(team, home) and not same_team(team, away):
        margin = float(home_margin)
    elif same_team(team, away) and not same_team(team, home):
        margin = -float(home_margin)
    elif team == home:
        margin = float(home_margin)
    elif team == away:
        margin = -float(home_margin)
    else:
        return None
    mark = judge(margin, parsed["side"], float(parsed["pts"]))
    status = { "贏": SUCCESS, "輸": FAIL, "走": PUSH }[mark]
    return {
        "b": f"{team}{parsed['side']}{parsed['pts']}分{mark}",
        "c": margin_text(team, margin),
        "d": status,
    }


def _slot_for(game_notes, title: str):
    if not isinstance(game_notes, dict):
        return None
    title = str(title or "").strip()
    exact = game_notes.get(title)
    if isinstance(exact, dict):
        return exact
    for key, slot in game_notes.items():
        key_text = str(key or "").strip()
        if isinstance(slot, dict) and key_text and (key_text == title or key_text in title or title in key_text):
            return slot
    return None


def lookup_pick(game_notes, title: str, key: str = MINE_KEY) -> str:
    if isinstance(game_notes, dict):
        bind_game_notes(game_notes, title)
    slot = _slot_for(game_notes, title)
    if not isinstance(slot, dict):
        return ""
    if key in slot and slot.get(key):
        return base_pick(slot.get(key))
    if key == MINE_KEY:
        return base_pick(slot.get(LEGACY_KEY))
    return ""


def remember_pick(game_notes, title: str, pick: str, key: str = MINE_KEY):
    if not isinstance(game_notes, dict):
        return
    slot = game_notes.get(title)
    if not isinstance(slot, dict):
        slot = {}
        game_notes[title] = slot
    slot[key] = pick
    if key == MINE_KEY:
        slot[LEGACY_KEY] = pick


def remember_verdict(game_notes, title: str, status: str, key: str = MINE_KEY):
    if status not in (SUCCESS, FAIL, PUSH):
        return
    slot = _slot_for(game_notes, title)
    if not isinstance(slot, dict):
        if not isinstance(game_notes, dict):
            return
        slot = game_notes.setdefault(str(title).strip(), {})
    if not isinstance(slot, dict):
        return
    if key == MINE_KEY or slot.get("預測結果") not in (SUCCESS, FAIL, PUSH):
        slot["預測結果"] = status


def find_header_row(ws, pick_row: int):
    for row in range(pick_row - 1, max(0, pick_row - 40), -1):
        marker = str(ws.cell(row, 1).value or "").strip()
        home = str(ws.cell(row, 2).value or "")
        if marker == "時間" or "（主）" in home or "(主)" in home:
            return row
        if "@" in marker:
            break
    return None


def find_spread_column(ws, header_row: int):
    columns = []
    if header_row:
        columns.append(header_row)
    columns.extend(range(1, 6))
    seen = set()
    for row in columns:
        if row in seen or row < 1:
            continue
        seen.add(row)
        for col in range(15, 81):
            if ws.cell(row, col).value == "讓分A":
                return col
    return None


def signed_from_display(token, home: str, header_d: str):
    number = parse_spread_token(token)
    if number is None:
        return None
    text = str(token)
    if number < 0 or re.search(r"\(\s*-", text):
        return -abs(number)
    header = str(header_d or "")
    if "受讓" in header and (not home or home in header):
        return -abs(number)
    return abs(number)


def _line_from_token(ws, header, col, raw, home, away):
    header_text = ws.cell(header, col).value
    suffix = settlement_suffix(raw)
    if col == 4 or (home and home in str(header_text or "")):
        return signed_from_display(raw, home, header_text), suffix, True
    away_signed = signed_from_display(raw, away, header_text)
    signed = None if away_signed is None else -float(away_signed)
    return signed, suffix, False


def read_latest_line(ws, pick_row: int):
    header = find_header_row(ws, pick_row)
    if header is None:
        return "", "", None, "", True
    home = strip_role(ws.cell(header, 2).value)
    away = strip_role(ws.cell(header, 3).value)
    spread_col = find_spread_column(ws, header)
    for row in range(pick_row - 1, header, -1):
        marker = str(ws.cell(row, 1).value or "").strip()
        second = str(ws.cell(row, 2).value or "").strip()
        if marker in NOTE_LABELS or marker == PICK_LABEL or second == AI_KEY:
            continue
        found = None
        for col in range(4, 16):
            raw = ws.cell(row, col).value
            points = parse_spread_token(raw)
            if points is not None and "(" in str(raw or ""):
                found = (col, raw)
                break
        if found is None and spread_col:
            raw = ws.cell(row, spread_col).value
            if isinstance(raw, (int, float)) and not isinstance(raw, bool) and _is_quarter_line(float(raw)):
                return home, away, float(raw), "", True
        if found is not None:
            signed, suffix, on_home = _line_from_token(ws, header, found[0], found[1], home, away)
            return home, away, signed, suffix, on_home
    return home, away, None, "", True


def result_below(ws, pick_row: int):
    for row in range(pick_row + 1, pick_row + 8):
        if ws.cell(row, 1).value == "比賽結果":
            return ws.cell(row, 2).value
    return None


def _apply_border(cell):
    cell.border = THIN
    cell.alignment = CENTER


def _clear_status(cell):
    cell.value = None
    cell.fill = PatternFill(fill_type=None)
    cell.font = VALUE_FONT
    _apply_border(cell)


def _add_menu(ws, cell, options):
    cleaned = []
    for item in options:
        text = str(item or "").strip()
        if text and text not in cleaned and "," not in text and '"' not in text:
            cleaned.append(text)
    if len(cleaned) < 2:
        return
    check = DataValidation(
        type="list",
        formula1='"' + ",".join(cleaned) + '"',
        allow_blank=True,
    )
    check.showErrorMessage = False
    check.showInputMessage = False
    ws.add_data_validation(check)
    check.add(cell)


def style_mine_pick(ws):
    """時段觀察的「我的推薦」置中，字比其他預測欄大一點。"""
    if ws is None:
        return
    for block in _iter_game_blocks(ws):
        header = _block_label_row(block, ws, PICK_LABEL)
        if header is None:
            continue
        label = ws.cell(header, MINE_PICK_COL)
        label.font = copy(MINE_LABEL_FONT)
        label.alignment = copy(CENTER)
        value = ws.cell(header + 1, MINE_PICK_COL)
        value.font = copy(MINE_VALUE_FONT)
        value.alignment = copy(CENTER)


def _write_side(ws, row, pick_col, saved, graded, options):
    pick_cell = ws.cell(row, pick_col, saved or None)
    pick_cell.font = MINE_VALUE_FONT if pick_col == MINE_PICK_COL else VALUE_FONT
    pick_cell.fill = PatternFill(fill_type=None)
    _apply_border(pick_cell)
    margin_cell = ws.cell(row, pick_col + 1)
    status_cell = ws.cell(row, pick_col + 2)
    if graded:
        margin_cell.value = graded["c"]
        margin_cell.font = VALUE_FONT
        margin_cell.fill = PatternFill(fill_type=None)
        _apply_border(margin_cell)
        fill, font = STATUS_STYLE[graded["d"]]
        status_cell.value = graded["d"]
        status_cell.fill = fill
        status_cell.font = font
        _apply_border(status_cell)
        return
    _clear_status(margin_cell)
    _clear_status(status_cell)
    menu = list(options)
    if saved and saved not in menu:
        menu.insert(0, saved)
    _add_menu(ws, pick_cell, menu)


def _generic_spread_header(value) -> bool:
    text = str(value or "").strip()
    if not text:
        return False
    if text in {"讓分", "受讓", "讓分A"}:
        return True
    return text.startswith(("主讓", "客讓", "主受", "客受"))


def _spread_cell(value) -> bool:
    return parse_spread_token(value) is not None and "(" in str(value or "")


def _book_key(letter):
    if not letter or letter == "A":
        return ""
    return letter


def _latest_pair(ws, header, pick_row, home_col, away_col):
    for row in range(pick_row - 1, header, -1):
        marker = str(ws.cell(row, 1).value or "").strip()
        second = str(ws.cell(row, 2).value or "").strip()
        if marker in NOTE_LABELS or marker == PICK_LABEL or second == AI_KEY:
            continue
        left = ws.cell(row, home_col).value
        right = ws.cell(row, away_col).value
        if _spread_cell(left) or _spread_cell(right):
            return left, right
    return None


def _label_spread_pair(ws, header, pick_row, home_col, away_col, home, away, suffix):
    home_header = ws.cell(header, home_col).value
    away_header = ws.cell(header, away_col).value
    if not (_generic_spread_header(home_header) or _generic_spread_header(away_header)):
        return
    latest = _latest_pair(ws, header, pick_row, home_col, away_col)
    if latest is None:
        return
    if _spread_cell(latest[0]) and not _spread_cell(latest[1]):
        home_label, away_label = f"{home}讓分{suffix}", f"{away}受讓{suffix}"
    elif _spread_cell(latest[1]) and not _spread_cell(latest[0]):
        home_label, away_label = f"{home}受讓{suffix}", f"{away}讓分{suffix}"
    else:
        return
    if _generic_spread_header(home_header):
        ws.cell(header, home_col).value = home_label
    if _generic_spread_header(away_header):
        ws.cell(header, away_col).value = away_label


def label_spread_headers(ws, pick_row: int):
    """讓分 A/B/C 與獨贏的表頭改成隊名。A 盤不加字母，B、C 保留。"""
    header = find_header_row(ws, pick_row)
    if header is None:
        return
    home = strip_role(ws.cell(header, 2).value)
    away = strip_role(ws.cell(header, 3).value)
    if not home or not away:
        return
    spread_pairs = {}
    for col in range(4, (ws.max_column or 4) + 1):
        text = str(ws.cell(header, col).value or "").strip()
        matched = SPREAD_HEADER_RE.match(text)
        if matched:
            spread_pairs.setdefault(_book_key(matched.group(2)), {})[matched.group(1)] = col
            continue
        moneyline = MONEYLINE_HEADER_RE.match(text)
        if moneyline:
            name = home if moneyline.group(1) == "主" else away
            ws.cell(header, col).value = f"{name}獨贏"
    for key, sides in spread_pairs.items():
        if "主" not in sides or "客" not in sides:
            continue
        _label_spread_pair(
            ws, header, pick_row, sides["主"], sides["客"], home, away, key
        )


def adopt_game_notes(notes, title):
    """開賽時間改了，標題會變。同一場舊標題裡的三行筆記要接到新標題。"""
    return bind_game_notes(notes, title)


def bind_game_notes(notes, title):
    """開賽時間改了，標題會變。同一場舊標題裡的筆記和推薦都接到新標題。"""
    if not isinstance(notes, dict) or not title:
        return {}
    slot = notes.get(title)
    if not isinstance(slot, dict):
        slot = {}
        notes[title] = slot
    key = _title_key(title)
    teams = teams_from_title(title)
    for other, fields in list(notes.items()):
        if other == title or not isinstance(fields, dict) or "@" not in str(other):
            continue
        if not _same_game(key, teams, _title_key(other), teams_from_title(other)):
            continue
        for label in NOTE_LABELS + (AI_KEY, MINE_KEY, LEGACY_KEY, "預測結果"):
            incoming = fields.get(label)
            if label in NOTE_LABELS:
                if not _note_text(slot.get(label)) and _note_text(incoming):
                    slot[label] = incoming
            elif not slot.get(label) and incoming:
                slot[label] = incoming
    if slot.get(MINE_KEY) and not slot.get(LEGACY_KEY):
        slot[LEGACY_KEY] = slot.get(MINE_KEY)
    return slot


def _note_rows_below(ws, pick_row):
    found = {}
    for current in range(pick_row, (ws.max_row or pick_row) + 1):
        marker = str(ws.cell(current, 1).value or "").strip()
        if current > pick_row and _title_key(marker) is not None:
            break
        if marker in NOTE_LABELS:
            found[marker] = current
    return found


def restore_written_notes(ws, title, pick_row, game_notes):
    """寫入時若新標題對不到舊筆記，從同一場舊標題或賽事筆記補回空白列。"""
    slot = adopt_game_notes(game_notes, title) if isinstance(game_notes, dict) else {}
    archive_fields = {}
    book = getattr(ws, "parent", None)
    if book is not None and "賽事筆記" in getattr(book, "sheetnames", []):
        diary = capture_diary(book["賽事筆記"])
        source = _find_note_game(read_archive_notes(book, diary), title)
        if source is not None:
            archive_fields = source["fields"]
    for label, note_row in _note_rows_below(ws, pick_row).items():
        if _note_text(_note_body(ws, note_row)):
            continue
        text = _note_text(slot.get(label)) or _note_text(archive_fields.get(label))
        if not text:
            continue
        _set_note_body(ws, note_row, text)
        if isinstance(slot, dict):
            slot[label] = text
    return slot


def render_pick(ws, title, row, game_notes, last_col=None):
    restore_written_notes(ws, title, row, game_notes)
    fill_sheet_finals(ws)
    label_spread_headers(ws, row)
    home, away, signed, suffix, on_home = read_latest_line(ws, row)
    options = menu_options(home, away, signed, suffix, on_home)
    result = result_below(ws, row)
    if not result and isinstance(game_notes, dict):
        slot = game_notes.get(title)
        if isinstance(slot, dict):
            result = slot.get("比賽結果")
    margin = resolve_home_margin(result, home, away)

    ws.row_dimensions[row].height = 32
    label = ws.cell(row, 1, PICK_LABEL)
    label.font = LABEL_FONT
    label.fill = LABEL_FILL
    _apply_border(label)
    for col, text in HEADER_LABELS:
        cell = ws.cell(row, col, text)
        cell.font = LABEL_FONT
        cell.fill = LABEL_FILL
        _apply_border(cell)

    value_row = row + 1
    ws.row_dimensions[value_row].height = 48
    ws.cell(value_row, 1).value = None
    for key, col in ((AI_KEY, 2), (MINE_KEY, 5)):
        saved = lookup_pick(game_notes, title, key)
        graded = grade_pick(saved, home, away, margin) if saved and margin is not None else None
        _write_side(ws, value_row, col, saved, graded, options)
        if saved:
            remember_pick(game_notes, title, saved, key)
        if graded:
            remember_verdict(game_notes, title, graded["d"], key)
    style_mine_pick(ws)
    return value_row + 1


def _title_above(ws, row: int):
    for current in range(row, 0, -1):
        text = str(ws.cell(current, 1).value or "").strip()
        if "@" in text and not text.startswith("賽"):
            return text
    return ""


def _note_text(value):
    text = str(value or "").strip()
    if text == "客分-主分":
        return ""
    return text


def _same_note(left, right) -> bool:
    left_text = _normalize_note_text(left)
    right_text = _normalize_note_text(right)
    return bool(left_text) and left_text == right_text


def _diary_text(diary, title) -> str:
    day = _row_date(title)
    if day is None:
        return ""
    return str((diary or {}).get(day, "") or "").strip()


def _without_diary(text, diary_text) -> str:
    text = _note_text(text)
    if text and diary_text and _same_note(text, diary_text):
        return ""
    return text


def read_archive_notes(wb, diary=None):
    """依欄名讀賽事筆記。每日心得在第 2 欄時，不能再把第 2 欄當成賽前想法。"""
    if wb is None:
        return []
    if hasattr(wb, "sheetnames"):
        if "賽事筆記" not in wb.sheetnames:
            return []
        ws = wb["賽事筆記"]
    else:
        ws = wb
    header_row, title_col = _archive_layout(ws)
    if not header_row or not title_col:
        return []
    if diary is None:
        diary = capture_diary(ws)
    columns = {label: _named_column(ws, header_row, label, create=False) for label in NOTE_LABELS}
    games = []
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        if not title or _title_key(title) is None:
            continue
        fields = {}
        for label, col in columns.items():
            fields[label] = _note_text(ws.cell(row, col).value) if col else ""
        fields["賽前想法"] = _without_diary(fields.get("賽前想法"), _diary_text(diary, title))
        games.append({
            "title": title,
            "key": _title_key(title),
            "teams": teams_from_title(title),
            "fields": fields,
        })
    return games


def harvest_period_note_fields(ws, diary=None):
    games = []
    if ws is None:
        return games
    current = None
    for row in range(1, (ws.max_row or 0) + 1):
        raw = ws.cell(row, 1).value
        text = str(raw or "").strip()
        if _title_key(text) is not None:
            current = {
                "title": text,
                "key": _title_key(text),
                "teams": teams_from_title(text),
                "fields": {label: "" for label in NOTE_LABELS},
            }
            games.append(current)
            continue
        if current is None or text not in NOTE_LABELS:
            continue
        value = _note_text(_note_body(ws, row))
        if text == "賽前想法":
            value = _without_diary(value, _diary_text(diary, current["title"]))
        current["fields"][text] = value
    return games


def _find_note_game(games, title):
    key = _title_key(title)
    teams = teams_from_title(title)
    hits = [
        game for game in games
        if _same_game(game["key"], game["teams"], key, teams)
    ]
    if len(hits) == 1:
        return hits[0]
    for game in hits:
        if game["key"] == key:
            return game
    if hits:
        return max(hits, key=lambda game: game["key"] or ())
    return None


def correct_note_columns(wb, notes):
    """舊的賽事筆記讀法仍看固定欄號。加入每日心得後，改依欄名把三行筆記讀回來。"""
    if not isinstance(notes, dict) or wb is None:
        return notes
    diary = {}
    if "賽事筆記" in getattr(wb, "sheetnames", []):
        diary = capture_diary(wb["賽事筆記"])
    archive_games = read_archive_notes(wb, diary) if "賽事筆記" in getattr(wb, "sheetnames", []) else []
    period_games = []
    if "時段觀察" in getattr(wb, "sheetnames", []):
        period_games = harvest_period_note_fields(wb["時段觀察"], diary)
    titles = [title for title in list(notes) if isinstance(title, str) and "@" in title]
    for game in period_games + archive_games:
        if game["title"] not in titles:
            titles.append(game["title"])
    for title in titles:
        period = _find_note_game(period_games, title)
        archive = _find_note_game(archive_games, title)
        if period is None and archive is None:
            continue
        slot = notes.setdefault(title, {})
        if not isinstance(slot, dict):
            continue
        for label in NOTE_LABELS:
            period_text = (period or {}).get("fields", {}).get(label, "")
            archive_text = (archive or {}).get("fields", {}).get(label, "")
            slot[label] = period_text or archive_text
    return notes


def separate_diary_thoughts(ws):
    """賽前想法若只是把當天每日心得再寫一次，清掉這份重複文字。"""
    if ws is None:
        return 0
    diary = capture_diary(ws)
    header_row, title_col = _archive_layout(ws)
    thought_col = _named_column(ws, header_row, "賽前想法", create=False) if header_row else None
    if not header_row or not title_col or not thought_col:
        return 0
    cleared = 0
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        thought = _note_text(ws.cell(row, thought_col).value)
        if thought and _same_note(thought, _diary_text(diary, title)):
            ws.cell(row, thought_col).value = None
            cleared += 1
    return cleared


def restore_period_team_headers(ws):
    """時段觀察表頭 B 欄是主隊，C 欄是客隊。依場次標題寫成固定簡稱。"""
    if ws is None:
        return 0
    fixed = 0
    for block in _iter_game_blocks(ws):
        title = str(ws.cell(block[0], 1).value or "")
        home, away = teams_from_title(title)
        header = None
        for row in block:
            if str(ws.cell(row, 1).value or "").strip() == "時間":
                header = row
                break
        if header is None or not home or not away:
            continue
        for merged in list(ws.merged_cells.ranges):
            if merged.min_row == header and merged.max_row == header and merged.min_col <= 3 and merged.max_col >= 2:
                ws.unmerge_cells(str(merged))
        home_text = f"{header_club(home)}（主）"
        away_text = header_club(away)
        if str(ws.cell(header, 2).value or "").strip() != home_text:
            ws.cell(header, 2, home_text)
            fixed += 1
        if str(ws.cell(header, 3).value or "").strip() != away_text:
            ws.cell(header, 3, away_text)
            fixed += 1
        _copy_header_style(ws, header, 3)
    return fixed


def _copy_header_style(ws, header, col):
    _copy_header_style_from(ws, header, 2, col)


def _copy_header_style_from(ws, header, source_col, col):
    source = ws.cell(header, source_col)
    target = ws.cell(header, col)
    if source.font is not None:
        target.font = copy(source.font)
    if source.fill is not None and source.fill.patternType:
        target.fill = copy(source.fill)
    if source.alignment is not None:
        target.alignment = copy(source.alignment)
    if source.border is not None:
        target.border = copy(source.border)


def restore_blank_spread_headers(ws):
    """「時間」列的讓分、受讓表頭若被清成空白，依該場最新盤口寫回隊名。"""
    if ws is None:
        return 0
    fixed = 0
    for block in _iter_game_blocks(ws):
        title = str(ws.cell(block[0], 1).value or "")
        home_name, away_name = teams_from_title(title)
        header = None
        pick_row = None
        for row in block:
            marker = str(ws.cell(row, 1).value or "").strip()
            if marker == "時間" and header is None:
                header = row
            elif marker == PICK_LABEL and pick_row is None:
                pick_row = row
        if header is None:
            continue
        home = strip_role(ws.cell(header, 2).value) or header_club(home_name or "")
        away = strip_role(ws.cell(header, 3).value) or header_club(away_name or "")
        if not home or not away:
            continue
        end = pick_row or (block[-1] + 1)
        for home_col, away_col, suffix in ((4, 5, ""), (6, 7, "B"), (8, 9, "C")):
            home_header = ws.cell(header, home_col).value
            away_header = ws.cell(header, away_col).value
            if home_header not in (None, "") and away_header not in (None, ""):
                continue
            latest = _latest_pair(ws, header, end, home_col, away_col)
            if latest is None:
                continue
            if _spread_cell(latest[0]) and not _spread_cell(latest[1]):
                home_label, away_label = f"{home}讓分{suffix}", f"{away}受讓{suffix}"
            elif _spread_cell(latest[1]) and not _spread_cell(latest[0]):
                home_label, away_label = f"{home}受讓{suffix}", f"{away}讓分{suffix}"
            else:
                continue
            style_col = home_col if home_header not in (None, "") else away_col
            if home_header in (None, "") and away_header in (None, ""):
                style_col = 2
            if home_header in (None, ""):
                ws.cell(header, home_col).value = home_label
                _copy_header_style_from(ws, header, style_col, home_col)
                fixed += 1
            if away_header in (None, ""):
                ws.cell(header, away_col).value = away_label
                _copy_header_style_from(ws, header, style_col, away_col)
                fixed += 1
        if ws.cell(header, 3).fill.patternType is None:
            _copy_header_style(ws, header, 3)
    return fixed


def restore_notes_from_archive(period, archive):
    """時段觀察空白的三行筆記，用賽事筆記同一場補回。"""
    if period is None or archive is None:
        return 0
    diary = capture_diary(archive)
    archive_games = read_archive_notes(archive, diary)
    restored = 0
    for block in _iter_game_blocks(period):
        title = str(period.cell(block[0], 1).value or "")
        source = _find_note_game(archive_games, title)
        if source is None:
            continue
        for row in block:
            label = str(period.cell(row, 1).value or "").strip()
            if label not in NOTE_LABELS:
                continue
            if _note_text(_note_body(period, row)):
                continue
            text = source["fields"].get(label, "")
            if label == "賽前想法":
                text = _without_diary(text, _diary_text(diary, title))
            if not text:
                continue
            _set_note_body(period, row, text)
            restored += 1
    return restored


def merge_picks(wb, notes):
    if not isinstance(notes, dict) or "時段觀察" not in wb.sheetnames:
        archive_into(notes, wb, seen=set())
        correct_note_columns(wb, notes)
        return notes
    ws = wb["時段觀察"]
    seen = set()
    current = ""
    for row in range(1, (ws.max_row or 0) + 1):
        marker = ws.cell(row, 1).value
        text = str(marker or "").strip()
        if "@" in text and not text.startswith("賽"):
            current = text
        if marker == PICK_LABEL and current:
            seen.add(current)
            slot = notes.setdefault(current, {})
            if not isinstance(slot, dict):
                continue
            if str(ws.cell(row, 2).value or "") == AI_KEY:
                slot[AI_KEY] = base_pick(ws.cell(row + 1, 2).value)
                slot[MINE_KEY] = base_pick(ws.cell(row + 1, 5).value)
                slot[LEGACY_KEY] = slot[MINE_KEY]
                status = ws.cell(row + 1, 7).value or ws.cell(row + 1, 4).value
            else:
                slot[MINE_KEY] = base_pick(ws.cell(row, 2).value)
                slot[LEGACY_KEY] = slot[MINE_KEY]
                status = ws.cell(row, 4).value
            if status in (SUCCESS, FAIL, PUSH):
                slot["預測結果"] = status
    archive_into(notes, wb, seen)
    correct_note_columns(wb, notes)
    return notes


def _archive_layout(ws):
    header_row = None
    title_col = None
    for row in range(1, 8):
        found = False
        for col in range(1, (ws.max_column or 1) + 1):
            value = ws.cell(row, col).value
            if value in NOTE_LABELS:
                header_row = row
                found = True
            if value in ("場次", "比賽", "標題"):
                title_col = col
        if found:
            break
    if header_row and title_col is None:
        title_col = 1
    return header_row, title_col


def _named_column(ws, header_row: int, name: str, create: bool):
    last = ws.max_column or 1
    for col in range(1, last + 1):
        if ws.cell(header_row, col).value == name:
            return col
    if not create:
        return None
    col = last + 1
    cell = ws.cell(header_row, col, name)
    sample = None
    for existing in range(1, last + 1):
        if ws.cell(header_row, existing).value in NOTE_LABELS:
            sample = ws.cell(header_row, existing)
            break
    if sample is None:
        cell.font = LABEL_FONT
    else:
        cell.font = copy(sample.font)
        cell.fill = copy(sample.fill)
        cell.alignment = copy(sample.alignment)
        cell.border = copy(sample.border)
    return col


def _row_date(title):
    match = DATE_AT_START.match(str(title or ""))
    if not match:
        return None
    return (int(match.group(1)), int(match.group(2)))


def _text_units(text) -> int:
    units = 0
    for char in str(text or ""):
        units += 2 if ord(char) > 0x2E80 else 1
    return units


def _wrapped_lines(text, width: float) -> int:
    usable = max(4.0, float(width) - 1.0)
    raw = "" if text is None else str(text).replace("\r\n", "\n")
    if raw.strip() == "":
        return 1
    lines = 0
    for para in raw.split("\n"):
        units = _text_units(para)
        lines += 1 if units == 0 else max(1, math.ceil(units / usable))
    return lines


def _column_width(ws, col: int) -> float:
    letter = ws.cell(1, col).column_letter
    width = ws.column_dimensions[letter].width
    if not isinstance(width, (int, float)) or width < 16:
        width = 32
        ws.column_dimensions[letter].width = width
    return float(width)


def _with_bottom(cell, side):
    current = cell.border
    cell.border = Border(
        left=current.left,
        right=current.right,
        top=current.top,
        bottom=side,
    )


def _needed_height(cell, width: float) -> float:
    size = cell.font.size if isinstance(getattr(cell.font, "size", None), (int, float)) else 11
    lines = _wrapped_lines(cell.value, width)
    # 手機 Excel 會把最後一行裁掉，多留一行的高度。
    if str(cell.value or "").strip() and lines >= 2:
        lines += 1
    return min(409, lines * (float(size) + 4) + 4)


def _diary_column(ws):
    header_row, _title_col = _archive_layout(ws)
    if not header_row:
        return None, None
    return header_row, _named_column(ws, header_row, DIARY_HEADER, create=False)


def _prefer_diary(current, saved) -> str:
    current = str(current or "").strip()
    saved = str(saved or "").strip()
    if not saved or saved in current:
        return current
    if not current or current in saved:
        return saved
    return saved + "\n" + current


def _merge_saved_diary(saved, captured):
    merged = dict(saved or {})
    for day, text in (captured or {}).items():
        merged[day] = _prefer_diary(merged.get(day, ""), text)
    return merged


def capture_diary(ws):
    """依日期留下每日心得。合併儲存格的文字在左上角。"""
    header_row, title_col = _archive_layout(ws)
    _header, diary = _diary_column(ws)
    if not header_row or not title_col or not diary:
        return {}
    saved = {}
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        day = _row_date(ws.cell(row, title_col).value)
        if day is None:
            continue
        text = str(ws.cell(row, diary).value or "").strip()
        if text:
            saved[day] = _prefer_diary(saved.get(day, ""), text)
    return saved


def restore_diary(ws, saved):
    """把記下來的每日心得寫回該天第一場。沒有新內容時不覆蓋。"""
    if not saved:
        return
    release_diary_merges(ws)
    header_row, title_col = _archive_layout(ws)
    _header, diary = _diary_column(ws)
    if not header_row or not title_col or not diary:
        return
    groups = {}
    order = []
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        day = _row_date(ws.cell(row, title_col).value)
        if day is None:
            continue
        if day not in groups:
            order.append(day)
            groups[day] = []
        groups[day].append(row)
    for day in order:
        rows = groups[day]
        current = ""
        for row in rows:
            current = _prefer_diary(current, ws.cell(row, diary).value)
        kept = _prefer_diary(current, saved.get(day, ""))
        if not kept:
            continue
        ws.cell(rows[0], diary, kept)
        for row in rows[1:]:
            if str(ws.cell(row, diary).value or "").strip() == kept:
                ws.cell(row, diary, None)


def release_diary_merges(ws):
    """拆開每日心得的合併。文字留在該天第一場，避免刪列或排序時丟字。"""
    _header_row, diary = _diary_column(ws)
    if not diary:
        return
    for merged in list(ws.merged_cells.ranges):
        if merged.min_col == diary and merged.max_col == diary:
            ws.unmerge_cells(str(merged))


def merge_daily_diary(ws, dated, diary_col, saved=None):
    """同一天的每日心得合成一格。"""
    if not diary_col or not dated:
        return
    groups = []
    current = []
    current_day = None
    for row, day in dated:
        if current and day != current_day:
            groups.append((current_day, current))
            current = []
        current.append(row)
        current_day = day
    if current:
        groups.append((current_day, current))
    fitted = THOUGHT_WIDTH * 11.0 / DIARY_FONT.size
    saved = saved or {}
    for day, rows in groups:
        parts = []
        for row in rows:
            text = str(ws.cell(row, diary_col).value or "").strip()
            if text and text not in parts:
                parts.append(text)
        kept = _prefer_diary("\n".join(parts), saved.get(day, ""))
        top = ws.cell(rows[0], diary_col, kept or None)
        top.font = DIARY_FONT
        top.alignment = DIARY_ALIGN
        top.fill = DIARY_FILL
        for row in rows[1:]:
            cell = ws.cell(row, diary_col, None)
            cell.fill = DIARY_FILL
            cell.font = DIARY_FONT
            cell.alignment = DIARY_ALIGN
        if len(rows) >= 2:
            ws.merge_cells(
                start_row=rows[0],
                start_column=diary_col,
                end_row=rows[-1],
                end_column=diary_col,
            )
        if not parts:
            continue
        needed = _needed_height(top, fitted)
        total = sum(ws.row_dimensions[row].height or 18 for row in rows)
        if needed > total:
            last = rows[-1]
            ws.row_dimensions[last].height = (ws.row_dimensions[last].height or 18) + (needed - total)


def repair_note_lines(ws, diary=None):
    """刪列或排序後，把每天的粗底線和每日心得合併畫回正確位置。"""
    diary = _merge_saved_diary(diary, capture_diary(ws))
    release_diary_merges(ws)
    header_row, title_col = _archive_layout(ws)
    if not header_row or not title_col:
        return
    last_col = 1
    for col in range(1, (ws.max_column or 1) + 1):
        if ws.cell(header_row, col).value not in (None, ""):
            last_col = col
    dated = []
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        day = _row_date(title) if title else None
        if day is not None:
            dated.append((row, day))
    boundaries = set()
    for index, (row, day) in enumerate(dated):
        nxt = dated[index + 1][1] if index + 1 < len(dated) else None
        if day != nxt:
            boundaries.add(row)
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        if not title:
            continue
        side = THICK_BOTTOM if row in boundaries else None
        for col in range(1, last_col + 1):
            cell = ws.cell(row, col)
            current = cell.border.bottom.style if cell.border.bottom is not None else None
            if side is None and current != "thick":
                continue
            _with_bottom(cell, side if side is not None else Side())
    _header_row, diary_col = _diary_column(ws)
    merge_daily_diary(ws, dated, diary_col, diary)


def fit_note_archive(ws, diary=None):
    """賽前想法、比賽結果依文字換行並調整列高，每天最後一列畫粗底線。"""
    diary = _merge_saved_diary(diary, capture_diary(ws))
    release_diary_merges(ws)
    arrange_note_columns(ws)
    header_row, title_col = _archive_layout(ws)
    if not header_row or not title_col:
        return
    note_cols = []
    last_col = 1
    for col in range(1, (ws.max_column or 1) + 1):
        value = ws.cell(header_row, col).value
        if value not in (None, ""):
            last_col = col
        if value in NOTE_HEADERS:
            note_cols.append(col)
    if not note_cols:
        note_cols = [2, 3]
        last_col = max(last_col, 3)
    widths = {}
    for col in note_cols:
        header_name = str(ws.cell(header_row, col).value or "").strip()
        letter = get_column_letter(col)
        if header_name in ("賽前想法", "賽後想法", DIARY_HEADER):
            ws.column_dimensions[letter].width = THOUGHT_WIDTH
            widths[col] = THOUGHT_WIDTH
        elif header_name == "賽前預測":
            ws.column_dimensions[letter].width = PICK_WIDTH
            widths[col] = PICK_WIDTH
        elif header_name == "預測結果":
            ws.column_dimensions[letter].width = VERDICT_WIDTH
            widths[col] = VERDICT_WIDTH
            ws.cell(header_row, col).alignment = CENTER
        else:
            widths[col] = _column_width(ws, col)
    title_letter = get_column_letter(title_col)
    ws.column_dimensions[title_letter].width = TITLE_WIDTH
    header = ws.cell(header_row, title_col)
    header.font = Font(bold=True, size=14, color="1F4E79")
    header.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    dated = []
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title_cell = ws.cell(row, title_col)
        title = str(title_cell.value or "").strip()
        if title:
            shown = format_archive_title(title)
            if shown != title:
                title_cell.value = shown
                title = shown
            title_cell.font = TITLE_FONT
            title_cell.alignment = TITLE_ALIGN
        if not title:
            continue
        day = _row_date(title)
        if day is not None:
            dated.append((row, day))
        height = _needed_height(title_cell, TITLE_WIDTH)
        for col in note_cols:
            cell = ws.cell(row, col)
            header_name = str(ws.cell(header_row, col).value or "").strip()
            if header_name == "賽前預測":
                cell.font = PICK_FONT
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                fitted = widths[col] * 11.0 / PICK_FONT.size
            elif header_name == "預測結果":
                cell.alignment = CENTER
                fitted = widths[col]
            elif header_name == DIARY_HEADER:
                cell.font = DIARY_FONT
                cell.alignment = DIARY_ALIGN
                cell.fill = DIARY_FILL
                continue
            else:
                cell.alignment = NOTE_ALIGN
                fitted = widths[col]
            height = max(height, _needed_height(cell, fitted))
        ws.row_dimensions[row].height = height
    boundaries = set()
    for index, (row, day) in enumerate(dated):
        nxt = dated[index + 1][1] if index + 1 < len(dated) else None
        if day != nxt:
            boundaries.add(row)
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        if not title:
            continue
        side = THICK_BOTTOM if row in boundaries else None
        for col in range(1, last_col + 1):
            cell = ws.cell(row, col)
            current = cell.border.bottom.style if cell.border.bottom is not None else None
            if side is None and current != "thick":
                continue
            _with_bottom(cell, side if side is not None else Side())
    _header_row, diary_col = _diary_column(ws)
    merge_daily_diary(ws, dated, diary_col, diary)


def archive_into(notes, wb, seen):
    if not isinstance(notes, dict) or "賽事筆記" not in wb.sheetnames:
        return
    ws = wb["賽事筆記"]
    header_row, title_col = _archive_layout(ws)
    if not header_row:
        return
    ai_col = _named_column(ws, header_row, AI_KEY, create=False)
    mine_col = _named_column(ws, header_row, MINE_KEY, create=False)
    legacy_col = _named_column(ws, header_row, LEGACY_KEY, create=False)
    if not ai_col and not mine_col and not legacy_col:
        return
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        if not title or title in seen:
            continue
        slot = notes.setdefault(title, {})
        if not isinstance(slot, dict):
            continue
        if ai_col and not slot.get(AI_KEY):
            slot[AI_KEY] = base_pick(ws.cell(row, ai_col).value)
        mine = base_pick(ws.cell(row, mine_col).value) if mine_col else ""
        if not mine and legacy_col:
            mine = base_pick(ws.cell(row, legacy_col).value)
        if mine and not slot.get(MINE_KEY):
            slot[MINE_KEY] = mine
            slot[LEGACY_KEY] = mine


def _season_key(month, day, hour=0, minute=0):
    year = 2026 if int(month) >= 7 else 2027
    return (year, int(month), int(day), int(hour), int(minute))


def _title_key(text):
    match = TITLE_STAMP.match(str(text or "").strip())
    if not match:
        return None
    return _season_key(*match.groups())


def _quote_key(text, title_key):
    """水位列的時間。Excel 常把舊水位存成日期，畫面卻顯示成 11-30 02:02。"""
    if isinstance(text, datetime):
        return (text.year, text.month, text.day, text.hour, text.minute)
    if isinstance(text, date):
        return (text.year, text.month, text.day, 0, 0)
    raw = str(text or "").strip()
    iso = re.match(
        r"^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::\d{2})?)?$",
        raw,
    )
    if iso:
        year, month, day, hour, minute = iso.groups()
        return (int(year), int(month), int(day), int(hour or 0), int(minute or 0))
    match = QUOTE_STAMP.match(raw)
    if not match:
        return None
    month, day, hour, minute = match.groups()
    if month is None:
        if title_key is None:
            return (0, 0, 0, int(hour), int(minute))
        return (title_key[0], title_key[1], title_key[2], int(hour), int(minute))
    return _season_key(month, day, hour, minute)


def _snapshot_row(ws, row, max_col):
    cells = []
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cells.append({
            "value": cell.value,
            "font": copy(cell.font),
            "fill": copy(cell.fill),
            "border": copy(cell.border),
            "alignment": copy(cell.alignment),
            "number_format": cell.number_format,
            "comment": copy(cell.comment) if cell.comment is not None else None,
        })
    return cells, ws.row_dimensions[row].height


def _write_snapshot(ws, row, cells, height):
    _unmerge_row(ws, row)
    for col, data in enumerate(cells, 1):
        cell = ws.cell(row, col)
        # value 是 None 時，cell(row, col, None) 不會清掉舊值，排序後舊資料會留在原格。
        cell.value = data["value"]
        cell.font = data["font"]
        cell.fill = data["fill"]
        cell.border = data["border"]
        cell.alignment = data["alignment"]
        cell.number_format = data["number_format"]
        cell.comment = copy(data["comment"]) if data.get("comment") is not None else None
    ws.row_dimensions[row].height = height


def _permute_rows(ws, order):
    """order 是舊列號由上到下的新順序。"""
    if order == list(range(1, len(order) + 1)):
        _drop_rows_after(ws, len(order))
        return
    max_col = ws.max_column or 1
    snaps = {row: _snapshot_row(ws, row, max_col) for row in order}
    mapping = {old: new for new, old in enumerate(order, 1)}
    merges = list(ws.merged_cells.ranges)
    for merged in merges:
        for row in range(merged.min_row, merged.max_row + 1):
            for col in range(merged.min_col, merged.max_col + 1):
                ws.cell(row, col)
        ws.unmerge_cells(str(merged))
    for new_row, old_row in enumerate(order, 1):
        cells, height = snaps[old_row]
        _write_snapshot(ws, new_row, cells, height)
    for merged in merges:
        rows = list(range(merged.min_row, merged.max_row + 1))
        if any(row not in mapping for row in rows):
            continue
        mapped = [mapping[row] for row in rows]
        if max(mapped) - min(mapped) + 1 != len(mapped):
            continue
        _hoist_merged_value(
            ws, min(mapped), max(mapped), merged.min_col, merged.max_col
        )
        ws.merge_cells(
            start_row=min(mapped),
            start_column=merged.min_col,
            end_row=max(mapped),
            end_column=merged.max_col,
        )
    _remap_validations(ws, mapping)
    _drop_rows_after(ws, len(order))


def _drop_rows_after(ws, last_kept):
    extra = (ws.max_row or 0) - last_kept
    if last_kept < 1 or extra <= 0:
        return
    for merged in list(ws.merged_cells.ranges):
        if merged.max_row > last_kept:
            for row in range(merged.min_row, merged.max_row + 1):
                for col in range(merged.min_col, merged.max_col + 1):
                    ws.cell(row, col)
            ws.unmerge_cells(str(merged))
    ws.delete_rows(last_kept + 1, extra)


def _shift_chart_rows(ws, deleted=None, insert_at=None, amount=0):
    deleted = deleted or set()
    for chart in getattr(ws, "_charts", []):
        anchor_row = _chart_anchor_row(chart)
        if not anchor_row:
            continue
        if deleted:
            shift = sum(1 for row in deleted if row < anchor_row)
            if shift:
                _set_chart_anchor_row(chart, anchor_row - shift)
        elif insert_at and amount and anchor_row >= insert_at:
            _set_chart_anchor_row(chart, anchor_row + amount)


def _release_merges(ws):
    """先解開合併並把內容留在原格，刪列或插列後才能把合併移到新列號。"""
    saved = []
    for merged in list(ws.merged_cells.ranges):
        saved.append((merged.min_row, merged.max_row, merged.min_col, merged.max_col))
        for row in range(merged.min_row, merged.max_row + 1):
            for col in range(merged.min_col, merged.max_col + 1):
                ws.cell(row, col)
        ws.unmerge_cells(str(merged))
    return saved


def _restore_merges(ws, saved, row_map):
    last = ws.max_row or 0
    for min_row, max_row, min_col, max_col in saved:
        mapped = []
        for row in range(min_row, max_row + 1):
            new_row = row_map(row)
            if new_row is None:
                mapped = []
                break
            mapped.append(new_row)
        if not mapped or min(mapped) < 1 or max(mapped) > last:
            continue
        if max(mapped) - min(mapped) + 1 != len(mapped):
            continue
        _hoist_merged_value(ws, min(mapped), max(mapped), min_col, max_col)
        ws.merge_cells(
            start_row=min(mapped),
            start_column=min_col,
            end_row=max(mapped),
            end_column=max_col,
        )


def _delete_rows_keep_merges(ws, start, count):
    """刪列時合併範圍跟著保留列移動，避免後面的「時間」列落到舊的筆記合併上。"""
    if ws is None or count <= 0 or start < 1:
        return
    last = ws.max_row or 0
    deleted = set(range(start, start + count))
    saved = _release_merges(ws)
    _shift_chart_rows(ws, deleted=deleted)
    ws.delete_rows(start, count)

    def row_map(row):
        if row in deleted:
            return None
        if row > start + count - 1:
            return row - count
        return row

    mapping = {}
    for row in range(1, last + 1):
        mapped = row_map(row)
        if mapped is not None:
            mapping[row] = mapped
    _remap_validations(ws, mapping)
    _restore_merges(ws, saved, row_map)


def _insert_rows_keep_merges(ws, idx, amount):
    """插入列時合併範圍跟著原本的列下移。"""
    if ws is None or amount <= 0 or idx < 1:
        return
    last = ws.max_row or 0
    saved = _release_merges(ws)
    ws.insert_rows(idx, amount)
    _shift_chart_rows(ws, insert_at=idx, amount=amount)

    def row_map(row):
        if row >= idx:
            return row + amount
        return row

    mapping = {row: row_map(row) for row in range(1, last + 1)}
    _remap_validations(ws, mapping)
    _restore_merges(ws, saved, row_map)


def _hoist_merged_value(ws, min_row, max_row, min_col, max_col):
    """合併會丟掉左上角以外的文字，先把內容搬到左上角。"""
    for col in range(min_col, max_col + 1):
        found = None
        for row in range(min_row, max_row + 1):
            value = ws.cell(row, col).value
            if value not in (None, "") and str(value).strip():
                found = (row, value)
                break
        if found and found[0] != min_row:
            ws.cell(min_row, col, found[1])
            ws.cell(found[0], col, None)


def _remap_validations(ws, mapping):
    for item in list(ws.data_validations.dataValidation):
        ranges = getattr(item.sqref, "ranges", None) or [CellRange(str(item.sqref))]
        pieces = []
        for ref in ranges:
            current = ref if isinstance(ref, CellRange) else CellRange(str(ref))
            rows = []
            kept = True
            for row in range(current.min_row, current.max_row + 1):
                if row not in mapping:
                    kept = False
                    break
                rows.append(mapping[row])
            if not kept or max(rows) - min(rows) + 1 != len(set(rows)):
                pieces.append(str(current))
                continue
            start = f"{get_column_letter(current.min_col)}{min(rows)}"
            end = f"{get_column_letter(current.max_col)}{max(rows)}"
            pieces.append(start if start == end else f"{start}:{end}")
        item.sqref = " ".join(pieces)


def _display_key(key):
    """日期新的在上，同一天開賽早的在上。"""
    year, month, day, hour, minute = key
    return (-year, -month, -day, hour, minute)


def _banner_text(value):
    if not isinstance(value, str):
        return value
    text = value.replace("時間由新到舊", "日期由新到舊，場次由早到晚")
    return text.replace("時間由舊到新", "日期由新到舊，場次由早到晚")


def _normalize_block(ws, rows, title_key):
    """水位全部留在「時間」和「賽前預測」之間，並由舊到新。"""
    header_at = None
    for index, row in enumerate(rows):
        if str(ws.cell(row, 1).value or "").strip() == "時間":
            header_at = index
            break
    if header_at is None:
        return rows
    quotes = []
    tail = []
    for row in rows[header_at + 1:]:
        raw = ws.cell(row, 1).value
        marker = str(raw or "").strip()
        if marker not in QUOTE_STOPS and _quote_key(raw, title_key) is not None:
            quotes.append(row)
        else:
            tail.append(row)
    quotes.sort(key=lambda row: _quote_key(ws.cell(row, 1).value, title_key))
    return rows[:header_at + 1] + quotes + tail


_TEAM_TOKEN = r"(?:76人|[\u4e00-\u9fff]{1,8})"
_RESULT_CLUB = re.compile(rf"[（(](客|主)[)）]\s*({_TEAM_TOKEN})")


def _note_groups(ws, rows):
    groups = []
    current = None
    for row in rows:
        marker = str(ws.cell(row, 1).value or "").strip()
        if marker == "賽前想法":
            if current:
                groups.append(current)
            current = [row]
        elif current is not None and marker in ("比賽結果", "賽後想法", ""):
            current.append(row)
        elif current is not None:
            groups.append(current)
            current = None
    if current:
        groups.append(current)
    return groups


def _split_extra_notes(ws, rows):
    """筆記裡的客隊、主隊對不上這場時，整段移走。第一段也一樣。"""
    title = str(ws.cell(rows[0], 1).value or "") if rows else ""
    home, away = teams_from_title(title)
    foreign = []
    for group in _note_groups(ws, rows):
        pairs = _matchup_pairs(ws, group)
        if not pairs:
            continue
        owns_all = all(
            same_team(host, home) and same_team(guest, away)
            for guest, host in pairs
        )
        if not owns_all:
            foreign.append(group)
    if not foreign:
        return rows, []
    foreign_ids = {row for group in foreign for row in group}
    kept = [row for row in rows if row not in foreign_ids]
    return kept, foreign


_RESULT_SEGMENT = re.compile(r"[（(]客[)）].*?(?=[（(]客[)）]|$)")


def _clubs_in_rows(ws, rows):
    found = []
    for row in rows:
        for col in range(1, 8):
            text = str(ws.cell(row, col).value or "")
            found.extend(_RESULT_CLUB.findall(text))
    return found


def _matchup_pairs(ws, rows):
    pairs = []
    for row in rows:
        for col in range(1, 8):
            text = str(ws.cell(row, col).value or "")
            for segment in _RESULT_SEGMENT.findall(text):
                clubs = _RESULT_CLUB.findall(segment)
                guest = next((name for role, name in clubs if role == "客"), "")
                host = next((name for role, name in clubs if role == "主"), "")
                if guest and host and (guest, host) not in pairs:
                    pairs.append((guest, host))
    return pairs


def _result_texts(ws, rows):
    texts = []
    for row in rows:
        for col in range(1, 8):
            text = str(ws.cell(row, col).value or "").strip()
            if text and _RESULT_CLUB.search(text):
                texts.append(text)
    return texts


def _block_contains_texts(ws, block, texts):
    blob = "\n".join(
        str(ws.cell(row, col).value or "")
        for row in block
        for col in range(1, 8)
    )
    return all(text in blob for text in texts)


def _assign(cell, value):
    """合併儲存格除了左上角以外不能寫值。"""
    if type(cell).__name__ == "MergedCell":
        return
    cell.value = value


def _blank_rows(ws, rows):
    last = ws.max_column or 1
    for row in rows:
        for col in range(1, last + 1):
            _assign(ws.cell(row, col), None)


def _compact(text):
    return re.sub(r"\s+", "", str(text or ""))


def _collapse_repeat(value):
    """同一個儲存格把比分寫了兩遍時，只留一遍。"""
    if not isinstance(value, str):
        return value
    raw = value.strip()
    compact = _compact(raw)
    if len(compact) < 2 or len(compact) % 2:
        return value
    half = compact[: len(compact) // 2]
    if compact != half + half or not _RESULT_CLUB.search(raw):
        return value
    seen = 0
    kept = []
    for char in raw:
        if char.isspace():
            kept.append(char)
            continue
        if seen < len(half) and char == half[seen]:
            kept.append(char)
            seen += 1
            if seen == len(half):
                return "".join(kept).strip()
        else:
            return value
    return value


def _row_body(ws, row):
    last = max(ws.max_column or 2, 2)
    parts = []
    for col in range(2, last + 1):
        text = ws.cell(row, col).value
        if isinstance(text, str) and text.strip():
            parts.append(text.strip())
    return "\n".join(parts)


def _clear_body(ws, row):
    last = max(ws.max_column or 2, 2)
    for col in range(2, last + 1):
        _assign(ws.cell(row, col), None)


def _dedupe_note_rows(ws, rows):
    """賽後想法若只是把比賽結果再寫一次，清掉後面那份。"""
    for group in _note_groups(ws, rows):
        result_row = None
        after_row = None
        for row in group:
            marker = str(ws.cell(row, 1).value or "").strip()
            if marker == "比賽結果":
                result_row = row
            elif marker == "賽後想法":
                after_row = row
        if result_row is not None:
            last = max(ws.max_column or 2, 2)
            for col in range(2, last + 1):
                cell = ws.cell(result_row, col)
                collapsed = _collapse_repeat(cell.value)
                if collapsed != cell.value:
                    _assign(cell, collapsed or None)
        if result_row is None or after_row is None:
            continue
        result_body = _compact(_row_body(ws, result_row))
        after_body = _compact(_row_body(ws, after_row))
        repeated = after_body in (result_body, result_body + result_body) or (
            after_body and result_body and after_body in result_body
        )
        if result_body and repeated:
            _clear_body(ws, after_row)


def _block_matching_notes(ws, blocks, rows):
    pairs = _matchup_pairs(ws, rows)
    if len(pairs) != 1:
        return None
    guest, host = pairs[0]
    for block in blocks:
        title = str(ws.cell(block[0], 1).value or "")
        home, away = teams_from_title(title)
        if same_team(host, home) and same_team(guest, away):
            return block
    return None


def _drop_unmatched_note(ws, rows):
    """對不上任何一場時，清掉文字，留下賽前想法、比賽結果、賽後想法。"""
    for row in rows:
        marker = str(ws.cell(row, 1).value or "").strip()
        if marker in ("賽前想法", "比賽結果", "賽後想法"):
            _clear_body(ws, row)
        else:
            for col in range(1, (ws.max_column or 1) + 1):
                _assign(ws.cell(row, col), None)


def _normalize_note_text(text):
    value = str(text or "")
    for old in ("塞爾提克", "賽爾提克", "賽爾蒂克"):
        value = value.replace(old, "塞爾蒂克")
    return value.strip()


def _note_body(ws, row):
    last = max(ws.max_column or 2, 2)
    parts = []
    for col in range(2, min(last, 8) + 1):
        value = ws.cell(row, col).value
        if isinstance(value, str) and value.strip():
            parts.append(value.strip())
    return _normalize_note_text(" ".join(parts))


def _is_placeholder_result(text):
    compact = _compact(text).replace("－", "-").replace("—", "-")
    return compact in {"客分-主分", "客分主分"}


def _score_items(text):
    items = []
    current = ""
    for segment in _RESULT_SEGMENT.findall(_normalize_note_text(text)):
        clubs = _RESULT_CLUB.findall(segment)
        guest = next((name for role, name in clubs if role == "客"), "")
        host = next((name for role, name in clubs if role == "主"), "")
        if guest and host and re.search(r"\d", segment):
            if current:
                items.append(current.strip())
            current = segment.strip()
        elif current:
            current += segment.strip()
    if current:
        items.append(current.strip())
    return items


def _team_aliases(full):
    aliases = [full]
    if len(full) >= 3:
        aliases.append(full[-3:])
    if len(full) >= 2:
        aliases.append(full[-2:])
    return [alias for alias in aliases if len(alias) >= 2]


def _mentioned_teams(text, roster):
    raw = _normalize_note_text(text)
    pairs = []
    for full in sorted(set(roster), key=len, reverse=True):
        for alias in _team_aliases(full):
            pairs.append((alias, full))
    pairs.sort(key=lambda item: len(item[0]), reverse=True)
    occupied = [False] * (len(raw) + 1)
    found = []
    for alias, full in pairs:
        start = 0
        while True:
            at = raw.find(alias, start)
            if at < 0:
                break
            end = at + len(alias)
            if not any(occupied[at:end]):
                for index in range(at, end):
                    occupied[index] = True
                if not any(same_team(full, got) for got in found):
                    found.append(full)
                break
            start = at + 1
    return found


def _note_fits(text, block, roster):
    mentioned = _mentioned_teams(text, roster)
    if not mentioned:
        return False
    home, away = block["teams"]
    return all(same_team(name, home) or same_team(name, away) for name in mentioned)


def _best_note_block(text, blocks):
    mentioned = _mentioned_teams(text, [name for block in blocks for name in block["teams"]])
    if not mentioned:
        return None
    ranked = []
    for block in blocks:
        home, away = block["teams"]
        if not all(same_team(name, home) or same_team(name, away) for name in mentioned):
            continue
        present = any(_normalize_note_text(got) == _normalize_note_text(text) for got in block["texts"])
        ranked.append((len(mentioned), present, -block["rows"][0], block))
    if not ranked:
        return None
    ranked.sort(reverse=True)
    return ranked[0][3]


def _set_note_body(ws, row, text):
    if row is None:
        return
    locked = set()
    for merged in ws.merged_cells.ranges:
        if merged.min_row <= row <= merged.max_row:
            for col in range(max(merged.min_col, 2), min(merged.max_col, 8) + 1):
                if not (row == merged.min_row and col == merged.min_col):
                    locked.add(col)
    for col in range(2, 9):
        if col in locked:
            continue
        _assign(ws.cell(row, col), text if col == 2 else None)


def _recommendation_keys(ws, rows):
    """這一場 AI推薦、我的推薦實際選到的句子。"""
    header = None
    for row in rows:
        if str(ws.cell(row, 1).value or "").strip() == PICK_LABEL:
            header = row
            break
    if header is None:
        return set()
    columns = []
    for col in range(2, 8):
        name = str(ws.cell(header, col).value or "").strip()
        if name in (AI_KEY, MINE_KEY, LEGACY_KEY):
            columns.append(col)
    if not columns:
        columns = [2, 5]
    value_row = None
    seen = False
    for row in rows:
        if row == header:
            seen = True
            continue
        if not seen:
            continue
        marker = str(ws.cell(row, 1).value or "").strip()
        if marker in NOTE_LABELS or marker in QUOTE_STOPS or _title_key(marker) is not None:
            break
        value_row = row
        break
    if value_row is None:
        return set()
    keys = set()
    for col in columns:
        value = ws.cell(value_row, col).value
        if not isinstance(value, str) or not value.strip():
            continue
        text = value.strip()
        if parse_pick(text):
            keys.add(_compact(text))
            base = base_pick(text)
            if base:
                keys.add(_compact(base))
    return keys


def _is_pick_echo(text, keys):
    raw = _compact(text)
    if not raw or not keys:
        return False
    if raw in keys:
        return True
    base = _compact(base_pick(text))
    return bool(base) and base in keys


def clear_recommendation_echoes(ws):
    """選項只留在我的推薦，不要抄進賽前想法或賽後想法。"""
    last = ws.max_row or 1
    blocks = []
    current = None
    for row in range(1, last + 1):
        text = str(ws.cell(row, 1).value or "").strip()
        if _title_key(text) is not None:
            current = [row]
            blocks.append(current)
            continue
        if current is not None:
            current.append(row)
    for rows in blocks:
        keys = _recommendation_keys(ws, rows)
        if not keys:
            continue
        for row in rows:
            marker = str(ws.cell(row, 1).value or "").strip()
            if marker not in ("賽前想法", "賽後想法"):
                continue
            if _is_pick_echo(_note_body(ws, row), keys):
                _set_note_body(ws, row, None)


ABBR_NAME = {
    "ATL": "老鷹", "BOS": "塞爾蒂克", "BKN": "籃網", "CHA": "黃蜂",
    "CHI": "公牛", "CLE": "騎士", "DAL": "獨行俠", "DEN": "金塊",
    "DET": "活塞", "GS": "勇士", "GSW": "勇士", "HOU": "火箭",
    "IND": "溜馬", "LAC": "快艇", "LAL": "湖人", "MEM": "灰熊",
    "MIA": "熱火", "MIL": "公鹿", "MIN": "灰狼", "NO": "鵜鶘",
    "NOP": "鵜鶘", "NY": "尼克", "NYK": "尼克", "OKC": "雷霆",
    "ORL": "魔術", "PHI": "76人", "PHX": "太陽", "POR": "拓荒者",
    "SAC": "國王", "SA": "馬刺", "SAS": "馬刺", "TOR": "暴龍",
    "UTA": "爵士", "UTAH": "爵士", "WAS": "巫師", "WSH": "巫師",
}
_FINALS_CACHE = None


def _cover_tail(margin, home_spread):
    """正的 home_spread 代表主隊讓分。過盤指讓分方有過。"""
    if home_spread is None:
        return ""
    spread = float(home_spread)
    if spread > 0:
        diff = float(margin) - spread
    elif spread < 0:
        diff = -float(margin) - abs(spread)
    else:
        diff = float(margin)
    if abs(diff) < 0.01:
        return "，讓分走盤"
    if diff > 0:
        return "，讓分過盤"
    return "，讓分沒過"


def result_sentence(home, away, home_score, away_score, home_spread=None):
    margin = int(home_score) - int(away_score)
    if margin > 0:
        who = f"（主）{home}贏{margin}分"
    elif margin < 0:
        who = f"（客）{away}贏{-margin}分"
    else:
        who = "平手"
    return (
        f"（客）{away}{int(away_score)}/（主）{home}{int(home_score)}，"
        f"{who}{_cover_tail(margin, home_spread)}"
    )


def finals_from_scoreboard(payload):
    finals = []
    for event in payload.get("events") or []:
        competitions = event.get("competitions") or []
        if not competitions:
            continue
        comp = competitions[0]
        status = (comp.get("status") or {}).get("type") or {}
        if not status.get("completed"):
            continue
        home = away = None
        home_score = away_score = None
        for side in comp.get("competitors") or []:
            abbr = str((side.get("team") or {}).get("abbreviation") or "").upper()
            name = ABBR_NAME.get(abbr)
            try:
                score = int(side.get("score"))
            except (TypeError, ValueError):
                score = None
            if side.get("homeAway") == "home":
                home, home_score = name, score
            else:
                away, away_score = name, score
        if home and away and home_score is not None and away_score is not None:
            finals.append({
                "home": home,
                "away": away,
                "home_score": home_score,
                "away_score": away_score,
            })
    return finals


def _closing_home_spread(ws, rows):
    pick_row = None
    for row in rows:
        marker = str(ws.cell(row, 1).value or "").strip()
        if marker == PICK_LABEL or marker in NOTE_LABELS:
            pick_row = row
            break
    if pick_row is None:
        return None
    _home, _away, signed, _suffix, _on_home = read_latest_line(ws, pick_row)
    if signed is None:
        return None
    return float(signed)


def _iter_game_blocks(ws):
    blocks = []
    current = None
    for row in range(1, (ws.max_row or 1) + 1):
        text = str(ws.cell(row, 1).value or "").strip()
        if _title_key(text) is not None:
            current = [row]
            blocks.append(current)
            continue
        if current is not None:
            current.append(row)
    return blocks


def apply_finals(ws, finals):
    """完賽比分寫進對得上、而且比賽結果還是空的那一場。"""
    written = []
    for rows in _iter_game_blocks(ws):
        title = str(ws.cell(rows[0], 1).value or "")
        home, away = teams_from_title(title)
        result_row = None
        for row in rows:
            if str(ws.cell(row, 1).value or "").strip() == "比賽結果":
                result_row = row
                break
        if result_row is None or _note_body(ws, result_row):
            continue
        final = next(
            (
                item for item in finals
                if same_team(home, item["home"]) and same_team(away, item["away"])
            ),
            None,
        )
        if final is None:
            continue
        sentence = result_sentence(
            final["home"],
            final["away"],
            final["home_score"],
            final["away_score"],
            _closing_home_spread(ws, rows),
        )
        _set_note_body(ws, result_row, sentence)
        written.append((title, sentence))
    return written


def _sheet_score_days(ws):
    days = []
    for row in range(1, (ws.max_row or 1) + 1):
        key = _title_key(ws.cell(row, 1).value)
        if not key:
            continue
        year, month, day = key[:3]
        current = date(int(year), int(month), int(day))
        for item in (current, current - timedelta(days=1)):
            if item not in days:
                days.append(item)
    return days


def fetch_scoreboard(day):
    url = (
        "https://site.api.espn.com/apis/site/v2/sports/basketball/nba/scoreboard"
        f"?dates={day:%Y%m%d}"
    )
    request = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(request, timeout=20) as response:
        return json.load(response)


def load_espn_finals(ws):
    finals = []
    seen = set()
    for day in _sheet_score_days(ws):
        try:
            payload = fetch_scoreboard(day)
        except Exception:
            continue
        for item in finals_from_scoreboard(payload):
            key = (item["away"], item["home"], item["away_score"], item["home_score"])
            if key in seen:
                continue
            seen.add(key)
            finals.append(item)
    return finals


def fill_sheet_finals(ws):
    """抓已結束的比分，補進空白的比賽結果。十五分鐘內不重複抓。"""
    global _FINALS_CACHE
    if os.environ.get("NBA_AUTO_FINALS", "1") == "0":
        return []
    now = time.time()
    cached = _FINALS_CACHE
    if cached and now - cached[0] < 900:
        finals = cached[1]
    else:
        try:
            finals = load_espn_finals(ws)
        except Exception:
            return []
        _FINALS_CACHE = (now, finals)
    if not finals:
        return []
    return apply_finals(ws, finals)


def fill_empty_results(ws, specs):
    """比賽結果還是空的，而且隊名對得上時，補上完賽比分。已有比分的不覆蓋。"""
    written = []
    last = ws.max_row or 1
    blocks = []
    current = None
    for row in range(1, last + 1):
        text = str(ws.cell(row, 1).value or "").strip()
        if _title_key(text) is not None:
            current = [row]
            blocks.append(current)
            continue
        if current is not None:
            current.append(row)
    for rows in blocks:
        title = str(ws.cell(rows[0], 1).value or "")
        home, away = teams_from_title(title)
        result_row = None
        for row in rows:
            if str(ws.cell(row, 1).value or "").strip() == "比賽結果":
                result_row = row
                break
        if result_row is None or _note_body(ws, result_row):
            continue
        for away_name, home_name, sentence in specs:
            if same_team(away, away_name) and same_team(home, home_name):
                _set_note_body(ws, result_row, sentence)
                written.append((title, sentence))
                break
    return written


def restore_missing_notes(ws, backup):
    """備份裡還在、現在被清掉的賽前想法和賽後想法，補回原場。比分和推薦選項不補。"""
    old_games = _period_note_index(backup)
    restored = []
    for game in _period_note_index(ws):
        matches = [
            item for item in old_games
            if _same_game(item["key"], item["teams"], game["key"], game["teams"])
        ]
        if not matches:
            continue
        previous = matches[0]
        picks = set(game["picks"]) | set(previous["picks"])
        for label in ("賽前想法", "賽後想法"):
            current = game["notes"].get(label)
            old = previous["notes"].get(label)
            if not current or not old or current["text"] or not old["text"]:
                continue
            if _score_items(old["text"]) or _is_pick_echo(old["text"], picks):
                continue
            _set_note_body(ws, current["row"], old["text"])
            restored.append(old["text"])
    return restored


def _period_note_index(ws):
    indexed = []
    for rows in _iter_game_blocks(ws):
        title = str(ws.cell(rows[0], 1).value or "")
        notes = {}
        for row in rows:
            marker = str(ws.cell(row, 1).value or "").strip()
            if marker in ("賽前想法", "比賽結果", "賽後想法"):
                notes[marker] = {"row": row, "text": _note_body(ws, row)}
        indexed.append({
            "key": _title_key(title),
            "teams": teams_from_title(title),
            "notes": notes,
            "picks": _recommendation_keys(ws, rows),
        })
    return indexed


def rehome_period_notes(ws):
    """賽前想法和比分只留在隊名相符的那一場，對不上的清掉。"""
    last = ws.max_row or 1
    blocks = []
    current = None
    for row in range(1, last + 1):
        text = str(ws.cell(row, 1).value or "").strip()
        if _title_key(text) is not None:
            current = [row]
            blocks.append(current)
            continue
        if current is not None:
            current.append(row)
    if not blocks:
        return
    parsed = []
    for rows in blocks:
        home, away = teams_from_title(ws.cell(rows[0], 1).value)
        notes = {}
        texts = []
        for row in rows:
            marker = str(ws.cell(row, 1).value or "").strip()
            if marker not in ("賽前想法", "比賽結果", "賽後想法"):
                continue
            body = _note_body(ws, row)
            notes[marker] = row
            if body:
                texts.append(body)
        parsed.append({"rows": rows, "teams": (home, away), "notes": notes, "texts": texts})
    roster = [name for block in parsed for name in block["teams"] if name]
    plan = {id(block): {} for block in parsed}
    used_scores = set()
    used_notes = set()
    for block in parsed:
        picks = _recommendation_keys(ws, block["rows"])
        for label in ("賽前想法", "賽後想法"):
            row = block["notes"].get(label)
            if row is None:
                continue
            body = _note_body(ws, row)
            if not body or _score_items(body) or _is_placeholder_result(body):
                continue
            if _is_pick_echo(body, picks) or not _note_fits(body, block, roster):
                continue
            plan[id(block)][label] = body
            used_notes.add(_compact(body))
    for block in parsed:
        for text in block["texts"]:
            for score in _score_items(text):
                key = _compact(score)
                if key in used_scores:
                    continue
                target = _best_note_block(score, parsed)
                if target is None or "比賽結果" not in target["notes"]:
                    continue
                slot = plan[id(target)]
                if slot.get("比賽結果"):
                    continue
                slot["比賽結果"] = score
                used_scores.add(key)
    used_notes.update(used_scores)
    for block in parsed:
        for text in block["texts"]:
            if _score_items(text) or _is_placeholder_result(text):
                continue
            key = _compact(text)
            if key in used_notes:
                continue
            target = _best_note_block(text, parsed)
            if target is None or "賽前想法" not in target["notes"]:
                continue
            slot = plan[id(target)]
            if not slot.get("賽前想法"):
                slot["賽前想法"] = text
                used_notes.add(key)
    for block in parsed:
        for text in block["texts"]:
            if _score_items(text) or _is_placeholder_result(text):
                continue
            key = _compact(text)
            if key in used_notes:
                continue
            target = _best_note_block(text, parsed)
            if target is None or "賽後想法" not in target["notes"]:
                continue
            slot = plan[id(target)]
            if slot.get("賽前想法") == text or slot.get("賽後想法"):
                continue
            slot["賽後想法"] = text
            used_notes.add(key)
    placed = {_compact(value) for slot in plan.values() for value in slot.values() if value}
    for block in parsed:
        slot = plan[id(block)]
        for label in ("賽前想法", "比賽結果", "賽後想法"):
            row = block["notes"].get(label)
            if row is None:
                continue
            current = _note_body(ws, row)
            wanted = slot.get(label)
            if wanted:
                _set_note_body(ws, row, wanted)
                continue
            if not current or _is_placeholder_result(current):
                _set_note_body(ws, row, None)
                continue
            if _compact(current) in placed:
                _set_note_body(ws, row, None)
                continue
            samples = _score_items(current) or [current]
            owner = _best_note_block(samples[0], parsed)
            destination = "比賽結果" if _score_items(current) else label
            if owner is not None and owner is not block and destination in owner["notes"]:
                _set_note_body(ws, row, None)
    clear_recommendation_echoes(ws)


def _row_richness(ws, row) -> int:
    total = 0
    for col in range(1, (ws.max_column or 1) + 1):
        value = ws.cell(row, col).value
        if value not in (None, ""):
            total += len(str(value).strip())
    return total


def _block_quote_rows(ws, rows):
    title_key = _title_key(ws.cell(rows[0], 1).value)
    quotes = []
    seen_header = False
    for row in rows[1:]:
        marker = str(ws.cell(row, 1).value or "").strip()
        if marker == "時間":
            seen_header = True
            continue
        if not seen_header:
            continue
        if marker in QUOTE_STOPS or marker in NOTE_LABELS or _title_key(marker) is not None:
            break
        if _quote_key(ws.cell(row, 1).value, title_key) is not None:
            quotes.append(row)
    return quotes


def _block_label_row(rows, ws, label):
    for row in rows:
        if str(ws.cell(row, 1).value or "").strip() == label:
            return row
    return None


def _pick_value_row(ws, rows):
    header = _block_label_row(rows, ws, PICK_LABEL)
    if header is None:
        return None
    for row in rows:
        if row <= header:
            continue
        marker = str(ws.cell(row, 1).value or "").strip()
        if marker in NOTE_LABELS or marker in QUOTE_STOPS or _title_key(marker) is not None:
            return None
        return row
    return None


def _note_merge_span(ws, row):
    for merged in ws.merged_cells.ranges:
        if merged.min_row == row and merged.max_row == row and merged.min_col >= 2:
            return merged.min_col, merged.max_col
    return None


def _unmerge_row(ws, row):
    for merged in list(ws.merged_cells.ranges):
        if merged.min_row <= row <= merged.max_row:
            for merged_row in range(merged.min_row, merged.max_row + 1):
                for col in range(merged.min_col, merged.max_col + 1):
                    ws.cell(merged_row, col)
            ws.unmerge_cells(str(merged))


def _copy_row_values(ws, source, dest):
    last = max(ws.max_column or 1, 1)
    for col in range(1, last + 1):
        src = ws.cell(source, col)
        target = ws.cell(dest, col)
        target.value = src.value
        target.font = copy(src.font)
        target.fill = copy(src.fill)
        target.border = copy(src.border)
        target.alignment = copy(src.alignment)
        target.number_format = src.number_format
    ws.row_dimensions[dest].height = ws.row_dimensions[source].height


def _prefer_text(current, incoming) -> str:
    left = str(current or "").strip()
    right = str(incoming or "").strip()
    if not right:
        return left
    if not left or len(right) > len(left):
        return right
    return left


def merge_period_games(ws):
    """同一天、同一組對戰只留一場。標題改成比較新的開賽時間，盤口依時間合併。"""
    repair_period_layout(ws)
    removed = 0
    while True:
        blocks = _iter_game_blocks(ws)
        groups = []
        for block in blocks:
            title = str(ws.cell(block[0], 1).value or "")
            key = _title_key(title)
            teams = teams_from_title(title)
            placed = False
            for group in groups:
                other = str(ws.cell(group[0][0], 1).value or "")
                if _same_game(key, teams, _title_key(other), teams_from_title(other)):
                    group.append(block)
                    placed = True
                    break
            if not placed:
                groups.append([block])
        pending = next((group for group in groups if len(group) >= 2), None)
        if pending is None:
            break
        deleted = _merge_period_group(ws, pending)
        if deleted <= 0:
            break
        removed += deleted
    return removed


def _merge_period_group(ws, group) -> int:
    parsed = []
    for block in group:
        title = str(ws.cell(block[0], 1).value or "")
        parsed.append({
            "title": title,
            "key": _title_key(title),
            "rows": block,
        })
    keeper = max(parsed, key=lambda item: (item["key"] or (), len(_block_quote_rows(ws, item["rows"]))))
    newest_title = keeper["title"]
    for item in parsed:
        if item["key"] and keeper["key"] and item["key"] > keeper["key"]:
            newest_title = item["title"]
            keeper = item

    max_col = ws.max_column or 1
    quotes = {}
    for item in parsed:
        title_key = item["key"]
        newer = item["key"] == max(part["key"] or () for part in parsed)
        for row in _block_quote_rows(ws, item["rows"]):
            stamp = _quote_key(ws.cell(row, 1).value, title_key)
            snap = _snapshot_row(ws, row, max_col)
            previous = quotes.get(stamp)
            if previous is None or _row_richness(ws, row) > previous["richness"] or (
                _row_richness(ws, row) == previous["richness"] and newer
            ):
                quotes[stamp] = {"snap": snap, "richness": _row_richness(ws, row)}

    notes = {}
    spans = {}
    for label in NOTE_LABELS:
        kept = ""
        span = None
        for item in parsed:
            row = _block_label_row(item["rows"], ws, label)
            if row is None:
                continue
            kept = _prefer_text(kept, _note_body(ws, row))
            span = span or _note_merge_span(ws, row)
        notes[label] = kept
        spans[label] = span

    picks = {}
    for item in parsed:
        row = _pick_value_row(ws, item["rows"])
        if row is None:
            continue
        for col in range(2, max_col + 1):
            value = ws.cell(row, col).value
            if value in (None, ""):
                continue
            picks[col] = _prefer_text(picks.get(col), value)

    keeper_rows = _refresh_block_rows(ws, keeper["title"])
    if not keeper_rows:
        return 0
    ws.cell(keeper_rows[0], 1, newest_title)

    existing = {}
    title_key = _title_key(newest_title)
    for row in _block_quote_rows(ws, keeper_rows):
        existing[_quote_key(ws.cell(row, 1).value, title_key)] = row
    missing = [stamp for stamp in sorted(quotes) if stamp not in existing]
    if missing:
        anchor = _block_label_row(keeper_rows, ws, PICK_LABEL) or (keeper_rows[-1] + 1)
        for label in NOTE_LABELS:
            row = _block_label_row(keeper_rows, ws, label)
            if row:
                _unmerge_row(ws, row)
        _insert_rows_keep_merges(ws, anchor, len(missing))
        for offset, stamp in enumerate(missing):
            cells, height = quotes[stamp]["snap"]
            _write_snapshot(ws, anchor + offset, cells, height)
        keeper_rows = _refresh_block_rows(ws, newest_title)

    for stamp, row in (
        (_quote_key(ws.cell(row, 1).value, title_key), row)
        for row in _block_quote_rows(ws, keeper_rows)
    ):
        chosen = quotes.get(stamp)
        if chosen and chosen["richness"] >= _row_richness(ws, row):
            cells, height = chosen["snap"]
            _write_snapshot(ws, row, cells, height)

    pick_header = _block_label_row(keeper_rows, ws, PICK_LABEL)
    if pick_header:
        for item in parsed:
            other_rows = _refresh_block_rows(ws, item["title"])
            if not other_rows or other_rows[0] == keeper_rows[0]:
                continue
            other_header = _block_label_row(other_rows, ws, PICK_LABEL)
            if other_header is None:
                continue
            _unmerge_row(ws, pick_header)
            for col in range(2, max_col + 1):
                if ws.cell(pick_header, col).value in (None, "") and ws.cell(other_header, col).value not in (None, ""):
                    ws.cell(pick_header, col, ws.cell(other_header, col).value)
    pick_row = _pick_value_row(ws, keeper_rows)
    if pick_row is None and pick_header:
        _insert_rows_keep_merges(ws, pick_header + 1, 1)
        pick_row = pick_header + 1
        keeper_rows = _refresh_block_rows(ws, newest_title)
    if pick_row:
        _unmerge_row(ws, pick_row)
        for col, value in picks.items():
            if ws.cell(pick_row, col).value in (None, ""):
                ws.cell(pick_row, col, value)
            elif len(str(value)) > len(str(ws.cell(pick_row, col).value)):
                ws.cell(pick_row, col, value)

    for label, text in notes.items():
        row = _block_label_row(keeper_rows, ws, label)
        if row is None:
            continue
        if text:
            _set_note_body(ws, row, text)
        span = spans.get(label)
        if span and not _note_merge_span(ws, row):
            ws.merge_cells(start_row=row, start_column=span[0], end_row=row, end_column=span[1])

    removed = 0
    for item in parsed:
        if item["title"] == newest_title and item is keeper:
            continue
        current = _refresh_block_rows(ws, item["title"])
        if not current:
            continue
        for row in current:
            _unmerge_row(ws, row)
        _delete_rows_keep_merges(ws, current[0], len(current))
        removed += 1
    if removed:
        repair_period_layout(ws)
    return removed


def _refresh_block_rows(ws, title):
    for block in _iter_game_blocks(ws):
        if str(ws.cell(block[0], 1).value or "") == title:
            return block
    return None


PHONE_NOTE_LAST_COL = 5  # iPhone 16e 凍結 A 欄後，B 到 E 是不用左右滑就看得到的寬度。


def _note_view_width(ws, note_end):
    total = 0.0
    for col in range(2, note_end + 1):
        letter = get_column_letter(col)
        width = ws.column_dimensions[letter].width
        total += float(width) if isinstance(width, (int, float)) and width > 0 else 8.43
    return max(total, 12.0)


def _thought_view_width(ws, note_end):
    """欄寬單位接近 11 級字。賽前想法是 18 級，換行寬度要按比例縮小。"""
    return _note_view_width(ws, note_end) * 11.0 / float(THOUGHT_FONT.size)


def _period_last_col(ws):
    """只看到盤口和盤口比對。第 40 欄起是隱藏的圖表數字，不能算進合併範圍。"""
    last = 1
    limit = PERIOD_HELPER_COL - 1
    max_col = min(ws.max_column or 1, limit)
    for merged in ws.merged_cells.ranges:
        if merged.max_col >= PERIOD_HELPER_COL or merged.min_col >= PERIOD_HELPER_COL:
            continue
        last = max(last, merged.max_col)
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row or 1, max_col=max_col):
        for cell in row:
            if cell.value not in (None, "") and str(cell.value).strip() != "回目錄":
                last = max(last, cell.column)
    for row in range(1, (ws.max_row or 1) + 1):
        if str(ws.cell(row, 1).value or "").strip() != "時間":
            continue
        for col in range(1, max_col + 1):
            if str(ws.cell(row, col).value or "").strip() in PERIOD_COMPARE_HEADERS:
                last = max(last, col)
    return max(last, 2)


def _shift_row_left(ws, row, last_col):
    for col in range(2, last_col + 1):
        source = ws.cell(row, col + 1)
        target = ws.cell(row, col)
        target.value = source.value
        target.font = copy(source.font)
        target.fill = copy(source.fill)
        target.border = copy(source.border)
        target.alignment = copy(source.alignment)
        target.number_format = source.number_format
    tail = ws.cell(row, last_col + 1)
    tail.value = None


def _looks_like_money(value) -> bool:
    text = str(value or "")
    return "%" in text and "人" in text


def _row_is_blank(ws, row):
    for col in range(1, (ws.max_column or 1) + 1):
        if ws.cell(row, col).value not in (None, ""):
            return False
    return True


def _sheet_row_height(ws, row):
    height = ws.row_dimensions[row].height
    if isinstance(height, (int, float)) and height > 0:
        return float(height)
    return 15.0


def _chart_anchor_row(chart):
    anchor = getattr(chart, "anchor", None)
    if isinstance(anchor, str):
        matched = re.search(r"(\d+)$", anchor)
        return int(matched.group(1)) if matched else None
    marker = getattr(anchor, "_from", None)
    if marker is None:
        return None
    return int(marker.row) + 1


def _set_chart_anchor_row(chart, row):
    anchor = getattr(chart, "anchor", None)
    if isinstance(anchor, str):
        matched = re.match(r"([A-Z]+)", anchor)
        if matched:
            chart.anchor = f"{matched.group(1)}{row}"
        return
    marker = getattr(anchor, "_from", None)
    if marker is None:
        return
    delta = (row - 1) - int(marker.row)
    marker.row = row - 1
    end = getattr(anchor, "to", None)
    if end is not None:
        end.row = int(end.row) + delta


def compact_period_blank_rows(ws):
    """刪掉每場筆記後面整列空白的列。內容高度不夠放右側圖表時，留下剛好夠用的空列。"""
    if ws is None:
        return 0
    delete = []
    for block in _iter_game_blocks(ws):
        content_rows = [row for row in block if not _row_is_blank(ws, row)]
        if not content_rows:
            continue
        last_content = max(content_rows)
        height = sum(_sheet_row_height(ws, row) for row in block if row <= last_content)
        for row in block:
            if row <= last_content or not _row_is_blank(ws, row):
                continue
            if height >= PERIOD_CHART_POINTS:
                delete.append(row)
            else:
                height += _sheet_row_height(ws, row)
    if not delete:
        return 0
    deleted = set(delete)
    for chart in getattr(ws, "_charts", []):
        anchor_row = _chart_anchor_row(chart)
        if not anchor_row:
            continue
        shift = sum(1 for row in deleted if row < anchor_row)
        if shift:
            _set_chart_anchor_row(chart, anchor_row - shift)
    kept = [row for row in range(1, (ws.max_row or 1) + 1) if row not in deleted]
    _permute_rows(ws, kept)
    return len(deleted)


def repair_period_layout(ws):
    """刪列後合併範圍會留在舊列。依目前的標題、欄名與備註列重新合併，並把滑到右邊的欄位移回。
    版面恢復成合併前：賽前預測欄名、單行賠率、標題與筆記底色鋪滿。
    賽前想法依手機寬度換行，並依 18 級字加高。
    """
    last_col = _period_last_col(ws)
    blocks = _iter_game_blocks(ws)
    owned = {row for block in blocks for row in block}
    preamble_end = min(owned) - 1 if owned else (ws.max_row or 1)
    for merged in list(ws.merged_cells.ranges):
        if merged.max_row <= preamble_end:
            continue
        for row in range(merged.min_row, merged.max_row + 1):
            for col in range(merged.min_col, merged.max_col + 1):
                ws.cell(row, col)
        ws.unmerge_cells(str(merged))
    for block in blocks:
        title_row = block[0]
        title_cell = ws.cell(title_row, 1)
        if not str(title_cell.value or "").strip():
            for col in range(2, last_col + 1):
                text = str(ws.cell(title_row, col).value or "").strip()
                if text and text != "回目錄":
                    title_cell.value = ws.cell(title_row, col).value
                    break
        fill = copy(title_cell.fill)
        font = copy(title_cell.font)
        back_col = None
        for col in range(2, last_col + 2):
            if str(ws.cell(title_row, col).value or "").strip() == "回目錄":
                back_col = col
                break
        merge_end = back_col - 1 if back_col else last_col
        for col in range(1, merge_end + 1):
            cell = ws.cell(title_row, col)
            if col > 1 and cell.value not in (None, ""):
                cell.value = None
            cell.fill = copy(fill)
            cell.font = copy(font)
        ws.merge_cells(start_row=title_row, start_column=1, end_row=title_row, end_column=merge_end)
        ws.row_dimensions[title_row].height = PERIOD_TITLE_HEIGHT
        header = None
        for row in block[1:]:
            if str(ws.cell(row, 1).value or "").strip() == "時間":
                header = row
                break
        header_home = str(ws.cell(header, 2).value or "") if header else ""
        header_away = str(ws.cell(header, 3).value or "") if header else ""
        header_slid = bool(header) and not header_home.strip() and ("（主）" in header_away or "(主)" in header_away)
        for row in block[1:]:
            label = str(ws.cell(row, 1).value or "").strip()
            if label in NOTE_LABELS:
                body = ws.cell(row, 2)
                if body.value in (None, ""):
                    for col in range(3, last_col + 1):
                        if ws.cell(row, col).value not in (None, ""):
                            body.value = ws.cell(row, col).value
                            ws.cell(row, col).value = None
                            break
                fill = copy(ws.cell(row, 1).fill)
                if not fill or fill.fill_type is None:
                    fill = copy(body.fill)
                for col in range(1, last_col + 1):
                    ws.cell(row, col).fill = copy(fill)
                note_end = min(last_col, PHONE_NOTE_LAST_COL)
                body.alignment = copy(NOTE_ALIGN)
                if label == "賽前想法":
                    ws.cell(row, 1).font = copy(THOUGHT_LABEL_FONT)
                    body.font = copy(THOUGHT_FONT)
                ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=note_end)
                view_width = _thought_view_width(ws, note_end) if label == "賽前想法" else _note_view_width(ws, note_end)
                ws.row_dimensions[row].height = max(36, _needed_height(body, view_width))
                continue
            if header_slid and row >= header:
                _shift_row_left(ws, row, last_col)
            elif (
                header
                and row > header
                and _quote_key(ws.cell(row, 1).value, None)
                and ws.cell(row, 2).value in (None, "")
                and _looks_like_money(ws.cell(row, 3).value)
            ):
                _shift_row_left(ws, row, last_col)
            if label == PICK_LABEL:
                for col, text in HEADER_LABELS:
                    cell = ws.cell(row, col)
                    if cell.value in (None, ""):
                        cell.value = text
                    cell.font = copy(LABEL_FONT)
                    cell.fill = copy(LABEL_FILL)
                ws.cell(row, 1).font = copy(LABEL_FONT)
                ws.cell(row, 1).fill = copy(LABEL_FILL)
                for col in range(1, last_col + 1):
                    ws.cell(row, col).fill = copy(LABEL_FILL)
                ws.row_dimensions[row].height = 32
            elif label == "時間":
                ws.row_dimensions[row].height = PERIOD_HEADER_HEIGHT
            elif _quote_key(ws.cell(row, 1).value, None):
                book_cols = []
                for col in range(1, last_col + 1):
                    if "\n" in str(ws.cell(row, col).value or ""):
                        book_cols.append(col)
                for col in range(1, last_col + 1):
                    cell = ws.cell(row, col)
                    alignment = copy(cell.alignment)
                    alignment.wrap_text = bool(col in book_cols and cell.value)
                    if col in book_cols and cell.value:
                        alignment.vertical = "center"
                        alignment.horizontal = "left"
                        bold = bool(cell.font and cell.font.bold)
                        cell.font = Font(name="Microsoft JhengHei", size=16, bold=bold)
                    cell.alignment = alignment
                if book_cols:
                    ws.row_dimensions[row].height = PERIOD_BOOK_HEIGHT
                else:
                    ws.row_dimensions[row].height = PERIOD_QUOTE_HEIGHT
                for col in range(1, last_col + 1):
                    cell = ws.cell(row, col)
                    border = cell.border
                    cell.border = Border(
                        left=border.left,
                        right=border.right,
                        top=border.top,
                        bottom=SLOT_BOTTOM,
                    )
            elif label == "" and row > 1 and str(ws.cell(row - 1, 1).value or "").strip() == PICK_LABEL:
                ws.row_dimensions[row].height = 48
    restore_period_menus(ws)
    style_mine_pick(ws)


def restore_period_menus(ws):
    """重排或合併後，把 AI推薦 和 我的推薦 的下拉選單重新掛回選擇列。"""
    kept = [item for item in ws.data_validations.dataValidation if item.type != "list"]
    ws.data_validations.dataValidation = kept
    for block in _iter_game_blocks(ws):
        header = _block_label_row(block, ws, PICK_LABEL)
        if header is None:
            continue
        value_row = header + 1
        marker = str(ws.cell(value_row, 1).value or "").strip()
        if marker in NOTE_LABELS or marker == PICK_LABEL or _title_key(marker) is not None or _quote_key(marker, None):
            continue
        title = str(ws.cell(block[0], 1).value or "")
        home, away, signed, suffix, on_home = read_latest_line(ws, header)
        options = menu_options(home, away, signed, suffix, on_home)
        result = result_below(ws, header)
        margin = resolve_home_margin(result, home, away)
        for col in (2, 5):
            saved = ws.cell(value_row, col).value
            graded = grade_pick(saved, home, away, margin) if saved and margin is not None else None
            if graded:
                continue
            menu = list(options)
            text = str(saved or "").strip()
            if text and text not in menu:
                menu.insert(0, text)
            _add_menu(ws, ws.cell(value_row, col), menu)


def order_period_sheet(ws):
    merge_period_games(ws)
    repair_period_layout(ws)
    rehome_period_notes(ws)
    last = ws.max_row or 1
    blocks = []
    preamble = []
    current = None
    for row in range(1, last + 1):
        text = str(ws.cell(row, 1).value or "").strip()
        if _title_key(text) is not None:
            current = [row]
            blocks.append(current)
            continue
        if current is None:
            preamble.append(row)
        else:
            current.append(row)
    banner_rows = [
        row for row in preamble
        if isinstance(ws.cell(row, 1).value, str) and ("由舊到新" in ws.cell(row, 1).value or "由新到舊" in ws.cell(row, 1).value)
    ]
    if not blocks and not banner_rows:
        return
    ranked = sorted(blocks, key=lambda rows: _display_key(_title_key(ws.cell(rows[0], 1).value)))
    owned = []
    for rows in ranked:
        _dedupe_note_rows(ws, rows)
        kept, groups = _split_extra_notes(ws, rows)
        owned.append([kept, groups])
    kept_blocks = [kept for kept, _groups in owned]
    for kept, groups in owned:
        for extra in groups:
            target = _block_matching_notes(ws, kept_blocks, extra)
            texts = _result_texts(ws, extra)
            if target is not None and target is not kept and texts and _block_contains_texts(ws, target, texts):
                _blank_rows(ws, extra)
                kept.extend(extra)
            elif target is not None and target is not kept:
                target.extend(extra)
            elif target is kept:
                kept.extend(extra)
            else:
                _drop_unmatched_note(ws, extra)
                kept.extend(extra)
    for row in banner_rows:
        ws.cell(row, 1).value = _banner_text(ws.cell(row, 1).value)
    ordered = list(preamble)
    for rows in kept_blocks:
        ordered.extend(_normalize_block(ws, rows, _title_key(ws.cell(rows[0], 1).value)))
    _permute_rows(ws, ordered)
    repair_period_layout(ws)
    if compact_period_blank_rows(ws):
        repair_period_layout(ws)


def _score_fits(text, home, away):
    items = _score_items(text)
    if not items:
        return True
    for item in items:
        clubs = _RESULT_CLUB.findall(item)
        guest = next((name for role, name in clubs if role == "客"), "")
        host = next((name for role, name in clubs if role == "主"), "")
        if not (guest and host and same_team(guest, away) and same_team(host, home)):
            return False
    return True


def _period_games(ws):
    games = []
    current = None
    rows = None
    for row in range(1, (ws.max_row or 1) + 1):
        text = str(ws.cell(row, 1).value or "").strip()
        if _title_key(text) is not None:
            if current is not None and rows is not None:
                current["picks"] = _recommendation_keys(ws, rows)
            current = {
                "key": _title_key(text),
                "teams": teams_from_title(text),
                "title": text,
                "notes": {},
                "picks": set(),
            }
            rows = [row]
            games.append(current)
            continue
        if current is None:
            continue
        rows.append(row)
        if text in NOTE_LABELS:
            body = _note_body(ws, row)
            if body and not _is_pick_echo(body, _recommendation_keys(ws, rows)):
                current["notes"][text] = body
    if current is not None and rows is not None:
        current["picks"] = _recommendation_keys(ws, rows)
    return games


def _titles_match(left, right) -> bool:
    if str(left or "").strip() == str(right or "").strip():
        return True
    return _same_game(
        _title_key(left),
        teams_from_title(left),
        _title_key(right),
        teams_from_title(right),
    )


def _same_game(left_key, left_teams, right_key, right_teams):
    left_home, left_away = left_teams
    right_home, right_away = right_teams
    if not (same_team(left_home, right_home) and same_team(left_away, right_away)):
        return False
    # 同一天、同一組對戰就是同一場。開賽時間改了仍算同一場。
    if left_key and right_key and left_key[:3] != right_key[:3]:
        return False
    return True


def _best_archive_row(text, rows):
    roster = [name for item in rows for name in item["teams"] if name]
    mentioned = _mentioned_teams(text, roster)
    if not mentioned:
        return None
    ranked = []
    for item in rows:
        home, away = item["teams"]
        if not all(same_team(name, home) or same_team(name, away) for name in mentioned):
            continue
        if not _score_fits(text, home, away):
            continue
        present = any(
            _normalize_note_text(got) == _normalize_note_text(text)
            for got in item["cells"].values()
            if got
        )
        ranked.append((present, len(mentioned), -item["row"], item))
    if not ranked:
        return None
    ranked.sort(reverse=True)
    if ranked[0][0] or len(ranked) == 1:
        return ranked[0][3]
    return None


def sync_archive_notes(period, archive):
    """賽事筆記的想法和比分，跟時段觀察同一場對齊。"""
    games = _period_games(period)
    header_row, title_col = _archive_layout(archive)
    if not header_row or not title_col or not games:
        return
    columns = {}
    for label in NOTE_LABELS:
        col = _named_column(archive, header_row, label, create=False)
        if col:
            columns[label] = col
    if not columns:
        return
    rows = []
    for row in range(header_row + 1, (archive.max_row or header_row) + 1):
        title = str(archive.cell(row, title_col).value or "").strip()
        key = _title_key(title)
        if key is None:
            continue
        cells = {}
        for label, col in columns.items():
            value = archive.cell(row, col).value
            cells[label] = _normalize_note_text(value) if isinstance(value, str) else ""
        picks = set()
        for name in (AI_KEY, MINE_KEY, LEGACY_KEY):
            col = _named_column(archive, header_row, name, create=False)
            if not col:
                continue
            chosen = archive.cell(row, col).value
            if isinstance(chosen, str) and parse_pick(chosen):
                picks.add(_compact(chosen.strip()))
                base = base_pick(chosen)
                if base:
                    picks.add(_compact(base))
        rows.append({
            "row": row,
            "key": key,
            "teams": teams_from_title(title),
            "cells": cells,
            "picks": picks,
        })
    if not rows:
        return

    def find_row(game):
        hits = [
            item for item in rows
            if _same_game(item["key"], item["teams"], game["key"], game["teams"])
        ]
        if len(hits) == 1:
            return hits[0]
        for item in hits:
            if item["key"] == game["key"]:
                return item
        if hits:
            return max(hits, key=lambda item: item["key"] or ())
        return None

    plan = {item["row"]: {} for item in rows}
    claimed = set()
    for game in games:
        target = find_row(game)
        if target is None:
            continue
        current_title = str(archive.cell(target["row"], title_col).value or "")
        incoming = str(game.get("title") or "")
        if incoming and _newer_title(current_title, incoming) != current_title:
            shown = format_archive_title(incoming)
            archive.cell(target["row"], title_col, shown or incoming)
            target["key"] = _title_key(shown or incoming)
        target["picks"].update(game.get("picks") or set())
        for label, text in game["notes"].items():
            if label not in columns or not text:
                continue
            if label in ("賽前想法", "賽後想法") and _is_pick_echo(text, game.get("picks")):
                continue
            plan[target["row"]][label] = text
            claimed.add(_compact(text))
    for item in rows:
        for label, text in item["cells"].items():
            if not text or _compact(text) in claimed or _is_placeholder_result(text):
                continue
            if label in ("賽前想法", "賽後想法") and _is_pick_echo(text, item["picks"]):
                continue
            target = _best_archive_row(text, rows)
            if target is None:
                continue
            dest = "比賽結果" if _score_items(text) and "比賽結果" in columns else label
            if plan[target["row"]].get(dest):
                continue
            plan[target["row"]][dest] = text
            claimed.add(_compact(text))
    for item in rows:
        home, away = item["teams"]
        for label, text in item["cells"].items():
            if not text or _compact(text) in claimed or label in plan[item["row"]]:
                continue
            if _is_placeholder_result(text) or _score_items(text):
                continue
            if label in ("賽前想法", "賽後想法") and _is_pick_echo(text, item["picks"]):
                continue
            mentioned = _mentioned_teams(text, [name for row in rows for name in row["teams"] if name])
            if mentioned and not all(same_team(name, home) or same_team(name, away) for name in mentioned):
                continue
            if not _score_fits(text, home, away):
                continue
            plan[item["row"]][label] = text
            claimed.add(_compact(text))
    for item in rows:
        for label, col in columns.items():
            wanted = plan[item["row"]].get(label)
            current = item["cells"].get(label) or ""
            if wanted:
                if _normalize_note_text(current) != _normalize_note_text(wanted):
                    _assign(archive.cell(item["row"], col), wanted)
            elif current:
                home, away = item["teams"]
                roster = [name for row in rows for name in row["teams"] if name]
                mentioned = _mentioned_teams(current, roster)
                fits = not mentioned or all(same_team(name, home) or same_team(name, away) for name in mentioned)
                # 時段觀察這格空白時，賽事筆記裡同一場原本的想法先留著，最後再補回時段觀察。
                if label in ("賽前想法", "賽後想法") and fits and not _score_items(current):
                    continue
                _assign(archive.cell(item["row"], col), None)


def _newer_title(left, right) -> str:
    left_key = _title_key(left)
    right_key = _title_key(right)
    if left_key and right_key and right_key > left_key:
        return right
    return left or right


def dedupe_note_archive(ws):
    """同一天、同一組對戰只留一列。時間改了就改成比較新的開賽時間。"""
    diary = capture_diary(ws)
    release_diary_merges(ws)
    header_row, title_col = _archive_layout(ws)
    if not header_row or not title_col:
        restore_diary(ws, diary)
        return 0
    last_col = ws.max_column or 1
    groups = []
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        if not title or _title_key(title) is None:
            continue
        placed = False
        for group in groups:
            kept = str(ws.cell(group[0], title_col).value or "")
            if _titles_match(kept, title):
                group.append(row)
                placed = True
                break
        if not placed:
            groups.append([row])

    def richness(row):
        total = 0
        for col in range(1, last_col + 1):
            if col == title_col:
                continue
            value = ws.cell(row, col).value
            if value not in (None, ""):
                total += len(str(value).strip())
        return total

    remove = []
    for group in groups:
        if len(group) < 2:
            continue
        keeper = max(group, key=lambda row: (richness(row), -row))
        newest = str(ws.cell(keeper, title_col).value or "")
        for row in group:
            newest = _newer_title(newest, str(ws.cell(row, title_col).value or ""))
            if row == keeper:
                continue
            for col in range(1, last_col + 1):
                if col == title_col:
                    continue
                dest = ws.cell(keeper, col)
                source = ws.cell(row, col).value
                if source in (None, ""):
                    continue
                if dest.value in (None, ""):
                    dest.value = source
                    continue
                if len(str(source).strip()) > len(str(dest.value).strip()):
                    dest.value = source
            remove.append(row)
        shown = format_archive_title(newest)
        ws.cell(keeper, title_col, shown or newest)
    for row in sorted(remove, reverse=True):
        ws.delete_rows(row)
    restore_diary(ws, diary)
    return len(remove)


def order_note_archive(ws):
    diary = capture_diary(ws)
    header_row, title_col = _archive_layout(ws)
    if not header_row or not title_col:
        return
    last = ws.max_row or header_row
    dated = []
    for row in range(header_row + 1, last + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        key = _title_key(title)
        if key is None:
            loose = DATE_AT_START.match(title)
            if loose and "@" in title:
                key = _season_key(loose.group(1), loose.group(2))
        if key is not None:
            dated.append((row, key))
    if len(dated) < 2:
        return
    slots = [row for row, _key in dated]
    ranked = sorted(dated, key=lambda item: _display_key(item[1]))
    order = list(range(1, last + 1))
    for slot, (source, _key) in zip(slots, ranked):
        order[slot - 1] = source
    _permute_rows(ws, order)
    restore_diary(ws, diary)


def _snapshot_cell(cell):
    return {
        "value": cell.value,
        "font": copy(cell.font),
        "fill": copy(cell.fill),
        "border": copy(cell.border),
        "alignment": copy(cell.alignment),
        "number_format": cell.number_format,
    }


def _permute_columns(ws, order):
    max_row = ws.max_row or 1
    old_max = ws.max_column or 1
    if order != list(range(1, len(order) + 1)):
        snaps = {}
        widths = {}
        for col in order:
            snaps[col] = [_snapshot_cell(ws.cell(row, col)) for row in range(1, max_row + 1)]
            widths[col] = ws.column_dimensions[get_column_letter(col)].width
        merges = list(ws.merged_cells.ranges)
        for merged in merges:
            ws.unmerge_cells(str(merged))
        for new_col, old_col in enumerate(order, 1):
            for row, data in enumerate(snaps[old_col], 1):
                cell = ws.cell(row, new_col)
                cell.value = data["value"]
                cell.font = data["font"]
                cell.fill = data["fill"]
                cell.border = data["border"]
                cell.alignment = data["alignment"]
                cell.number_format = data["number_format"]
            width = widths[old_col]
            if isinstance(width, (int, float)):
                ws.column_dimensions[get_column_letter(new_col)].width = width
        mapping = {old: new for new, old in enumerate(order, 1)}
        for merged in merges:
            cols = list(range(merged.min_col, merged.max_col + 1))
            if any(col not in mapping for col in cols):
                continue
            mapped = [mapping[col] for col in cols]
            if max(mapped) - min(mapped) + 1 != len(set(mapped)):
                continue
            _hoist_merged_value(
                ws, merged.min_row, merged.max_row, min(mapped), max(mapped)
            )
            ws.merge_cells(
                start_row=merged.min_row,
                start_column=min(mapped),
                end_row=merged.max_row,
                end_column=max(mapped),
            )
    if old_max > len(order):
        ws.delete_cols(len(order) + 1, old_max - len(order))


def arrange_note_columns(ws):
    header_row, title_col = _archive_layout(ws)
    if not header_row:
        return
    for name in (DIARY_HEADER, "賽前預測", "預測結果"):
        _named_column(ws, header_row, name, create=True)
    last = ws.max_column or 1
    found = {}
    for col in range(1, last + 1):
        name = str(ws.cell(header_row, col).value or "").strip()
        if name and name not in found:
            found[name] = col
    if "場次" not in found and title_col:
        found["場次"] = title_col
    ordered = []
    used = set()
    for name in ARCHIVE_HEADERS:
        col = found.get(name)
        if col and col not in used:
            ordered.append(col)
            used.add(col)
    for col in range(1, last + 1):
        if col in used:
            continue
        name = str(ws.cell(header_row, col).value or "").strip()
        if name and name in found and found[name] != col:
            continue
        ordered.append(col)
        used.add(col)
    _permute_columns(ws, ordered)


def _paint_verdict(cell, status):
    fill, font = STATUS_STYLE[status]
    cell.value = status
    cell.fill = fill
    cell.font = font
    cell.alignment = CENTER


def fill_archive_verdicts(ws, game_notes=None):
    header_row, title_col = _archive_layout(ws)
    if not header_row:
        return
    pick_col = _named_column(ws, header_row, LEGACY_KEY, create=False)
    mine_col = _named_column(ws, header_row, MINE_KEY, create=False)
    ai_col = _named_column(ws, header_row, AI_KEY, create=False)
    result_col = _named_column(ws, header_row, "比賽結果", create=False)
    verdict_col = _named_column(ws, header_row, "預測結果", create=False)
    if not pick_col or not verdict_col:
        return
    letter = get_column_letter(verdict_col)
    ws.column_dimensions[letter].hidden = False
    width = ws.column_dimensions[letter].width
    if not isinstance(width, (int, float)) or width < 12:
        ws.column_dimensions[letter].width = 14
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        if not title:
            continue
        slot = _slot_for(game_notes, title)
        chosen = base_pick(ws.cell(row, pick_col).value)
        if not chosen and mine_col:
            chosen = base_pick(ws.cell(row, mine_col).value)
        if not chosen and ai_col:
            chosen = base_pick(ws.cell(row, ai_col).value)
        if not chosen and isinstance(slot, dict):
            chosen = base_pick(slot.get(MINE_KEY) or slot.get(LEGACY_KEY) or slot.get(AI_KEY))
        if chosen and not base_pick(ws.cell(row, pick_col).value):
            ws.cell(row, pick_col, chosen)
        home, away = teams_from_title(title)
        margin = None
        if result_col:
            margin = resolve_home_margin(ws.cell(row, result_col).value, home, away)
        graded = grade_pick(chosen, home, away, margin) if chosen and margin is not None else None
        status = graded["d"] if graded else ""
        if not status and isinstance(slot, dict) and slot.get("預測結果") in (SUCCESS, FAIL, PUSH):
            status = slot["預測結果"]
        if status:
            _paint_verdict(ws.cell(row, verdict_col), status)


def present_newest_first(wb, diary=None):
    names = getattr(wb, "sheetnames", [])
    archive = wb["賽事筆記"] if "賽事筆記" in names else None
    if archive is not None:
        diary = _merge_saved_diary(diary, capture_diary(archive))
        separate_diary_thoughts(archive)
    if "賽事筆記" in names:
        dedupe_note_archive(wb["賽事筆記"])
    if "時段觀察" in names and archive is not None:
        restore_notes_from_archive(wb["時段觀察"], archive)
    if "時段觀察" in names:
        fill_sheet_finals(wb["時段觀察"])
        order_period_sheet(wb["時段觀察"])
    if "時段觀察" in names and "賽事筆記" in names:
        sync_archive_notes(wb["時段觀察"], wb["賽事筆記"])
        separate_diary_thoughts(wb["賽事筆記"])
    if "賽事筆記" in names:
        dedupe_note_archive(wb["賽事筆記"])
        order_note_archive(wb["賽事筆記"])
        fill_archive_verdicts(wb["賽事筆記"])
        restore_diary(wb["賽事筆記"], diary)
        repair_note_lines(wb["賽事筆記"], diary)
    if "時段觀察" in names:
        if "賽事筆記" in names:
            restore_notes_from_archive(wb["時段觀察"], wb["賽事筆記"])
        restore_period_team_headers(wb["時段觀察"])
        restore_blank_spread_headers(wb["時段觀察"])


def update_note_archive(wb, game_notes):
    """賽事筆記已存在時，只更新同一場的三行筆記，不刪掉整張重寫。"""
    if not isinstance(game_notes, dict) or "賽事筆記" not in getattr(wb, "sheetnames", []):
        return False
    ws = wb["賽事筆記"]
    header_row, title_col = _archive_layout(ws)
    if not header_row or not title_col:
        return False
    columns = {label: _named_column(ws, header_row, label, create=False) for label in NOTE_LABELS}
    if not any(columns.values()):
        return False
    rows = []
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        if not title:
            continue
        rows.append({
            "row": row,
            "title": title,
            "key": _title_key(title),
            "teams": teams_from_title(title),
        })

    def find_row(title):
        key = _title_key(title)
        teams = teams_from_title(title)
        hits = [item for item in rows if _same_game(item["key"], item["teams"], key, teams)]
        if len(hits) == 1:
            return hits[0]
        for item in hits:
            if item["key"] == key:
                return item
        if hits:
            return hits[0]
        return None

    seen = set()
    for title, slot in list(game_notes.items()):
        title_text = str(title or "").strip()
        if not title_text or "@" not in title_text or not isinstance(slot, dict):
            continue
        bind_game_notes(game_notes, title_text)
        slot = game_notes.get(title_text) or slot
        marker = (_title_key(title_text), teams_from_title(title_text))
        if marker in seen:
            continue
        seen.add(marker)
        target = find_row(title_text)
        if target is None:
            target_row = (ws.max_row or header_row) + 1
            shown = format_archive_title(title_text) or title_text
            ws.cell(target_row, title_col, shown)
            target = {
                "row": target_row,
                "title": shown,
                "key": _title_key(shown),
                "teams": teams_from_title(shown),
            }
            rows.append(target)
        for label, col in columns.items():
            if not col:
                continue
            incoming = _note_text(slot.get(label))
            if not incoming:
                continue
            current = _note_text(ws.cell(target["row"], col).value)
            if current != incoming:
                ws.cell(target["row"], col, slot.get(label))
    return True


def archive_picks(wb, game_notes, diary=None):
    if not isinstance(game_notes, dict) or "賽事筆記" not in getattr(wb, "sheetnames", []):
        return
    ws = wb["賽事筆記"]
    diary = _merge_saved_diary(diary, capture_diary(ws))
    arrange_note_columns(ws)
    dedupe_note_archive(ws)
    header_row, title_col = _archive_layout(ws)
    if not header_row:
        return
    columns = {
        AI_KEY: _named_column(ws, header_row, AI_KEY, create=True),
        MINE_KEY: _named_column(ws, header_row, MINE_KEY, create=True),
    }
    rows = {}
    for row in range(header_row + 1, (ws.max_row or header_row) + 1):
        title = str(ws.cell(row, title_col).value or "").strip()
        if title:
            rows[title] = row
    for title, slot in game_notes.items():
        if not isinstance(slot, dict):
            continue
        if AI_KEY not in slot and MINE_KEY not in slot and LEGACY_KEY not in slot:
            continue
        stored = {
            AI_KEY: base_pick(slot.get(AI_KEY)),
            MINE_KEY: base_pick(slot.get(MINE_KEY) or slot.get(LEGACY_KEY)),
        }
        title_text = str(title).strip()
        target = rows.get(title_text)
        if target is None:
            for key, row in rows.items():
                if key and _titles_match(key, title_text):
                    target = row
                    break
        if target is None:
            if not stored[AI_KEY] and not stored[MINE_KEY]:
                continue
            target = (ws.max_row or header_row) + 1
            shown = format_archive_title(title_text)
            ws.cell(target, title_col, shown)
            rows[shown] = target
        else:
            current_title = str(ws.cell(target, title_col).value or "")
            if _newer_title(current_title, title_text) != current_title:
                shown = format_archive_title(title_text)
                ws.cell(target, title_col, shown or title_text)
        for key, col in columns.items():
            ws.cell(target, col, stored[key] or None)
    present_newest_first(wb, diary)
    fill_archive_verdicts(ws, game_notes)
    fit_note_archive(ws, diary)


def selftest():
    assert format_points(2) == "2"
    assert format_points(14.5) == "14.5"
    assert parse_spread_token("(7+50)") == 7
    assert parse_spread_token("(2-25)0.95") == 2
    assert parse_spread_token("(2.5)0.95") == 2.5
    assert parse_spread_token("0.95") is None
    assert parse_spread_token("(-2)0.9") == -2
    assert base_pick("活塞讓2分贏") == "活塞讓2分"
    assert base_pick("快艇受讓7分贏25") == "快艇受讓7分贏25"
    assert base_pick("灰熊讓7分-25") == "灰熊讓7分-25"
    assert menu_options("老鷹", "活塞", -2) == ["活塞讓2分", "老鷹受讓2分"]
    assert menu_options("灰熊", "快艇", 7, "-25", True) == ["灰熊讓7分-25", "快艇受讓7分贏25"]
    covered = grade_pick("灰熊讓7分-25", "灰熊", "快艇", 18)
    assert covered["c"] == "灰熊贏18分" and covered["d"] == SUCCESS
    missed = grade_pick("快艇受讓7分贏25", "灰熊", "快艇", 18)
    assert missed["c"] == "快艇輸18分" and missed["d"] == FAIL

    win = grade_pick("活塞讓2分", "老鷹", "活塞", -5)
    assert win["b"] == "活塞讓2分贏" and win["c"] == "活塞贏5分" and win["d"] == SUCCESS
    lose = grade_pick("活塞讓2分", "老鷹", "活塞", -1)
    assert lose["b"] == "活塞讓2分輸" and lose["c"] == "活塞贏1分" and lose["d"] == FAIL
    push = grade_pick("活塞讓2分", "老鷹", "活塞", -2)
    assert push["b"] == "活塞讓2分走" and push["c"] == "活塞贏2分" and push["d"] == PUSH
    dog = grade_pick("老鷹受讓2分", "老鷹", "活塞", -1)
    assert dog["d"] == SUCCESS and dog["c"] == "老鷹輸1分"
    dog_lose = grade_pick("老鷹受讓2分", "老鷹", "活塞", -5)
    assert dog_lose["d"] == FAIL
    assert grade_pick("活塞讓2.5分", "老鷹", "活塞", -2)["d"] == FAIL
    assert grade_pick("活塞讓2.5分", "老鷹", "活塞", -3)["d"] == SUCCESS
    assert resolve_home_margin("客116-主111 客隊贏5", "老鷹", "活塞") == -5
    assert resolve_home_margin("活塞116:老鷹111", "老鷹", "活塞") == -5
    print("nba_pick selftest ok")


if __name__ == "__main__":
    selftest()
