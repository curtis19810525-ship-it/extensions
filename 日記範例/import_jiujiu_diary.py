# -*- coding: utf-8 -*-
"""把玖九時段觀察的 C 盤與金流寫進量化日記，判斷交給 Excel 公式。

由「回家日常並合成.bat」在合成文字檔之後呼叫。

已存在、而且大盤氣候是手打文字的日期整日略過，不蓋掉 NotebookLM 的結論。
公式列再次執行時只更新事實欄，讓 Excel 重算。
"""

from __future__ import annotations

import re
import shutil
import sys
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
DIARY_NAMES = (
    "NBA26-27分析及日記.xlsx",
    "NBA26-27_Quant_Betting_Journal (1).xlsx",
    "NBA26-27_Quant_Betting_Journal.xlsx",
)
JIUJIU_NAMES = ("玖九盤口變化.xlsx",)
MASTER = "2_Master_Log"
EQUITY = "3_Equity_Timeline"
JOURNAL = "4_Daily_Journal"
LAST_ROW = 500
SEASON_START_YEAR = 2026

CLIMATE_A = "氣候A (放養紅利期)"
CLIMATE_B = "氣候B (設局誘盤期)"
CLIMATE_C = "氣候C (大收割日)"
CLIMATE_D = "氣候D (冷卻重置期)"
LOCK = "風控鎖倉"
LOCK_PICK = "【$0 風控鎖倉】"

NAVY = "1F4E78"
ICE = "DCE6F1"
GREEN = "E2EFDA"
LINE = "B0B7C3"
FONT_NAME = "Calibri"
THIN = Border(
    left=Side(style="thin", color=LINE),
    right=Side(style="thin", color=LINE),
    top=Side(style="thin", color=LINE),
    bottom=Side(style="thin", color=LINE),
)
FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_ICE = PatternFill("solid", fgColor=ICE)
FILL_GREEN = PatternFill("solid", fgColor=GREEN)
FONT_BODY = Font(name=FONT_NAME, size=11, color="1A1A1A")
FONT_HEAD = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)

# 事實欄。A–N 維持原本的流水帳，公式讀這些欄。
FACT_HEADERS = (
    (16, "客隊金流"),
    (17, "主隊金流"),
    (18, "C盤初盤讓分"),
    (19, "C盤終盤讓分"),
    (20, "客隊初水"),
    (21, "客隊終水"),
    (22, "主隊初水"),
    (23, "主隊終水"),
    (24, "客分"),
    (25, "主分"),
    (26, "客隊"),
    (27, "主隊"),
)
TITLE_RE = re.compile(
    r"^\s*(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{2})\s+(.+?)\s*@\s*(.+?)\s*$"
)
ROW_TIME_RE = re.compile(
    r"^\s*(?:(\d{1,2})-(\d{1,2})\s+)?(\d{1,2}):(\d{2})\s*$"
)
SPREAD_RE = re.compile(r"\(([+-]?\d+(?:\.\d+)?)(?:[+-]\d+)?\)\s*(\d+(?:\.\d+)?)?")
PCT_RE = re.compile(r"(\d+(?:\.\d+)?)\s*%")
SCORE_RE = re.compile(r"客.*?(\d{2,3})\s*[/／\-－]\s*.*?主.*?(\d{2,3})")
ROLE_RE = re.compile(r"[（(]主[)）]")


class ImportError_(Exception):
    pass


@dataclass
class Quote:
    when: datetime
    away_cf: float | None
    home_cf: float | None
    home_spread: float | None
    away_water: float | None
    home_water: float | None


@dataclass
class GameFacts:
    day: date
    tip: datetime
    away: str
    home: str
    away_cf: float
    home_cf: float
    open_spread: float
    close_spread: float
    away_open_water: float
    away_close_water: float
    home_open_water: float
    home_close_water: float
    away_score: int | None
    home_score: int | None

    @property
    def matchup(self) -> str:
        return f"{self.away} @ {self.home}"


def season_year(month: int) -> int:
    return SEASON_START_YEAR if month >= 7 else SEASON_START_YEAR + 1


def year_of(month: int, anchor: date) -> int:
    if month >= 10 and anchor.month <= 2:
        return anchor.year - 1
    return anchor.year


def clean_name(value) -> str:
    return ROLE_RE.sub("", str(value or "")).strip()


def parse_pct(value) -> float | None:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = float(value)
        return number / 100 if number > 1 else number
    matched = PCT_RE.search(str(value or ""))
    if not matched:
        return None
    return float(matched.group(1)) / 100


def parse_price(value) -> float | None:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = float(value)
        if 0.5 <= number <= 2:
            return number
        return None
    matched = re.search(r"(\d+(?:\.\d+)?)", str(value or ""))
    if not matched:
        return None
    number = float(matched.group(1))
    if 0.5 <= number <= 2:
        return number
    return None


def parse_side(value) -> tuple[float | None, float | None]:
    """回傳 (讓分, 水位)。有括號的那一側才有讓分。"""
    text = str(value or "").strip()
    if not text:
        return None, None
    matched = SPREAD_RE.search(text)
    if matched:
        water = float(matched.group(2)) if matched.group(2) else parse_price(text[matched.end():])
        return float(matched.group(1)), water
    return None, parse_price(text)


def parse_score(value) -> tuple[int | None, int | None]:
    text = str(value or "")
    matched = SCORE_RE.search(text)
    if not matched:
        return None, None
    return int(matched.group(1)), int(matched.group(2))


def _row_when(text: str, anchor: date) -> datetime | None:
    matched = ROW_TIME_RE.match(text)
    if not matched:
        return None
    month, day, hour, minute = matched.groups()
    if month is None:
        stamp_day = anchor
    else:
        stamp_month = int(month)
        stamp_day = date(year_of(stamp_month, anchor), stamp_month, int(day))
    return datetime(stamp_day.year, stamp_day.month, stamp_day.day, int(hour), int(minute))


def parse_period_sheet(ws) -> list[GameFacts]:
    games: list[GameFacts] = []
    row = 1
    last = ws.max_row or 1
    while row <= last:
        title = str(ws.cell(row, 1).value or "").strip()
        matched = TITLE_RE.match(title)
        if not matched:
            row += 1
            continue
        month, day, hour, minute, away_raw, home_raw = matched.groups()
        anchor = date(season_year(int(month)), int(month), int(day))
        tip = datetime(anchor.year, anchor.month, anchor.day, int(hour), int(minute))
        away = clean_name(away_raw)
        home = clean_name(home_raw)
        header = None
        for look in range(row + 1, min(row + 4, last + 1)):
            if str(ws.cell(look, 1).value or "").strip() == "時間":
                header = look
                break
        if header is None:
            row += 1
            continue
        quotes: list[Quote] = []
        scores = (None, None)
        cursor = header + 1
        while cursor <= last:
            marker = str(ws.cell(cursor, 1).value or "").strip()
            if TITLE_RE.match(marker):
                break
            if marker == "比賽結果":
                scores = parse_score(ws.cell(cursor, 2).value)
                if scores == (None, None):
                    scores = parse_score(ws.cell(cursor, 3).value)
            when = _row_when(marker, anchor)
            if when is not None and when < tip:
                away_spread, away_water = parse_side(ws.cell(cursor, 9).value)
                home_spread, home_water = parse_side(ws.cell(cursor, 8).value)
                signed = None
                if home_spread is not None and away_spread is None:
                    signed = abs(home_spread)
                elif away_spread is not None and home_spread is None:
                    signed = -abs(away_spread)
                if signed is not None and home_water is not None and away_water is not None:
                    quotes.append(Quote(
                        when,
                        parse_pct(ws.cell(cursor, 3).value),
                        parse_pct(ws.cell(cursor, 2).value),
                        signed,
                        away_water,
                        home_water,
                    ))
            cursor += 1
        usable = [item for item in quotes if item.away_cf is not None and item.home_cf is not None]
        if usable:
            opening, closing = usable[0], usable[-1]
            games.append(GameFacts(
                anchor, tip, away, home,
                closing.away_cf, closing.home_cf,
                opening.home_spread, closing.home_spread,
                opening.away_water, closing.away_water,
                opening.home_water, closing.home_water,
                scores[0], scores[1],
            ))
        row = cursor
    games.sort(key=lambda item: (item.day, item.tip, item.matchup))
    return games


def excel_ready(value):
    """新函式要加 _xlfn. 前綴，Excel 才不會在開啟時把公式刪掉。"""
    if not isinstance(value, str) or not value.startswith("="):
        return value
    return value.replace("TEXTJOIN(", "_xlfn.TEXTJOIN(")


def _put(cell, value, fill, align=CENTER, fmt=None):
    cell.value = excel_ready(value)
    cell.font = FONT_BODY
    cell.fill = fill
    cell.alignment = align
    cell.border = THIN
    if fmt:
        cell.number_format = fmt


def ensure_fact_headers(ws) -> None:
    for col, name in FACT_HEADERS:
        cell = ws.cell(2, col)
        if cell.value in (None, ""):
            cell.value = name
            cell.font = FONT_HEAD
            cell.fill = FILL_NAVY
            cell.alignment = CENTER
            cell.border = THIN


def climate_formula(row: int) -> str:
    day = f"A{row}"
    games = f"COUNTIF($A$3:$A${LAST_ROW},{day})"
    hot = (
        f"SUMPRODUCT(($A$3:$A${LAST_ROW}={day})"
        f"*((($P$3:$P${LAST_ROW}>=0.7)+($Q$3:$Q${LAST_ROW}>=0.7))>0))"
    )
    hi = (
        f"SUMPRODUCT(($A$3:$A${LAST_ROW}={day})"
        f"*((($P$3:$P${LAST_ROW}>=0.75)+($Q$3:$Q${LAST_ROW}>=0.75))>0))"
    )
    ygames = f"COUNTIF($A$3:$A${LAST_ROW},{day}-1)"
    yhot = (
        f"SUMPRODUCT(($A$3:$A${LAST_ROW}={day}-1)"
        f"*((($P$3:$P${LAST_ROW}>=0.7)+($Q$3:$Q${LAST_ROW}>=0.7))>0))"
    )
    yhi = (
        f"SUMPRODUCT(($A$3:$A${LAST_ROW}={day}-1)"
        f"*((($P$3:$P${LAST_ROW}>=0.75)+($Q$3:$Q${LAST_ROW}>=0.75))>0))"
    )
    yratio = f"IF({ygames}=0,0,{yhot}/{ygames})"
    ratio = f"IF({games}=0,0,{hot}/{games})"
    return (
        f'=IF({day}="","",'
        f'IF(AND(OR({yratio}>=0.4,{yhi}>=2),{ratio}<0.15),"{CLIMATE_D}",'
        f'IF(OR({ratio}>=0.4,{hi}>=2),"{CLIMATE_C}",'
        f'IF({ratio}>=0.15,"{CLIMATE_B}","{CLIMATE_A}"))))'
    )


def signal_formula(row: int) -> str:
    dog_cut = (
        f'IF(S{row}>0,OR(U{row}<=0.835,T{row}-U{row}>=0.08),OR(W{row}<=0.835,V{row}-W{row}>=0.08))'
    )
    line_up = f'IF(S{row}>0,S{row}-R{row},IF(S{row}<0,R{row}-S{row},0))'
    fav_cf = f'IF(S{row}>0,Q{row},P{row})'
    dog_cf = f'IF(S{row}>0,P{row},Q{row})'
    low_is_away = f'P{row}<=Q{row}'
    low_cut = (
        f'IF({low_is_away},OR(U{row}<=0.835,T{row}-U{row}>=0.08),OR(W{row}<=0.835,V{row}-W{row}>=0.08))'
    )
    high_water = f'IF({low_is_away},W{row},U{row})'
    p1 = f'AND(S{row}<>0,{fav_cf}>=0.7,OR({dog_cut},{line_up}>=0.5))'
    p2 = (
        f'OR(AND(Q{row}>=0.6,Q{row}>P{row},S{row}-R{row}>=0.5),'
        f'AND(P{row}>=0.6,P{row}>Q{row},R{row}-S{row}>=0.5))'
    )
    p3 = f'AND(MIN(P{row},Q{row})>=0.3,MIN(P{row},Q{row})<=0.49,{low_cut},{high_water}>1.05)'
    p4 = f'AND(S{row}<>0,{dog_cf}<={fav_cf},{dog_cf}>=0.3,{dog_cf}<=0.49,ABS(S{row})<8.5,{dog_cut})'
    return (
        f'=IF(OR(A{row}="",S{row}=""),"",'
        f'IF({p1},"高溫熔斷受讓",'
        f'IF({p2},"RLM逆向推盤",'
        f'IF({p3},"KeyPoint鎖水",'
        f'IF({p4},"低溫盲區受讓","{LOCK}")))))'
    )


def _dog_pick(row: int) -> str:
    points = f'TEXT(ABS(S{row}),"0.##")'
    return (
        f'IF(S{row}>0,Z{row}&" 受讓 +"&{points},AA{row}&" 受讓 +"&{points})'
    )


def _side_pick(row: int, away_bet: str) -> str:
    points = f'TEXT(ABS(S{row}),"0.##")'
    return (
        f'IF({away_bet},'
        f'IF(S{row}>0,Z{row}&" 受讓 +"&{points},Z{row}&" 讓 -"&{points}),'
        f'IF(S{row}<0,AA{row}&" 受讓 +"&{points},AA{row}&" 讓 -"&{points}))'
    )


def pick_formula(row: int) -> str:
    return (
        f'=IF(H{row}="","",'
        f'IF(H{row}="{LOCK}","{LOCK_PICK}",'
        f'IF(OR(H{row}="高溫熔斷受讓",H{row}="低溫盲區受讓"),{_dog_pick(row)},'
        f'IF(H{row}="KeyPoint鎖水",{_side_pick(row, f"P{row}<=Q{row}")},'
        f'{_side_pick(row, f"S{row}-R{row}>=0.5")}))))'
    )


def stake_formula(row: int) -> str:
    return (
        f'=IF(H{row}="","",'
        f'IF(H{row}="{LOCK}",0,'
        f'IF(LEFT(D{row},3)="氣候A",0.5,'
        f'IF(OR(H{row}="高溫熔斷受讓",H{row}="RLM逆向推盤"),1,0.5))))'
    )


def line_formula(row: int) -> str:
    water = (
        f'IF(OR(H{row}="高溫熔斷受讓",H{row}="低溫盲區受讓"),'
        f'IF(S{row}>0,U{row},W{row}),'
        f'IF(H{row}="KeyPoint鎖水",IF(P{row}<=Q{row},U{row},W{row}),'
        f'IF(S{row}-R{row}>=0.5,U{row},W{row})))'
    )
    return (
        f'=IF(H{row}="","",IF(H{row}="{LOCK}","—","C盤 "&TEXT({water},"0.000")))'
    )


def flow_formula(row: int) -> str:
    chosen = (
        f'IF(OR(H{row}="高溫熔斷受讓",H{row}="低溫盲區受讓"),'
        f'IF(S{row}>0,P{row},Q{row}),'
        f'IF(H{row}="KeyPoint鎖水",MIN(P{row},Q{row}),'
        f'IF(S{row}-R{row}>=0.5,P{row},Q{row})))'
    )
    return f'=IF(H{row}="","",IF(H{row}="{LOCK}",MAX(P{row},Q{row}),{chosen}))'


def score_formula(row: int) -> str:
    return (
        f'=IF(A{row}="","",IF(OR(X{row}="",Y{row}=""),"待開賽",X{row}&" : "&Y{row}))'
    )


def margin_formula(row: int) -> str:
    return f'=IF(OR(X{row}="",Y{row}=""),"",Y{row}-X{row})'


def _bet_is_dog(row: int) -> str:
    return (
        f'IF(OR(H{row}="高溫熔斷受讓",H{row}="低溫盲區受讓"),TRUE,'
        f'IF(H{row}="KeyPoint鎖水",IF(P{row}<=Q{row},S{row}>0,S{row}<0),'
        f'IF(S{row}-R{row}>=0.5,S{row}>0,S{row}<0)))'
    )


def result_formula(row: int) -> str:
    points = f"ABS(S{row})"
    split = f"MOD(ROUND({points}*4,0),2)=1"
    low = f"IF({split},{points}-0.25,{points})"
    high = f"IF({split},{points}+0.25,{points})"
    dog_margin = f"IF(S{row}>0,X{row}-Y{row},Y{row}-X{row})"
    dog = _bet_is_dog(row)
    edge = (
        f'IF({dog},{dog_margin}+{{line}},-({dog_margin})-{{line}})'
    )
    e1 = edge.format(line=low)
    e2 = edge.format(line=high)
    wins = f"(({e1})>0)+(({e2})>0)"
    losses = f"(({e1})<0)+(({e2})<0)"
    judged = (
        f'IF(AND({wins}=0,{losses}=0),"走盤",'
        f'IF({losses}=0,IF({wins}>=2,"全贏","半贏"),'
        f'IF({wins}=0,IF({losses}>=2,"全輸","半輸"),"走盤")))'
    )
    return (
        f'=IF(H{row}="","",'
        f'IF(H{row}="{LOCK}","鎖倉避險",'
        f'IF(OR(X{row}="",Y{row}=""),"待結算",{judged})))'
    )


def pnl_formula(row: int) -> str:
    odds = f'IFERROR(VALUE(TRIM(RIGHT(SUBSTITUTE(F{row}," ",REPT(" ",99)),99))),0)'
    return (
        f'=IF(OR(A{row}="",L{row}="",L{row}="待結算"),"",'
        f'IF(OR(L{row}="鎖倉避險",L{row}="走盤",L{row}="平手"),0,'
        f'IF(L{row}="全贏",N(I{row})*({odds}),'
        f'IF(L{row}="全輸",-N(I{row}),'
        f'IF(L{row}="半贏",0.5*N(I{row})*({odds}),'
        f'IF(L{row}="半輸",-0.5*N(I{row}),""))))))'
    )


def note_formula(row: int) -> str:
    return (
        f'=IF(H{row}="","",'
        f'C{row}&"。 "&H{row}&"。推薦 "&E{row}&"。注碼 "&TEXT(I{row},"0.0")&"U。"'
        f'&IF(L{row}="待結算","尚未開賽。","終場 "&J{row}&"，"&L{row}&"。"))'
    )


FORMULA_COLUMNS = (
    (4, climate_formula, None),
    (5, pick_formula, None),
    (6, line_formula, None),
    (7, flow_formula, "0.0%"),
    (8, signal_formula, None),
    (9, stake_formula, "0.0"),
    (10, score_formula, None),
    (11, margin_formula, "0.0"),
    (12, result_formula, None),
    (13, pnl_formula, '+0.000"U";-0.000"U";0.000"U"'),
    (14, note_formula, None),
)


def write_formulas(ws, row: int) -> None:
    for col, builder, fmt in FORMULA_COLUMNS:
        align = LEFT if col in (5, 6, 14) else CENTER
        _put(ws.cell(row, col), builder(row), FILL_GREEN, align, fmt)
        if col == 13:
            ws.cell(row, col).font = Font(name=FONT_NAME, size=11, bold=True)


def write_facts(ws, row: int, game: GameFacts, game_id: str, fresh: bool) -> None:
    if fresh:
        _put(ws.cell(row, 1), game.day, FILL_ICE, CENTER, "yyyy-mm-dd")
        _put(ws.cell(row, 2), game_id, FILL_ICE)
        _put(ws.cell(row, 3), game.matchup, FILL_ICE, LEFT)
    values = (
        (16, game.away_cf, "0.0%"),
        (17, game.home_cf, "0.0%"),
        (18, game.open_spread, "0.00"),
        (19, game.close_spread, "0.00"),
        (20, game.away_open_water, "0.000"),
        (21, game.away_close_water, "0.000"),
        (22, game.home_open_water, "0.000"),
        (23, game.home_close_water, "0.000"),
        (24, game.away_score, "0"),
        (25, game.home_score, "0"),
        (26, game.away, None),
        (27, game.home, None),
    )
    for col, value, fmt in values:
        _put(ws.cell(row, col), value, FILL_ICE, CENTER, fmt)
    ws.row_dimensions[row].height = 30


def water_cut(open_water: float, close_water: float) -> bool:
    return close_water <= 0.835 or open_water - close_water >= 0.08


def judge_signal(game: GameFacts) -> str:
    """跟 Excel 訊號公式同一套門檻，只給測試與預覽用。寫入日記的是公式。"""
    spread = game.close_spread
    opened = game.open_spread
    away_cf, home_cf = game.away_cf, game.home_cf
    if spread > 0:
        dog_cf, fav_cf = away_cf, home_cf
        dog_cut = water_cut(game.away_open_water, game.away_close_water)
        line_up = spread - opened
    elif spread < 0:
        dog_cf, fav_cf = home_cf, away_cf
        dog_cut = water_cut(game.home_open_water, game.home_close_water)
        line_up = opened - spread
    else:
        dog_cf, fav_cf = 0.0, 0.0
        dog_cut = False
        line_up = 0.0
    hot_home = home_cf >= 0.6 and home_cf > away_cf and spread - opened >= 0.5
    hot_away = away_cf >= 0.6 and away_cf > home_cf and opened - spread >= 0.5
    low_is_away = away_cf <= home_cf
    low_cf = min(away_cf, home_cf)
    if low_is_away:
        low_cut = water_cut(game.away_open_water, game.away_close_water)
        high_water = game.home_close_water
    else:
        low_cut = water_cut(game.home_open_water, game.home_close_water)
        high_water = game.away_close_water
    if spread != 0 and fav_cf >= 0.7 and (dog_cut or line_up >= 0.5):
        return "高溫熔斷受讓"
    if hot_home or hot_away:
        return "RLM逆向推盤"
    if 0.3 <= low_cf <= 0.49 and low_cut and high_water > 1.05:
        return "KeyPoint鎖水"
    if (
        spread != 0
        and dog_cf <= fav_cf
        and 0.3 <= dog_cf <= 0.49
        and abs(spread) < 8.5
        and dog_cut
    ):
        return "低溫盲區受讓"
    return LOCK


def climate_name(hot: int, games: int, hot_75: int, yesterday_was_c: bool) -> str:
    ratio = 0 if games == 0 else hot / games
    if yesterday_was_c and ratio < 0.15:
        return CLIMATE_D
    if ratio >= 0.4 or hot_75 >= 2:
        return CLIMATE_C
    if ratio >= 0.15:
        return CLIMATE_B
    return CLIMATE_A


def stake_units(signal: str, climate: str) -> float:
    if signal == LOCK:
        return 0
    if climate.startswith("氣候A"):
        return 0.5
    if signal in ("高溫熔斷受讓", "RLM逆向推盤"):
        return 1
    return 0.5


def settle_result(game: GameFacts, signal: str) -> str:
    if signal == LOCK:
        return "鎖倉避險"
    if game.away_score is None or game.home_score is None:
        return "待結算"
    points = abs(game.close_spread)
    split = round(points * 4) % 2 == 1
    lines = (points - 0.25, points + 0.25) if split else (points, points)
    if game.close_spread > 0:
        dog_margin = game.away_score - game.home_score
        bet_dog = signal in ("高溫熔斷受讓", "低溫盲區受讓") or (
            signal == "KeyPoint鎖水" and game.away_cf <= game.home_cf
        ) or (signal == "RLM逆向推盤" and game.close_spread - game.open_spread >= 0.5)
    else:
        dog_margin = game.home_score - game.away_score
        bet_dog = signal in ("高溫熔斷受讓", "低溫盲區受讓") or (
            signal == "KeyPoint鎖水" and game.home_cf < game.away_cf
        ) or (signal == "RLM逆向推盤" and game.open_spread - game.close_spread >= 0.5)
    if game.close_spread == 0:
        dog_margin = game.away_score - game.home_score
        bet_dog = False
    wins = losses = 0
    for line in lines:
        edge = dog_margin + line if bet_dog else -dog_margin - line
        if edge > 0:
            wins += 1
        elif edge < 0:
            losses += 1
    if wins == 0 and losses == 0:
        return "走盤"
    if losses == 0:
        return "全贏" if wins >= 2 else "半贏"
    if wins == 0:
        return "全輸" if losses >= 2 else "半輸"
    return "走盤"


def cell_date(value) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def manual_dates(ws) -> set[date]:
    found = set()
    for row in range(3, LAST_ROW + 1):
        day = cell_date(ws.cell(row, 1).value)
        climate = ws.cell(row, 4).value
        if day is not None and isinstance(climate, str) and not climate.startswith("="):
            found.add(day)
    return found


def formula_rows(ws) -> dict[tuple[date, str], int]:
    found = {}
    for row in range(3, LAST_ROW + 1):
        day = cell_date(ws.cell(row, 1).value)
        climate = ws.cell(row, 4).value
        matchup = str(ws.cell(row, 3).value or "").strip()
        if day is None or not matchup:
            continue
        if isinstance(climate, str) and climate.startswith("="):
            found[(day, matchup)] = row
    return found


def next_game_id(ws, day: date) -> int:
    highest = 0
    for row in range(3, LAST_ROW + 1):
        if cell_date(ws.cell(row, 1).value) != day:
            continue
        text = str(ws.cell(row, 2).value or "")
        matched = re.fullmatch(r"G(\d+)", text.strip())
        if matched:
            highest = max(highest, int(matched.group(1)))
    return highest + 1


def last_master_row(ws) -> int:
    last = 2
    for row in range(3, LAST_ROW + 1):
        if ws.cell(row, 1).value not in (None, ""):
            last = row
    return last


def extend_filter(ws, last: int) -> None:
    if last < 3:
        return
    current = ws.auto_filter.ref or ""
    end = last
    matched = re.search(r":[A-Z]+(\d+)$", current)
    if matched:
        end = max(end, int(matched.group(1)))
    ws.auto_filter.ref = f"A2:N{end}"


def journal_formula(day_cell: str, pending: bool) -> str:
    area_a = f"'{MASTER}'!$A$3:$A${LAST_ROW}"
    area_l = f"'{MASTER}'!$L$3:$L${LAST_ROW}"
    area_n = f"'{MASTER}'!$N$3:$N${LAST_ROW}"
    if pending:
        status = f'({area_l}="待結算")'
        empty = "沒有未開賽場次"
    else:
        status = f'(({area_l}<>"待結算")*({area_l}<>""))'
        empty = "沒有已結算場次"
    return (
        f'=IFERROR(TEXTJOIN(CHAR(10),TRUE,IF(({area_a}={day_cell})*{status},{area_n},"")),"{empty}")'
    )


def append_equity(wb, day: date) -> None:
    if EQUITY not in wb.sheetnames:
        return
    ws = wb[EQUITY]
    for row in range(3, LAST_ROW + 1):
        if cell_date(ws.cell(row, 1).value) == day:
            return
    row = 3
    while row <= LAST_ROW and ws.cell(row, 1).value not in (None, ""):
        row += 1
    _put(ws.cell(row, 1), day, FILL_ICE, CENTER, "yyyy-mm-dd")
    _put(
        ws.cell(row, 2),
        f'=IFERROR(INDEX(\'{MASTER}\'!$D$3:$D${LAST_ROW},MATCH(A{row},\'{MASTER}\'!$A$3:$A${LAST_ROW},0)),"")',
        FILL_GREEN, LEFT,
    )
    _put(ws.cell(row, 3), f"=COUNTIFS('{MASTER}'!A:A,A{row},'{MASTER}'!I:I,\">0\")", FILL_GREEN, CENTER, "0")
    _put(ws.cell(row, 4), f"=COUNTIFS('{MASTER}'!A:A,A{row},'{MASTER}'!I:I,0)", FILL_GREEN, CENTER, "0")
    _put(ws.cell(row, 5), f"=SUMIF('{MASTER}'!A:A,A{row},'{MASTER}'!I:I)", FILL_GREEN, CENTER, '0.0"U"')
    _put(
        ws.cell(row, 6),
        f"=SUMIF('{MASTER}'!A:A,A{row},'{MASTER}'!M:M)",
        FILL_GREEN, CENTER, '+0.000"U";-0.000"U";0.000"U"',
    )
    _put(ws.cell(row, 7), f"=SUM(F$3:F{row})", FILL_GREEN, CENTER, '+0.000"U";-0.000"U";0.000"U"')
    _put(
        ws.cell(row, 8),
        f'=IFERROR(COUNTIFS(\'{MASTER}\'!A:A,A{row},\'{MASTER}\'!L:L,"全贏")/C{row},0)',
        FILL_GREEN, CENTER, "0.0%",
    )
    if JOURNAL in wb.sheetnames:
        _put(
            ws.cell(row, 9),
            f'=HYPERLINK("#\'{JOURNAL}\'!A"&MATCH(A{row},\'{JOURNAL}\'!A:A,0),"查看當日日誌")',
            FILL_GREEN, CENTER,
        )
    ws.row_dimensions[row].height = 24


def append_journal(wb, day: date) -> None:
    if JOURNAL not in wb.sheetnames:
        return
    ws = wb[JOURNAL]
    for row in range(3, (ws.max_row or 3) + 1):
        if cell_date(ws.cell(row, 1).value) != day:
            continue
        banner = ws.cell(row, 2).value
        banner_text = str(banner or "")
        next_text = str(ws.cell(row + 1, 2).value or "")
        if banner_text.startswith("=") or (banner_text == "" and next_text == ""):
            _put(ws.cell(row, 2), f'="日期 "&TEXT(A{row},"yyyy-mm-dd")', FILL_NAVY, LEFT)
            ws.cell(row, 2).font = FONT_HEAD
            _put(ws.cell(row + 1, 2), journal_formula(f"A{row}", pending=True), FILL_ICE, TOP)
            _put(ws.cell(row + 2, 2), journal_formula(f"A{row}", pending=False), FILL_GREEN, TOP)
        return
    row = 2
    for cursor in range(3, (ws.max_row or 3) + 1):
        if ws.cell(cursor, 1).value not in (None, "") or ws.cell(cursor, 2).value not in (None, ""):
            row = cursor
    row += 2
    _put(ws.cell(row, 1), day, FILL_NAVY, CENTER, "yyyy-mm-dd")
    _put(ws.cell(row, 2), f'="日期 "&TEXT(A{row},"yyyy-mm-dd")', FILL_NAVY, LEFT)
    ws.cell(row, 2).font = FONT_HEAD
    _put(ws.cell(row + 1, 2), journal_formula(f"A{row}", pending=True), FILL_ICE, TOP)
    _put(ws.cell(row + 2, 2), journal_formula(f"A{row}", pending=False), FILL_GREEN, TOP)
    ws.row_dimensions[row + 1].height = 80
    ws.row_dimensions[row + 2].height = 80


def apply_games(wb, games: list[GameFacts]) -> dict:
    if MASTER not in wb.sheetnames:
        raise ImportError_(f"日記裡沒有 {MASTER}")
    ws = wb[MASTER]
    ensure_fact_headers(ws)
    blocked = manual_dates(ws)
    existing = formula_rows(ws)
    added = []
    updated = []
    skipped = []
    serial = {}
    for game in games:
        if game.day in blocked:
            skipped.append(game)
            continue
        key = (game.day, game.matchup)
        row = existing.get(key)
        if row is None:
            serial[game.day] = serial.get(game.day, next_game_id(ws, game.day))
            row = last_master_row(ws) + 1
            if row > LAST_ROW:
                raise ImportError_(f"流水帳只預留到第 {LAST_ROW} 列。")
            write_facts(ws, row, game, f"G{serial[game.day]}", fresh=True)
            write_formulas(ws, row)
            serial[game.day] += 1
            existing[key] = row
            added.append(game)
        else:
            write_facts(ws, row, game, str(ws.cell(row, 2).value or ""), fresh=False)
            write_formulas(ws, row)
            updated.append(game)
    if added or updated:
        extend_filter(ws, last_master_row(ws))
    fresh_days = sorted({game.day for game in added})
    for day in fresh_days:
        append_equity(wb, day)
        append_journal(wb, day)
    return {"added": added, "updated": updated, "skipped": skipped}


def search_roots() -> list[Path]:
    home = Path.home()
    roots = [
        Path(__file__).resolve().parent,
        Path(__file__).resolve().parent.parent,
        Path.cwd(),
        home / "OneDrive" / "NBA26-27",
        home / "OneDrive" / "Downloads",
        home / "Downloads",
        home / "Desktop",
        home / "OneDrive" / "桌面",
        home / "OneDrive" / "Desktop",
    ]
    unique = []
    seen = set()
    for root in roots:
        try:
            key = root.resolve()
        except OSError:
            continue
        if key in seen:
            continue
        seen.add(key)
        unique.append(root)
    return unique


def find_named(names: tuple[str, ...], explicit: Path | None) -> Path:
    if explicit is not None:
        if not explicit.is_file():
            raise ImportError_(f"找不到檔案：{explicit}")
        return explicit
    for name in names:
        for root in search_roots():
            path = root / name
            if path.is_file():
                return path
    raise ImportError_("找不到檔案：" + "、".join(names))


def backup(path: Path) -> Path:
    stamp = datetime.now().strftime("%Y%m%d%H%M%S")
    target = path.with_name(f"{path.stem}.bak-formula-{stamp}{path.suffix}")
    shutil.copy2(path, target)
    return target


def format_summary(result: dict) -> str:
    lines = [
        f"新寫入 {len(result['added'])} 場",
        f"更新事實 {len(result['updated'])} 場",
        f"略過已有手寫結論 {len(result['skipped'])} 場",
    ]
    for game in result["added"]:
        lines.append(f"  新增 {game.day.isoformat()} {game.matchup}")
    for game in result["updated"]:
        lines.append(f"  更新 {game.day.isoformat()} {game.matchup}")
    return "\n".join(lines)


def import_diary(jiujiu: Path, diary: Path, dry_run: bool = False) -> dict:
    source = load_workbook(jiujiu, data_only=False)
    if "時段觀察" not in source.sheetnames:
        raise ImportError_("玖九盤口變化裡沒有「時段觀察」。")
    games = parse_period_sheet(source["時段觀察"])
    source.close()
    book = load_workbook(diary)
    result = apply_games(book, games)
    print(format_summary(result))
    if dry_run:
        print("這是預覽，還沒有寫入。")
        book.close()
        return result
    book.calculation.calcMode = "auto"
    book.calculation.fullCalcOnLoad = True
    saved = backup(diary)
    try:
        book.save(diary)
    except PermissionError as exc:
        raise ImportError_(f"日記檔開著，沒有寫入。請先關掉 Excel。備份在 {saved.name}") from exc
    print(f"已寫入 {diary}")
    print(f"寫入前備份 {saved.name}")
    return result


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    dry_run = "--dry-run" in argv
    jiujiu = None
    diary = None
    if "--jiujiu" in argv:
        jiujiu = Path(argv[argv.index("--jiujiu") + 1])
    if "--diary" in argv:
        diary = Path(argv[argv.index("--diary") + 1])
    try:
        import_diary(
            find_named(JIUJIU_NAMES, jiujiu),
            find_named(DIARY_NAMES, diary),
            dry_run=dry_run,
        )
    except (ImportError_, OSError, IndexError, ValueError) as exc:
        print(exc)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
