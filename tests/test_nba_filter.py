# -*- coding: utf-8 -*-
import importlib.util
import re
import sys
import types
import unittest
from datetime import date, datetime
from pathlib import Path
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parents[1]
FILTER = ROOT / "jiujiu_pick" / "nba_filter.py"
TZ = ZoneInfo("Asia/Taipei")


def _parse_start_time(開賽時間: str, ref: date | None = None):
    """對齊 VPS mlb_filter.parse_start_time：月日沒有年份時補 ref.year。"""
    s = str(開賽時間 or "").strip()
    if not s:
        return None
    ref = ref or datetime.now(TZ).date()
    m = re.search(r"(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})\s+(\d{1,2}):(\d{2})", s)
    if m:
        return datetime(
            int(m.group(1)),
            int(m.group(2)),
            int(m.group(3)),
            int(m.group(4)),
            int(m.group(5)),
            tzinfo=TZ,
        )
    m = re.search(r"(\d{2})-(\d{2})\s+(\d{1,2}):(\d{2})", s)
    if m:
        return datetime(
            ref.year,
            int(m.group(1)),
            int(m.group(2)),
            int(m.group(3)),
            int(m.group(4)),
            tzinfo=TZ,
        )
    m = re.search(r"(\d{1,2})[/\-](\d{1,2})\s+(\d{1,2}):(\d{2})", s)
    if m:
        return datetime(
            ref.year,
            int(m.group(1)),
            int(m.group(2)),
            int(m.group(3)),
            int(m.group(4)),
            tzinfo=TZ,
        )
    m = re.search(r"(\d{1,2}):(\d{2})", s)
    if m:
        return datetime(ref.year, ref.month, ref.day, int(m.group(1)), int(m.group(2)), tzinfo=TZ)
    return None


def load_filter():
    stub = types.ModuleType("mlb_filter")
    stub.parse_start_time = _parse_start_time
    sys.modules["mlb_filter"] = stub
    spec = importlib.util.spec_from_file_location("nba_filter_under_test", FILTER)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


nba_filter = load_filter()


def game(start: str, away: str = "黃蜂", home: str = "活塞") -> dict:
    return {"客隊": away, "主隊": home, "開賽時間": start, "原始區塊": ""}


class YearRolloverTests(unittest.TestCase):
    def test_dec_31_keeps_jan_1_game(self):
        now = datetime(2026, 12, 31, 15, 26, tzinfo=TZ)
        ok, reason = nba_filter.passes_nba_game(game("01-01 02:00"), now=now)
        self.assertTrue(ok, reason)
        self.assertEqual(reason, "OK")

    def test_dec_31_still_drops_same_day_started_game(self):
        now = datetime(2026, 12, 31, 15, 26, tzinfo=TZ)
        ok, reason = nba_filter.passes_nba_game(game("12-31 08:00"), now=now)
        self.assertFalse(ok)
        self.assertEqual(reason, "已開打")

    def test_dec_31_keeps_later_same_day_game(self):
        now = datetime(2026, 12, 31, 15, 26, tzinfo=TZ)
        ok, reason = nba_filter.passes_nba_game(game("12-31 19:00"), now=now)
        self.assertTrue(ok, reason)

    def test_jan_2_drops_jan_1_game_already_started(self):
        now = datetime(2027, 1, 2, 12, 0, tzinfo=TZ)
        ok, reason = nba_filter.passes_nba_game(game("01-01 02:00"), now=now)
        self.assertFalse(ok)
        self.assertEqual(reason, "已開打")

    def test_jan_1_drops_previous_dec_31_game(self):
        now = datetime(2027, 1, 1, 12, 0, tzinfo=TZ)
        ok, reason = nba_filter.passes_nba_game(game("12-31 08:00"), now=now)
        self.assertFalse(ok)
        self.assertEqual(reason, "已開打")

    def test_full_year_is_not_shifted(self):
        now = datetime(2026, 12, 31, 15, 26, tzinfo=TZ)
        start = datetime(2027, 1, 1, 2, 0, tzinfo=TZ)
        self.assertEqual(nba_filter.correct_nba_start(start, now), start)

    def test_logged_jan_1_games_pass_on_dec_31(self):
        now = datetime(2026, 12, 31, 15, 26, tzinfo=TZ)
        logged = [
            game("01-01 02:00", "聖安東尼奧馬刺", "夏洛特黃蜂(主)"),
            game("01-01 04:00", "密爾瓦基公鹿", "亞特蘭大老鷹(主)"),
            game("01-01 04:00", "洛杉磯快艇", "克里夫蘭騎士(主)"),
            game("01-01 04:00", "奧蘭多魔術", "印第安納溜馬(主)"),
            game("01-01 05:00", "丹佛金塊", "明尼蘇達灰狼(主)"),
            game("01-01 07:00", "布魯克林籃網", "沙加緬度國王(主)"),
        ]
        kept = nba_filter.filter_upcoming_nba_games(logged, now=now)
        self.assertEqual(len(kept), len(logged))

    def test_parser_still_fills_current_year(self):
        parsed = _parse_start_time("01-01 02:00", date(2026, 12, 31))
        self.assertEqual(parsed, datetime(2026, 1, 1, 2, 0, tzinfo=TZ))


if __name__ == "__main__":
    unittest.main()
