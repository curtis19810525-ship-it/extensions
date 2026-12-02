# -*- coding: utf-8 -*-
import importlib.util
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "jiujiu_pick" / "fix_nba_team_parse.py"


def load():
    spec = importlib.util.spec_from_file_location("fix_nba_team_parse", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


fix = load()


def bare_team(value):
    return str(value or "").replace("(主)", "").replace(" ", "")


def same_club(left, right):
    x = bare_team(left)
    y = bare_team(right)
    if not x or not y:
        return True
    if x == y:
        return True
    short, long = (x, y) if len(x) <= len(y) else (y, x)
    return len(short) >= 2 and long.endswith(short)


def pick_away_home(names):
    home = ""
    for name in names:
        if "(主)" in name:
            home = name
    away = ""
    for name in names:
        if not away and not same_club(name, home):
            away = bare_team(name)
    return away, home


class SameTeamParseTests(unittest.TestCase):
    def test_home_title_does_not_take_the_away_slot(self):
        cases = [
            (["費城76人(主)", "費城76人", "丹佛金塊"], "丹佛金塊", "費城76人(主)"),
            (["76人", "費城76人(主)", "丹佛金塊"], "丹佛金塊", "費城76人(主)"),
            (["波士頓塞爾蒂克(主)", "塞爾蒂克", "夏洛特黃蜂"], "夏洛特黃蜂", "波士頓塞爾蒂克(主)"),
            (["奧克拉荷馬雷霆(主)", "雷霆", "布魯克林籃網"], "布魯克林籃網", "奧克拉荷馬雷霆(主)"),
        ]
        for names, away, home in cases:
            self.assertEqual(pick_away_home(names), (away, home))

    def test_upgrade_rewrites_the_installed_v3_parser(self):
        sample = "\n".join([
            "prefix",
            fix.OLD_PICK,
            fix.OLD_FALLBACK_IF,
            "middle",
            fix.OLD_INLINE,
            "tail",
        ])
        updated = fix.upgrade_v4(sample)
        self.assertIn(fix.MARKER4, updated)
        self.assertNotIn(fix.OLD_PICK, updated)
        self.assertNotIn("else if (!away)", updated)
        self.assertNotIn("大小讓赔賠NBA職籃未開賽滾球", updated)
        self.assertIn("sameClub(lines[j], home)", updated)
        self.assertIn("j < i + 16", updated)
        self.assertIn(fix.NEW_PICK, updated)
        again = fix.upgrade_v4(updated)
        self.assertEqual(again, updated)
