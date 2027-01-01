# -*- coding: utf-8 -*-
import os
import sys
import tempfile
import unittest

from openpyxl import Workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from jiujiu_pick.spread_compare import (
    accumulate,
    compare_game,
    format_moneyline_compare,
    format_period_compare,
    format_source_comment,
    format_source_line,
    format_spread_compare,
    parse_quote,
    read_period_games,
    settle_spread,
    update_workbook,
)


def _history_row(start, away, home, quote_a, quote_b, quote_c, ml_away, ml_home, away_score, home_score, side="客"):
    item = {
        "開賽": start,
        "客隊": away,
        "主隊": home,
        "讓分方": side,
        "第一次出現": start,
        "最後出現": start,
        "讓分A": quote_a,
        "讓分B": quote_b,
        "讓分C": quote_c,
        "獨贏客": ml_away,
        "獨贏主": ml_home,
        "客分": away_score,
        "主分": home_score,
        "A結算": "",
        "B結算": "",
        "C結算": "",
        "獨贏": "",
    }
    from jiujiu_pick.spread_compare import _settle_row

    _settle_row(item)
    return item


class SpreadCompareTest(unittest.TestCase):
    def test_quote_keeps_suffix_separate_from_points(self):
        parsed = parse_quote("(4-75)0.95")
        self.assertEqual(parsed["points"], 4)
        self.assertEqual(parsed["suffix"], "-75")
        self.assertEqual(parsed["odds"], 0.95)
        self.assertEqual(parsed["spread_key"], "(4-75)")

    def test_exact_four_follows_the_agreed_rule(self):
        self.assertEqual(settle_spread("(4-25)0.95", 4), "倒25%")
        self.assertEqual(settle_spread("(4-50)0.95", 4), "倒50%")
        self.assertEqual(settle_spread("(4-75)0.95", 4), "倒75%")
        self.assertEqual(settle_spread("(4+25)0.95", 4), "過25%")
        self.assertEqual(settle_spread("(4+50)0.95", 4), "過50%")
        self.assertEqual(settle_spread("(4+75)0.95", 4), "過75%")
        self.assertEqual(settle_spread("(4)0.925", 4), "走")
        self.assertEqual(settle_spread("(4-75)0.95", 5), "過")
        self.assertEqual(settle_spread("(4+75)0.95", 5), "過")
        self.assertEqual(settle_spread("(4+75)0.95", 3), "倒")
        self.assertEqual(settle_spread("(4+25)0.95", -3), "倒")
        self.assertEqual(settle_spread("(9)0.93", -3), "倒")
        self.assertEqual(settle_spread("(9.5)1.01", -3), "倒")
        self.assertEqual(settle_spread("(4)0.925", 3), "倒")

    def test_example_lookups_match_the_discussed_counts(self):
        archive = [
            _history_row("12-01 08:00", "馬刺", "雷霆", "(4-75)0.95", "(4)0.925", "(4-50)0.90", "0.584", "1.52", 118, 112),
            _history_row("12-02 08:00", "馬刺", "雷霆", "(4-75)0.95", "(4)0.925", "(4-50)0.88", "0.584", "1.52", 110, 106),
            _history_row("12-03 08:00", "馬刺", "雷霆", "(4-75)0.95", "(4)0.925", "(4-50)0.90", "0.620", "1.45", 108, 106),
            _history_row("12-04 08:00", "馬刺", "雷霆", "(4-75)0.88", "(4)0.925", "(4-50)0.90", "0.584", "1.52", 115, 110),
            _history_row("12-05 08:00", "馬刺", "雷霆", "(4-75)0.95", "(4)0.95", "(4-50)0.90", "0.584", "1.52", 100, 103),
            _history_row("12-06 08:00", "馬刺", "雷霆", "(4-50)0.95", "(4)0.925", "(4-50)0.90", "0.584", "1.52", 120, 112),
        ]
        game = {"開賽": "12-21 08:00", "客隊": "馬刺", "主隊": "雷霆", "讓分方": "客"}
        latest = {
            "讓分A": "(4-75)0.95",
            "讓分B": "(4)0.925",
            "讓分C": "(4-50)0.90",
            "獨贏客": "0.584",
            "獨贏主": "1.52",
        }
        result = compare_game(game, latest, archive)
        self.assertEqual(result["B比對"], "1過/1倒，50%，不推薦")
        self.assertEqual(result["C比對"], "1過/2倒，33%，不推薦")
        self.assertEqual(result["獨贏比對"], "A 2過/2倒，獨贏 3贏/1輸")

    def test_partial_cover_counts_once(self):
        archive = [
            _history_row("12-01 08:00", "尼克", "巫師", "(9+25)0.95", "(9)0.93", "(9.5)1.01", "0.32", "2.66", 115, 105),
            _history_row("12-02 08:00", "尼克", "巫師", "(9+25)0.95", "(9)0.93", "(9.5)1.01", "0.32", "2.66", 113, 105),
            _history_row("12-03 08:00", "尼克", "巫師", "(9+25)0.95", "(9)0.93", "(9.5)1.01", "0.32", "2.66", 114, 105),
            _history_row("12-04 08:00", "尼克", "巫師", "(9-25)0.95", "(9)0.93", "(9.5)1.01", "0.32", "2.66", 114, 105),
        ]
        self.assertEqual(archive[0]["A結算"], "過")
        self.assertEqual(archive[0]["B結算"], "過")
        self.assertEqual(archive[1]["A結算"], "倒")
        self.assertEqual(archive[1]["B結算"], "倒")
        self.assertEqual(archive[2]["A結算"], "過25%")
        self.assertEqual(archive[2]["B結算"], "走")
        self.assertEqual(archive[3]["A結算"], "倒25%")
        game = {"開賽": "12-21 08:00", "客隊": "湖人", "主隊": "勇士", "讓分方": "客"}
        latest = {
            "讓分A": "(9+25)0.95",
            "讓分B": "(9)0.93",
            "讓分C": "",
            "獨贏客": "0.32",
            "獨贏主": "2.66",
        }
        result = compare_game(game, latest, archive)
        self.assertEqual(result["B比對"], "1過/1倒，50%，不推薦")
        self.assertEqual(result["獨贏比對"], "A 2過/1倒，獨贏 3贏/0輸")

    def test_same_game_counts_once(self):
        first = _history_row("12-01 08:00", "馬刺", "雷霆", "(4-75)0.95", "(4)0.925", "(4-50)0.90", "0.584", "1.52", 118, 112)
        again = dict(first)
        again["第一次出現"] = "12-01 06:00"
        game = {"開賽": "12-21 08:00", "客隊": "湖人", "主隊": "勇士", "讓分方": "客"}
        latest = {
            "讓分A": "(4-75)0.95",
            "讓分B": "(4)0.925",
            "讓分C": "",
            "獨贏客": "",
            "獨贏主": "",
        }
        result = compare_game(game, latest, [first, again])
        self.assertEqual(result["B比對"], "1過/0倒，100%，推薦")

    def test_period_sheet_layout_accumulates_and_settles(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        ws["A1"] = "12-21 05:00太陽灰熊(主)"
        headers = ["時間", "", "", "灰熊讓分", "太陽受讓", "灰熊讓分B", "太陽受讓B", "灰熊讓分C", "太陽受讓C", "太陽獨贏", "灰熊獨贏"]
        for col, header in enumerate(headers, 1):
            ws.cell(2, col, header)
        ws["A3"] = "12-20 12:01"
        ws["D3"] = "(4-75)0.95"
        ws["E3"] = 0.95
        ws["F3"] = "(4)0.925"
        ws["G3"] = 0.961
        ws["H3"] = "(4-50)0.90"
        ws["J3"] = 0.584
        ws["K3"] = 1.52
        ws["A4"] = "12-20 13:01"
        ws["D4"] = "(4-75)0.95"
        ws["F4"] = "(4)0.925"
        ws["H4"] = "(4-50)0.90"
        ws["J4"] = 0.584
        ws["K4"] = 1.52
        ws["A5"] = "比賽結果"
        ws["B5"] = "（客）太陽110/（主）灰熊118，（主）灰熊贏8分"
        notes = wb.create_sheet("賽事筆記")
        notes["A1"] = "場次"
        notes["B1"] = "比賽結果"

        games = read_period_games(ws)
        self.assertEqual(len(games), 1)
        self.assertEqual(games[0]["客隊"], "太陽")
        self.assertEqual(games[0]["主隊"], "灰熊")
        self.assertEqual(games[0]["讓分方"], "主")
        self.assertEqual(len(games[0]["quotes"]), 2)
        self.assertEqual(games[0]["quotes"][0]["讓分A"], "(4-75)0.95")
        self.assertEqual(games[0]["quotes"][0]["讓分B"], "(4)0.925")

        rows = accumulate([], games, {})
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["客分"], 110)
        self.assertEqual(rows[0]["主分"], 118)
        # 主隊讓分，主隊贏 8 分，(4-75)、(4)、(4-50) 都過，獨贏讓分方贏
        self.assertEqual(rows[0]["A結算"], "過")
        self.assertEqual(rows[0]["B結算"], "過")
        self.assertEqual(rows[0]["C結算"], "過")
        self.assertEqual(rows[0]["獨贏"], "贏")

        handle = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        handle.close()
        try:
            wb.save(handle.name)
            summary = update_workbook(handle.name)
            self.assertEqual(summary["archive"], 1)
            self.assertEqual(summary["games"], 1)
            # 活頁簿存檔再打開後，重算不能因為列印設定中斷。
            again = update_workbook(handle.name)
            self.assertEqual(again["games"], 1)
            from openpyxl import load_workbook

            saved = load_workbook(handle.name)
            self.assertIn("盤口累積", saved.sheetnames)
            self.assertIn("盤口比對", saved.sheetnames)
            self.assertEqual(saved["盤口比對"]["G2"].value, "尚無紀錄")
            archive = saved["盤口累積"]
            headers = [archive.cell(1, col).value for col in range(1, 22)]
            self.assertEqual(archive.cell(2, headers.index("A結算") + 1).value, "過")
            period = saved["時段觀察"]
            self.assertIsNone(period.cell(2, 12).value)
            self.assertTrue(str(period.cell(3, 6).value).startswith("(4)0.925\n"))
            self.assertIn("尚無過盤場次", period.cell(3, 6).value)
            self.assertEqual(period.cell(3, 6).value, period.cell(4, 6).value)
            self.assertTrue(period.cell(3, 6).alignment.wrap_text)
            self.assertEqual(period.cell(3, 6).alignment.horizontal, "left")
            self.assertEqual(period.row_dimensions[3].height, 84)
            self.assertEqual(period.cell(3, 6).font.size, 16)
            self.assertEqual(period.column_dimensions["F"].width, 38)
            self.assertEqual(period.column_dimensions["K"].width, 38)
            self.assertEqual(period["D3"].value, "(4-75)0.95")
            archive = saved["盤口累積"]
            headers = [archive.cell(1, col).value for col in range(1, 22)]
            self.assertEqual(archive.cell(2, headers.index("讓分B") + 1).value, "(4)0.925")
        finally:
            os.unlink(handle.name)

    def test_each_quote_row_compares_its_own_line(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        ws["A1"] = "12-21 05:00太陽灰熊(主)"
        headers = ["時間", "", "", "灰熊讓分", "太陽受讓", "灰熊讓分B", "太陽受讓B", "灰熊讓分C", "太陽受讓C", "太陽獨贏", "灰熊獨贏"]
        for col, header in enumerate(headers, 1):
            ws.cell(2, col, header)
        ws["A3"] = "12-20 12:01"
        ws["D3"] = "(4-75)0.95"
        ws["F3"] = "(4)0.925"
        ws["H3"] = "(4-50)0.90"
        ws["J3"] = 0.584
        ws["K3"] = 1.52
        ws["A4"] = "12-20 13:01"
        ws["D4"] = "(4-75)0.88"
        ws["F4"] = "(4)0.925"
        ws["H4"] = "(4-50)0.90"
        ws["J4"] = 0.584
        ws["K4"] = 1.52

        archive = wb.create_sheet("盤口累積")
        archive_headers = [
            "開賽", "客隊", "主隊", "讓分方", "第一次出現", "最後出現",
            "讓分A", "讓分B", "讓分C", "獨贏客", "獨贏主", "客分", "主分",
            "A結算", "B結算", "C結算", "獨贏",
        ]
        for col, header in enumerate(archive_headers, 1):
            archive.cell(1, col, header)
        history = [
            ("12-01 08:00", "(4-75)0.95", 110, 100),
            ("12-02 08:00", "(4-75)0.88", 100, 110),
        ]
        for offset, (start, quote_a, away_score, home_score) in enumerate(history, 2):
            values = [
                start, "湖人", "勇士", "客", start, start,
                quote_a, "(4)0.925", "(4-50)0.90", "0.584", "1.52",
                away_score, home_score, "", "", "", "",
            ]
            for col, value in enumerate(values, 1):
                archive.cell(offset, col, value)

        handle = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        handle.close()
        try:
            wb.save(handle.name)
            summary = update_workbook(handle.name)
            self.assertEqual(summary["period_rows"], 2)
            from openpyxl import load_workbook

            saved = load_workbook(handle.name)
            period = saved["時段觀察"]
            first = period.cell(3, 6).value
            second = period.cell(4, 6).value
            self.assertTrue(str(first).startswith("(4)0.925\n"))
            self.assertIn("1過/0倒，100%，推薦", first)
            self.assertIn("0過/1倒，0%，不推薦", second)
            self.assertIsNone(saved["時段觀察"].cell(2, 12).value)
            self.assertEqual(saved["盤口比對"]["A2"].value, "12-21 05:00")
            again = update_workbook(handle.name)
            self.assertEqual(again["period_rows"], 2)
            saved = load_workbook(handle.name)
            self.assertIsNone(saved["時段觀察"].cell(2, 12).value)
            self.assertEqual(saved["時段觀察"].cell(3, 6).value, first)
            comment = saved["時段觀察"].cell(3, 6).comment
            self.assertIsNotNone(comment)
            self.assertIn("B 來源", comment.text)
            self.assertIn("湖人110 勇士100", comment.text)
            self.assertIn("a盤湖人讓（4-75）0.95", comment.text)
            self.assertIn("b盤（4）0.925", comment.text)
        finally:
            os.unlink(handle.name)

    def test_source_line_matches_the_agreed_format(self):
        item = _history_row(
            "12-22 08:00", "熱火", "塞爾提克",
            "(4)0.95", "(4)0.925", "(4-50)0.90",
            "0.610", "1.45", 120, 112, side="客",
        )
        self.assertEqual(
            format_source_line(item, "B"),
            "12-22 08:00 熱火120 塞爾提克112 a盤熱火讓（4）0.95,b盤（4）0.925 熱火過盤 熱火獨贏",
        )
        self.assertEqual(
            format_source_line(item, "C"),
            "12-22 08:00 熱火120 塞爾提克112 a盤熱火讓（4）0.95,c盤（4-50）0.90 熱火過盤 熱火獨贏",
        )
        self.assertEqual(
            format_source_line(item, "ML"),
            "12-22 08:00 熱火120 塞爾提克112 a盤熱火讓（4）0.95,獨贏 熱火0.61/塞爾提克1.45 熱火過盤 熱火獨贏",
        )
        empty = format_source_comment([], [], [])
        self.assertIn("B 來源\n尚無歷史比賽", empty)
        self.assertIn("C 來源\n尚無歷史比賽", empty)
        self.assertIn("獨贏來源\n尚無歷史比賽", empty)

    def test_compare_column_stays_beside_odds_when_helper_columns_exist(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        ws["A1"] = "12-21 05:00太陽灰熊(主)"
        headers = ["時間", "灰熊（主）", "太陽", "灰熊讓分", "太陽受讓", "灰熊讓分B", "太陽受讓B", "灰熊讓分C", "太陽受讓C", "太陽獨贏", "灰熊獨贏"]
        for col, header in enumerate(headers, 1):
            ws.cell(2, col, header)
        ws.cell(2, 40, "主金流%")
        ws.cell(2, 41, "讓分A")
        ws.cell(2, 42, "盤口比對")
        ws["A3"] = "12-20 12:01"
        ws["D3"] = "(4-75)0.95"
        ws["F3"] = "(4)0.925"
        ws["H3"] = "(4-50)0.90"
        ws["J3"] = 0.584
        ws["K3"] = 1.52
        ws.cell(3, 42, "舊欄")

        handle = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        handle.close()
        try:
            wb.save(handle.name)
            update_workbook(handle.name)
            from openpyxl import load_workbook

            saved = load_workbook(handle.name)["時段觀察"]
            self.assertIsNone(saved.cell(2, 12).value)
            self.assertIsNone(saved.cell(2, 13).value)
            self.assertTrue(str(saved.cell(3, 6).value).startswith("(4)0.925\n"))
            self.assertIn("｜", saved.cell(3, 6).value)
            self.assertEqual(saved.cell(2, 40).value, "主金流%")
            self.assertEqual(saved.cell(2, 41).value, "讓分A")
            self.assertIsNone(saved.cell(2, 42).value)
            self.assertIsNone(saved.cell(3, 42).value)
        finally:
            os.unlink(handle.name)

    def test_period_compare_text_keeps_three_lines(self):
        text = format_period_compare({
            "B比對": "1過/0倒，100%，推薦",
            "C比對": "尚無紀錄",
            "獨贏比對": "A 1過/0倒，獨贏 1贏/0輸",
        })
        self.assertEqual(
            text,
            "B 1過/0倒，100%，推薦\nC 尚無紀錄\n獨贏 A 1過/0倒，獨贏 1贏/0輸",
        )

    def test_pregame_thought_row_grows_to_show_last_line(self):
        from jiujiu_pick.spread_compare import fit_thought_rows

        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        for col, width in (("B", 15), ("C", 13), ("D", 14), ("E", 12)):
            ws.column_dimensions[col].width = width
        ws["A1"] = "賽前想法"
        ws["B1"] = "黃蜂戰力較佳魔術傷兵較多，黃蜂連勝讓1-25降至1+50不合理，所以我看好魔術"
        ws.row_dimensions[1].height = 36
        fitted = fit_thought_rows(ws)
        self.assertEqual(fitted, 1)
        self.assertGreater(ws.row_dimensions[1].height, 36)
        self.assertTrue(ws["B1"].alignment.wrap_text)
        self.assertEqual(ws["B1"].font.size, 18)

    def test_empty_history_label(self):
        self.assertEqual(format_spread_compare(0, 0, 0.925), "尚無紀錄")
        self.assertEqual(format_moneyline_compare(0, 0, 0, 0), "尚無紀錄")

    def test_period_recommendation_names_the_team(self):
        from jiujiu_pick.spread_compare import format_period_side

        favorite = format_period_side(
            {
                "B比對": "2過/0倒，100%，推薦",
                "C比對": "1過/0倒，100%，推薦",
                "獨贏比對": "A 1過/0倒，獨贏 1贏/0輸",
                "獨贏勝": 1,
                "獨贏敗": 0,
            },
            "黃蜂",
            0.88,
        )
        dog = format_period_side(
            {
                "B比對": "0過/1倒，0%，不推薦",
                "C比對": "0過/1倒，0%，不推薦",
                "獨贏比對": "A 0過/1倒，獨贏 0贏/1輸",
                "獨贏勝": 0,
                "獨贏敗": 1,
            },
            "魔術",
            0.97,
        )
        self.assertEqual(
            favorite,
            "B 2過/0倒，100%，推薦黃蜂\nC 1過/0倒，100%，推薦黃蜂\n獨贏 A 1過/0倒，獨贏 1贏/0輸，推薦黃蜂獨贏",
        )
        self.assertEqual(
            dog,
            "B 0過/1倒，0%，不推薦魔術\nC 0過/1倒，0%，不推薦魔術\n獨贏 A 0過/1倒，獨贏 0贏/1輸，不推薦魔術獨贏",
        )
        self.assertEqual(
            format_period_side({"B比對": "尚無紀錄", "C比對": "尚無紀錄", "獨贏比對": "尚無紀錄"}, "黃蜂", 0.88),
            "B 尚無紀錄\nC 尚無紀錄\n獨贏 尚無紀錄",
        )

    def test_recalc_keeps_live_headers_and_fixes_plus_line(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        ws["A1"] = "12-19 08:00尼克巫師(主)"
        headers = ["時間", "巫師（主）", "尼克", "尼克讓分", "巫師受讓", "尼克讓分B", "巫師受讓B", "尼克讓分C", "巫師受讓C", "尼克獨贏", "巫師獨贏"]
        for col, header in enumerate(headers, 1):
            ws.cell(2, col, header)
        ws["A3"] = "12-19 07:01"
        ws["D3"] = "(9+25)0.95"
        ws["F3"] = "(9)0.93"
        ws["H3"] = "(9.5)1.01"
        ws["J3"] = 0.32
        ws["K3"] = 2.66
        ws["A4"] = "比賽結果"
        ws["B4"] = "（客）尼克105/（主）巫師108，（主）巫師贏3分"

        archive = wb.create_sheet("盤口累積")
        live_headers = [
            "開賽", "客隊", "主隊", "讓分客", "第一次出現", "最後出現",
            "讓分A", "讓分B", "讓分C", "獨贏客", "獨贏主", "客分", "主分",
            "A結果", "B結果", "C結果", "獨贏",
        ]
        for col, header in enumerate(live_headers, 1):
            archive.cell(1, col, header)
        values = [
            "12-19 08:00", "尼克", "巫師", "客", "12-19 07:01", "12-19 07:01",
            "(9+25)0.95", "(9)0.93", "(9.5)1.01", "0.32", "2.66",
            105, 108, "過", "倒", "倒", "輸",
        ]
        for col, value in enumerate(values, 1):
            archive.cell(2, col, value)

        handle = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        handle.close()
        try:
            wb.save(handle.name)
            update_workbook(handle.name)
            from openpyxl import load_workbook

            saved = load_workbook(handle.name)["盤口累積"]
            headers = [saved.cell(1, col).value for col in range(1, 22)]
            self.assertEqual(headers[3], "讓分客")
            self.assertEqual(headers[9:13], ["A受讓", "B受讓", "C受讓", "受讓方獨贏"])
            self.assertEqual(headers[17:21], ["A結果", "B結果", "C結果", "獨贏"])
            self.assertEqual(saved.cell(2, 18).value, "倒")
            self.assertEqual(saved.cell(2, 19).value, "倒")
            self.assertEqual(saved.cell(2, 20).value, "倒")
            self.assertEqual(saved.cell(2, 21).value, "輸")
        finally:
            os.unlink(handle.name)


    def test_underdog_line_reverses_suffix_and_counts_the_other_side(self):
        from jiujiu_pick.spread_compare import compare_dog_game, dog_quote, reverse_spread_key

        self.assertEqual(reverse_spread_key("(7+75)0.95"), "(+7-75)")
        self.assertEqual(reverse_spread_key("(7)0.95"), "(+7)")
        self.assertEqual(dog_quote("(7+75)0.95", 0.88), "(+7-75)0.88")

        archive = [
            _history_row("12-01 08:00", "籃網", "拓荒者", "(7+75)0.95", "(7)0.92", "(7.5)1.08", "2.15", "0.39", 100, 108, side="主"),
            _history_row("12-02 08:00", "籃網", "拓荒者", "(7+75)0.95", "(7)0.92", "(7.5)1.08", "2.15", "0.39", 110, 106, side="主"),
            _history_row("12-03 08:00", "籃網", "拓荒者", "(7)0.95", "(7)0.92", "(7.5)1.08", "2.15", "0.39", 100, 108, side="主"),
        ]
        for item, dog_b in zip(archive, ("0.88", "0.88", "0.88")):
            item["A受讓"] = dog_quote(item["讓分A"], 0.95)
            item["B受讓"] = dog_quote(item["讓分B"], dog_b)
            item["C受讓"] = dog_quote(item["讓分C"], 0.80)
            item["受讓方獨贏"] = item["獨贏客"]
        self.assertEqual(archive[0]["A結算"], "過")
        self.assertEqual(archive[1]["A結算"], "倒")
        game = {"開賽": "12-30 11:10", "客隊": "籃網", "主隊": "拓荒者", "讓分方": "主"}
        latest = {
            "讓分A": "(7+75)0.95",
            "讓分B": "(7)0.92",
            "讓分C": "(7.5)1.08",
            "A受讓": "(+7-75)0.95",
            "B受讓": "(+7)0.88",
            "C受讓": "(+7.5)0.8",
            "受讓方獨贏": "2.15",
            "獨贏客": "2.15",
            "獨贏主": "0.39",
        }
        result = compare_dog_game(game, latest, archive)
        # 第一場主隊贏 8，讓分方過，受讓方倒。第二場主隊輸球，受讓方過。
        # 第三場讓分 A 是 (7)，受讓盤不同，不列入。
        self.assertEqual(result["B比對"], "1過/1倒，50%，不推薦")
        self.assertEqual(result["獨贏比對"], "A 1過/1倒，獨贏 1贏/1輸")

    def test_snapshot_fills_receiving_odds_and_charts_move_right(self):
        from openpyxl.chart import LineChart, Reference

        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        ws["A1"] = "12-30 11:10籃網拓荒者(主)"
        headers = ["時間", "拓荒者（主）", "籃網", "拓荒者讓分", "籃網受讓", "拓荒者讓分B", "籃網受讓B", "拓荒者讓分C", "籃網受讓C", "拓荒者獨贏", "籃網獨贏"]
        for col, header in enumerate(headers, 1):
            ws.cell(2, col, header)
        ws["A3"] = "12-29 13:01"
        ws["D3"] = "(7+75)0.95"
        ws["E3"] = 0.95
        ws["F3"] = "(7)"
        ws["G3"] = 0.884
        ws["H3"] = "(7.5)1.08"
        ws["I3"] = 0.806
        ws["J3"] = 0.396
        ws["K3"] = 2.15
        chart = LineChart()
        chart.add_data(Reference(ws, min_col=2, min_row=2, max_row=3))
        ws.add_chart(chart, "M2")

        archive = wb.create_sheet("盤口累積")
        old_headers = [
            "開賽", "客隊", "主隊", "讓分方", "第一次出現", "最後出現",
            "讓分A", "讓分B", "讓分C", "獨贏客", "獨贏主", "客分", "主分",
            "A結算", "B結算", "C結算", "獨贏",
        ]
        for col, header in enumerate(old_headers, 1):
            archive.cell(1, col, header)
        old_row = [
            "12-28 08:00", "籃網", "拓荒者", "主", "12-27 13:01", "12-27 13:01",
            "(7+75)0.95", "(7)", "(7.5)1.08", "2.15", "0.39",
            100, 108, "", "", "", "",
        ]
        for col, value in enumerate(old_row, 1):
            archive.cell(2, col, value)

        snap = wb.create_sheet("NBA快照")
        snap_headers = [
            "抓取時間", "開賽時間", "客隊", "主隊",
            "讓球1_客盤", "讓球1_客賠率", "讓球1_主盤", "讓球1_主賠率",
            "讓球2_客盤", "讓球2_客賠率", "讓球2_主盤", "讓球2_主賠率",
            "讓球3_客盤", "讓球3_客賠率", "讓球3_主盤", "讓球3_主賠率",
            "獨贏_客", "獨贏_主",
        ]
        for col, header in enumerate(snap_headers, 1):
            snap.cell(1, col, header)
        snap_row = [
            "2026-12-27 13:01:25", "12-28 08:00", "布魯克林籃網", "波特蘭拓荒者(主)",
            None, 0.95, "7+75", 0.95,
            None, 0.884, "7", None,
            None, 0.806, "7.5", 1.08,
            2.15, 0.39,
        ]
        for col, value in enumerate(snap_row, 1):
            snap.cell(2, col, value)

        handle = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        handle.close()
        try:
            wb.save(handle.name)
            update_workbook(handle.name)
            from openpyxl import load_workbook

            saved = load_workbook(handle.name)
            period = saved["時段觀察"]
            self.assertIsNone(period.cell(2, 12).value)
            self.assertIsNone(period.cell(2, 13).value)
            self.assertTrue(str(period.cell(3, 7).value).startswith("0.884\n"))
            self.assertIn("｜", period.cell(3, 7).value)
            self.assertEqual(period._charts[0].anchor._from.col, 17)
            again = update_workbook(handle.name)
            self.assertEqual(again["period_rows"], 1)
            saved = load_workbook(handle.name)
            self.assertEqual(saved["時段觀察"]._charts[0].anchor._from.col, 17)
            archive = saved["盤口累積"]
            headers = [archive.cell(1, col).value for col in range(1, 22)]
            filled = None
            for row in range(2, archive.max_row + 1):
                if archive.cell(row, 1).value == "12-28 08:00":
                    filled = row
                    break
            self.assertIsNotNone(filled)
            self.assertEqual(archive.cell(filled, headers.index("B受讓") + 1).value, "(+7)0.884")
            self.assertEqual(archive.cell(filled, headers.index("受讓方獨贏") + 1).value, "2.15")
            self.assertEqual(saved["盤口比對"].cell(1, 7).value, "B比對")
        finally:
            os.unlink(handle.name)

    def test_cover_range_splits_when_middle_odds_is_short(self):
        from jiujiu_pick.spread_compare import (
            cover_odds_groups,
            format_cover_range,
            cover_range_position,
        )

        rows = []
        # 0.90 三筆全過，0.91 只有一筆，0.92 三筆裡兩過一倒。
        specs = [
            ("12-01 08:00", 0.90, 110, 100),
            ("12-02 08:00", 0.90, 111, 100),
            ("12-03 08:00", 0.90, 112, 100),
            ("12-04 08:00", 0.91, 110, 100),
            ("12-05 08:00", 0.92, 110, 100),
            ("12-06 08:00", 0.92, 111, 100),
            ("12-07 08:00", 0.92, 100, 110),
        ]
        for start, odds, away, home in specs:
            rows.append(_history_row(start, "湖人", "勇士", "(5.5)0.95", f"(5.5){odds}", "(6)0.90", "0.60", "1.40", away, home))
        groups = cover_odds_groups(
            rows,
            lambda item: item.get("讓分B"),
            lambda item: item.get("B結算") == "過" or str(item.get("B結算")).startswith("過"),
            lambda item: item.get("B結算") == "倒" or str(item.get("B結算")).startswith("倒"),
        )
        self.assertEqual(format_cover_range(groups), "0.90、0.92")
        self.assertEqual(cover_range_position(0.90, groups), "區間內")
        self.assertEqual(cover_range_position(0.91, groups), "不在區間")
        self.assertEqual(cover_range_position(1.01, [[1.018, 1.049]]), "低於區間")

    def test_range_block_keeps_other_period_columns(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        ws["A1"] = "12-28 08:00鵜鶘暴龍(主)"
        headers = ["時間", "暴龍（主）", "鵜鶘", "暴龍讓分", "鵜鶘受讓", "暴龍讓分B", "鵜鶘受讓B", "暴龍讓分C", "鵜鶘受讓C", "暴龍獨贏", "鵜鶘獨贏"]
        for col, header in enumerate(headers, 1):
            ws.cell(2, col, header)
        ws["A3"] = "12-28 20:19"
        ws["B3"] = "62% 113人"
        ws["C3"] = "38% 70人"
        ws["D3"] = "(5+75)0.95"
        ws["E3"] = 0.90
        ws["F3"] = "(5)0.98"
        ws["G3"] = 0.87
        ws["H3"] = "(5.5)1.06"
        ws["I3"] = 0.80
        ws["J3"] = 0.52
        ws["K3"] = 1.61
        ws["A4"] = "賽前預測"
        ws["E5"] = "暴龍讓5分"
        ws["A6"] = "賽前想法"
        ws["B6"] = "看好暴龍"
        ws["A7"] = "比賽結果"
        ws["B7"] = "尚未開賽"
        ws.column_dimensions["D"].width = 14
        ws.row_dimensions[6].height = 48

        archive = wb.create_sheet("盤口累積")
        archive_headers = [
            "開賽", "客隊", "主隊", "讓分方", "第一次出現", "最後出現",
            "讓分A", "讓分B", "讓分C", "A受讓", "B受讓", "C受讓", "受讓方獨贏",
            "獨贏客", "獨贏主", "客分", "主分", "A結算", "B結算", "C結算", "獨贏",
        ]
        for col, header in enumerate(archive_headers, 1):
            archive.cell(1, col, header)
        history = [
            ("12-01 08:00", 100, 110),
            ("12-02 08:00", 101, 112),
            ("12-03 08:00", 100, 108),
            ("12-04 08:00", 110, 100),
        ]
        for offset, (start, away, home) in enumerate(history, 2):
            values = [
                start, "熱火", "魔術", "主", start, start,
                "(5+75)0.95", "(5)0.98", "(5.5)1.06", "(+5-75)0.90", "(+5)0.87", "(+5.5)0.80", "1.61",
                "1.61", "0.52", away, home, "", "", "", "",
            ]
            for col, value in enumerate(values, 1):
                archive.cell(offset, col, value)
        archive.cell(6, 1, "12-05 08:00")
        archive.cell(6, 2, "主A")
        archive.cell(6, 3, "魔術")
        archive.cell(6, 4, "主")
        archive.cell(6, 7, "(5+75)0.95")
        archive.cell(6, 8, "(5)0.98")
        archive.cell(6, 14, "1.61")
        archive.cell(6, 15, "0.52")
        archive.cell(6, 16, 90)
        archive.cell(6, 17, 120)

        handle = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        handle.close()
        try:
            wb.save(handle.name)
            update_workbook(handle.name)
            from openpyxl import load_workbook

            saved = load_workbook(handle.name)["時段觀察"]
            favorite = saved.cell(3, 6).value
            dog = saved.cell(3, 7).value
            self.assertEqual(
                favorite,
                "(5)0.98\n（3場）中間值0.98｜區間內\n4過/1倒，80%，推薦",
            )
            self.assertEqual(
                dog,
                "0.87\n（1場）中間值0.87｜尚無過盤區間\n1過/3倒，25%，不推薦",
            )
            self.assertEqual(saved["D3"].value, "(5+75)0.95")
            self.assertEqual(saved["E3"].value, 0.9)
            self.assertEqual(saved["B3"].value, "62% 113人")
            self.assertEqual(saved["E5"].value, "暴龍讓5分")
            self.assertEqual(saved["B6"].value, "看好暴龍")
            self.assertEqual(saved["B7"].value, "尚未開賽")
            self.assertEqual(saved.column_dimensions["D"].width, 14)
            self.assertEqual(saved.column_dimensions["F"].width, 38)
            self.assertEqual(saved.row_dimensions[6].height, 48)
            self.assertEqual(saved.row_dimensions[3].height, 84)
            self.assertEqual(saved.cell(3, 1).border.bottom.style, "medium")
            self.assertEqual(saved.cell(3, 6).border.bottom.style, "medium")
            self.assertNotEqual(saved.cell(2, 1).border.bottom.style, "medium")
            self.assertIsNone(saved.cell(2, 12).value)
            self.assertIsNone(saved.cell(2, 13).value)
        finally:
            os.unlink(handle.name)

    def test_period_menu_groups_by_day_and_is_not_read_as_a_game(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        ws["A1"] = "最近三天（2026-01-01～2026-01-02）。日期由新到舊"
        ws.freeze_panes = "B3"
        ws["A3"] = "01-02 08:30 奧蘭多魔術 @ 底特律活塞(主)"
        ws["A4"] = "時間"
        ws["D4"] = "活塞讓分"
        ws["E4"] = "魔術受讓"
        ws["F4"] = "活塞讓分B"
        ws["A5"] = "01-01 12:01"
        ws["D5"] = "(4)0.95"
        ws["F5"] = "(4)0.91"
        ws["A6"] = "比賽結果"
        ws["B6"] = "尚未開賽"
        ws.row_dimensions[6].height = 48
        ws["A8"] = "01-01 02:00 聖安東尼奧馬刺 @ 夏洛特黃蜂(主)"
        ws["A9"] = "時間"
        ws["D9"] = "馬刺讓分"
        ws["E9"] = "黃蜂受讓"
        ws["F9"] = "馬刺讓分B"
        ws["A10"] = "12-31 15:59"
        ws["D10"] = "(9)0.95"
        ws["F10"] = "(9)0.91"
        ws["A11"] = "比賽結果"
        ws["B11"] = "尚未開賽"

        handle = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        handle.close()
        try:
            from openpyxl.chart import LineChart

            chart = LineChart()
            ws.add_chart(chart, "M3")
            wb.save(handle.name)
            update_workbook(handle.name)
            from openpyxl import load_workbook

            saved = load_workbook(handle.name)["時段觀察"]
            self.assertEqual(saved["A2"].value, "場次目錄")
            self.assertEqual(saved["A3"].value, "1/2")
            self.assertIsNone(saved.freeze_panes)
            self.assertIsNone(saved.sheet_view.pane)
            self.assertEqual(saved["A4"].value, "08:30  奧蘭多魔術 @ 底特律活塞(主)")
            self.assertEqual(saved["A5"].value, "1/1")
            self.assertEqual(saved["A6"].value, "02:00  聖安東尼奧馬刺 @ 夏洛特黃蜂(主)")
            self.assertFalse(read_period_games(saved)[0]["title"].startswith("08:30"))
            self.assertEqual(len(read_period_games(saved)), 2)
            quote_row = next(
                row for row in range(1, saved.max_row + 1)
                if saved.cell(row, 1).value == "01-01 12:01"
            )
            self.assertIn("\n", str(saved.cell(quote_row, 6).value))
            self.assertEqual(saved.row_dimensions[quote_row].height, 84)
            note_row = next(
                row for row in range(1, saved.max_row + 1)
                if saved.cell(row, 1).value == "比賽結果" and saved.cell(row, 2).value == "尚未開賽"
            )
            self.assertGreaterEqual(saved.row_dimensions[note_row].height, 36)
            title_row = next(
                row for row in range(1, saved.max_row + 1)
                if saved.cell(row, 1).value == "01-02 08:30 奧蘭多魔術 @ 底特律活塞(主)"
            )
            back_col = next(
                col for col in range(1, 16)
                if saved.cell(title_row, col).value == "回目錄"
            )
            self.assertEqual(back_col, 7)
            back_link = saved.cell(title_row, back_col).hyperlink
            self.assertEqual(back_link.location, "'時段觀察'!A3")
            self.assertIsNone(back_link.target)
            menu_link = saved["A4"].hyperlink
            self.assertEqual(menu_link.location, f"'時段觀察'!A{title_row}")
            self.assertIsNone(menu_link.target)
            import zipfile
            with zipfile.ZipFile(handle.name) as book:
                sheet_xml = book.read("xl/worksheets/sheet1.xml").decode()
                rel_name = "xl/worksheets/_rels/sheet1.xml.rels"
                rels = book.read(rel_name).decode() if rel_name in book.namelist() else ""
            self.assertIn(f"location=\"'時段觀察'!A{title_row}\"", sheet_xml)
            self.assertIn("location=\"'時段觀察'!A3\"", sheet_xml)
            self.assertEqual(saved["A3"].value, "1/2")
            self.assertNotIn("TargetMode=\"External\"", rels)
            self.assertNotIn("#'時段觀察'", sheet_xml)
            self.assertNotIn("#'時段觀察'", rels)
            self.assertIn(f"A{title_row}:F{title_row}", {str(item) for item in saved.merged_cells.ranges})
            self.assertEqual(
                saved._charts[0].anchor._from.row + 1
                if not isinstance(saved._charts[0].anchor, str)
                else int(str(saved._charts[0].anchor)[1:]),
                title_row,
            )
            again = update_workbook(handle.name)
            saved = load_workbook(handle.name)["時段觀察"]
            marks = [
                saved.cell(row, 1).value
                for row in range(1, saved.max_row + 1)
                if saved.cell(row, 1).value == "場次目錄"
            ]
            self.assertEqual(marks, ["場次目錄"])
            self.assertEqual(len(read_period_games(saved)), 2)
            self.assertEqual(again["games"], 2)
            quote_row = next(
                row for row in range(1, saved.max_row + 1)
                if saved.cell(row, 1).value == "01-01 12:01"
            )
            self.assertEqual(saved.row_dimensions[quote_row].height, 84)

            from openpyxl.chart import LineChart
            from jiujiu_pick import nba_pick

            chart_book = load_workbook(handle.name)
            period = chart_book["時段觀察"]
            title_row = next(
                row for row in range(1, period.max_row + 1)
                if period.cell(row, 1).value == "01-02 08:30 奧蘭多魔術 @ 底特律活塞(主)"
            )
            chart = LineChart()
            period.add_chart(chart, f"M{title_row}")
            nba_pick.repair_period_layout(period)
            back_col = next(
                col for col in range(1, 16)
                if period.cell(title_row, col).value == "回目錄"
            )
            merged = {str(item) for item in period.merged_cells.ranges}
            self.assertIn(f"A{title_row}:F{title_row}", merged)
            self.assertNotIn(f"A{title_row}:G{title_row}", merged)
            self.assertEqual(period.cell(title_row, back_col).value, "回目錄")
            self.assertEqual(nba_pick._chart_anchor_row(period._charts[0]), title_row)
        finally:
            os.unlink(handle.name)

    def test_period_menu_keeps_pick_menu_and_note_row_heights(self):
        from openpyxl.worksheet.datavalidation import DataValidation

        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        ws["A1"] = "最近三天（2026-01-01～2026-01-02）。日期由新到舊"
        ws["A2"] = "場次目錄"
        ws["A3"] = "1/2"
        ws["A4"] = "08:30  奧蘭多魔術 @ 底特律活塞(主)"
        ws["A6"] = "01-02 08:30 奧蘭多魔術 @ 底特律活塞(主)"
        ws["A7"] = "時間"
        ws["B7"] = "活塞（主）"
        ws["C7"] = "魔術"
        ws["D7"] = "活塞讓分"
        ws["E7"] = "魔術受讓"
        ws["F7"] = "活塞讓分B"
        ws["A8"] = "01-01 12:01"
        ws["D8"] = "(4)0.95"
        ws["F8"] = "(4)0.91"
        ws["A9"] = "賽前預測"
        ws["B9"] = "AI推薦"
        ws["E9"] = "我的推薦"
        stale = DataValidation(type="list", formula1='"舊選項甲,舊選項乙"', allow_blank=True)
        ws.add_data_validation(stale)
        stale.add("B4")
        stale.add("E4")
        ws["A11"] = "賽前想法"
        ws["B11"] = "馬刺戰力強讓13分合理，看好馬刺"
        ws.row_dimensions[11].height = 15
        ws["A12"] = "比賽結果"
        ws["B12"] = "尚未開賽"
        ws.row_dimensions[12].height = 15
        ws["A13"] = "賽後想法"
        ws.row_dimensions[13].height = 15

        handle = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        handle.close()
        try:
            wb.save(handle.name)
            update_workbook(handle.name)
            from openpyxl import load_workbook

            saved = load_workbook(handle.name)["時段觀察"]
            pick_row = next(
                row for row in range(1, saved.max_row + 1)
                if saved.cell(row, 1).value == "賽前預測"
            )
            choice = pick_row + 1
            formulas = [
                str(item.formula1)
                for item in saved.data_validations.dataValidation
                if f"E{choice}" in str(item.sqref) or f"B{choice}" in str(item.sqref)
            ]
            self.assertTrue(formulas)
            self.assertTrue(any("活塞讓4分" in formula and "魔術受讓4分" in formula for formula in formulas))
            self.assertFalse(any("舊選項甲" in str(item.formula1) for item in saved.data_validations.dataValidation))
            self.assertEqual(saved.row_dimensions[choice].height, 48)
            for label in ("賽前想法", "比賽結果", "賽後想法"):
                note_row = next(
                    row for row in range(1, saved.max_row + 1)
                    if saved.cell(row, 1).value == label
                )
                self.assertGreaterEqual(saved.row_dimensions[note_row].height, 36)

            update_workbook(handle.name)
            saved = load_workbook(handle.name)["時段觀察"]
            pick_row = next(
                row for row in range(1, saved.max_row + 1)
                if saved.cell(row, 1).value == "賽前預測"
            )
            choice = pick_row + 1
            formulas = [
                str(item.formula1)
                for item in saved.data_validations.dataValidation
                if f"E{choice}" in str(item.sqref)
            ]
            self.assertTrue(formulas)
            self.assertIn("活塞讓4分", formulas[0])
            self.assertEqual(saved.row_dimensions[choice].height, 48)
        finally:
            os.unlink(handle.name)


if __name__ == "__main__":
    unittest.main()
