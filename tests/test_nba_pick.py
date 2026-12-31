# -*- coding: utf-8 -*-
import importlib.util
import os
import sys
import tempfile
import unittest

os.environ["NBA_AUTO_FINALS"] = "0"
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = Path(__file__).resolve().parents[1]
PICK = ROOT / "jiujiu_pick" / "nba_pick.py"
APPLY = ROOT / "jiujiu_pick" / "apply_on_vps.py"


def load(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


pick = load("nba_pick_module", PICK)
apply = load("apply_nba_pick", APPLY)


class GradeTests(unittest.TestCase):
    def test_selftest_examples(self):
        pick.selftest()

    def test_cover_receive_and_half_point(self):
        self.assertEqual(pick.grade_pick("老鷹受讓2分", "老鷹", "活塞", -1)["d"], "預測正確")
        self.assertEqual(pick.grade_pick("活塞讓2分", "老鷹", "活塞", -1)["c"], "活塞贏1分")
        self.assertEqual(pick.grade_pick("活塞讓2.5分", "老鷹", "活塞", -2)["d"], "預測失敗")
        self.assertEqual(pick.grade_pick("活塞讓2.5分", "老鷹", "活塞", -3)["d"], "預測正確")

    def test_display_token_follows_header_when_unsigned(self):
        self.assertEqual(pick.signed_from_display("(7+50)0.95", "老鷹", "老鷹受讓"), -7)
        self.assertEqual(pick.signed_from_display("(2-25)0.95", "老鷹", "老鷹受讓"), -2)
        self.assertEqual(pick.signed_from_display("(2.5)0.95", "湖人", "湖人讓分"), 2.5)
        self.assertEqual(pick.parse_spread_token("0.95"), None)
        self.assertEqual(pick.parse_spread_token("(-3.5)0.9"), -3.5)

    def test_base_pick_strips_result_mark(self):
        self.assertEqual(pick.base_pick("活塞讓2分輸"), "活塞讓2分")
        self.assertEqual(pick.base_pick("隨便寫"), "")


def build_game(ws):
    ws["A1"] = "11-23 04:30 活塞 @ 老鷹(主)"
    ws["A2"] = "時間"
    ws["B2"] = "老鷹（主）"
    ws["C2"] = "活塞"
    ws["D2"] = "老鷹受讓"
    ws["E2"] = "活塞讓分"
    ws.cell(2, 42, "讓分A")
    ws["A3"] = "07:00"
    ws["D3"] = "(2)0.95"
    ws.cell(3, 42, -2)


class SheetTests(unittest.TestCase):
    def test_phone_sheet_reads_the_spread_not_the_price(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "11-23 04:30 底特律活塞 @ 亞特蘭大老鷹(主)"
        ws["A2"] = "時間"
        ws["B2"] = "老鷹（主）"
        ws["C2"] = "活塞"
        ws["D2"] = "老鷹受讓"
        ws["E2"] = "活塞讓分"
        ws["A3"] = "11-23 04:02"
        ws["D3"] = 0.95
        ws["E3"] = "(2-25)0.95"
        title = ws["A1"].value
        pick.render_pick(ws, title, 4, {title: {}}, 12)
        self.assertEqual(ws["A4"].value, "賽前預測")
        self.assertEqual(ws["B4"].value, "AI推薦")
        self.assertEqual(ws["E4"].value, "我的推薦")
        formula = ws.data_validations.dataValidation[0].formula1
        self.assertIn("活塞讓2分-25", formula)
        self.assertIn("老鷹受讓2分贏25", formula)
        self.assertNotIn("0.95", formula)
        pick.repair_period_layout(ws)
        self.assertEqual(ws["E4"].alignment.horizontal, "center")
        self.assertEqual(ws["E4"].alignment.vertical, "center")
        self.assertEqual(ws["E5"].alignment.horizontal, "center")
        self.assertEqual(ws["E5"].alignment.vertical, "center")
        self.assertEqual(ws["E4"].font.size, 16)
        self.assertEqual(ws["E5"].font.size, 18)
        self.assertEqual(ws["B4"].font.size, 14)
        self.assertEqual(ws["B5"].font.size, 16)

    def test_two_picks_grade_each_side(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "11-26 09:30 快艇 @ 灰熊(主)"
        ws["A2"] = "時間"
        ws["B2"] = "灰熊（主）"
        ws["C2"] = "快艇"
        ws["D2"] = "灰熊讓分"
        ws["A3"] = "11-26 07:02"
        ws["D3"] = "(7-25)0.95"
        title = ws["A1"].value
        notes = {title: {"AI推薦": "快艇受讓7分贏25", "我的推薦": "灰熊讓7分-25"}}
        ws["A6"] = "比賽結果"
        ws["B6"] = "（客）快艇97/（主）灰熊115，（主）灰熊贏18分，讓分過盤"
        pick.render_pick(ws, title, 4, notes, 12)
        self.assertEqual(ws["B5"].value, "快艇受讓7分贏25")
        self.assertEqual(ws["C5"].value, "快艇輸18分")
        self.assertEqual(ws["D5"].value, "預測失敗")
        self.assertTrue(str(ws["D5"].fill.fgColor.rgb).endswith("FFC7CE"))
        self.assertEqual(ws["E5"].value, "灰熊讓7分-25")
        self.assertEqual(ws["F5"].value, "灰熊贏18分")
        self.assertEqual(ws["G5"].value, "預測正確")
        self.assertTrue(str(ws["G5"].fill.fgColor.rgb).endswith("C6EFCE"))

    def test_menu_before_game_and_grade_after(self):
        wb = Workbook()
        ws = wb.active
        build_game(ws)
        notes = {"11-23 04:30 活塞 @ 老鷹(主)": {"賽前預測": "活塞讓2分", "比賽結果": ""}}
        pick.render_pick(ws, "11-23 04:30 活塞 @ 老鷹(主)", 4, notes, 12)
        self.assertEqual(ws["A4"].value, "賽前預測")
        self.assertEqual(ws["E5"].value, "活塞讓2分")
        self.assertIsNone(ws["G5"].value)
        self.assertIn("活塞讓2分", ws.data_validations.dataValidation[0].formula1)
        self.assertIn("老鷹受讓2分", ws.data_validations.dataValidation[0].formula1)

        ws["A6"] = "比賽結果"
        ws["B6"] = "客116-主111 客隊贏5"
        pick.render_pick(ws, "11-23 04:30 活塞 @ 老鷹(主)", 4, notes, 12)
        self.assertEqual(ws["E5"].value, "活塞讓2分")
        self.assertEqual(ws["F5"].value, "活塞贏5分")
        self.assertEqual(ws["G5"].value, "預測正確")
        self.assertTrue(str(ws["G5"].fill.fgColor.rgb).endswith("C6EFCE"))

    def test_failure_is_red_and_saved_line_does_not_follow_a_later_number(self):
        wb = Workbook()
        ws = wb.active
        build_game(ws)
        ws.cell(3, 42, -6)
        title = "11-23 04:30 活塞 @ 老鷹(主)"
        notes = {title: {"賽前預測": "活塞讓2分"}}
        ws["A6"] = "比賽結果"
        ws["B6"] = "活塞101:老鷹100"
        pick.render_pick(ws, title, 4, notes, 12)
        self.assertEqual(ws["E5"].value, "活塞讓2分")
        self.assertEqual(ws["F5"].value, "活塞贏1分")
        self.assertEqual(ws["G5"].value, "預測失敗")
        self.assertTrue(str(ws["G5"].fill.fgColor.rgb).endswith("FFC7CE"))
        self.assertEqual(notes[title]["我的推薦"], "活塞讓2分")

    def test_empty_pick_stays_blank_after_the_score(self):
        wb = Workbook()
        ws = wb.active
        build_game(ws)
        title = "11-23 04:30 活塞 @ 老鷹(主)"
        ws["A6"] = "比賽結果"
        ws["B6"] = "客116-主111"
        pick.render_pick(ws, title, 4, {title: {}}, 12)
        self.assertIsNone(ws["B5"].value)
        self.assertIsNone(ws["E5"].value)
        self.assertIsNone(ws["G5"].value)

    def test_merge_and_archive_keep_the_pick(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        build_game(ws)
        ws["A4"] = "賽前預測"
        ws["B4"] = "活塞讓2分贏"
        notes = {}
        pick.merge_picks(wb, notes)
        title = "11-23 04:30 活塞 @ 老鷹(主)"
        self.assertEqual(notes[title]["賽前預測"], "活塞讓2分")

        archive = wb.create_sheet("賽事筆記")
        archive["A1"] = "場次"
        archive["B1"] = "賽前想法"
        archive["C1"] = "比賽結果"
        archive["D1"] = "賽後想法"
        pick.archive_picks(wb, notes)
        headers = [archive.cell(1, col).value for col in range(1, 8)]
        self.assertEqual(
            headers,
            ["場次", "每日心得", "賽前想法", "賽前預測", "比賽結果", "預測結果", "賽後想法"],
        )
        self.assertEqual(archive["A2"].value, "11-23 04:30\n活塞@\n老鷹（主）")
        self.assertEqual(archive["D2"].value, "活塞讓2分")
        mine = next(
            col for col in range(1, archive.max_column + 1) if archive.cell(1, col).value == "我的推薦"
        )
        self.assertEqual(archive.cell(2, mine).value, "活塞讓2分")

        book = Workbook()
        book.active.title = "時段觀察"
        sheet = book.create_sheet("賽事筆記")
        sheet["A1"] = "場次"
        sheet["B1"] = "賽前想法"
        sheet["E1"] = "賽前預測"
        sheet["A2"] = title
        sheet["E2"] = "活塞讓2分"
        restored = {}
        pick.merge_picks(book, restored)
        self.assertEqual(restored[title]["賽前預測"], "活塞讓2分")

    def test_home_favorite_headers_name_the_teams(self):
        wb = Workbook()
        ws = wb.active
        title = "11-28 08:00 邁阿密熱火 @ 紐約尼克(主)"
        ws["A1"] = title
        ws["A2"] = "時間"
        ws["B2"] = "尼克 (主)"
        ws["C2"] = "熱火"
        ws["D2"] = "主讓分"
        ws["E2"] = "客讓分"
        ws["A3"] = "11-27 12:02"
        ws["D3"] = "(4+50)0.95"
        ws["E3"] = "0.95"
        ws["A4"] = "11-27 15:02"
        ws["D4"] = "(3.5)0.95"
        ws["E4"] = 0.95
        pick.render_pick(ws, title, 5, {title: {}}, 12)
        self.assertEqual(ws["D2"].value, "尼克讓分")
        self.assertEqual(ws["E2"].value, "熱火受讓")
        formula = ws.data_validations.dataValidation[0].formula1
        self.assertIn("尼克讓3.5分", formula)
        self.assertIn("熱火受讓3.5分", formula)

    def test_away_favorite_placeholder_and_named_headers(self):
        wb = Workbook()
        ws = wb.active
        title = "11-26 11:00 聖安東尼奧馬刺 @ 波特蘭拓荒者(主)"
        ws["A1"] = title
        ws["A2"] = "時間"
        ws["B2"] = "拓荒者 (主)"
        ws["C2"] = "馬刺"
        ws["D2"] = "主讓分A"
        ws["E2"] = "客讓分"
        ws["A3"] = "11-26 03:02"
        ws["D3"] = 0.95
        ws["E3"] = "(3+25)0.95"
        pick.render_pick(ws, title, 4, {title: {}}, 12)
        self.assertEqual(ws["D2"].value, "拓荒者受讓")
        self.assertEqual(ws["E2"].value, "馬刺讓分")

        ws["D2"] = "拓荒者受讓"
        ws["E2"] = "馬刺讓"
        pick.render_pick(ws, title, 4, {title: {}}, 12)
        self.assertEqual(ws["D2"].value, "拓荒者受讓")
        self.assertEqual(ws["E2"].value, "馬刺讓")

    def test_books_b_c_and_moneyline_use_team_names(self):
        wb = Workbook()
        ws = wb.active
        title = "11-28 08:00 邁阿密熱火 @ 紐約尼克(主)"
        ws["A1"] = title
        ws["A2"] = "時間"
        ws["B2"] = "尼克 (主)"
        ws["C2"] = "熱火"
        ws["D2"] = "尼克讓分"
        ws["E2"] = "熱火受讓"
        ws["F2"] = "主讓分B"
        ws["G2"] = "客讓分B"
        ws["H2"] = "主讓分C"
        ws["I2"] = "客讓分C"
        ws["J2"] = "主獨贏"
        ws["K2"] = "客獨贏"
        ws["A3"] = "11-27 17:02"
        ws["D3"] = "(4)0.95"
        ws["E3"] = 0.95
        ws["F3"] = "(4)0.967"
        ws["G3"] = 0.88
        ws["H3"] = "(4.5)1.045"
        ws["I3"] = 0.90
        ws["J3"] = 1.35
        ws["K3"] = 3.10
        pick.render_pick(ws, title, 4, {title: {}}, 12)
        self.assertEqual(ws["D2"].value, "尼克讓分")
        self.assertEqual(ws["E2"].value, "熱火受讓")
        self.assertEqual(ws["F2"].value, "尼克讓分B")
        self.assertEqual(ws["G2"].value, "熱火受讓B")
        self.assertEqual(ws["H2"].value, "尼克讓分C")
        self.assertEqual(ws["I2"].value, "熱火受讓C")
        self.assertEqual(ws["J2"].value, "尼克獨贏")
        self.assertEqual(ws["K2"].value, "熱火獨贏")

        ws["F2"] = "主讓分B"
        ws["G2"] = "客讓分B"
        ws["F3"] = 0.88
        ws["G3"] = "(4)0.967"
        pick.render_pick(ws, title, 4, {title: {}}, 12)
        self.assertEqual(ws["F2"].value, "尼克受讓B")
        self.assertEqual(ws["G2"].value, "熱火讓分B")

    def test_archive_fits_note_text_and_draws_a_day_line(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        ws["A1"] = "場次"
        ws["B1"] = "賽前想法"
        ws["C1"] = "比賽結果"
        ws.column_dimensions["B"].width = 20
        ws.column_dimensions["C"].width = 20
        long_note = "老鷹主場讓分從6.5到8.75，覺得是順向盤，看好老鷹贏9分以上。"
        rows = [
            (2, "11-20 09:00 勇士 @ 灰熊(主)", "短", "灰熊贏"),
            (3, "11-21 08:00 黃蜂 @ 老鷹(主)", long_note * 5, "黃蜂97-老鷹111，老鷹贏14分"),
            (4, "11-21 08:30 溜馬 @ 騎士(主)", "短", "騎士贏"),
        ]
        for row, title, pregame, result in rows:
            ws.cell(row, 1, title)
            ws.cell(row, 2, pregame)
            ws.cell(row, 3, result)
        ws.row_dimensions[3].height = 15
        for col in range(1, 4):
            ws.cell(3, col).border = Border(bottom=Side(style="thick", color="000000"))

        pick.archive_picks(wb, {})

        self.assertTrue(ws["B2"].alignment.wrap_text)
        self.assertEqual(ws["B2"].alignment.vertical, "center")
        self.assertEqual(ws["C2"].alignment.vertical, "top")
        self.assertTrue(ws["C4"].alignment.wrap_text)
        self.assertGreater(ws.row_dimensions[2].height, ws.row_dimensions[3].height)
        self.assertGreater(ws.row_dimensions[2].height, 15)
        self.assertEqual(ws["A2"].value, "11-21 08:00\n黃蜂@\n老鷹（主）")
        self.assertEqual(ws["A3"].value, "11-21 08:30\n溜馬@\n騎士（主）")
        self.assertEqual(ws["A4"].value, "11-20 09:00\n勇士@\n灰熊（主）")
        self.assertEqual(ws.column_dimensions["A"].width, 16)
        self.assertEqual(ws["A2"].font.size, 15)
        self.assertEqual(ws.column_dimensions["B"].width, 48)
        self.assertNotEqual(ws["A2"].border.bottom.style, "thick")
        self.assertEqual(ws["A3"].border.bottom.style, "thick")
        self.assertEqual(ws["B3"].border.bottom.style, "thick")
        self.assertEqual(ws["C3"].border.bottom.style, "thick")
        self.assertEqual(ws["A4"].border.bottom.style, "thick")
        self.assertEqual(ws["C4"].border.bottom.style, "thick")

    def test_archive_shows_pick_and_verdict_between_the_notes(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        ws["A1"] = "場次"
        ws["B1"] = "賽前想法"
        ws["C1"] = "比賽結果"
        ws["D1"] = "賽後想法"
        ws["A2"] = "11-19 08:00 巫師 @ 黃蜂(主)"
        ws["B2"] = "看好黃蜂"
        ws["C2"] = "（客）巫師103/（主）黃蜂115，（主）黃蜂贏12分，讓分過盤"
        ws["D2"] = "讓分過盤"
        ws["A3"] = "11-19 09:00 魔術 @ 活塞(主)"
        ws["B3"] = "魔術有機會"
        ws["C3"] = "（客）魔術108/（主）活塞101，（客）魔術贏7分，讓分沒過"
        notes = {
            "11-19 08:00 巫師 @ 黃蜂(主)": {"我的推薦": "黃蜂讓4分"},
            "11-19 09:00 魔術 @ 活塞(主)": {"賽前預測": "活塞讓5分"},
        }
        pick.archive_picks(wb, notes)
        pick.archive_picks(wb, notes)
        self.assertEqual(
            [ws.cell(1, col).value for col in range(1, 8)],
            ["場次", "每日心得", "賽前想法", "賽前預測", "比賽結果", "預測結果", "賽後想法"],
        )
        self.assertEqual(ws["C2"].value, "看好黃蜂")
        self.assertEqual(ws["D2"].value, "黃蜂讓4分")
        self.assertIn("黃蜂115", ws["E2"].value)
        self.assertEqual(ws["F2"].value, "預測正確")
        self.assertEqual(ws["G2"].value, "讓分過盤")
        self.assertEqual(ws["D3"].value, "活塞讓5分")
        self.assertEqual(ws["F3"].value, "預測失敗")

    def test_archive_grades_a_short_nickname_against_the_full_name(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        title = "11-19 08:00 華盛頓巫師 @ 夏洛特黃蜂(主)"
        period["A1"] = title
        period["A2"] = "時間"
        period["B2"] = "黃蜂（主）"
        period["C2"] = "巫師"
        period["D2"] = "黃蜂讓分"
        period["A3"] = "11-19 07:02"
        period["D3"] = "(4)0.95"
        notes = {title: {"我的推薦": "黃蜂讓4分"}}
        period["A6"] = "比賽結果"
        period["B6"] = "（客）巫師103/（主）黃蜂115，（主）黃蜂贏12分，讓分過盤"
        pick.render_pick(period, title, 4, notes, 12)
        self.assertEqual(period["G5"].value, "預測正確")
        self.assertEqual(notes[title]["預測結果"], "預測正確")

        archive = wb.create_sheet("賽事筆記")
        archive["A1"] = "場次"
        archive["B1"] = "賽前想法"
        archive["C1"] = "比賽結果"
        archive["D1"] = "賽後想法"
        archive["A2"] = title
        archive["B2"] = "看好黃蜂"
        archive["C2"] = period["B6"].value
        pick.archive_picks(wb, notes)
        self.assertEqual(archive["F1"].value, "預測結果")
        self.assertEqual(archive["D2"].value, "黃蜂讓4分")
        self.assertEqual(archive["F2"].value, "預測正確")

    def test_archive_does_not_read_76_as_the_home_score(self):
        text = "（客）金塊103/（主）76人119，（主）76人贏16分，讓分沒過"
        margin = pick.resolve_home_margin(text, "費城76人", "丹佛金塊")
        self.assertEqual(margin, 16)
        graded = pick.grade_pick("金塊讓8分+50", "費城76人", "丹佛金塊", margin)
        self.assertEqual(graded["c"], "金塊輸16分")
        self.assertEqual(graded["d"], "預測失敗")
        hornets = "（客）黃蜂99/（主）塞爾蒂克105，（主）塞爾蒂克贏6分，讓分沒過"
        hornets_margin = pick.resolve_home_margin(hornets, "波士頓塞爾蒂克", "夏洛特黃蜂")
        self.assertEqual(hornets_margin, 6)
        covered = pick.grade_pick("黃蜂受讓12分贏50", "波士頓塞爾蒂克", "夏洛特黃蜂", hornets_margin)
        self.assertEqual(covered["d"], "預測正確")

        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        ws["A1"] = "場次"
        ws["B1"] = "賽前想法"
        ws["C1"] = "比賽結果"
        ws["D1"] = "賽後想法"
        ws["A2"] = "12-03 08:00 丹佛金塊 @ 費城76人(主)"
        ws["C2"] = text
        ws["A3"] = "12-03 08:30 夏洛特黃蜂 @ 波士頓塞爾蒂克(主)"
        ws["C3"] = hornets
        pick.archive_picks(wb, {
            ws["A2"].value: {"我的推薦": "金塊讓8分+50"},
            ws["A3"].value: {"我的推薦": "黃蜂受讓12分贏50"},
        })
        self.assertEqual(ws["F2"].value, "預測失敗")
        self.assertEqual(ws["F3"].value, "預測正確")
        self.assertEqual(ws["A2"].value, "12-3 08:00\n丹佛金塊@\n76人（主）")
        self.assertEqual(ws["B1"].value, "每日心得")
        self.assertEqual(ws.column_dimensions["B"].width, 48)
        self.assertEqual(ws["B2"].font.size, 16)
        self.assertEqual(ws.column_dimensions["D"].width, 12)
        self.assertEqual(ws.column_dimensions["F"].width, 14)
        self.assertEqual(ws["F2"].alignment.horizontal, "center")
        self.assertEqual(ws["F2"].alignment.vertical, "center")
        self.assertEqual(ws.column_dimensions["G"].width, 48)
        self.assertEqual(ws["D2"].font.size, 18)
        self.assertTrue(ws["C2"].alignment.wrap_text)
        self.assertEqual(
            pick._title_key(ws["A2"].value),
            pick._title_key("12-03 08:00 丹佛金塊 @ 費城76人(主)"),
        )
        pick.archive_picks(wb, {
            "12-03 08:00 丹佛金塊 @ 費城76人(主)": {"我的推薦": "金塊讓8分+50"},
            "12-03 08:30 夏洛特黃蜂 @ 波士頓塞爾蒂克(主)": {"我的推薦": "黃蜂受讓12分贏50"},
        })
        titles = [ws.cell(row, 1).value for row in range(2, ws.max_row + 1)]
        self.assertEqual(titles.count("12-3 08:00\n丹佛金塊@\n76人（主）"), 1)

    def test_reformatted_title_does_not_leave_a_second_row(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        ws["A1"] = "場次"
        ws["B1"] = "賽前想法"
        ws["C1"] = "賽前預測"
        ws["A2"] = "12-3 08:00\n丹佛金塊@\n76人（主）"
        ws["B2"] = "看好金塊，開賽前投注了"
        ws["A3"] = "12-03 08:00 丹佛金塊 @ 費城76人(主)"
        ws["C3"] = "金塊讓8分+50"
        ws["A4"] = "12-4 08:30\n巫師@\n熱火（主）"
        ws["A5"] = "12-04 08:30 華盛頓巫師 @ 邁阿密熱火(主)"
        ws["A6"] = "12-3 08:00\n灰熊@\n活塞（主）"

        pick.present_newest_first(wb)

        titles = [
            ws.cell(row, 1).value
            for row in range(2, (ws.max_row or 1) + 1)
            if ws.cell(row, 1).value
        ]
        self.assertEqual(len(titles), 3)
        nuggets = next(row for row in range(2, ws.max_row + 1) if "金塊" in str(ws.cell(row, 1).value))
        self.assertIn("看好金塊", str(ws.cell(nuggets, 2).value))
        self.assertEqual(ws.cell(nuggets, 3).value, "金塊讓8分+50")
        self.assertEqual(sum("灰熊" in str(title) for title in titles), 1)

    def test_scraper_long_title_is_folded_into_the_existing_row(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        long_title = "12-03 08:00 丹佛金塊 @ 費城76人(主)"
        ws["A1"] = "場次"
        ws["B1"] = "賽前想法"
        ws["C1"] = "賽前預測"
        ws["A2"] = "12-3 08:00\n丹佛金塊@\n76人（主）"
        ws["B2"] = "看好金塊，開賽前投注了"
        ws["A3"] = long_title
        pick.archive_picks(wb, {long_title: {"我的推薦": "金塊讓8分+50"}})
        titles = [
            ws.cell(row, 1).value
            for row in range(2, (ws.max_row or 1) + 1)
            if ws.cell(row, 1).value
        ]
        self.assertEqual(titles.count("12-3 08:00\n丹佛金塊@\n76人（主）"), 1)
        row = next(row for row in range(2, ws.max_row + 1) if ws.cell(row, 1).value)
        thought = next(
            col for col in range(1, ws.max_column + 1) if ws.cell(1, col).value == "賽前想法"
        )
        self.assertIn("看好金塊", str(ws.cell(row, thought).value))
        pick_col = next(
            col for col in range(1, ws.max_column + 1) if ws.cell(1, col).value == "賽前預測"
        )
        self.assertEqual(ws.cell(row, pick_col).value, "金塊讓8分+50")

    def test_daily_note_stays_between_the_title_and_the_thought(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        title = "12-03 08:00 丹佛金塊 @ 費城76人(主)"
        period["A1"] = title
        period["A2"] = "賽前想法"
        period["B2"] = "看好金塊"
        archive = wb.create_sheet("賽事筆記")
        archive["A1"] = "場次"
        archive["B1"] = "賽前想法"
        archive["A2"] = title
        archive["B2"] = "看好金塊"
        pick.fit_note_archive(archive)
        self.assertEqual(
            [archive.cell(1, col).value for col in range(1, 4)],
            ["場次", "每日心得", "賽前想法"],
        )
        self.assertEqual(archive["C2"].value, "看好金塊")
        self.assertEqual(archive.column_dimensions["B"].width, 48)
        self.assertEqual(archive["B2"].font.size, 16)
        archive["B2"] = "今天只看金塊"
        pick.present_newest_first(wb)
        diary = next(
            col for col in range(1, archive.max_column + 1) if archive.cell(1, col).value == "每日心得"
        )
        row = next(row for row in range(2, archive.max_row + 1) if "金塊" in str(archive.cell(row, 1).value))
        self.assertEqual(archive.cell(row, diary).value, "今天只看金塊")
        self.assertEqual(
            archive.cell(row, next(
                col for col in range(1, archive.max_column + 1) if archive.cell(1, col).value == "賽前想法"
            )).value,
            "看好金塊",
        )

    def test_same_day_diary_merges_into_one_cell(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        ws["A1"] = "場次"
        ws["B1"] = "每日心得"
        ws["C1"] = "賽前想法"
        ws["A2"] = "12-04 11:00 猶他爵士 @ 波特蘭拓荒者(主)"
        ws["B2"] = "晚上補一句"
        ws["A3"] = "12-04 08:30 華盛頓巫師 @ 邁阿密熱火(主)"
        ws["B3"] = "早上這則"
        ws["A4"] = "12-04 09:00 克里夫蘭騎士 @ 芝加哥公牛(主)"
        ws["A5"] = "12-03 08:00 丹佛金塊 @ 費城76人(主)"
        ws["B5"] = "昨天的心得"
        pick.present_newest_first(wb)
        pick.fit_note_archive(ws)
        merges = {str(item) for item in ws.merged_cells.ranges}
        self.assertIn("B2:B4", merges)
        self.assertEqual(ws["B2"].value, "早上這則\n晚上補一句")
        self.assertEqual(ws["B5"].value, "昨天的心得")
        self.assertNotIn("B5:B6", merges)
        pick.fit_note_archive(ws)
        self.assertEqual(ws["B2"].value, "早上這則\n晚上補一句")
        self.assertEqual({str(item) for item in ws.merged_cells.ranges}, {"B2:B4"})

    def test_diary_survives_when_the_update_clears_the_column(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        ws["A1"] = "場次"
        ws["B1"] = "每日心得"
        ws["C1"] = "賽前想法"
        ws["A2"] = "12-5 10:30\n馬刺@\n獨行俠（主）"
        ws["B2"] = "今天的心得不能丟"
        ws["C2"] = "看好馬刺"
        ws["A3"] = "12-5 08:00\n76人@\n老鷹（主）"
        ws["C3"] = "看好76人"
        ws.merge_cells("B2:B3")
        saved = pick.capture_diary(ws)
        ws["B2"] = None
        pick.archive_picks(wb, {
            "12-5 10:30\n馬刺@\n獨行俠（主）": {"我的推薦": "馬刺讓2分"},
            "12-5 08:00\n76人@\n老鷹（主）": {"我的推薦": "76人讓1分"},
        }, saved)
        self.assertEqual(ws["B2"].value, "今天的心得不能丟")
        self.assertIn("B2:B3", {str(item) for item in ws.merged_cells.ranges})

    def test_newest_game_and_quote_move_to_the_top(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "最近三天（2026-11-20～2026-11-21）。時間由新到舊"
        period["A3"] = "11-21 08:30 溜馬 @ 騎士(主)"
        period["A4"] = "時間"
        period["A5"] = "11-21 07:02"
        period["A6"] = "賽前預測"
        period["A7"] = "11-21 06:02"
        period["B7"] = "跑掉的水位"
        period["A8"] = "比賽結果"
        period.merge_cells("B8:D8")
        period["A10"] = "11-20 09:00 勇士 @ 灰熊(主)"
        period["A11"] = "時間"
        period["A12"] = "11-20 08:02"
        period["B12"] = "新水位"
        period["A13"] = "11-20 07:02"
        period["B13"] = "舊水位"
        period["A14"] = "賽前想法"
        notes = wb.create_sheet("賽事筆記")
        notes["A1"] = "場次"
        notes["B1"] = "賽前想法"
        notes["A2"] = "11-20 09:00 勇士 @ 灰熊(主)"
        notes["B2"] = "舊場"
        notes["A3"] = "11-21 08:30 溜馬 @ 騎士(主)"
        notes["B3"] = "新場"

        pick.present_newest_first(wb)

        self.assertIn("日期由新到舊，場次由早到晚", period["A1"].value)
        self.assertEqual(period["A3"].value, "11-21 08:30 溜馬 @ 騎士(主)")
        self.assertEqual(period["A4"].value, "時間")
        self.assertEqual(period["A5"].value, "11-21 06:02")
        self.assertEqual(period["B5"].value, "跑掉的水位")
        self.assertEqual(period["A6"].value, "11-21 07:02")
        self.assertEqual(period["A7"].value, "賽前預測")
        self.assertEqual(period["A8"].value, "比賽結果")
        self.assertIn("B8:E8", {str(item) for item in period.merged_cells.ranges})
        self.assertEqual(period["A10"].value, "11-20 09:00 勇士 @ 灰熊(主)")
        self.assertEqual(period["A11"].value, "時間")
        self.assertEqual(period["A12"].value, "11-20 07:02")
        self.assertEqual(period["B12"].value, "舊水位")
        self.assertEqual(period["A13"].value, "11-20 08:02")
        self.assertEqual(period["B13"].value, "新水位")
        self.assertEqual(period["A14"].value, "賽前想法")
        self.assertEqual(notes["A2"].value, "11-21 08:30 溜馬 @ 騎士(主)")
        self.assertEqual(notes["B2"].value, "新場")
        self.assertEqual(notes["A3"].value, "11-20 09:00 勇士 @ 灰熊(主)")
        self.assertEqual(notes["B3"].value, "舊場")

    def test_dated_quote_returns_above_the_pick_and_foreign_notes_go_home(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "最近三天（2026-11-30～2026-12-02）。日期由新到舊"
        period["A3"] = "12-03 08:00 丹佛金塊 @ 費城76人(主)"
        period["A4"] = "時間"
        period["B4"] = "76人（主）"
        period["C4"] = "金塊"
        period["D4"] = "主讓分A"
        period["E4"] = "客讓分"
        period["A5"] = "12-02 17:02"
        period["A6"] = "賽前預測"
        period["B6"] = "AI推薦"
        period["C6"] = "賽後結果"
        period["D6"] = "預測結果"
        period["E6"] = "我的推薦"
        period["A7"] = "11-30 03:02"
        period["B7"] = "44% 366人"
        period["D7"] = "(1-25)0.95"
        period["A8"] = "賽前想法"
        period["A9"] = "比賽結果"
        sentence = "（客）熱火124/（主）騎士119，（客）熱火贏5分，讓分沒過"
        period["B9"] = sentence + sentence
        period["A10"] = "賽後想法"
        period["B10"] = sentence
        period["A12"] = "賽前想法"
        period["A13"] = "比賽結果"
        period["B13"] = period["B9"].value
        period["A14"] = "賽後想法"
        period["B14"] = period["B10"].value
        period["A17"] = "12-02 08:00 邁阿密熱火 @ 克里夫蘭騎士(主)"
        period["A18"] = "時間"
        period["A19"] = "賽前想法"

        pick.present_newest_first(wb)

        self.assertEqual(period["A3"].value, "12-03 08:00 丹佛金塊 @ 費城76人(主)")
        self.assertEqual(
            pick._quote_key(datetime(2026, 11, 30, 3, 2), None),
            (2026, 11, 30, 3, 2),
        )
        self.assertEqual(period["A4"].value, "時間")
        self.assertEqual(period["A5"].value, "11-30 03:02")
        self.assertEqual(period["B5"].value, "44% 366人")
        self.assertEqual(period["D5"].value, "(1-25)0.95")
        self.assertEqual(period["A6"].value, "12-02 17:02")
        self.assertEqual(period["A7"].value, "賽前預測")
        self.assertEqual(period["B7"].value, "AI推薦")
        titles = [period.cell(row, 1).value for row in range(1, period.max_row + 1)]
        heat_at = titles.index("12-02 08:00 邁阿密熱火 @ 克里夫蘭騎士(主)")
        self.assertLess(titles.index("12-03 08:00 丹佛金塊 @ 費城76人(主)"), heat_at)
        heat_zone = [
            period.cell(row, 2).value
            for row in range(heat_at, period.max_row + 1)
        ]
        heat_hits = [
            value for value in heat_zone
            if isinstance(value, str) and "熱火124" in value
        ]
        self.assertEqual(heat_hits, [sentence])
        for row in range(heat_at, period.max_row + 1):
            if period.cell(row, 1).value == "賽後想法":
                self.assertFalse(period.cell(row, 2).value)
        sixers_zone = [
            period.cell(row, 2).value
            for row in range(3, heat_at)
        ]
        self.assertFalse(any(isinstance(value, str) and "熱火124" in value for value in sixers_zone))

    def test_notes_for_other_games_are_cleared_when_that_game_is_gone(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "最近三天（2026-11-30～2026-12-02）。日期由新到舊"
        period["A3"] = "11-30 05:00 波士頓塞爾蒂克 @ 聖安東尼奧馬刺(主)"
        period["A4"] = "時間"
        period["A5"] = "賽前預測"
        period["A6"] = "賽前想法"
        period["B6"] = "馬刺55%讓分13-50大降至8-75（不合理，所以我覺得公鹿有機會）"
        period["A7"] = "比賽結果"
        period["B7"] = "（客）灰狼116/（主）國王98，（客）灰狼贏18分，讓分過盤（客）籃網118/（主）黃蜂116，（客）籃網贏2分，讓分沒過"
        period["A8"] = "賽後想法"
        period["B8"] = "（客）灰狼116/（主）國王98，（客）籃網118/（主）黃蜂116"

        pick.present_newest_first(wb)

        self.assertEqual(period["A6"].value, "賽前想法")
        self.assertEqual(period["A7"].value, "比賽結果")
        self.assertEqual(period["A8"].value, "賽後想法")
        blob = " ".join(
            str(period.cell(row, col).value or "")
            for row in range(3, 12)
            for col in range(1, 6)
        )
        for word in ("公鹿", "灰狼", "國王", "籃網", "黃蜂"):
            self.assertNotIn(word, blob)

    def test_notes_move_back_to_the_teams_they_name(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        rows = {
            3: "11-30 04:30 邁阿密熱火 @ 克里夫蘭騎士(主)",
            4: "賽前想法",
            5: "比賽結果",
            6: "賽後想法",
            8: "11-30 05:00 波士頓塞爾蒂克 @ 聖安東尼奧馬刺(主)",
            9: "賽前想法",
            10: "比賽結果",
            11: "賽後想法",
            13: "11-30 10:00 明尼蘇達灰狼 @ 沙加緬度國王(主)",
            14: "賽前想法",
            15: "比賽結果",
            16: "賽後想法",
            18: "12-01 09:00 聖安東尼奧馬刺 @ 密爾瓦基公鹿(主)",
            19: "賽前想法",
            20: "比賽結果",
            21: "賽後想法",
            23: "12-03 09:00 布魯克林籃網 @ 奧克拉荷馬雷霆(主)",
            24: "賽前想法",
            25: "比賽結果",
            26: "賽後想法",
        }
        for row, value in rows.items():
            period.cell(row, 1).value = value
        heat = "（客）熱火124/（主）騎士119，（客）熱火贏5分，讓分沒過"
        wolves = "（客）灰狼116/（主）國王98，（客）灰狼贏18分，讓分過盤"
        spurs = "馬刺55%讓分13-50大降至8-75（不合理）所以我覺得公鹿有機會"
        period["B5"] = heat
        period["B6"] = heat
        period["B9"] = spurs
        period["B10"] = wolves
        period["B11"] = "（客）籃網118/（主）黃蜂116，（客）籃網贏2分，讓分沒過"
        period["B14"] = "灰狼70%8+75升至10+75，但是灰狼近況佳覺得有鬼，所以國王"
        period["B15"] = wolves
        period["B16"] = wolves
        period["B19"] = "尼克53%讓分6-75降至老鷹有機會"
        period["B25"] = "客分-主分"

        pick.present_newest_first(wb)

        def zone(title):
            start = next(
                row for row in range(1, period.max_row + 1)
                if title in str(period.cell(row, 1).value or "")
            )
            found = {}
            for row in range(start + 1, period.max_row + 1):
                marker = str(period.cell(row, 1).value or "").strip()
                if "@" in marker:
                    break
                if marker in ("賽前想法", "比賽結果", "賽後想法"):
                    found[marker] = period.cell(row, 2).value
            return found

        heat_zone = zone("邁阿密熱火")
        self.assertEqual(heat_zone["比賽結果"], heat)
        self.assertFalse(heat_zone["賽後想法"])
        celtics = zone("波士頓塞爾蒂克")
        self.assertFalse(celtics["賽前想法"])
        self.assertFalse(celtics["比賽結果"])
        self.assertFalse(celtics["賽後想法"])
        wolves_zone = zone("明尼蘇達灰狼")
        self.assertIn("灰狼70%", wolves_zone["賽前想法"])
        self.assertEqual(wolves_zone["比賽結果"], wolves)
        self.assertFalse(wolves_zone["賽後想法"])
        bucks = zone("密爾瓦基公鹿")
        self.assertEqual(bucks["賽前想法"], spurs)
        self.assertFalse(bucks["比賽結果"])
        nets = zone("布魯克林籃網")
        self.assertFalse(nets["比賽結果"])

    def test_clearing_a_merged_note_does_not_raise(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A3"] = "11-30 04:30 邁阿密熱火 @ 克里夫蘭騎士(主)"
        period["A4"] = "時間"
        period["A5"] = "賽前預測"
        period["A6"] = "賽前想法"
        period["A7"] = "比賽結果"
        sentence = "（客）熱火124/（主）騎士119，（客）熱火贏5分，讓分沒過"
        period["B7"] = sentence
        period["A8"] = "賽後想法"
        period["B8"] = sentence
        period.merge_cells("B8:E8")

        pick.present_newest_first(wb)

        self.assertEqual(period["B7"].value, sentence)
        self.assertFalse(period["B8"].value)

    def test_archive_notes_follow_the_period_sheet(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        blocks = [
            (3, "12-03 08:30 夏洛特黃蜂 @ 波士頓塞爾蒂克(主)", "", "", ""),
            (8, "12-03 09:00 奧蘭多魔術 @ 達拉斯獨行俠(主)", "", "", ""),
            (13, "12-01 09:00 聖安東尼奧馬刺 @ 密爾瓦基公鹿(主)", "馬刺55%讓分13-50大降至8-75（不合理）所以我覺得公鹿有機會", "", ""),
            (18, "11-30 05:00 洛杉磯湖人 @ 曼斐斯灰熊(主)", "湖人金流60%4-25升至5+50，覺得湖人有機會", "", ""),
            (23, "11-30 07:00 奧蘭多魔術 @ 底特律活塞(主)", "活塞67%讓分5+75降至4，魔術33%覺得魔術有機會", "（客）魔術108/（主）活塞101，（客）魔術贏7分，讓分沒過", ""),
            (28, "11-30 07:00 亞特蘭大老鷹 @ 紐約尼克(主)", "尼克53%讓分6-75降至老鷹有機會", "", "老鷹贏了"),
        ]
        for row, title, pre, result, after in blocks:
            period.cell(row, 1, title)
            period.cell(row + 1, 1, "賽前想法")
            period.cell(row + 1, 2, pre or None)
            period.cell(row + 2, 1, "比賽結果")
            period.cell(row + 2, 2, result or None)
            period.cell(row + 3, 1, "賽後想法")
            period.cell(row + 3, 2, after or None)
        archive = wb.create_sheet("賽事筆記")
        archive["A1"] = "場次"
        archive["B1"] = "賽前想法"
        archive["C1"] = "賽前預測"
        archive["D1"] = "比賽結果"
        archive["E1"] = "預測結果"
        archive["F1"] = "賽後想法"
        misplaced = [
            ("12-03 08:30 夏洛特黃蜂 @ 波士頓塞爾蒂克(主)", "湖人金流60%4-25升至5+50，覺得湖人有機會", "黃蜂讓2分", "", ""),
            ("12-03 09:00 奧蘭多魔術 @ 達拉斯獨行俠(主)", "尼克53%讓分6-75降至老鷹有機會", "", "（客）魔術108/（主）活塞101，（客）魔術贏7分，讓分沒過", ""),
            ("12-01 09:00 聖安東尼奧馬刺 @ 密爾瓦基公鹿(主)", "", "", "", ""),
            ("11-30 05:00 洛杉磯湖人 @ 曼斐斯灰熊(主)", "", "", "", "這場沒寫隊名"),
            ("11-30 07:00 奧蘭多魔術 @ 底特律活塞(主)", "", "", "", ""),
            ("11-30 07:00 亞特蘭大老鷹 @ 紐約尼克(主)", "活塞67%讓分5+75降至4，魔術33%覺得魔術有機會", "", "", ""),
        ]
        for offset, (title, pre, pick_text, result, after) in enumerate(misplaced):
            row = 2 + offset
            archive.cell(row, 1, title)
            archive.cell(row, 2, pre or None)
            archive.cell(row, 3, pick_text or None)
            archive.cell(row, 4, result or None)
            archive.cell(row, 6, after or None)

        pick.present_newest_first(wb)

        found = {}
        for row in range(2, archive.max_row + 1):
            title = str(archive.cell(row, 1).value or "")
            found[title] = {
                "想法": archive.cell(row, 2).value,
                "預測": archive.cell(row, 3).value,
                "結果": archive.cell(row, 4).value,
                "賽後": archive.cell(row, 6).value,
            }
        hornets = found["12-03 08:30 夏洛特黃蜂 @ 波士頓塞爾蒂克(主)"]
        self.assertFalse(hornets["想法"])
        self.assertEqual(hornets["預測"], "黃蜂讓2分")
        mavs = found["12-03 09:00 奧蘭多魔術 @ 達拉斯獨行俠(主)"]
        self.assertFalse(mavs["想法"])
        self.assertFalse(mavs["結果"])
        bucks = found["12-01 09:00 聖安東尼奧馬刺 @ 密爾瓦基公鹿(主)"]
        self.assertIn("公鹿有機會", bucks["想法"])
        lakers = found["11-30 05:00 洛杉磯湖人 @ 曼斐斯灰熊(主)"]
        self.assertIn("湖人金流", lakers["想法"])
        self.assertEqual(lakers["賽後"], "這場沒寫隊名")
        magic = found["11-30 07:00 奧蘭多魔術 @ 底特律活塞(主)"]
        self.assertIn("魔術33%", magic["想法"])
        self.assertIn("魔術108", magic["結果"])
        hawks = found["11-30 07:00 亞特蘭大老鷹 @ 紐約尼克(主)"]
        self.assertIn("尼克53%", hawks["想法"])
        self.assertEqual(hawks["賽後"], "老鷹贏了")

    def test_selected_pick_is_not_copied_into_the_thoughts(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A3"] = "12-03 08:00 丹佛金塊 @ 費城76人(主)"
        period["A4"] = "時間"
        period["A5"] = "賽前預測"
        period["B5"] = "AI推薦"
        period["E5"] = "我的推薦"
        period["E6"] = "金塊讓8分+50"
        period["A7"] = "賽前想法"
        thought = "金塊45%讓分6升至8+50，查了一下76人本次傷兵多，所以看好金塊"
        period["B7"] = thought
        period["A8"] = "比賽結果"
        period["A9"] = "賽後想法"
        period["B9"] = "金塊讓8分+50"
        period["A11"] = "12-03 08:30 夏洛特黃蜂 @ 波士頓塞爾蒂克(主)"
        period["A12"] = "時間"
        period["A13"] = "賽前預測"
        period["B13"] = "AI推薦"
        period["E13"] = "我的推薦"
        period["E14"] = "黃蜂受讓12分贏50"
        period["A15"] = "賽前想法"
        celtics = "塞爾蒂克讓太多，所以我反而看好黃蜂"
        period["B15"] = celtics
        period["A16"] = "比賽結果"
        period["A17"] = "賽後想法"
        period["B17"] = "黃蜂受讓12分贏50"
        period["A19"] = "12-01 09:00 波士頓塞爾蒂克 @ 達拉斯獨行俠(主)"
        period["A20"] = "賽前想法"
        period["B20"] = "覺得獨行俠有機會"
        period["A21"] = "比賽結果"
        period["A22"] = "賽後想法"
        period["B22"] = "獨行俠受讓2分贏75"

        pick.present_newest_first(wb)

        def body(title, marker):
            start = next(
                row for row in range(1, period.max_row + 1)
                if title in str(period.cell(row, 1).value or "")
            )
            for row in range(start + 1, period.max_row + 1):
                label = str(period.cell(row, 1).value or "").strip()
                if "@" in label:
                    break
                if label == marker:
                    return period.cell(row, 2).value
            return None

        self.assertEqual(body("丹佛金塊", "賽前想法"), thought)
        self.assertFalse(body("丹佛金塊", "賽後想法"))
        self.assertEqual(period["E6"].value, "金塊讓8分+50")
        self.assertEqual(body("夏洛特黃蜂", "賽前想法"), celtics)
        self.assertFalse(body("夏洛特黃蜂", "賽後想法"))
        hornets = next(
            row for row in range(1, period.max_row + 1)
            if "夏洛特黃蜂" in str(period.cell(row, 1).value or "")
        )
        pick_row = next(
            row for row in range(hornets + 1, period.max_row + 1)
            if period.cell(row, 5).value == "我的推薦"
        )
        self.assertEqual(period.cell(pick_row + 1, 5).value, "黃蜂受讓12分贏50")
        self.assertEqual(body("達拉斯獨行俠", "賽前想法"), "覺得獨行俠有機會")
        self.assertEqual(body("達拉斯獨行俠", "賽後想法"), "獨行俠受讓2分贏75")

    def test_fill_empty_results_skips_a_score_already_there(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        ws["A3"] = "12-03 08:00 丹佛金塊 @ 費城76人(主)"
        ws["A4"] = "賽前想法"
        ws["B4"] = "看好金塊"
        ws["A5"] = "比賽結果"
        ws["A6"] = "賽後想法"
        ws["A8"] = "12-03 08:00 曼斐斯灰熊 @ 底特律活塞(主)"
        ws["A9"] = "比賽結果"
        ws["B9"] = "（客）灰熊89/（主）活塞97，（主）活塞贏8分，讓分過盤"
        specs = [
            ("金塊", "76人", "（客）金塊103/（主）76人119，（主）76人贏16分，讓分沒過"),
            ("灰熊", "活塞", "不該蓋掉"),
        ]
        written = pick.fill_empty_results(ws, specs)
        self.assertEqual(len(written), 1)
        self.assertIn("金塊103", ws["B5"].value)
        self.assertEqual(ws["B4"].value, "看好金塊")
        self.assertIn("灰熊89", ws["B9"].value)
        self.assertNotIn("不該蓋掉", ws["B9"].value)

    def test_finished_score_fills_a_game_that_already_has_a_pick(self):
        payload = {
            "events": [
                {
                    "competitions": [
                        {
                            "status": {"type": {"completed": True}},
                            "competitors": [
                                {"homeAway": "home", "score": "119", "team": {"abbreviation": "PHI"}},
                                {"homeAway": "away", "score": "103", "team": {"abbreviation": "DEN"}},
                            ],
                        }
                    ]
                },
                {
                    "competitions": [
                        {
                            "status": {"type": {"completed": False}},
                            "competitors": [
                                {"homeAway": "home", "score": "0", "team": {"abbreviation": "BOS"}},
                                {"homeAway": "away", "score": "0", "team": {"abbreviation": "CHA"}},
                            ],
                        }
                    ]
                },
            ]
        }
        finals = pick.finals_from_scoreboard(payload)
        self.assertEqual(finals, [{
            "home": "76人",
            "away": "金塊",
            "home_score": 119,
            "away_score": 103,
        }])
        self.assertEqual(
            pick.result_sentence("76人", "金塊", 119, 103, -8),
            "（客）金塊103/（主）76人119，（主）76人贏16分，讓分沒過",
        )
        self.assertEqual(
            pick.result_sentence("塞爾蒂克", "黃蜂", 105, 99, 12),
            "（客）黃蜂99/（主）塞爾蒂克105，（主）塞爾蒂克贏6分，讓分沒過",
        )
        self.assertEqual(
            pick.result_sentence("活塞", "灰熊", 97, 89, 4),
            "（客）灰熊89/（主）活塞97，（主）活塞贏8分，讓分過盤",
        )
        self.assertIn("讓分走盤", pick.result_sentence("活塞", "灰熊", 97, 89, 8))
        self.assertEqual(
            pick.result_sentence("活塞", "灰熊", 97, 89),
            "（客）灰熊89/（主）活塞97，（主）活塞贏8分",
        )
        wb = Workbook()
        ws = wb.active
        ws["A3"] = "12-03 08:00 丹佛金塊 @ 費城76人(主)"
        ws["A4"] = "時間"
        ws["B4"] = "76人（主）"
        ws["C4"] = "金塊"
        ws["D4"] = "76人受讓"
        ws["A5"] = "12-03 07:02"
        ws["D5"] = "(8)0.95"
        ws["A6"] = "賽前預測"
        ws["E6"] = "我的推薦"
        ws["E7"] = "金塊讓8分+50"
        ws["A8"] = "賽前想法"
        ws["B8"] = "看好金塊"
        ws["A9"] = "比賽結果"
        ws["A10"] = "賽後想法"
        written = pick.apply_finals(ws, finals)
        self.assertEqual(len(written), 1)
        self.assertEqual(ws["B9"].value, "（客）金塊103/（主）76人119，（主）76人贏16分，讓分沒過")
        self.assertEqual(ws["B8"].value, "看好金塊")
        self.assertEqual(ws["E7"].value, "金塊讓8分+50")
        again = pick.apply_finals(ws, finals)
        self.assertEqual(again, [])
        self.assertEqual(pick.fill_sheet_finals(ws), [])

    def test_score_stays_on_the_result_row_and_pregame_note_stays(self):
        celtics = "塞爾蒂克61%讓分12-25小升至12-50，看合理，但我覺得塞爾蒂克讓太多，所以我反而看好黃蜂"
        nuggets = "金塊45%讓分6升至8+50，查了一下76人本次傷兵多，所以看好金塊"
        score = "（客）金塊103/（主）76人119，（主）76人贏16分，讓分沒過"
        self.assertEqual(pick._score_items(score), [score])
        wb = Workbook()
        ws = wb.active
        ws.title = "時段觀察"
        ws["A3"] = "12-03 08:00 丹佛金塊 @ 費城76人(主)"
        ws["A4"] = "賽前預測"
        ws["E4"] = "我的推薦"
        ws["E5"] = "金塊讓8分+50"
        ws["A6"] = "賽前想法"
        ws["B6"] = nuggets
        ws["A7"] = "比賽結果"
        ws["A8"] = "賽後想法"
        ws["B8"] = score
        ws["A10"] = "12-03 08:30 夏洛特黃蜂 @ 波士頓塞爾蒂克(主)"
        ws["A11"] = "賽前預測"
        ws["E11"] = "我的推薦"
        ws["E12"] = "黃蜂受讓12分贏50"
        ws["A13"] = "賽前想法"
        ws["B13"] = celtics
        ws["A14"] = "比賽結果"
        ws["B14"] = "（客）黃蜂99/（主）塞爾蒂克105，（主）塞爾蒂克贏6分，讓分沒過"
        ws["A15"] = "賽後想法"
        ws["B15"] = "黃蜂受讓12分贏50"
        backup = Workbook()
        old = backup.active
        old["A3"] = "12-03 08:30 夏洛特黃蜂 @ 波士頓塞爾蒂克(主)"
        old["A4"] = "賽前想法"
        old["B4"] = celtics
        old["A5"] = "賽後想法"
        old["B5"] = "黃蜂受讓12分贏50"
        ws["B13"] = None
        restored = pick.restore_missing_notes(ws, old)
        self.assertIn(celtics, restored)
        pick.order_period_sheet(ws)

        def body(title, marker):
            start = next(
                row for row in range(1, ws.max_row + 1)
                if title in str(ws.cell(row, 1).value or "")
            )
            for row in range(start + 1, ws.max_row + 1):
                label = str(ws.cell(row, 1).value or "").strip()
                if "@" in label:
                    break
                if label == marker:
                    return ws.cell(row, 2).value
            return None

        self.assertEqual(body("丹佛金塊", "賽前想法"), nuggets)
        self.assertEqual(body("丹佛金塊", "比賽結果"), score)
        self.assertFalse(body("丹佛金塊", "賽後想法"))
        self.assertEqual(body("夏洛特黃蜂", "賽前想法"), celtics)
        self.assertIn("塞爾蒂克105", body("夏洛特黃蜂", "比賽結果"))
        self.assertFalse(body("夏洛特黃蜂", "賽後想法"))
        self.assertEqual(
            pick._mentioned_teams(celtics, ["波士頓塞爾蒂克", "賽爾蒂克", "夏洛特黃蜂"]),
            ["波士頓塞爾蒂克", "夏洛特黃蜂"],
        )


FAKE_NOTES = '''# -*- coding: utf-8 -*-
def merged_game_notes(wb):
    return {}

def write_game_notes(ws, title, row, game_notes, last_col):
    ws.cell(row, 1, "賽前想法")
    ws.cell(row + 1, 1, "比賽結果")
    ws.cell(row + 1, 2, "客116-主111 客隊贏5")
    ws.cell(row + 2, 1, "賽後想法")
    return row + 3

def write_game_note_archive(wb, game_notes):
    ws = wb.create_sheet("賽事筆記")
    ws["A1"] = "場次"
    ws["B1"] = "賽前想法"
    ws["A2"] = "11-23 04:30 活塞 @ 老鷹(主)"
'''


class InstallTests(unittest.TestCase):
    def test_wrapper_puts_the_menu_above_the_notes(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            (root / "nba_game_notes.py").write_text(FAKE_NOTES, encoding="utf-8")
            apply.install(root, PICK)
            sys.path.insert(0, str(root))
            try:
                notes = load("nba_game_notes_wrapped", root / "nba_game_notes.py")
                wb = Workbook()
                ws = wb.active
                build_game(ws)
                title = "11-23 04:30 活塞 @ 老鷹(主)"
                game_notes = {title: {"賽前預測": "活塞讓2分"}}
                notes.write_game_notes(ws, title, 4, game_notes, 12)
                self.assertEqual(ws["A4"].value, "賽前預測")
                self.assertEqual(ws["B4"].value, "AI推薦")
                self.assertEqual(ws["A6"].value, "賽前想法")
                self.assertEqual(ws["A7"].value, "比賽結果")
                self.assertEqual(ws["E5"].value, "活塞讓2分")
                self.assertEqual(ws["G5"].value, "預測正確")
                notes.write_game_note_archive(wb, game_notes)
                archive = wb["賽事筆記"]
                self.assertEqual(archive["B1"].value, "每日心得")
                self.assertEqual(archive["D1"].value, "賽前預測")
                self.assertEqual(archive["E1"].value, "預測結果")
                self.assertEqual(archive["D2"].value, "活塞讓2分")
                apply.install(root, PICK)
                text = (root / "nba_game_notes.py").read_text(encoding="utf-8")
                self.assertEqual(text.count(apply.MARKER), 1)
            finally:
                sys.path.remove(str(root))
                sys.modules.pop("nba_pick", None)

    def test_wrapper_accepts_row_before_title(self):
        notes_text = FAKE_NOTES.replace(
            "def write_game_notes(ws, title, row, game_notes, last_col):",
            "def write_game_notes(ws, row, title, game_notes, last_col):",
        )
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            (root / "nba_game_notes.py").write_text(notes_text, encoding="utf-8")
            apply.install(root, PICK)
            sys.path.insert(0, str(root))
            try:
                notes = load("nba_game_notes_row_first", root / "nba_game_notes.py")
                wb = Workbook()
                ws = wb.active
                build_game(ws)
                title = "11-23 04:30 活塞 @ 老鷹(主)"
                game_notes = {title: {"賽前預測": "活塞讓2分"}}
                notes.write_game_notes(ws, 4, title, game_notes, 12)
                self.assertEqual(ws["A4"].value, "賽前預測")
                self.assertEqual(ws["A6"].value, "賽前想法")
                self.assertEqual(ws["E5"].value, "活塞讓2分")
                self.assertEqual(ws["G5"].value, "預測正確")
            finally:
                sys.path.remove(str(root))
                sys.modules.pop("nba_pick", None)


class NoteDedupeTest(unittest.TestCase):
    def _sheet(self, rows):
        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        ws["A1"] = "場次"
        ws["B1"] = "每日心得"
        ws["C1"] = "賽前想法"
        for index, (title, note) in enumerate(rows, 2):
            ws.cell(index, 1, title)
            ws.cell(index, 3, note)
        return ws

    def test_same_day_same_teams_keep_newer_time_and_note(self):
        ws = self._sheet([
            ("12-24 08:30\n火箭@\n76人（主）", "先看讓分"),
            ("12-24 08:40\n火箭@\n76人（主）", None),
            ("12-24 08:10\n騎士@\n巫師（主）", "第一列"),
            ("12-24 08:10\n騎士@\n巫師（主）", "第一列比較完整的想法"),
            ("12-24 08:30\n公牛@\n熱火（主）", None),
        ])
        removed = pick.dedupe_note_archive(ws)
        self.assertEqual(removed, 2)
        titles = [ws.cell(row, 1).value for row in range(2, (ws.max_row or 1) + 1)]
        notes = [ws.cell(row, 3).value for row in range(2, (ws.max_row or 1) + 1)]
        self.assertEqual(len(titles), 3)
        self.assertTrue(any(title and title.startswith("12-24 08:40") and "火箭" in title for title in titles))
        self.assertIn("先看讓分", notes)
        self.assertIn("第一列比較完整的想法", notes)
        self.assertFalse(any(title and "08:30" in title and "火箭" in title for title in titles))

    def test_longer_note_wins_when_both_rows_have_text(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        ws["A1"] = "場次"
        ws["B1"] = "賽前想法"
        ws["C1"] = "賽後想法"
        ws["A2"] = "12-24 08:00\n黃蜂@\n魔術（主）"
        ws["B2"] = "短"
        ws["C2"] = "賽後想法寫得很完整，所以這一列內容比較多"
        ws["A3"] = "12-24 08:10\n黃蜂@\n魔術（主）"
        ws["B3"] = "這是比較完整的賽前想法"
        pick.dedupe_note_archive(ws)
        titles = [ws.cell(row, 1).value for row in range(2, (ws.max_row or 1) + 1) if ws.cell(row, 1).value]
        self.assertEqual(len(titles), 1)
        self.assertTrue(str(titles[0]).startswith("12-24 08:10"))
        self.assertEqual(ws["B2"].value, "這是比較完整的賽前想法")
        self.assertEqual(ws["C2"].value, "賽後想法寫得很完整，所以這一列內容比較多")

    def test_same_teams_on_another_day_stay_separate(self):
        ws = self._sheet([
            ("12-24 08:00\n黃蜂@\n魔術（主）", "第一天"),
            ("12-25 08:00\n黃蜂@\n魔術（主）", "第二天"),
        ])
        removed = pick.dedupe_note_archive(ws)
        self.assertEqual(removed, 0)
        titles = [ws.cell(row, 1).value for row in range(2, (ws.max_row or 1) + 1) if ws.cell(row, 1).value]
        self.assertEqual(len(titles), 2)

    def test_changed_kickoff_updates_the_existing_row(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        ws["A1"] = "場次"
        ws["B1"] = "賽前想法"
        ws["C1"] = "賽前預測"
        ws["A2"] = "12-24 08:30\n火箭@\n76人（主）"
        ws["B2"] = "先看讓分"
        pick.archive_picks(wb, {
            "12-24 08:40 休士頓火箭 @ 費城76人(主)": {"我的推薦": "火箭讓2分"},
        })
        titles = [ws.cell(row, 1).value for row in range(2, (ws.max_row or 1) + 1) if ws.cell(row, 1).value]
        self.assertEqual(len(titles), 1)
        self.assertEqual(titles[0], "12-24 08:40\n火箭@\n76人（主）")
        thought = next(col for col in range(1, ws.max_column + 1) if ws.cell(1, col).value == "賽前想法")
        self.assertEqual(ws.cell(2, thought).value, "先看讓分")

    def test_period_sheet_newer_time_replaces_archive_time(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-24 11:10 丹佛金塊 @ 洛杉磯湖人(主)"
        period["A2"] = "賽前想法"
        period["B2"] = "湖人主場"
        archive = wb.create_sheet("賽事筆記")
        archive["A1"] = "場次"
        archive["B1"] = "賽前想法"
        archive["A2"] = "12-24 11:00\n金塊@\n湖人（主）"
        archive["B2"] = "舊時間那列"
        pick.present_newest_first(wb)
        titles = [
            archive.cell(row, 1).value
            for row in range(2, (archive.max_row or 1) + 1)
            if archive.cell(row, 1).value
        ]
        self.assertEqual(len(titles), 1)
        self.assertEqual(titles[0], "12-24 11:10\n丹佛金塊@\n湖人（主）")
        thought = next(col for col in range(1, archive.max_column + 1) if archive.cell(1, col).value == "賽前想法")
        self.assertEqual(archive.cell(2, thought).value, "湖人主場")

    def test_dedupe_redraws_day_lines_and_diary_merges(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "賽事筆記"
        ws["A1"] = "場次"
        ws["B1"] = "每日心得"
        ws["C1"] = "賽前想法"
        rows = [
            (2, "12-24 08:00\n黃蜂@\n魔術（主）", "12-24 心得"),
            (3, "12-24 08:10\n黃蜂@\n魔術（主）", None),
            (4, "12-24 11:10\n丹佛金塊@\n湖人（主）", None),
            (5, "12-23 08:10\n暴龍@\n巫師（主）", "12-23 心得"),
            (6, "12-23 11:30\n獨行俠@\n金州勇士（主）", None),
        ]
        for row, title, diary in rows:
            ws.cell(row, 1, title)
            ws.cell(row, 2, diary)
        ws.merge_cells("B2:B3")
        for col in range(1, 4):
            ws.cell(3, col).border = Border(bottom=Side(style="thick", color="000000"))
            ws.cell(5, col).border = Border(bottom=Side(style="thick", color="000000"))

        pick.dedupe_note_archive(ws)
        pick.order_note_archive(ws)
        pick.repair_note_lines(ws)

        titles = [ws.cell(row, 1).value for row in range(2, (ws.max_row or 1) + 1) if ws.cell(row, 1).value]
        self.assertEqual(len(titles), 4)
        self.assertEqual(ws["A2"].value, "12-24 08:10\n黃蜂@\n魔術（主）")
        self.assertEqual(ws["A3"].value, "12-24 11:10\n丹佛金塊@\n湖人（主）")
        self.assertNotEqual(ws["A2"].border.bottom.style, "thick")
        self.assertEqual(ws["A3"].border.bottom.style, "thick")
        self.assertEqual(ws["B3"].border.bottom.style, "thick")
        self.assertNotEqual(ws["A4"].border.bottom.style, "thick")
        self.assertEqual(ws["A5"].border.bottom.style, "thick")
        self.assertIn("B2:B3", {str(item) for item in ws.merged_cells.ranges})
        self.assertIn("B4:B5", {str(item) for item in ws.merged_cells.ranges})
        self.assertEqual(ws["B2"].value, "12-24 心得")
        self.assertEqual(ws["B4"].value, "12-23 心得")


    def test_period_sheet_merges_same_day_matchup_after_tipoff_moves(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-26 01:00 聖安東尼奧馬刺 @ 紐約尼克(主)"
        period["A2"] = "時間"
        period["B2"] = "尼克（主）"
        period["C2"] = "馬刺"
        period["A3"] = "12-24 13:01"
        period["B3"] = "37% 21人"
        period["E3"] = "(4-25)0.95"
        period["A4"] = "12-25 06:01"
        period["B4"] = "41% 77人"
        period["A5"] = "賽前預測"
        period["B5"] = "AI推薦"
        period["E5"] = "我的推薦"
        period["A6"] = None
        period["E6"] = "馬刺受讓4分"
        period["A7"] = "賽前想法"
        period["B7"] = "短"
        period["A8"] = "比賽結果"
        period["A9"] = "賽後想法"
        period["A11"] = "12-26 01:10 聖安東尼奧馬刺 @ 紐約尼克(主)"
        period["A12"] = "時間"
        period["A13"] = "12-24 12:01"
        period["B13"] = "43% 21人"
        period["E13"] = "(4-75)0.95"
        period["A14"] = "賽前預測"
        period["A15"] = "賽前想法"
        period["B15"] = "這是比較完整的賽前想法"
        period["A16"] = "比賽結果"
        period["A17"] = "賽後想法"
        period["A19"] = "12-26 01:00 洛杉磯湖人 @ 金州勇士(主)"
        period["A20"] = "時間"
        period["A21"] = "12-24 13:01"

        pick.present_newest_first(wb)

        titles = [
            period.cell(row, 1).value
            for row in range(1, period.max_row + 1)
            if pick._title_key(period.cell(row, 1).value)
        ]
        self.assertEqual(titles.count("12-26 01:10 聖安東尼奧馬刺 @ 紐約尼克(主)"), 1)
        self.assertNotIn("12-26 01:00 聖安東尼奧馬刺 @ 紐約尼克(主)", titles)
        self.assertIn("12-26 01:00 洛杉磯湖人 @ 金州勇士(主)", titles)
        start = titles and next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "12-26 01:10 聖安東尼奧馬刺 @ 紐約尼克(主)"
        )
        quotes = []
        note = None
        pick_text = None
        for row in range(start + 1, period.max_row + 1):
            marker = str(period.cell(row, 1).value or "")
            if pick._title_key(marker):
                break
            if marker == "賽前想法":
                note = period.cell(row, 2).value
            if marker == "賽前預測":
                pick_text = period.cell(row + 1, 5).value
            if pick._quote_key(period.cell(row, 1).value, None):
                quotes.append(marker)
        self.assertEqual(quotes, ["12-24 12:01", "12-24 13:01", "12-25 06:01"])
        self.assertEqual(note, "這是比較完整的賽前想法")
        self.assertEqual(pick_text, "馬刺受讓4分")

    def test_period_sheet_merges_every_moved_tipoff_pair(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-26 01:00 聖安東尼奧馬刺 @ 紐約尼克(主)"
        period["A2"] = "時間"
        period["A3"] = "12-24 13:01"
        period["B3"] = "37% 21人"
        period["A4"] = "賽前預測"
        period["A5"] = "賽前想法"
        period["A6"] = "比賽結果"
        period["A7"] = "賽後想法"
        period["A9"] = "12-26 01:10 聖安東尼奧馬刺 @ 紐約尼克(主)"
        period["A10"] = "時間"
        period["A11"] = "12-24 12:01"
        period["B11"] = "43% 21人"
        period["A12"] = "賽前預測"
        period["A13"] = "賽前想法"
        period["A14"] = "比賽結果"
        period["A15"] = "賽後想法"
        period["A17"] = "12-26 03:30 邁阿密熱火 @ 波士頓塞爾蒂克(主)"
        period["A18"] = "時間"
        period["A19"] = "12-24 13:01"
        period["A20"] = "賽前預測"
        period["A21"] = "賽前想法"
        period["A22"] = "比賽結果"
        period["A23"] = "賽後想法"
        period["A25"] = "12-26 03:40 邁阿密熱火 @ 波士頓塞爾蒂克(主)"
        period["A26"] = "時間"
        period["A27"] = "12-24 12:01"
        period["A28"] = "賽前預測"
        period["A29"] = "賽前想法"
        period["A30"] = "比賽結果"
        period["A31"] = "賽後想法"

        removed = pick.merge_period_games(period)
        pick.order_period_sheet(period)

        titles = [
            period.cell(row, 1).value
            for row in range(1, period.max_row + 1)
            if pick._title_key(period.cell(row, 1).value)
        ]
        self.assertEqual(removed, 2)
        self.assertEqual(titles, [
            "12-26 01:10 聖安東尼奧馬刺 @ 紐約尼克(主)",
            "12-26 03:40 邁阿密熱火 @ 波士頓塞爾蒂克(主)",
        ])
        quotes = [
            period.cell(row, 1).value
            for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value in ("12-24 12:01", "12-24 13:01")
        ]
        self.assertEqual(quotes, ["12-24 12:01", "12-24 13:01", "12-24 12:01", "12-24 13:01"])

    def test_period_layout_restores_pick_labels_odds_and_note_fill(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-27 02:00 波特蘭拓荒者 @ 華盛頓巫師(主)"
        period["A1"].fill = PatternFill("solid", fgColor="C6EFCE")
        period["A2"] = "時間"
        period["B2"] = "巫師（主）"
        period["C2"] = "拓荒者"
        period["K2"] = "客獨贏"
        period["A3"] = "12-26 19:01"
        period["D3"] = "(5-50)0.95"
        period["D3"].alignment = Alignment(wrap_text=True)
        period.row_dimensions[3].height = 20
        period["A4"] = "賽前預測"
        period.row_dimensions[4].height = 22
        period.row_dimensions[5].height = 24
        period["A6"] = "賽前想法"
        period["A6"].fill = PatternFill("solid", fgColor="FFFF00")
        period["B6"] = "想法"
        period["A7"] = "比賽結果"
        period["A7"].fill = PatternFill("solid", fgColor="D9D9D9")
        period["A8"] = "賽後想法"
        period["A8"].fill = PatternFill("solid", fgColor="FFFF00")

        pick.order_period_sheet(period)

        title = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "12-27 02:00 波特蘭拓荒者 @ 華盛頓巫師(主)"
        )
        merges = {str(item) for item in period.merged_cells.ranges}
        self.assertIn(f"A{title}:K{title}", merges)
        quote = title + 2
        self.assertEqual(period.cell(quote, 4).value, "(5-50)0.95")
        self.assertFalse(period.cell(quote, 4).alignment.wrap_text)
        self.assertEqual(period.row_dimensions[quote].height, 28)
        pick_row = next(
            row for row in range(title, period.max_row + 1)
            if period.cell(row, 1).value == "賽前預測"
        )
        self.assertEqual(period.cell(pick_row, 2).value, "AI推薦")
        self.assertEqual(period.cell(pick_row, 3).value, "賽後結果")
        self.assertEqual(period.cell(pick_row, 4).value, "預測結果")
        self.assertEqual(period.cell(pick_row, 5).value, "我的推薦")
        self.assertEqual(period.cell(pick_row, 2).fill.fgColor.rgb[-6:], "DDEBF7")
        self.assertEqual(period.row_dimensions[pick_row].height, 32)
        self.assertEqual(period.row_dimensions[pick_row + 1].height, 48)
        note = pick_row + 2
        self.assertEqual(period.cell(note, 1).value, "賽前想法")
        self.assertIn(f"B{note}:E{note}", merges)
        self.assertEqual(period.cell(note, 2).fill.fgColor.rgb[-6:], "FFFF00")
        self.assertEqual(period.cell(note + 1, 1).fill.fgColor.rgb[-6:], "D9D9D9")

    def test_period_layout_keeps_quote_compare_wrapped(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-27 02:00 波特蘭拓荒者 @ 華盛頓巫師(主)"
        period["A2"] = "時間"
        period["B2"] = "巫師（主）"
        period["C2"] = "拓荒者"
        period["K2"] = "客獨贏"
        period["F2"] = "巫師讓分B"
        period["A3"] = "12-26 19:01"
        period["D3"] = "(5-50)0.95"
        period["F3"] = "(5)0.91\n（5場）中間值0.92｜區間內\n5過/2倒，71%，推薦"
        period["F3"].alignment = Alignment(wrap_text=False)
        period.row_dimensions[3].height = 22
        period["A4"] = "賽前預測"
        period["A6"] = "賽前想法"
        period["B6"] = "想法"
        period["A7"] = "比賽結果"
        period["A8"] = "賽後想法"

        pick.repair_period_layout(period)

        self.assertEqual(period.row_dimensions[3].height, 84)
        self.assertEqual(period.cell(3, 1).border.bottom.style, "medium")
        self.assertEqual(period.cell(3, 6).border.bottom.style, "medium")
        self.assertEqual(period.cell(3, 6).font.size, 16)
        self.assertTrue(period.cell(3, 6).alignment.wrap_text)
        self.assertEqual(period.cell(3, 6).alignment.horizontal, "left")
        self.assertFalse(period.cell(3, 4).alignment.wrap_text)
        self.assertIn("A1:K1", {str(item) for item in period.merged_cells.ranges})

    def test_period_layout_restores_mine_pick_dropdown(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-27 02:00 波特蘭拓荒者 @ 華盛頓巫師(主)"
        period["A2"] = "時間"
        period["B2"] = "巫師（主）"
        period["C2"] = "拓荒者"
        period["D2"] = "巫師受讓"
        period["E2"] = "拓荒者讓"
        period["A3"] = "12-26 22:24"
        period["D3"] = "0.95"
        period["E3"] = "(6-50)0.95"
        period["A4"] = "賽前預測"
        period["E4"] = "我的推薦"
        period["A6"] = "賽前想法"
        period["A7"] = "比賽結果"
        period["A8"] = "賽後想法"

        pick.order_period_sheet(period)

        pick_row = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "賽前預測"
        )
        self.assertIsNone(period.cell(pick_row + 1, 1).value)
        self.assertEqual(period.cell(pick_row + 2, 1).value, "賽前想法")
        formulas = [
            item.formula1
            for item in period.data_validations.dataValidation
            if f"E{pick_row + 1}" in str(item.sqref)
        ]
        self.assertTrue(formulas)
        self.assertIn("拓荒者讓6分", formulas[0])
        self.assertIn("巫師受讓6分", formulas[0])

    def test_period_pregame_note_wraps_within_phone_width(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-27 01:00 多倫多暴龍 @ 奧蘭多魔術(主)"
        period["A2"] = "時間"
        period["B2"] = "魔術（主）"
        period["C2"] = "暴龍"
        period["K2"] = "客獨贏"
        period["A3"] = "12-27 07:01"
        period["A4"] = "賽前預測"
        period["A6"] = "賽前想法"
        period["B6"] = "魔術金流70%偏高，讓分一下降的跡象，我覺得暴龍有機會。"
        period["A7"] = "比賽結果"
        period["A8"] = "賽後想法"

        pick.order_period_sheet(period)

        note = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "賽前想法"
        )
        merges = {str(item) for item in period.merged_cells.ranges}
        self.assertIn(f"B{note}:E{note}", merges)
        self.assertNotIn(f"B{note}:K{note}", merges)
        self.assertTrue(period.cell(note, 2).alignment.wrap_text)
        self.assertGreater(period.row_dimensions[note].height, 36)
        self.assertEqual(period.cell(note, 1).font.size, 18)
        self.assertEqual(period.cell(note, 2).font.size, 18)
        self.assertEqual(
            period.cell(note, 2).value,
            "魔術金流70%偏高，讓分一下降的跡象，我覺得暴龍有機會。",
        )

    def test_period_pregame_note_height_fits_18pt_wrap(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-29 07:20 紐奧良鵜鶘 @ 多倫多暴龍(主)"
        period["A2"] = "時間"
        period["B2"] = "暴龍（主）"
        period["C2"] = "鵜鶘"
        period["K2"] = "客獨贏"
        period.column_dimensions["B"].width = 16
        period.column_dimensions["C"].width = 14
        period.column_dimensions["D"].width = 10
        period.column_dimensions["E"].width = 10
        period["A3"] = "12-28 12:01"
        period["A4"] = "賽前預測"
        period["A6"] = "賽前想法"
        thought = "鵜鶘弱但是無傷兵，暴龍中傷兵多，綜合起來差不多，最近無傷兵的反而輪，但是今天遭到主場，暴龍傷兵較多。"
        period["B6"] = thought
        period["A7"] = "比賽結果"
        period["A8"] = "賽後想法"

        pick.order_period_sheet(period)

        note = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "賽前想法"
        )
        body = period.cell(note, 2)
        scaled = pick._thought_view_width(period, 5)
        unscaled = pick._note_view_width(period, 5)
        needed = pick._needed_height(body, scaled)
        old = pick._needed_height(body, unscaled)
        self.assertEqual(body.font.size, 18)
        self.assertEqual(body.value, thought)
        self.assertLess(scaled, unscaled)
        self.assertGreater(needed, old)
        self.assertGreaterEqual(period.row_dimensions[note].height, needed)
        self.assertGreater(period.row_dimensions[note].height, old)

    def test_period_merge_writes_through_stale_quote_merge(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-26 01:00 聖安東尼奧馬刺 @ 紐約尼克(主)"
        period.merge_cells("A1:H1")
        period["A2"] = "時間"
        period["B2"] = "尼克（主）"
        period["A3"] = "12-24 13:01"
        period["B3"] = "37% 21人"
        period["A4"] = "賽前預測"
        period["A5"] = "賽前想法"
        period["B5"] = "舊想法"
        period.merge_cells("B5:H5")
        period["A6"] = "比賽結果"
        period.merge_cells("B6:H6")
        period["A7"] = "賽後想法"
        period.merge_cells("B7:H7")
        period["A9"] = "12-26 01:10 聖安東尼奧馬刺 @ 紐約尼克(主)"
        period.merge_cells("A9:H9")
        period["A10"] = "時間"
        period["B10"] = "尼克（主）"
        period["A11"] = "12-24 12:01"
        period["B11"] = "43% 21人"
        period.merge_cells("B11:H11")
        period["A12"] = "賽前預測"
        period["A13"] = "賽前想法"
        period["B13"] = "完整想法"
        period.merge_cells("B13:H13")
        period["A14"] = "比賽結果"
        period.merge_cells("B14:H14")
        period["A15"] = "賽後想法"
        period.merge_cells("B15:H15")

        removed = pick.merge_period_games(period)

        self.assertEqual(removed, 1)
        titles = [
            period.cell(row, 1).value
            for row in range(1, period.max_row + 1)
            if pick._title_key(period.cell(row, 1).value)
        ]
        self.assertEqual(titles, ["12-26 01:10 聖安東尼奧馬刺 @ 紐約尼克(主)"])
        quotes = [
            period.cell(row, 1).value
            for row in range(1, period.max_row + 1)
            if pick._quote_key(period.cell(row, 1).value, None)
        ]
        self.assertEqual(quotes, ["12-24 12:01", "12-24 13:01"])
        kept = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "12-24 12:01"
        )
        self.assertEqual(period.cell(kept, 2).value, "43% 21人")
        last_content = max(
            row for row in range(1, period.max_row + 1)
            if any(period.cell(row, col).value not in (None, "") for col in range(1, 9))
        )
        for merged in period.merged_cells.ranges:
            self.assertLessEqual(merged.max_row, last_content)

    def test_period_sheet_restores_title_merges_and_slid_columns(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-26 01:00 聖安東尼奧馬刺 @ 紐約尼克(主)"
        period.merge_cells("A1:H1")
        period["A2"] = "時間"
        period["B2"] = "尼克（主）"
        period["C2"] = "馬刺"
        period["A3"] = "12-24 13:01"
        period["B3"] = "37% 21人"
        period["A4"] = "賽前預測"
        period["A5"] = "賽前想法"
        period["B5"] = "短"
        period.merge_cells("B5:H5")
        period["A6"] = "比賽結果"
        period.merge_cells("B6:H6")
        period["A7"] = "賽後想法"
        period.merge_cells("B7:H7")
        period["A9"] = "12-26 01:10 聖安東尼奧馬刺 @ 紐約尼克(主)"
        period.merge_cells("A9:H9")
        period["A10"] = "時間"
        period["B10"] = "尼克（主）"
        period["C10"] = "馬刺"
        period["A11"] = "12-24 12:01"
        period["B11"] = "43% 21人"
        period["A12"] = "賽前預測"
        period["A13"] = "賽前想法"
        period["B13"] = "這是比較完整的賽前想法"
        period.merge_cells("B13:H13")
        period["A14"] = "比賽結果"
        period.merge_cells("B14:H14")
        period["A15"] = "賽後想法"
        period.merge_cells("B15:H15")
        period["A17"] = "12-24 08:10 克里夫蘭騎士 @ 華盛頓巫師(主)"
        period.merge_cells("A17:H17")
        period["A18"] = "時間"
        period["C18"] = "巫師（主）"
        period["D18"] = "騎士"
        period["A19"] = "12-24 02:01"
        period["C19"] = "61% 386人"
        period["A20"] = "賽前預測"
        period["A21"] = "賽前想法"
        period["B21"] = "巫師想法"
        period.merge_cells("B21:H21")
        period["A22"] = "比賽結果"
        period.merge_cells("B22:H22")
        period["A23"] = "賽後想法"
        period.merge_cells("B23:H23")
        period.row_dimensions[19].height = 48

        pick.present_newest_first(wb)

        merges = {str(item) for item in period.merged_cells.ranges}
        spurs = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "12-26 01:10 聖安東尼奧馬刺 @ 紐約尼克(主)"
        )
        wizards = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "12-24 08:10 克里夫蘭騎士 @ 華盛頓巫師(主)"
        )
        self.assertIn(f"A{spurs}:H{spurs}", merges)
        self.assertIn(f"A{wizards}:H{wizards}", merges)
        self.assertEqual(period.cell(wizards + 1, 2).value, "巫師（主）")
        self.assertEqual(period.cell(wizards + 1, 3).value, "騎士")
        quote = next(
            row for row in range(wizards + 1, period.max_row + 1)
            if period.cell(row, 1).value == "12-24 02:01"
        )
        self.assertEqual(period.cell(quote, 2).value, "61% 386人")
        self.assertEqual(period.row_dimensions[quote].height, 28)
        self.assertFalse(period.cell(quote, 2).alignment.wrap_text)
        note = next(
            row for row in range(wizards + 1, period.max_row + 1)
            if period.cell(row, 1).value == "賽前想法"
        )
        self.assertEqual(period.cell(note, 2).value, "巫師想法")
        self.assertIn(f"B{note}:E{note}", merges)
        self.assertLess(spurs, wizards)
        last_content = max(
            row for row in range(1, period.max_row + 1)
            if any(period.cell(row, col).value not in (None, "") for col in range(1, 9))
        )
        for merged in period.merged_cells.ranges:
            self.assertLessEqual(merged.max_row, last_content)


class DiaryColumnTests(unittest.TestCase):
    def _book(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-28 07:10 夏洛特黃蜂 @ 邁阿密熱火(主)"
        period["A2"] = "時間"
        period["A3"] = "賽前預測"
        period["A4"] = "賽前想法"
        period["A5"] = "比賽結果"
        period["A6"] = "賽後想法"
        period["A8"] = "12-27 08:00 多倫多暴龍 @ 奧蘭多魔術(主)"
        period["A9"] = "時間"
        period["A10"] = "賽前預測"
        period["A11"] = "賽前想法"
        period["B11"] = "魔術金流70%偏高，我覺得暴龍有機會"
        period["A12"] = "比賽結果"
        period["A13"] = "賽後想法"
        archive = wb.create_sheet("賽事筆記")
        headers = ["場次", "每日心得", "賽前想法", "賽前預測", "比賽結果", "預測結果", "賽後想法"]
        for col, name in enumerate(headers, 1):
            archive.cell(1, col, name)
        archive["A2"] = "12-28 07:10\n黃蜂@\n熱火（主）"
        archive["C2"] = "熱火戰力完整，看好熱火"
        archive["A3"] = "12-27 02:00\n拓荒者@\n巫師（主）"
        archive["B3"] = "12/27（日）反向操作，盤口故意營造出不看好的樣子，最後過盤"
        archive["C3"] = "12/27（日）反向操作，盤口故意營造出不看好的樣子，最後過盤"
        archive["E3"] = "巫師讓分過盤"
        archive["A4"] = "12-27 08:00\n暴龍@\n魔術（主）"
        archive["C4"] = "魔術金流70%偏高，我覺得暴龍有機會"
        archive.merge_cells("B3:B4")
        return wb

    def test_old_fixed_columns_treat_diary_as_pregame_thought(self):
        wb = self._book()
        archive = wb["賽事筆記"]
        misread = archive.cell(3, 2).value
        self.assertEqual(misread, archive.cell(3, 3).value)
        notes = {
            "12-27 02:00\n拓荒者@\n巫師（主）": {
                "賽前想法": misread,
                "比賽結果": archive.cell(3, 3).value,
                "賽後想法": "",
            },
            "12-28 07:10 夏洛特黃蜂 @ 邁阿密熱火(主)": {
                "賽前想法": "",
                "比賽結果": "",
                "賽後想法": "",
            },
        }
        pick.merge_picks(wb, notes)
        self.assertEqual(notes["12-28 07:10 夏洛特黃蜂 @ 邁阿密熱火(主)"]["賽前想法"], "熱火戰力完整，看好熱火")
        self.assertEqual(notes["12-27 02:00\n拓荒者@\n巫師（主）"]["賽前想法"], "")
        self.assertEqual(notes["12-27 02:00\n拓荒者@\n巫師（主）"]["比賽結果"], "巫師讓分過盤")
        self.assertEqual(archive["B3"].value, "12/27（日）反向操作，盤口故意營造出不看好的樣子，最後過盤")

    def test_blank_period_thought_returns_from_archive(self):
        wb = self._book()
        pick.present_newest_first(wb)
        period = wb["時段觀察"]
        archive = wb["賽事筆記"]
        heat = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "賽前想法"
        )
        self.assertEqual(period.cell(heat, 2).value, "熱火戰力完整，看好熱火")
        thought_col = next(col for col in range(1, archive.max_column + 1) if archive.cell(1, col).value == "賽前想法")
        diary_col = next(col for col in range(1, archive.max_column + 1) if archive.cell(1, col).value == "每日心得")
        wizard = next(
            row for row in range(2, archive.max_row + 1)
            if "巫師" in str(archive.cell(row, 1).value or "")
        )
        self.assertEqual(archive.cell(wizard, diary_col).value, "12/27（日）反向操作，盤口故意營造出不看好的樣子，最後過盤")
        self.assertFalse(archive.cell(wizard, thought_col).value)
        raptor = next(
            row for row in range(2, archive.max_row + 1)
            if "暴龍" in str(archive.cell(row, 1).value or "")
        )
        self.assertEqual(archive.cell(raptor, thought_col).value, "魔術金流70%偏高，我覺得暴龍有機會")

    def test_tipoff_change_keeps_pregame_thought(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        old_title = "12-28 07:10  夏洛特黃蜂 @ 邁阿密熱火(主)"
        new_title = "12-28 07:00  夏洛特黃蜂 @ 邁阿密熱火(主)"
        period["A1"] = old_title
        period["A2"] = "賽前想法"
        period["B2"] = "熱火戰力完整，看好熱火"
        archive = wb.create_sheet("賽事筆記")
        archive["A1"] = "場次"
        archive["B1"] = "每日心得"
        archive["C1"] = "賽前想法"
        archive["A2"] = "12-28 07:10\n黃蜂@\n熱火（主）"
        archive["C2"] = "熱火戰力完整，看好熱火"
        notes = {old_title: {"賽前想法": "熱火戰力完整，看好熱火", "比賽結果": "", "賽後想法": ""}}
        pick.merge_picks(wb, notes)
        notes.setdefault(new_title, {"賽前想法": "", "比賽結果": "", "賽後想法": ""})
        period["A1"] = new_title
        period["B2"] = None
        period["A3"] = "賽前預測"
        period["A4"] = "賽前想法"
        period["B4"] = None
        pick.render_pick(period, new_title, 3, notes)
        self.assertEqual(period["B4"].value, "熱火戰力完整，看好熱火")
        self.assertEqual(notes[new_title]["賽前想法"], "熱火戰力完整，看好熱火")

    def test_blank_period_thought_returns_from_archive_and_keeps_away_header(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "最近三天。時間由舊到新"
        period["A3"] = "12-29 08:40  紐奧良鵜鶘 @ 多倫多暴龍(主)"
        period["A4"] = "時間"
        period["B4"] = "暴龍（主）"
        period["C4"] = None
        period["A5"] = "12-28 19:01"
        period["A6"] = "賽前預測"
        period["A8"] = "賽前想法"
        period["A9"] = "比賽結果"
        period["A10"] = "賽後想法"
        period["A12"] = "12-28 07:10  夏洛特黃蜂 @ 邁阿密熱火(主)"
        period["A13"] = "時間"
        period["B13"] = "熱火（主）"
        period["C13"] = "黃蜂"
        period["A14"] = "12-28 06:01"
        period["A15"] = "賽前預測"
        period["A17"] = "賽前想法"
        period["B17"] = None
        period["A18"] = "比賽結果"
        period["B18"] = "（客）黃蜂129/（主）熱火123，（客）黃蜂贏6分，讓分沒過"
        period["A19"] = "賽後想法"
        archive = wb.create_sheet("賽事筆記")
        archive["A1"] = "場次"
        archive["B1"] = "每日心得"
        archive["C1"] = "賽前想法"
        archive["E1"] = "比賽結果"
        archive["A2"] = "12-28 07:10\n黃蜂@\n熱火（主）"
        archive["C2"] = "熱火戰力完整，看好熱火"
        pick.present_newest_first(wb)
        period = wb["時段觀察"]
        raptor_header = next(
            row for row in range(1, period.max_row + 1)
            if str(period.cell(row, 1).value or "").strip() == "時間"
            and "暴龍" in str(period.cell(row, 2).value or "")
        )
        self.assertEqual(period.cell(raptor_header, 3).value, "鵜鶘")
        heat_thought = None
        title = ""
        for row in range(1, period.max_row + 1):
            marker = str(period.cell(row, 1).value or "").strip()
            if "@" in marker:
                title = marker
            if marker == "賽前想法" and "熱火" in title:
                heat_thought = period.cell(row, 2).value
        self.assertEqual(heat_thought, "熱火戰力完整，看好熱火")
        archive = wb["賽事筆記"]
        kept = [
            archive.cell(row, 3).value
            for row in range(2, archive.max_row + 1)
            if "熱火" in str(archive.cell(row, 1).value or "")
        ]
        self.assertIn("熱火戰力完整，看好熱火", kept)

    def test_tipoff_change_keeps_saved_pick(self):
        old_title = "12-28 07:10  夏洛特黃蜂 @ 邁阿密熱火(主)"
        new_title = "12-28 07:00  夏洛特黃蜂 @ 邁阿密熱火(主)"
        notes = {
            old_title: {"我的推薦": "熱火讓6分", "AI推薦": "熱火讓6分", "賽前想法": "熱火戰力完整，看好熱火"},
            new_title: {"賽前想法": "", "比賽結果": "", "賽後想法": ""},
        }
        self.assertEqual(pick.lookup_pick(notes, new_title, "我的推薦"), "熱火讓6分")
        self.assertEqual(pick.lookup_pick(notes, new_title, "AI推薦"), "熱火讓6分")
        self.assertEqual(notes[new_title]["賽前想法"], "熱火戰力完整，看好熱火")

    def test_archive_update_keeps_diary_and_columns(self):
        wb = self._book()
        archive = wb["賽事筆記"]
        before_headers = [archive.cell(1, col).value for col in range(1, 8)]
        notes = {
            "12-28 07:00  夏洛特黃蜂 @ 邁阿密熱火(主)": {
                "賽前想法": "熱火戰力完整，看好熱火",
                "比賽結果": "",
                "賽後想法": "",
            }
        }
        self.assertTrue(pick.update_note_archive(wb, notes))
        self.assertEqual([archive.cell(1, col).value for col in range(1, 8)], before_headers)
        self.assertEqual(archive["B3"].value, "12/27（日）反向操作，盤口故意營造出不看好的樣子，最後過盤")
        self.assertEqual(archive["C2"].value, "熱火戰力完整，看好熱火")
        self.assertEqual(wb.sheetnames.count("賽事筆記"), 1)

    def test_layout_ignores_hidden_chart_columns_and_keeps_rebuild_heights(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-29 09:05  克里夫蘭騎士 @ 波士頓塞爾蒂克(主)"
        period.merge_cells("A1:AN1")
        period["A2"] = "時間"
        period["B2"] = "波士頓塞爾蒂克（主）"
        period["C2"] = "騎士"
        period["K2"] = "客獨贏"
        period.cell(2, 40, "主金流%")
        period.row_dimensions[1].height = 36
        period.row_dimensions[2].height = 24
        period["A3"] = "12-28 19:01"
        period["B3"] = "53% 56人"
        period.row_dimensions[3].height = 28
        period["A4"] = "賽前預測"
        period["A6"] = "賽前想法"
        period["B6"] = "看好塞爾蒂克"
        period["A7"] = "比賽結果"
        period["A8"] = "賽後想法"
        pick.repair_period_layout(period)
        pick.restore_period_team_headers(period)
        merges = {str(item) for item in period.merged_cells.ranges}
        self.assertIn("A1:K1", merges)
        self.assertNotIn("A1:AN1", merges)
        self.assertEqual(period.row_dimensions[1].height, 36)
        self.assertEqual(period.row_dimensions[2].height, 24)
        self.assertEqual(period.row_dimensions[3].height, 28)
        self.assertEqual(period["B2"].value, "塞爾蒂克（主）")
        self.assertEqual(period["C2"].value, "騎士")
        self.assertEqual(pick.header_club("丹佛金塊"), "金塊")
        self.assertEqual(pick.header_club("波士頓塞爾蒂克"), "塞爾蒂克")


class ArchiveReadInstallTests(unittest.TestCase):
    def test_wrapped_archive_reader_uses_column_names(self):
        source = '''# -*- coding: utf-8 -*-
LABELS = ("賽前想法", "比賽結果", "賽後想法")

def _text(value):
    return "" if value is None else str(value).strip()

def harvest_period_notes(wb):
    return {}

def read_archive(wb):
    ws = wb["賽事筆記"]
    found = {}
    for row in range(2, ws.max_row + 1):
        key = _text(ws.cell(row, 1).value)
        if not key:
            continue
        found[key] = {label: _text(ws.cell(row, index).value) for index, label in enumerate(LABELS, start=2)}
    return found

def merged_game_notes(wb):
    return read_archive(wb)

def write_game_notes(ws, row, title, game_notes, last_col):
    return row

def write_game_note_archive(wb, notes):
    return None
'''
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            (root / "nba_game_notes.py").write_text(source, encoding="utf-8")
            apply.install(root, PICK)
            sys.path.insert(0, str(root))
            try:
                notes = load("nba_game_notes_named_columns", root / "nba_game_notes.py")
                wb = Workbook()
                archive = wb.active
                archive.title = "賽事筆記"
                headers = ["場次", "每日心得", "賽前想法", "賽前預測", "比賽結果", "預測結果", "賽後想法"]
                for col, name in enumerate(headers, 1):
                    archive.cell(1, col, name)
                archive["A2"] = "12-28 07:00\n黃蜂@\n熱火（主）"
                archive["B2"] = "今天先看熱火"
                archive["C2"] = "熱火戰力完整，看好熱火"
                archive["E2"] = "客116-主111 客隊贏5"
                archive["G2"] = "熱火守住了"
                found = notes.read_archive(wb)
                fields = found["12-28 07:00\n黃蜂@\n熱火（主）"]
                self.assertEqual(fields["賽前想法"], "熱火戰力完整，看好熱火")
                self.assertEqual(fields["比賽結果"], "客116-主111 客隊贏5")
                self.assertEqual(fields["賽後想法"], "熱火守住了")
            finally:
                sys.path.remove(str(root))
                sys.modules.pop("nba_pick", None)
                sys.modules.pop("nba_game_notes_named_columns", None)


class CompactBlankRowsTests(unittest.TestCase):
    def test_blank_rows_between_games_are_removed_but_quote_time_stays(self):
        from openpyxl.chart import LineChart, Reference

        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-29 11:35 明尼蘇達灰狼 @ 丹佛金塊(主)"
        period["A2"] = "時間"
        period["B2"] = "金塊（主）"
        period["C2"] = "灰狼"
        period["K2"] = "客獨贏"
        period["A3"] = "12-28 12:01"
        period["A4"] = "12-28 18:01"
        period["B4"] = "50% 21人"
        period["C4"] = "50% 21人"
        period["A5"] = "賽前預測"
        period["A7"] = "賽前想法"
        period["A8"] = "比賽結果"
        period["A9"] = "賽後想法"
        for row in range(10, 20):
            period.row_dimensions[row].height = 28
        period["A20"] = "12-28 04:40 奧克拉荷馬雷霆 @ 休士頓火箭(主)"
        period["A21"] = "時間"
        period["B21"] = "火箭（主）"
        period["C21"] = "雷霆"
        period["A22"] = "12-28 19:01"
        period["B22"] = "55% 42人"
        period["A23"] = "賽前預測"
        period["A25"] = "賽前想法"
        period["A26"] = "比賽結果"
        period["A27"] = "賽後想法"
        chart = LineChart()
        chart.add_data(Reference(period, min_col=2, min_row=21, max_row=22))
        period.add_chart(chart, "M20")

        pick.order_period_sheet(period)

        titles = [
            row for row in range(1, period.max_row + 1)
            if pick._title_key(period.cell(row, 1).value)
        ]
        self.assertEqual(len(titles), 2)
        second = titles[1]
        after = next(
            row for row in range(titles[0], second)
            if period.cell(row, 1).value == "賽後想法"
        )
        gap = list(range(after + 1, second))
        self.assertEqual(gap, [])
        quote = next(
            row for row in range(titles[0], second)
            if period.cell(row, 1).value == "12-28 12:01"
        )
        self.assertEqual(period.cell(quote, 1).value, "12-28 12:01")
        anchor_row = pick._chart_anchor_row(period._charts[0])
        self.assertEqual(anchor_row, second)


class HeaderKeepTests(unittest.TestCase):
    def _game(self, period, title_row, title, home, away, home_spread, away_spread, stamp, line):
        period.cell(title_row, 1, title)
        period.merge_cells(start_row=title_row, start_column=1, end_row=title_row, end_column=8)
        header = title_row + 1
        labels = ["時間", f"{home}（主）", away, home_spread, away_spread, f"{home}讓分B", f"{away}受讓B"]
        fill = PatternFill("solid", fgColor="DDEBF7")
        for col, value in enumerate(labels, 1):
            cell = period.cell(header, col, value)
            cell.font = Font(bold=True, size=14)
            if col > 1:
                cell.fill = fill
        period.cell(header + 1, 1, stamp)
        period.cell(header + 1, 4, line)
        period.cell(header + 1, 5, "0.95")
        period.cell(header + 2, 1, "賽前預測")
        for offset, label in enumerate(("賽前想法", "比賽結果", "賽後想法")):
            row = header + 3 + offset
            period.cell(row, 1, label)
            period.cell(row, 2, label)
            period.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
        return header + 6

    def test_delete_keeps_later_spread_headers(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        self._game(
            period, 1, "12-30 08:00  奧蘭多魔術 @ 夏洛特黃蜂(主)",
            "黃蜂", "魔術", "黃蜂讓分", "魔術受讓", "12-29 12:02", "(1)0.95",
        )
        self._game(
            period, 12, "12-30 08:10  洛杉磯快艇 @ 印第安納溜馬(主)",
            "溜馬", "快艇", "溜馬讓分", "快艇受讓", "12-29 12:02", "(7+25)0.95",
        )

        pick._delete_rows_keep_merges(period, 1, 8)
        pick.repair_period_layout(period)
        pick.restore_period_team_headers(period)

        header = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "時間" and period.cell(row, 2).value == "溜馬（主）"
        )
        self.assertEqual(period.cell(header, 3).value, "快艇")
        self.assertEqual(period.cell(header, 4).value, "溜馬讓分")
        self.assertEqual(period.cell(header, 5).value, "快艇受讓")
        self.assertEqual(period.cell(header, 3).fill.patternType, "solid")
        self.assertEqual(period.cell(header, 4).fill.patternType, "solid")
        self.assertEqual(period.cell(header, 4).font.size, 14)

    def test_insert_keeps_later_spread_headers(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        self._game(
            period, 1, "12-30 08:00  奧蘭多魔術 @ 夏洛特黃蜂(主)",
            "黃蜂", "魔術", "黃蜂讓分", "魔術受讓", "12-29 12:02", "(1)0.95",
        )
        self._game(
            period, 12, "12-30 08:10  洛杉磯快艇 @ 印第安納溜馬(主)",
            "溜馬", "快艇", "溜馬讓分", "快艇受讓", "12-29 12:02", "(7+25)0.95",
        )

        pick._insert_rows_keep_merges(period, 8, 3)
        pick.repair_period_layout(period)
        pick.restore_period_team_headers(period)

        header = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "時間" and period.cell(row, 2).value == "溜馬（主）"
        )
        self.assertEqual(period.cell(header, 4).value, "溜馬讓分")
        self.assertEqual(period.cell(header, 5).value, "快艇受讓")
        note = next(
            row for row in range(1, period.max_row + 1)
            if period.cell(row, 1).value == "賽前想法" and period.cell(row, 2).value == "賽前想法"
            and row > header
        )
        merged = [
            item for item in period.merged_cells.ranges
            if item.min_row == note and item.min_col == 2 and item.max_col == 5
        ]
        self.assertEqual(len(merged), 1)

    def test_blank_spread_headers_are_rewritten_from_quotes(self):
        wb = Workbook()
        period = wb.active
        period.title = "時段觀察"
        period["A1"] = "12-30 08:10  洛杉磯快艇 @ 印第安納溜馬(主)"
        period["A2"] = "時間"
        period["B2"] = "溜馬（主）"
        period["B2"].fill = PatternFill("solid", fgColor="DDEBF7")
        period["B2"].font = Font(bold=True, size=14)
        period["C2"] = "快艇"
        period["F2"] = "溜馬讓分B"
        period["G2"] = "快艇受讓B"
        period["A3"] = "12-29 12:02"
        period["D3"] = "(7+25)0.95"
        period["E3"] = "0.95"
        period["A4"] = "賽前預測"

        pick.restore_blank_spread_headers(period)

        self.assertEqual(period["D2"].value, "溜馬讓分")
        self.assertEqual(period["E2"].value, "快艇受讓")
        self.assertEqual(period["F2"].value, "溜馬讓分B")
        self.assertEqual(period["C2"].fill.patternType, "solid")
        self.assertEqual(period["D2"].font.size, 14)


if __name__ == "__main__":
    unittest.main()
