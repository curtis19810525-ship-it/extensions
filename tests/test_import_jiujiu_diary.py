# -*- coding: utf-8 -*-
import importlib.util
import os
import sys
import unittest
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location(
    "import_jiujiu_diary", ROOT / "日記範例" / "import_jiujiu_diary.py"
)
diary = importlib.util.module_from_spec(SPEC)
sys.modules["import_jiujiu_diary"] = diary
SPEC.loader.exec_module(diary)


def game(**overrides):
    base = dict(
        day=date(2026, 11, 29),
        tip=datetime(2026, 11, 29, 8, 0),
        away="76人",
        home="溜馬",
        away_cf=0.62,
        home_cf=0.38,
        open_spread=-4,
        close_spread=-4,
        away_open_water=0.90,
        away_close_water=1.02,
        home_open_water=0.920,
        home_close_water=0.837,
        away_score=None,
        home_score=None,
    )
    base.update(overrides)
    return diary.GameFacts(**base)


def balanced(formula: str) -> bool:
    depth = 0
    for char in formula:
        if char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
            if depth < 0:
                return False
    return depth == 0


class RuleTests(unittest.TestCase):
    def test_heat_at_knicks_locks(self):
        item = game(
            away="熱火", home="尼克",
            away_cf=0.47, home_cf=0.53,
            open_spread=4, close_spread=4,
            away_open_water=0.95, away_close_water=0.95,
            home_open_water=0.95, home_close_water=0.95,
        )
        self.assertEqual(diary.judge_signal(item), diary.LOCK)

    def test_pacers_dog_is_p4_and_climate_a_stays_half_unit(self):
        item = game()
        signal = diary.judge_signal(item)
        self.assertEqual(signal, "低溫盲區受讓")
        self.assertTrue(diary.water_cut(0.920, 0.837))
        climate = diary.climate_name(hot=0, games=10, hot_75=0, yesterday_was_c=False)
        self.assertEqual(climate, diary.CLIMATE_A)
        self.assertEqual(diary.stake_units(signal, climate), 0.5)

    def test_deep_line_locks_but_p1_still_fires_past_eight_point_five(self):
        deep = game(close_spread=10.5, open_spread=10.5, home_cf=0.55, away_cf=0.45,
                    home_open_water=0.95, home_close_water=0.95,
                    away_open_water=0.95, away_close_water=0.95)
        self.assertEqual(diary.judge_signal(deep), diary.LOCK)
        exact = game(close_spread=-8.5, open_spread=-8.5)
        self.assertEqual(diary.judge_signal(exact), diary.LOCK)
        melted = game(
            close_spread=-9, open_spread=-9,
            away_cf=0.78, home_cf=0.22,
            home_open_water=0.90, home_close_water=0.80,
        )
        self.assertEqual(diary.judge_signal(melted), "高溫熔斷受讓")

    def test_climate_bands_and_yesterday_reset(self):
        self.assertEqual(diary.climate_name(1, 10, 0, False), diary.CLIMATE_A)
        self.assertEqual(diary.climate_name(2, 10, 0, False), diary.CLIMATE_B)
        self.assertEqual(diary.climate_name(4, 10, 0, False), diary.CLIMATE_C)
        self.assertEqual(diary.climate_name(0, 10, 2, False), diary.CLIMATE_C)
        self.assertEqual(diary.climate_name(1, 10, 0, True), diary.CLIMATE_D)
        self.assertEqual(diary.climate_name(2, 10, 0, True), diary.CLIMATE_B)

    def test_rlm_and_keypoint(self):
        rlm = game(
            away_cf=0.35, home_cf=0.65,
            open_spread=3, close_spread=4,
            away_open_water=0.95, away_close_water=0.95,
            home_open_water=0.95, home_close_water=0.95,
        )
        self.assertEqual(diary.judge_signal(rlm), "RLM逆向推盤")
        self.assertEqual(diary.stake_units("RLM逆向推盤", diary.CLIMATE_B), 1)
        locked = game(
            away_cf=0.40, home_cf=0.60,
            open_spread=3, close_spread=3,
            away_open_water=0.90, away_close_water=0.80,
            home_open_water=1.10, home_close_water=1.08,
        )
        self.assertEqual(diary.judge_signal(locked), "KeyPoint鎖水")
        self.assertEqual(diary.stake_units("KeyPoint鎖水", diary.CLIMATE_A), 0.5)

    def test_quarter_line_half_win(self):
        item = game(close_spread=-4.25, open_spread=-4.25, away_score=104, home_score=100)
        signal = diary.judge_signal(item)
        self.assertEqual(signal, "低溫盲區受讓")
        self.assertEqual(diary.settle_result(item, signal), "半贏")

    def test_formula_text_keeps_the_thresholds(self):
        text = "\n".join(
            builder(12)
            for builder in (
                diary.climate_formula,
                diary.signal_formula,
                diary.stake_formula,
                diary.result_formula,
                diary.pnl_formula,
            )
        )
        for token in ("0.7", "0.75", "0.835", "0.08", "8.5", "0.6", "1.05", "0.15", "0.4"):
            self.assertIn(token, text)
        self.assertIn("0.5", diary.stake_formula(12))
        self.assertNotIn("0.25", diary.stake_formula(12))
        for builder in (
            diary.climate_formula, diary.signal_formula, diary.pick_formula,
            diary.result_formula, diary.pnl_formula, diary.note_formula,
        ):
            formula = builder(12)
            self.assertTrue(formula.startswith("="), formula[:40])
            self.assertTrue(balanced(formula), formula)
            self.assertLess(len(formula), 8000)


class BatTests(unittest.TestCase):
    def test_combined_bat_imports_after_the_existing_steps(self):
        path = ROOT / "回家日常並合成.bat"
        text = path.read_bytes().decode("cp950")
        self.assertIn("home_pipeline.py", text)
        self.assertIn("merge_daily_report.py", text)
        self.assertIn("import_jiujiu_diary.py", text)
        self.assertLess(text.index("home_pipeline.py"), text.index("merge_daily_report.py"))
        self.assertLess(text.index("merge_daily_report.py"), text.index("import_jiujiu_diary.py"))
        self.assertFalse((ROOT / "回家日常並轉成文字.bat").exists())


class WorkbookTests(unittest.TestCase):
    def test_parser_reads_open_close_and_score(self):
        book = Workbook()
        sheet = book.active
        sheet.title = "時段觀察"
        sheet["A1"] = "11-28 08:00 邁阿密熱火 @ 紐約尼克(主)"
        sheet["A2"] = "時間"
        sheet["B2"] = "尼克 (主)"
        sheet["C2"] = "熱火"
        sheet["H2"] = "尼克讓分C"
        sheet["I2"] = "熱火受讓C"
        sheet["A3"] = "11-27 12:02"
        sheet["B3"] = "50% 24人"
        sheet["C3"] = "50% 24人"
        sheet["H3"] = "(4)0.920"
        sheet["I3"] = "0.880"
        sheet["A4"] = "11-27 17:02"
        sheet["B4"] = "53% 85人"
        sheet["C4"] = "47% 74人"
        sheet["H4"] = "(4)0.950"
        sheet["I4"] = "0.950"
        sheet["A5"] = "11-28 09:00"
        sheet["B5"] = "60% 10人"
        sheet["C5"] = "40% 10人"
        sheet["H5"] = "(6)0.800"
        sheet["I5"] = "1.100"
        sheet["A6"] = "比賽結果"
        sheet["B6"] = "（客）熱火100/（主）尼克108，（主）尼克贏8分"
        games = diary.parse_period_sheet(sheet)
        self.assertEqual(len(games), 1)
        item = games[0]
        self.assertEqual(item.day, date(2026, 11, 28))
        self.assertEqual(item.matchup, "邁阿密熱火 @ 紐約尼克")
        self.assertEqual(item.home_cf, 0.53)
        self.assertEqual(item.away_cf, 0.47)
        self.assertEqual(item.open_spread, 4)
        self.assertEqual(item.close_spread, 4)
        self.assertEqual(item.home_open_water, 0.920)
        self.assertEqual(item.home_close_water, 0.950)
        self.assertEqual((item.away_score, item.home_score), (100, 108))

    def test_import_skips_handwritten_days_and_refreshes_formula_rows(self):
        jiujiu = Workbook()
        sheet = jiujiu.active
        sheet.title = "時段觀察"
        sheet["A1"] = "11-28 08:00 邁阿密熱火 @ 紐約尼克(主)"
        sheet["A2"] = "時間"
        sheet["A3"] = "11-27 12:00"
        sheet["B3"] = "53% 10人"
        sheet["C3"] = "47% 10人"
        sheet["H3"] = "(4)0.950"
        sheet["I3"] = "0.950"
        sheet["A8"] = "11-29 08:00 費城76人 @ 印第安納溜馬(主)"
        sheet["A9"] = "時間"
        sheet["A10"] = "11-28 12:00"
        sheet["B10"] = "38% 40人"
        sheet["C10"] = "62% 70人"
        sheet["H10"] = "0.920"
        sheet["I10"] = "(4)0.900"
        sheet["A11"] = "11-28 18:00"
        sheet["B11"] = "38% 80人"
        sheet["C11"] = "62% 90人"
        sheet["H11"] = "0.837"
        sheet["I11"] = "(4)1.020"

        journal = Workbook()
        master = journal.active
        master.title = "2_Master_Log"
        master["A2"] = "日期"
        master["D2"] = "大盤氣候"
        master["A3"] = date(2026, 11, 28)
        master["B3"] = "G1"
        master["C3"] = "邁阿密熱火 @ 紐約尼克"
        master["D3"] = diary.CLIMATE_A
        master["E3"] = diary.LOCK_PICK
        journal.create_sheet("3_Equity_Timeline")
        journal.create_sheet("4_Daily_Journal")
        journal["4_Daily_Journal"]["A3"] = date(2026, 10, 25)
        journal["4_Daily_Journal"]["B4"] = "舊日記"

        root = Path(os.environ.get("TMPDIR", "/tmp")) / "jiujiu-diary-test"
        root.mkdir(exist_ok=True)
        jiujiu_path = root / "玖九盤口變化.xlsx"
        diary_path = root / "NBA26-27分析及日記.xlsx"
        jiujiu.save(jiujiu_path)
        journal.save(diary_path)

        first = diary.import_diary(jiujiu_path, diary_path)
        self.assertEqual(len(first["skipped"]), 1)
        self.assertEqual(len(first["added"]), 1)
        saved = load_workbook(diary_path)
        log = saved["2_Master_Log"]
        self.assertEqual(log["D3"].value, diary.CLIMATE_A)
        self.assertEqual(log["E3"].value, diary.LOCK_PICK)
        self.assertEqual(log["A4"].value.date(), date(2026, 11, 29))
        self.assertEqual(log["C4"].value, "費城76人 @ 印第安納溜馬")
        self.assertEqual(log["P4"].value, 0.62)
        self.assertEqual(log["Q4"].value, 0.38)
        self.assertEqual(log["S4"].value, -4)
        self.assertTrue(str(log["D4"].value).startswith("=IF"))
        self.assertNotIn("LET(", log["D4"].value)
        self.assertTrue(str(log["H4"].value).startswith("=IF"))
        self.assertIn("0.835", log["H4"].value)
        self.assertEqual(saved["3_Equity_Timeline"]["A3"].value.date(), date(2026, 11, 29))
        journal_formula = str(saved["4_Daily_Journal"]["B7"].value)
        self.assertTrue(journal_formula.startswith("=IFERROR"))
        self.assertIn("_xlfn.TEXTJOIN(", journal_formula)
        self.assertNotIn("FILTER(", journal_formula)
        self.assertEqual(saved["4_Daily_Journal"]["B4"].value, "舊日記")
        saved.close()

        sheet["A12"] = "比賽結果"
        sheet["B12"] = "（客）76人104/（主）溜馬100"
        jiujiu.save(jiujiu_path)
        second = diary.import_diary(jiujiu_path, diary_path)
        self.assertEqual(len(second["added"]), 0)
        self.assertEqual(len(second["updated"]), 1)
        saved = load_workbook(diary_path)
        log = saved["2_Master_Log"]
        self.assertEqual(log["A5"].value, None)
        self.assertEqual(log["X4"].value, 104)
        self.assertEqual(log["Y4"].value, 100)
        self.assertEqual(log["D3"].value, diary.CLIMATE_A)
        saved.close()


if __name__ == "__main__":
    unittest.main()
