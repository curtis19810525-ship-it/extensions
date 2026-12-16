# -*- coding: utf-8 -*-
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from jiujiu_pick.apply_sportsplays_on_vps import replace_attach
from jiujiu_pick.sportsplays_flow import attach_sportsplays_spread, parse_consensus_games

PAGE = """
<details class="csgm card">
  <b class="cstm" title="San Antonio Spurs">Spurs</b>
  <time datetime="2026-12-16T01:11:00Z"></time>
  <b class="cstm" title="Cleveland Cavaliers">Cavaliers</b>
  <div class="csk-spread">
    <div class="cssplit" title="Picks"><i class="a on" style="width:71%">71% <small>1,127</small></i><i class="h" style="width:29%"><small>462</small> 29%</i></div>
  </div>
</details>
<details class="csgm card">
  <b class="cstm" title="Denver Nuggets">Nuggets</b>
  <time datetime="2026-12-16T04:10:00Z"></time>
  <b class="cstm" title="Portland Trail Blazers">Trail Blazers</b>
  <div class="csk-spread">
    <div class="cssplit" title="Picks"><i class="a on">55% <small>660</small></i><i class="h"> <small>548</small> 45%</i></div>
  </div>
</details>
<details class="csgm card">
  <b class="cstm" title="Los Angeles Clippers">Clippers</b>
  <time datetime="2026-12-17T00:00:00Z"></time>
  <b class="cstm" title="Charlotte Hornets">Hornets</b>
  <div class="csk-spread">
    <div class="cssplit" title="Picks"><i class="a">0%</i><i class="h on"><small>14</small> 100%</i></div>
  </div>
</details>
"""


class SportsPlaysFlowTest(unittest.TestCase):
    def test_parse_puts_away_team_first_and_keeps_comma_counts(self):
        rows = parse_consensus_games(PAGE)
        self.assertEqual(rows[0]["客隊"], "San Antonio Spurs")
        self.assertEqual(rows[0]["國際盤讓分_客百分比"], "71%")
        self.assertEqual(rows[0]["國際盤讓分_客人數"], "1127")
        self.assertEqual(rows[0]["國際盤讓分_主百分比"], "29%")
        self.assertEqual(rows[0]["國際盤讓分_主人數"], "462")

    def test_attach_fills_matching_game_and_skips_tiny_sample(self):
        games = [
            {"開賽時間": "12-16 09:00", "客隊": "聖安東尼奧馬刺", "主隊": "克里夫蘭騎士"},
            {"開賽時間": "2026-12-16 12:10", "客隊": "丹佛金塊", "主隊": "波特蘭拓荒者"},
            {"開賽時間": "12-17 08:00", "客隊": "洛杉磯快艇", "主隊": "夏洛特黃蜂"},
            {"開賽時間": "12-16 09:00", "客隊": "波士頓塞爾提克", "主隊": "紐約尼克"},
        ]
        attach_sportsplays_spread(games, html=PAGE)
        self.assertEqual(games[0]["國際盤讓分_客百分比"], "71%")
        self.assertEqual(games[0]["國際盤讓分_客人數"], "1127")
        self.assertEqual(games[0]["國際盤讓分_主百分比"], "29%")
        self.assertEqual(games[0]["國際盤讓分_主人數"], "462")
        self.assertEqual(games[1]["國際盤讓分_客百分比"], "55%")
        self.assertEqual(games[1]["國際盤讓分_主人數"], "548")
        self.assertEqual(games[2]["國際盤讓分_客百分比"], "")
        self.assertEqual(games[3]["國際盤讓分_客百分比"], "")

    def test_patch_replaces_playsport_attach_once(self):
        original = "def attach_playsport_spread(games):\n    return games\n\ndef flow_filled_count(games):\n    return 0\n"
        updated = replace_attach(original)
        self.assertIn("sportsplays_flow_installed", updated)
        self.assertIn("attach_sportsplays_spread", updated)
        self.assertIn("def flow_filled_count", updated)
        self.assertNotIn("return games\n\ndef flow_filled_count", updated)
        self.assertEqual(replace_attach(updated), updated)


if __name__ == "__main__":
    unittest.main()
