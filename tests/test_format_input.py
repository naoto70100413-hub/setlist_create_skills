#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""format-setlist-input/scripts/format_input.py の単体テスト・CLI統合テスト。"""
import importlib.util
import subprocess
import sys
import unittest
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPT_PATH = REPO_ROOT / "format-setlist-input" / "scripts" / "format_input.py"


def _load_module():
    spec = importlib.util.spec_from_file_location("format_input", SCRIPT_PATH)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


fi = _load_module()


class SimilarTeamNameTest(unittest.TestCase):
    def test_detects_near_duplicate(self):
        import pandas as pd
        df = pd.DataFrame({
            "受付番号": ["01", "02", "03"],
            "チーム名": ["TEAM A", "team a ", "TEAM ZETA"],
        })
        pairs = fi.find_similar_team_names(df)
        self.assertEqual(len(pairs), 1)
        name_a, id_a, name_b, id_b, ratio = pairs[0]
        self.assertEqual({name_a, name_b}, {"TEAM A", "team a"})
        self.assertEqual(ratio, 1.0)

    def test_no_pairs_when_all_distinct(self):
        import pandas as pd
        df = pd.DataFrame({
            "受付番号": ["01", "02"],
            "チーム名": ["ALPHA", "ZETA"],
        })
        self.assertEqual(fi.find_similar_team_names(df), [])

    def test_blank_names_ignored(self):
        import pandas as pd
        df = pd.DataFrame({
            "受付番号": ["01", "02"],
            "チーム名": ["ALPHA", ""],
        })
        self.assertEqual(fi.find_similar_team_names(df), [])


class CliIntegrationTest(unittest.TestCase):
    def setUp(self):
        self.tmp_dir = Path(__file__).resolve().parent / "_tmp_cli_format"
        self.tmp_dir.mkdir(exist_ok=True)
        self.songs_path = self.tmp_dir / "songs.csv"
        self.teams_path = self.tmp_dir / "teams.csv"
        self.songs_path.write_text(
            "受付番号,曲名,アーティスト名\n"
            "01,s1,ar1\n"
            "02,s2,ar2\n"
            "03,s3,ar3\n",
            encoding="utf-8-sig")
        self.teams_path.write_text(
            "受付番号,チーム名,希望時間帯\n"
            "01,TEAM A,\n"
            "02,team a ,\n"
            "03,TEAM ZETA,\n",
            encoding="utf-8-sig")

    def tearDown(self):
        import shutil
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_end_to_end_reports_similar_names(self):
        output_path = self.tmp_dir / "output.xlsx"
        cmd = [sys.executable, "-I", str(SCRIPT_PATH),
               "--songs", str(self.songs_path), "--teams", str(self.teams_path),
               "--output", str(output_path)]
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertTrue(output_path.exists())
        self.assertIn("WARNING", result.stdout)

        import openpyxl
        wb = openpyxl.load_workbook(output_path)
        self.assertIn("チーム名表記揺れチェック", wb.sheetnames)
        ws = wb["チーム名表記揺れチェック"]
        self.assertGreaterEqual(ws.max_row, 2)


class LatestSubmissionTest(unittest.TestCase):
    """同じ受付番号の複数回答から、最後に提出されたものが採用されることの確認。"""
    TEAMS = "受付番号(数値),チーム名,希望時間帯\n1,TEAM A,前半\n"

    def _run(self, songs, teams=TEAMS, extra=()):
        import tempfile
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            (d / "s.csv").write_text(songs, encoding="utf-8-sig")
            (d / "t.csv").write_text(teams, encoding="utf-8-sig")
            r = subprocess.run(
                [sys.executable, "-X", "utf8", str(SCRIPT_PATH), "--songs", str(d / "s.csv"),
                 "--teams", str(d / "t.csv"), "--output", str(d / "o.xlsx"), *extra],
                capture_output=True, text=True, encoding="utf-8", timeout=60)
            self.assertEqual(r.returncode, 0, r.stderr)
            ws = openpyxl.load_workbook(d / "o.xlsx").worksheets[0]
            rows = [v for v in ws.iter_rows(min_row=2, values_only=True) if v[0]]
            return rows, r.stdout

    def _songs(self, *rows):
        return "タイムスタンプ,受付番号(数値),曲名,アーティスト名\n" + "".join(
            "{},{},{},x\n".format(*r) for r in rows)

    def _assert_new_adopted(self, songs, **kw):
        rows, out = self._run(songs, **kw)
        self.assertEqual([r[2] for r in rows], ["new"])
        return rows, out

    def test_latest_adopted_regardless_of_row_order(self):
        _, out = self._assert_new_adopted(self._songs(
            ("2026/01/02 10:00:00", "1", "new"), ("2026/01/01 10:00:00", "1", "old")))
        self.assertIn("1 行を不採用", out)

    def test_numeric_column_preferred_over_plain_id(self):
        for col in ("受付番号(数値)", "受付番号（数値）"):
            self._assert_new_adopted(
                "タイムスタンプ,受付番号," + col + ",曲名,アーティスト名\n"
                "2026/01/01 10:00:00,9 A,1,old,x\n2026/01/02 10:00:00,8 A,1,new,x\n")

    def test_explicit_col_id_wins(self):
        rows, _ = self._run(
            "受付番号,受付番号(数値),曲名,アーティスト名\n1,5,s,x\n",
            "受付番号,受付番号(数値),チーム名\n1,6,A\n", ("--col-id", "受付番号"))
        self.assertEqual(len(rows), 1)

    def test_no_timestamp_column_uses_last_row(self):
        _, out = self._assert_new_adopted(
            "受付番号(数値),曲名,アーティスト名\n1,old,x\n1,new,x\n")
        self.assertIn("WARNING", out)

    def test_same_time_uses_last_row(self):
        self._assert_new_adopted(self._songs(
            ("2026/01/01 10:00:00", "1", "old"), ("2026/01/01 10:00:00", "1", "new")))

    def test_unreadable_timestamp_uses_last_row(self):
        _, out = self._assert_new_adopted(self._songs(
            ("2026/01/01 10:00:00", "1", "old"), ("不明", "1", "new")))
        self.assertIn("日時を読み取れない", out)

    def test_japanese_am_pm(self):
        self._assert_new_adopted(self._songs(
            ("2026/01/01 1:00:00 午後 GMT+9", "1", "new"),
            ("2026/01/01 9:00:00 午前 GMT+9", "1", "old")))

    def test_mixed_timestamp_formats(self):
        self._assert_new_adopted(self._songs(
            ("2026-01-02 10:00", "1", "new"), ("2026/01/01 10:00:00", "1", "old")))

    def test_id_notation_differences_are_same_team(self):
        rows, _ = self._assert_new_adopted(self._songs(
            ("2026/01/01 10:00:00", "1", "old"), ("2026/01/02 10:00:00", "１", "old2"),
            ("2026/01/03 10:00:00", "01", "new")))
        self.assertEqual(rows[0][0], "01")

    def test_team_info_resubmission_with_changed_name(self):
        rows, _ = self._run(
            self._songs(("2026/01/01 10:00:00", "1", "s")),
            "タイムスタンプ,受付番号(数値),チーム名,希望時間帯\n"
            "2026/01/01 10:00:00,1,OLD NAME,前半\n2026/01/02 10:00:00,1,NEW NAME,後半\n")
        self.assertEqual([(r[1], r[5]) for r in rows], [("NEW NAME", "後半")])

    def test_blank_ids_excluded_with_warning(self):
        rows, out = self._run(self._songs(
            ("2026/01/01 10:00:00", "1", "s"), ("2026/01/02 10:00:00", "", "b1"),
            ("2026/01/03 10:00:00", "", "b2")))
        self.assertEqual([r[2] for r in rows], ["s"])
        self.assertIn("空欄の行を 2 件除外", out)

    def test_parse_timestamp(self):
        import pandas as pd
        for text, expected in [
            ("2026/01/01 午後 1:05:00", "2026-01-01 13:05"),
            ("2026/01/01 12:00:00 午前 GMT+9", "2026-01-01 00:00"),
            ("2026/01/01 12:00:00 PM", "2026-01-01 12:00"),
            ("2026年1月2日 9:00", "2026-01-02 09:00"),
            ("1/2/2026 13:00:00", "2026-01-02 13:00"),
        ]:
            self.assertEqual(fi.parse_timestamp(text), pd.Timestamp(expected), text)
        for text in ("", "不明", "2026/13/45 10:00"):
            self.assertTrue(pd.isna(fi.parse_timestamp(text)), text)


if __name__ == "__main__":
    unittest.main()
