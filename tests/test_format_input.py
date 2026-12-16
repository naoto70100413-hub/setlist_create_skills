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


if __name__ == "__main__":
    unittest.main()
