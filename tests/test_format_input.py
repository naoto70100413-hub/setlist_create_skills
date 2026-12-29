#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""format-setlist-input/scripts/format_input.py の単体テスト・CLI統合テスト。"""
import importlib.util
import json
import subprocess
import sys
import unittest
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPT_PATH = REPO_ROOT / "skills" / "format-setlist-input" / "scripts" / "format_input.py"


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



class SharedTeamResolverTest(unittest.TestCase):
    """掛け持ち欄の表記揺れの照合。"""
    TEAMS = [("01", "Z"), ("02", "TEAM_B"), ("03", "TEAM_A"), ("04", "Blue Moon"), ("05", "24karats"),
             ("06", "A、B"), ("07", "X,Y"), ("08", "未定(No.08)")]

    def _resolve(self, *cells, own=("01", "Z"), teams=None, **kw):
        return fi.SharedTeamResolver(teams or self.TEAMS, **kw).resolve_row(own[0], own[1], cells)

    def _assert_fixed(self, raw, expected):
        value, records = self._resolve(raw)
        self.assertEqual(value, expected, raw)
        self.assertNotIn(fi.ST_REVIEW, [r["状態"] for r in records], raw)

    def _assert_review(self, raw, reason="", **kw):
        value, records = self._resolve(raw, **kw)
        self.assertEqual(value, raw)  # 元の記載を残し、後工程で必ず止まるようにする
        self.assertEqual([r["状態"] for r in records], [fi.ST_REVIEW], raw)
        self.assertIn(reason, records[0]["理由"])
        return records[0]

    def test_exact_names_are_kept_without_record(self):
        for name in ("TEAM_A", "24karats", "A、B", "X,Y", "Blue Moon"):
            self.assertEqual(self._resolve(name), (name, []))

    def test_entry_id_prefix(self):
        for raw in ("03 TEAM_A", "03TEAM_A", "3　team_a", "０３ TEAM_A", "No.3 TEAM_A", "3番 TEAM_A",
                    "3:TEAM_A", "【03】TEAM_A", "(3) TEAM_A", "TEAM_A（3）", "3（TEAM_A）", "03 TEAM_A/曲名"):
            self._assert_fixed(raw, "TEAM_A")
        self._assert_fixed("05 24karats", "24karats")
        self._assert_fixed("06 A、B", "A、B")
        self._assert_fixed("8 未定", "未定(No.08)")

    def test_id_only(self):
        self._assert_fixed("03", "TEAM_A")
        self._assert_fixed("03 04", "TEAM_A, Blue Moon")
        self._assert_review("99")

    def test_notation_differences(self):
        self._assert_fixed("ＴＥＡＭ_Ａ", "TEAM_A")
        self._assert_fixed("bluemoon", "Blue Moon")

    def test_none_words(self):
        for raw in ("なし", "特になし", "N/A", "-"):
            self._assert_fixed(raw, "")
        self.assertEqual(self._resolve("なし", teams=[("01", "Z"), ("02", "なし")])[0], "なし")

    def test_conflicts_and_unknowns_need_review(self):
        rec = self._assert_review("03 TEAM_B", "別のチーム")
        self.assertEqual(rec["候補"], "TEAM_A, TEAM_B")
        self._assert_review("03 ZZZZ", "チーム名が一致しない")
        self._assert_review("03（ZZZZ）", "チーム名が一致しない")
        self._assert_review("99 TEAM_A", "受付番号に該当するチームがない")
        self.assertIn("TEAM_A", self._assert_review("TEAM_C", "該当するチームがない")["候補"])
        self._assert_review("TEAM_A 3")
        self._assert_review("Blue Moonn")

    def test_partial_space_match_is_not_adopted(self):
        self._assert_review("Blue Moonn", teams=[("01", "Z"), ("02", "Blue")])

    def test_ambiguous_and_self_reference_need_review(self):
        self._assert_review("ＴＥＡＭ", "複数ある", teams=[("01", "Z"), ("02", "TEAM"), ("03", "team")])
        self._assert_review("01", "記入元と同じ")
        # 実在チーム名のままだと後工程で止まらないため、印が付く
        self.assertEqual(self._resolve("Z")[0], "【要確認】Z")

    def test_excluded_team_reason(self):
        self._assert_review("GONE", "出力対象外", excluded=[("10", "GONE")])
        self._assert_review("10 GONE", "出力対象外", excluded=[("10", "GONE")])

    def test_multiple_in_one_cell(self):
        for raw in ("03 TEAM_A, 04 Blue Moon", "TEAM_A\nBlue Moon", "TEAM_A・04", "TEAM_A Blue Moon",
                    "TEAM_A（曲1、曲2）、Blue Moon/曲"):
            self._assert_fixed(raw, "TEAM_A, Blue Moon")
        value, records = self._resolve("誤記、03 TEAM_A")
        self.assertEqual(value, "誤記, TEAM_A")
        self.assertEqual([r["状態"] for r in records], [fi.ST_REVIEW, fi.ST_FIXED])

    SEP_TEAMS = [("01", "Z"), ("02", "TEAM_A"), ("03", "花、鳥、風"), ("04", "X,Y"), ("05", "Blue Moon")]

    def test_separator_in_team_name(self):
        for raw, expected in [
            ("TEAM_A、花、鳥、風、X,Y,Blue Moon", "TEAM_A, 花、鳥、風, X,Y, Blue Moon"),
            ("TEAM_A,花,鳥,風", "TEAM_A, 花、鳥、風"),
            ("X、Y、TEAM_A", "X,Y, TEAM_A"),
            ("03 花、鳥、風、04 X,Y", "花、鳥、風, X,Y"),
            ("TEAM_A、花、鳥、風（曲1、曲2）、X,Y", "TEAM_A, 花、鳥、風, X,Y"),
            ("花、鳥、風/曲名、TEAM_A", "花、鳥、風, TEAM_A"),
            ("TEAM_A 花、鳥、風", "TEAM_A, 花、鳥、風"),
        ]:
            value, records = self._resolve(raw, teams=self.SEP_TEAMS)
            self.assertEqual(value, expected, raw)
            self.assertNotIn(fi.ST_REVIEW, [r["状態"] for r in records], raw)
        self.assertEqual(self._resolve("Wow、TEAM_A", teams=self.TEAMS + [("20", "Wow、")])[0], "Wow、, TEAM_A")

    def test_misspelled_name_with_separator_is_one_review(self):
        for raw, group in [("花、鳥、凧、TEAM_A", "花、鳥、凧"), ("TEAM_A、花、鳥、X,Y", "花、鳥"),
                           ("03 花、鳥、凧（曲）、TEAM_A", "03 花、鳥、凧（曲）")]:
            _, records = self._resolve(raw, teams=self.SEP_TEAMS)
            self.assertEqual([(r["元の記載"], r["状態"]) for r in records], [(group, fi.ST_REVIEW)], raw)
            self.assertIn("花、鳥、風", records[0]["候補"])
        rec = self._assert_review("02 花、鳥、風", "別のチーム", teams=self.SEP_TEAMS)
        self.assertEqual(rec["候補"], "TEAM_A, 花、鳥、風")
        _, records = self._resolve("TYPO1、TYPO2", teams=self.SEP_TEAMS)
        self.assertEqual([r["元の記載"] for r in records], ["TYPO1", "TYPO2"])
        value, _ = self._resolve("花、鳥、凧、TEAM_A", teams=self.SEP_TEAMS,
                                 overrides={"01": {"花、鳥、凧": "花、鳥、風"}})
        self.assertEqual(value, "花、鳥、風, TEAM_A")

    def test_ambiguous_readings_need_review(self):
        teams = [("01", "Z"), ("02", "ALPHA"), ("03", "BETA"), ("04", "ALPHA、BETA")]
        for raw in ("ALPHA、BETA", "ALPHA,BETA"):
            value, records = self._resolve(raw, teams=teams)
            self.assertEqual(value, "【要確認】" + raw)
            self.assertIn("とも読める", records[0]["理由"])
            for target, expected in (("ALPHA、BETA", "ALPHA、BETA"), (["ALPHA", "BETA"], "ALPHA, BETA")):
                self.assertEqual(self._resolve(raw, teams=teams, overrides={"1": {raw: target}})[0], expected)
        # 順序が違えば読み方は1通り
        self.assertEqual(self._resolve("BETA、ALPHA", teams=teams), ("BETA, ALPHA", []))
        crossing = [("01", "Z"), ("02", "A、B"), ("03", "C"), ("04", "A"), ("05", "B、C")]
        self.assertEqual(self._resolve("A、B、C", teams=crossing)[1][0]["状態"], fi.ST_REVIEW)
        # 余りなく読める方法が1通りだけなら、それを採用する
        self.assertEqual(self._resolve("A、B、C", teams=[crossing[0]] + crossing[3:] + [crossing[1]])[0],
                         "A, B、C")

    def test_separate_teams_not_joined_into_one_name(self):
        teams = [("01", "Z"), ("02", "X"), ("03", "Y"), ("04", "X, Y")]
        self.assertEqual(self._resolve("X", "Y", teams=teams)[0], "X,Y")

    def test_second_team_after_slash_is_not_dropped(self):
        self._assert_review("TEAM_A/TEAM_B", "複数のチーム")

    def test_marker_order(self):
        self._assert_fixed("TEAM_A（曲/歌手）", "TEAM_A")

    def test_duplicates_removed_across_cells(self):
        self.assertEqual(self._resolve("TEAM_A", "03", "3 TEAM_A")[0], "TEAM_A")

    def test_overrides(self):
        ov = {"1": {"誤記": "TEAM_A", "辞退": "", "まとめ": ["02", "Blue Moon"], "未使用": "TEAM_A"}}
        r = fi.SharedTeamResolver(self.TEAMS, overrides=ov)
        value, records = r.resolve_row("01", "Z", ["誤記、辞退", "まとめ"])
        self.assertEqual(value, "TEAM_A, TEAM_B, Blue Moon")
        self.assertEqual({x["状態"] for x in records}, {fi.ST_CONFIRMED})
        self.assertEqual(r.unused_overrides(), [("1", "未使用")])
        # 別チームの同じ記載には適用しない
        self.assertEqual(r.resolve_row("02", "TEAM_B", ["誤記"])[0], "誤記")

    def test_override_to_unknown_team_is_rejected(self):
        with self.assertRaises(ValueError):
            fi.SharedTeamResolver(self.TEAMS, overrides={"1": {"誤記": "NOPE"}})


class SharedTeamCliTest(unittest.TestCase):
    def _run(self, d, *extra):
        (d / "s.csv").write_text("受付番号,曲名,アーティスト名\n01,s1,a1\n02,s2,a2\n03,s3,a3\n", encoding="utf-8-sig")
        (d / "t.csv").write_text(
            "受付番号,チーム名,掛け持ちチーム名,掛け持ちチーム名2,希望時間帯\n"
            "01,ALPHA,02 BRAVO,TYPO,\n02,BRAVO,なし,,\n03,CHARLIE,,,\n04,DELTA,TYPO2,,\n", encoding="utf-8-sig")
        return subprocess.run(
            [sys.executable, "-X", "utf8", str(SCRIPT_PATH), "--songs", str(d / "s.csv"),
             "--teams", str(d / "t.csv"), "--output", str(d / "o.xlsx"), *extra],
            capture_output=True, text=True, encoding="utf-8", timeout=60)

    def test_review_then_override(self):
        import tempfile
        import openpyxl
        with tempfile.TemporaryDirectory() as tmp:
            d = Path(tmp)
            r = self._run(d)
            self.assertEqual(r.returncode, 0, r.stderr)
            self.assertIn("要確認の記載が 1 件", r.stdout)
            wb = openpyxl.load_workbook(d / "o.xlsx")
            self.assertEqual(wb.worksheets[0]["E2"].value, "BRAVO, TYPO")
            ws = wb["掛け持ち照合チェック"]
            self.assertEqual([c.value for c in ws["A"]], ["状態", "要確認", "自動修正", "空欄扱い"])

            (d / "ov.json").write_text(json.dumps({"01": {"TYPO": "CHARLIE"}}), encoding="utf-8")
            r = self._run(d, "--shared-overrides", str(d / "ov.json"))
            self.assertEqual(r.returncode, 0, r.stderr)
            self.assertNotIn("要確認の記載", r.stdout)
            wb = openpyxl.load_workbook(d / "o.xlsx")
            self.assertEqual(wb.worksheets[0]["E2"].value, "BRAVO, CHARLIE")

            for bad in ("{bad", '{"01": {"TYPO": "NOPE"}}', '{"01": "CHARLIE"}'):
                r = self._run(d, "--shared-overrides", bad)
                self.assertNotEqual(r.returncode, 0)
                self.assertIn("[ERROR]", r.stderr)


if __name__ == "__main__":
    unittest.main()
