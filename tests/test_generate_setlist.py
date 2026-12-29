#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""create-setlist/scripts/generate_setlist.py の単体テスト・CLI統合テスト。

ネットワーク呼び出し（Spotify API）が絡む関数は対象外。CP-SAT(OR-Tools)を
使うテストは ortools がインストールされている場合のみ実行する。
"""
import importlib.util
import json
import subprocess
import sys
import unittest
from datetime import datetime, timedelta
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPT_PATH = REPO_ROOT / "create-setlist" / "scripts" / "generate_setlist.py"


def _load_module():
    spec = importlib.util.spec_from_file_location("generate_setlist", SCRIPT_PATH)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


gs = _load_module()


class RoundUp5Test(unittest.TestCase):
    def test_exact_mark_unchanged(self):
        dt = datetime(2026, 1, 1, 10, 25, 0)
        self.assertEqual(gs.round_up_5(dt), dt)

    def test_rounds_up_to_next_5min(self):
        dt = datetime(2026, 1, 1, 10, 21, 3)
        self.assertEqual(gs.round_up_5(dt), datetime(2026, 1, 1, 10, 25, 0))

    def test_break_duration_always_within_min_and_min_plus_5(self):
        for start_min in range(60):
            for sec in (0, 1, 17, 45, 59):
                start = datetime(2026, 1, 1, 10, start_min, sec)
                end = gs.round_up_5(start + timedelta(minutes=gs.MIN_BREAK_MINUTES))
                gap = (end - start).total_seconds()
                self.assertGreaterEqual(gap, gs.MIN_BREAK_MINUTES * 60)
                self.assertLess(gap, gs.MIN_BREAK_MINUTES * 60 + 300)
                self.assertEqual(end.minute % 5, 0)
                self.assertEqual(end.second, 0)


class BlockBoundaryTest(unittest.TestCase):
    def test_compute_block_boundaries_even_split(self):
        self.assertEqual(gs.compute_block_boundaries(8, 2), [4])
        self.assertEqual(gs.compute_block_boundaries(9, 3), [3, 6])

    def test_compute_block_boundaries_single_block(self):
        self.assertEqual(gs.compute_block_boundaries(8, 1), [])

    def test_block_of_rank_matches_boundaries(self):
        lookup = gs.block_of_rank(9, 3)
        self.assertEqual(lookup, [0, 0, 0, 1, 1, 1, 2, 2, 2])

    def test_block_last_ranks(self):
        boundaries = gs.compute_block_boundaries(9, 3)
        self.assertEqual(gs.block_last_ranks(9, boundaries), {2, 5, 8})

    def test_block_last_ranks_single_block(self):
        self.assertEqual(gs.block_last_ranks(5, []), {4})


class PrefNormalizeTest(unittest.TestCase):
    def test_half_text_fallback(self):
        self.assertEqual(gs.normalize_pref(None, "前半がいい"), {"type": "first"})
        self.assertEqual(gs.normalize_pref(None, "後半で"), {"type": "second"})
        self.assertIsNone(gs.normalize_pref(None, "特になし"))

    def test_structured_override_simple_types(self):
        for t in ("first", "second", "early", "late", "block_last", "show_last"):
            self.assertEqual(gs.normalize_pref({"type": t}, None), {"type": t})

    def test_before_after_require_time(self):
        self.assertEqual(
            gs.normalize_pref({"type": "before", "time": "15:00"}, None),
            {"type": "before", "time": "15:00"})
        self.assertIsNone(gs.normalize_pref({"type": "before"}, None))

    def test_block_requires_block_number(self):
        self.assertEqual(gs.normalize_pref({"type": "block", "block": "2"}, None),
                          {"type": "block", "block": 2})
        self.assertIsNone(gs.normalize_pref({"type": "block"}, None))

    def test_unknown_type_falls_back_to_raw_text(self):
        self.assertIsNone(gs.normalize_pref({"type": "nonsense"}, None))


class ConflictBuildingTest(unittest.TestCase):
    def test_build_conflicts_symmetric(self):
        teams = [
            {"name": "A", "shared_teams": ["B"]},
            {"name": "B", "shared_teams": []},
            {"name": "C", "shared_teams": []},
        ]
        self.assertEqual(gs.build_conflicts(teams), {frozenset(["A", "B"])})

    def test_build_conflicts_ignores_unknown_refs_silently(self):
        # 現状の build_conflicts 自体は無視するだけ（警告は main() 側の
        # validate_shared_team_refs が担当する）。
        teams = [{"name": "A", "shared_teams": ["DOES_NOT_EXIST"]}]
        self.assertEqual(gs.build_conflicts(teams), set())

    def test_build_similarity_conflicts(self):
        teams = [
            {"name": "A", "song": "X"},
            {"name": "B", "song": "X"},
            {"name": "C", "song": "Y"},
        ]
        self.assertEqual(gs.build_similarity_conflicts(teams, "song"),
                          {frozenset(["A", "B"])})


class InputValidationTest(unittest.TestCase):
    def test_validate_required_columns_all_present(self):
        import pandas as pd
        df = pd.DataFrame({"name": ["A"], "song": ["s"], "artist": ["ar"]})
        self.assertEqual(gs.validate_required_columns(df, {}), [])

    def test_validate_required_columns_reports_missing(self):
        import pandas as pd
        df = pd.DataFrame({"name": ["A"], "artist": ["ar"]})
        missing = gs.validate_required_columns(
            df, {"song": "曲名", "artist": "アーティスト名"})
        self.assertEqual(missing, [("song", "曲名")])

    def test_find_duplicate_team_names_exact(self):
        self.assertEqual(gs.find_duplicate_team_names(["A", "B", "A"]),
                          [["A", "A"]])

    def test_find_duplicate_team_names_width_and_case(self):
        groups = gs.find_duplicate_team_names(["TEAM A", "team a "])
        self.assertEqual(groups, [["TEAM A", "team a "]])

    def test_find_duplicate_team_names_none_when_distinct(self):
        self.assertEqual(gs.find_duplicate_team_names(["A", "B", "C"]), [])

    def test_find_similar_team_name_pairs_detects_near_match(self):
        pairs = gs.find_similar_team_name_pairs(["TEAM ALPHA", "TEAM ALPHA2", "TEAM ZETA"])
        self.assertEqual(len(pairs), 1)
        self.assertEqual({pairs[0][0], pairs[0][1]}, {"TEAM ALPHA", "TEAM ALPHA2"})

    def test_find_similar_team_name_pairs_excludes_exact_normalized_match(self):
        # 完全一致(表記違い含む)は find_duplicate_team_names の役割なのでここには出ない。
        pairs = gs.find_similar_team_name_pairs(["TEAM A", "team a "])
        self.assertEqual(pairs, [])

    def test_validate_shared_team_refs_ok(self):
        teams = [{"name": "A", "shared_teams": ["B"]}, {"name": "B", "shared_teams": []}]
        self.assertEqual(gs.validate_shared_team_refs(teams), [])

    def test_validate_shared_team_refs_suggests_close_match(self):
        teams = [{"name": "A", "shared_teams": ["TEAM C"]}, {"name": "TEAM_C", "shared_teams": []}]
        result = gs.validate_shared_team_refs(teams)
        self.assertEqual(len(result), 1)
        self.assertEqual(result[0][0], "A")
        self.assertEqual(result[0][1], "TEAM C")
        self.assertEqual(result[0][2], "TEAM_C")

    def test_validate_shared_team_refs_no_suggestion_when_nothing_close(self):
        teams = [{"name": "A", "shared_teams": ["ZZZZZ"]}, {"name": "B", "shared_teams": []}]
        result = gs.validate_shared_team_refs(teams)
        self.assertEqual(result, [("A", "ZZZZZ", None)])

    def test_validate_shared_team_refs_suggestion_ignores_case_and_width(self):
        teams = [{"name": "Z", "shared_teams": ["team_a", "ＴＥＡＭ_Ａ"]}, {"name": "TEAM_A", "shared_teams": []}]
        self.assertEqual([r[2] for r in gs.validate_shared_team_refs(teams)], ["TEAM_A", "TEAM_A"])

    def test_parse_shared_keeps_known_name_containing_comma(self):
        self.assertEqual(gs.parse_shared("A, X,Y, B", {"A", "X,Y", "B"}), ["A", "X,Y", "B"])
        self.assertEqual(gs.parse_shared("A, B"), ["A", "B"])
        self.assertEqual(gs.parse_shared(float("nan")), [])


class ScheduleCalcTest(unittest.TestCase):
    def test_next_team_start_adds_duration_and_interval(self):
        start = datetime(2026, 1, 1, 10, 0, 0)
        nxt = gs.next_team_start(start, 90)
        self.assertEqual(nxt, datetime(2026, 1, 1, 10, 2, 0))  # 90s + 30s interval

    def test_calc_schedule_single_block_no_break(self):
        blocks = [["A", "B"]]
        durations = {"A": 60, "B": 60}
        schedule = gs.calc_schedule(blocks, durations, "10:00")
        teams = [e for e in schedule if e["type"] == "team"]
        self.assertEqual(teams[0]["start"], datetime(1900, 1, 1, 10, 0, 0))
        self.assertEqual(teams[1]["start"], datetime(1900, 1, 1, 10, 1, 30))

    def test_calc_schedule_break_within_bounds(self):
        blocks = [["A"], ["B"]]
        durations = {"A": 60, "B": 60}
        schedule = gs.calc_schedule(blocks, durations, "10:00")
        breaks = [e for e in schedule if e["type"] == "break"]
        self.assertEqual(len(breaks), 1)
        self.assertGreaterEqual(breaks[0]["duration_sec"], gs.MIN_BREAK_MINUTES * 60)
        self.assertLess(breaks[0]["duration_sec"], gs.MIN_BREAK_MINUTES * 60 + 300)


class ViolationCheckTest(unittest.TestCase):
    def test_check_violations_detects_short_gap(self):
        ordered = ["A", "B"]
        durations = {"A": 60, "B": 60}
        conflicts = {frozenset(["A", "B"])}
        violations = gs.check_violations(ordered, durations, conflicts)
        self.assertEqual(len(violations), 1)

    def test_check_violations_none_when_gap_sufficient(self):
        ordered = ["A", "B"]
        durations = {"A": 3600, "B": 60}
        conflicts = {frozenset(["A", "B"])}
        self.assertEqual(gs.check_violations(ordered, durations, conflicts), [])

    def test_shared_notes_always_empty_since_ideal_equals_min(self):
        # IDEAL_SHARED_GAP_SEC == MIN_SHARED_GAP_SEC(40分) なので
        # 「最低は満たすが目安未達」の中間状態は存在しない。
        self.assertEqual(gs.IDEAL_SHARED_GAP_SEC, gs.MIN_SHARED_GAP_SEC)
        ordered = ["A", "B"]
        durations = {"A": 3000, "B": 60}  # 掛け持ち間隔は40分超
        conflicts = {frozenset(["A", "B"])}
        self.assertEqual(gs.check_shared_notes(ordered, durations, conflicts), [])


class RemarkTest(unittest.TestCase):
    """備考には守れなかった制約と要確認事項だけを載せる。"""

    def _checks(self, prefs, durations=None):
        ordered = ["A", "B", "C", "D"]
        durations = durations or dict.fromkeys(ordered, 180)
        schedule = gs.calc_schedule(gs.assign_blocks(ordered, 2), durations, "14:30")
        return ordered, gs.build_pref_checks(ordered, prefs, {n: "原文" for n in prefs}, schedule, 2)

    def test_satisfied_pref_is_not_written(self):
        ordered, checks = self._checks({
            "A": {"type": "first"}, "B": {"type": "between", "from": "14:30", "to": "15:00"},
            "D": {"type": "show_last"}})
        self.assertTrue(all(c["ok"] for c in checks))
        self.assertFalse(any(gs.build_remarks(ordered, [], [], [], [], checks).values()))

    def test_unmet_between_reports_both_directions(self):
        ordered, checks = self._checks({
            "A": {"type": "between", "from": "15:00", "to": "16:00"},
            "D": {"type": "between", "from": "14:00", "to": "14:30"}})
        remarks = gs.build_remarks(ordered, [], [], [], [], checks)
        self.assertEqual(remarks["A"][0][0],
                         "希望時間帯「原文」を満たせていません（実際 14:30-14:33、希望より約30分早い）")
        self.assertIn("遅い", remarks["D"][0][0])

    def test_unresolved_pref_detection(self):
        for raw in (None, float("nan"), "", "なし", "特になし", "特に希望はありません。", "いつでもOKです"):
            self.assertFalse(gs.is_unresolved_pref(None, raw), raw)
        self.assertTrue(gs.is_unresolved_pref(None, "REWINDより先がいい"))
        self.assertTrue(gs.is_unresolved_pref({"type": "before", "time": "15時"}, "15時まで"))
        self.assertFalse(gs.is_unresolved_pref({"type": "none"}, "REWINDより先がいい"))
        self.assertFalse(gs.is_unresolved_pref(None, "前半希望"))

    @unittest.skipUnless(gs.HAS_ORTOOLS, "ortools が必要")
    def test_cpsat_respects_between(self):
        teams = [{"name": x, "preferred_time": None} for x in "ABCDEF"]
        order = gs._cpsat_solve(
            teams, dict.fromkeys("ABCDEF", 270), set(), 1, 0, set(), set(),
            {"A": {"type": "between", "from": "14:39", "to": "14:41"}},
            datetime(1900, 1, 1, 14, 30), time_limit_sec=5, hard_pref=True)
        self.assertEqual(order[2], "A")  # 5分間隔なので 14:40 開始の3番目のみ可


@unittest.skipUnless(gs.HAS_ORTOOLS, "ortools が必要")
class CpsatSharedGapTest(unittest.TestCase):
    def test_hard_gap_is_measured_from_end_to_start(self):
        # A,Bの間に4組: 開始同士の差は2450秒(40分超)だが、実際の空きは1990秒しかない
        names = list("ABCDEF")
        durations = dict.fromkeys(names, 460)
        teams = [{"name": x, "preferred_time": None} for x in names]
        pair = {frozenset("AB")}
        common = (teams, durations, pair, 1, 0, set(), set(), {}, datetime(1900, 1, 1, 10, 0), 5, 4)
        order, _ = gs._cpsat_build_and_solve(*common, True, False, False, False)
        self.assertIsNone(order)
        durations = dict.fromkeys(names, 600)  # 両端に置けば 4*600+5*30=2550秒空く
        order, _ = gs._cpsat_build_and_solve(teams, durations, *common[2:], True, False, False, False)
        self.assertEqual({order[0], order[-1]}, {"A", "B"})


class CliIntegrationTest(unittest.TestCase):
    """実際にスクリプトをサブプロセスで実行し、CLI全体の挙動を検証する。"""

    def setUp(self):
        import pandas as pd
        self.tmp_dir = Path(__file__).resolve().parent / "_tmp_cli"
        self.tmp_dir.mkdir(exist_ok=True)
        self.input_path = self.tmp_dir / "input.xlsx"
        pd.DataFrame({
            "受付番号": ["01", "02", "03"],
            "チーム名": ["A", "B", "C"],
            "曲名": ["s1", "s2", "s3"],
            "アーティスト名": ["ar1", "ar2", "ar3"],
        }).to_excel(self.input_path, index=False)

    def tearDown(self):
        import shutil
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def _run(self, extra_args):
        output_path = self.tmp_dir / "output.xlsx"
        cmd = [sys.executable, "-I", str(SCRIPT_PATH),
               "--input", str(self.input_path), "--start-time", "10:00",
               "--output", str(output_path)] + extra_args
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        return result, output_path

    def test_missing_durations_without_override_fails(self):
        result, output_path = self._run([])
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("ERROR", result.stdout + result.stderr)
        self.assertFalse(output_path.exists())

    def test_missing_durations_with_allow_flag_succeeds(self):
        result, output_path = self._run(["--allow-missing-durations"])
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertTrue(output_path.exists())

    def test_happy_path_with_overrides_succeeds(self):
        overrides = json.dumps({"A": 90, "B": 90, "C": 90})
        result, output_path = self._run(["--duration-overrides", overrides])
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertTrue(output_path.exists())
        self.assertIn("SETLIST COMPLETE", result.stdout)

    HEADERS = ["受付番号", "出演順", "ブロック内番号", "出演開始時間", "チーム名", "曲名",
               "アーティスト名", "出演時間", "入りはけ時間"]

    def _write_input(self, **extra):
        import pandas as pd
        data = {"受付番号": ["01", "02", "03"], "チーム名": ["A", "B", "C"],
                "曲名": ["s1", "s2", "s3"], "アーティスト名": ["ar1", "ar2", "ar3"]}
        data.update(extra)
        pd.DataFrame(data).to_excel(self.input_path, index=False)

    def test_output_format_and_remarks(self):
        from openpyxl import load_workbook
        self._write_input(掛け持ちチーム=["B", "", ""], 希望時間帯=["前半", "特になし", "Aの近く"])
        order = self.tmp_dir / "order.json"
        order.write_text(json.dumps(["A", "B", "C"]), encoding="utf-8")
        args = ["--duration-overrides", json.dumps({"A": 90, "B": 90, "C": 90}), "--n-blocks", "1",
                "--fixed-order-file", str(order), "--notes", json.dumps({"C": ["曲未確定"]})]
        result, out = self._run(args)
        self.assertEqual(result.returncode, 0, result.stderr)
        wb = load_workbook(out)
        self.assertEqual(wb.sheetnames, ["セットリスト", "掛け持ちチェック"])
        ws = wb["セットリスト"]
        self.assertEqual([c.value for c in ws[1]], self.HEADERS + ["掛け持ちチーム1", "備考"])
        self.assertEqual([c.value for c in ws[2]][:5], ["01", 1, "1-1", "10:00:00", "A"])
        self.assertEqual(ws["K2"].value, "掛け持ち間隔不足: Bと0:00:30（基準40分）")
        self.assertEqual(ws["A2"].fill.fgColor.rgb, "00FFF2CC")
        self.assertEqual(ws["K4"].value, "曲未確定 / 希望時間帯「Aの近く」は自動判定できていないため要確認")
        self.assertIsNone(ws["A4"].fill.fill_type)
        self.assertEqual(ws.column_dimensions["K"].width, 55)

    def test_reordered_excel_is_recalculated(self):
        from openpyxl import load_workbook
        base = ["--duration-overrides", json.dumps({"A": 90, "B": 60, "C": 90}), "--n-blocks", "2"]
        result, out = self._run(base)
        self.assertEqual(result.returncode, 0, result.stderr)
        wb = load_workbook(out); ws = wb["セットリスト"]
        rows = [r for r in range(2, ws.max_row + 1) if ws.cell(r, 5).value != "チーム名"]
        for r, name in zip(rows, ["C", "B", "A"]):
            ws.cell(r, 5).value = name
        edited = self.tmp_dir / "edited.xlsx"; wb.save(edited)
        result, out = self._run(base + ["--fixed-order-file", str(edited)])
        self.assertEqual(result.returncode, 0, result.stderr)
        ws = load_workbook(out)["セットリスト"]
        self.assertEqual([ws.cell(r, 5).value for r in rows], ["C", "B", "A"])
        self.assertEqual(ws.cell(rows[1], 4).value, "10:02:00")

    def test_unknown_team_in_notes_fails(self):
        result, out = self._run(["--duration-overrides", json.dumps({"A": 90, "B": 90, "C": 90}),
                                 "--notes", json.dumps({"Z": ["x"]})])
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("--notes", result.stderr)
        self.assertFalse(out.exists())

    def test_duplicate_team_name_fails(self):
        import pandas as pd
        pd.DataFrame({
            "受付番号": ["01", "02"],
            "チーム名": ["A", "A"],
            "曲名": ["s1", "s2"],
            "アーティスト名": ["ar1", "ar2"],
        }).to_excel(self.input_path, index=False)
        overrides = json.dumps({"A": 90})
        result, output_path = self._run(["--duration-overrides", overrides])
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("重複", result.stdout + result.stderr)
        self.assertFalse(output_path.exists())

    def test_missing_required_column_fails(self):
        import pandas as pd
        pd.DataFrame({
            "受付番号": ["01"],
            "チーム名": ["A"],
            "アーティスト名": ["ar1"],
        }).to_excel(self.input_path, index=False)
        result, output_path = self._run([])
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("必須列", result.stdout + result.stderr)
        self.assertFalse(output_path.exists())

    def test_unresolved_shared_team_ref_fails(self):
        import pandas as pd
        pd.DataFrame({
            "受付番号": ["01", "02"],
            "チーム名": ["A", "B"],
            "曲名": ["s1", "s2"],
            "アーティスト名": ["ar1", "ar2"],
            "掛け持ちチーム": ["TEAM_TYPO", ""],
        }).to_excel(self.input_path, index=False)
        overrides = json.dumps({"A": 90, "B": 90})
        result, output_path = self._run(["--duration-overrides", overrides])
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("掛け持ちチーム", result.stdout + result.stderr)
        self.assertFalse(output_path.exists())


if __name__ == "__main__":
    unittest.main()
