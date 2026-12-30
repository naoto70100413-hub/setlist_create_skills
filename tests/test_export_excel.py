#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""export-setlist-excel のテスト。create-setlist との受け渡しも通しで確認する。"""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

REPO_ROOT = Path(__file__).resolve().parent.parent
CREATE = REPO_ROOT / "skills" / "create-setlist" / "scripts" / "generate_setlist.py"
EXPORT = REPO_ROOT / "skills" / "export-setlist-excel" / "scripts" / "export_excel.py"
DURATIONS = json.dumps({"=F!DL": 90, "B": 60, "C": 90})


def run(script, *args):
    return subprocess.run([sys.executable, "-I", str(script), *map(str, args)],
                          capture_output=True, text=True, timeout=60)


class ExportTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        self.input = self.dir / "input.csv"
        pd.DataFrame({
            "受付番号": ["01", "02", "03"], "チーム名": ["=F!DL", "B", "C"],
            "曲名": ["s1", "s2", "s3"], "アーティスト名": ["ar1", "ar2", "ar3"],
            "掛け持ちチーム": ["B", "", ""], "希望時間帯": ["前半", "特になし", "Bの近く"],
        }).to_csv(self.input, index=False)
        self.order = self.dir / "order.json"
        self.order.write_text(json.dumps(["=F!DL", "B", "C"]), encoding="utf-8")
        self.result = self.create(self.order)

    def create(self, order):
        out = self.dir / "result.json"
        r = run(CREATE, "--input", self.input, "--start-time", "10:00", "--n-blocks", "2",
                "--duration-overrides", DURATIONS, "--fixed-order-file", order, "--output", out)
        self.assertEqual(r.returncode, 0, r.stderr)
        return out

    def export(self, *args):
        out = self.dir / "out.xlsx"
        r = run(EXPORT, "--input", self.result, "--output", out, *args)
        self.assertEqual(r.returncode, 0, r.stderr)
        return load_workbook(out)

    def test_fixed_format(self):
        wb = self.export("--notes", json.dumps({"C": ["曲未確定"]}))
        self.assertEqual(wb.sheetnames,
                         ["セットリスト", "掛け持ちチェック", "共有用", "希望時間帯チェック", "設定"])
        ws = wb["セットリスト"]
        headers = ["受付番号", "出演順", "ブロック内番号", "出演開始時間", "チーム名", "曲名",
                   "アーティスト名", "出演時間", "入りはけ時間", "掛け持ちチーム1", "備考"]
        self.assertEqual([c.value for c in ws[1]], headers)
        self.assertEqual([c.value for c in ws[2]],
                         ["01", 1, "1-1", ws["D5"].value, "=F!DL", "s1", "ar1", "1:30", "0:30", "B",
                          "掛け持ち間隔不足: Bと0:00:30（基準40分）"])
        self.assertEqual([c.value for c in ws[4]], headers)  # 2ブロック目の見出し
        self.assertEqual(ws["C5"].value, "2-1")
        self.assertEqual(ws["K5"].value, "希望時間帯「Bの近く」は自動判定できていないため要確認 / 曲未確定")
        self.assertEqual(ws["A2"].fill.fgColor.rgb, "00FFF2CC")
        self.assertEqual(ws["A5"].fill.fill_type, None)
        self.assertEqual(ws.column_dimensions["K"].width, 55)
        self.assertEqual([c.value for c in wb["掛け持ちチェック"][2]],
                         ["=F!DL", "B", "0:00:30", "40分以上", "要確認"])
        # 数式は開始時間だけ（=F!DL のようなチーム名は文字列のまま）
        self.assertEqual({c.coordinate for w in wb for row in w.iter_rows() for c in row
                          if c.data_type == "f"}, {"D2", "D3", "D5"})
        self.assertEqual(len({ws[c].value for c in ("D2", "D3", "D5")}), 1)

    def test_cached_start_times_and_settings(self):
        self.export()
        wb = load_workbook(self.dir / "out.xlsx", data_only=True)
        starts = [wb["セットリスト"][c].value.strftime("%H:%M:%S") for c in ("D2", "D3", "D5")]
        self.assertEqual(starts, ["10:00:00", "10:02:00", "10:15:00"])
        self.assertEqual([c.value for c in wb["設定"]["B"]][1:], [10, 5])

    def test_shared_sheet(self):
        wb = self.export("--notes", json.dumps({"C": ["曲未確定"]}))
        ws = wb["共有用"]
        headers = ["受付番号", "出演順", "ブロック内番号", "出演開始時間", "チーム名", "曲名",
                   "アーティスト名", "出演時間", "入りはけ時間"]
        self.assertEqual([c.value for c in ws[1]], headers)
        self.assertEqual([c.value for c in ws[2]],
                         ["01", 1, "1-1", "10:00:00", "=F!DL", "s1", "ar1", "1:30", "0:30"])
        self.assertEqual([c.value for c in ws[4]], headers)  # 2ブロック目の見出し
        self.assertEqual(ws["C5"].value, "2-1")
        self.assertEqual(ws["D5"].value, "10:15:00")
        # 出演開始時間は数式ではなく文字列として直接書き込まれている
        self.assertEqual(ws["D2"].data_type, "s")
        self.assertEqual({c.coordinate for row in ws.iter_rows() for c in row
                          if c.data_type == "f"}, set())
        # 掛け持ち間隔不足の強調表示は残るが、掛け持ち先の名前・備考は載らない
        self.assertEqual(ws["A2"].fill.fgColor.rgb, "00FFF2CC")
        self.assertEqual(ws["A5"].fill.fill_type, None)

    def test_shared_sheet_column_widths_fit_longest_value(self):
        ws = self.export()["共有用"]
        # 幅 = 見出し・データのうち最長の文字列の表示幅（全角2・半角1）+ パディング2
        # 例: C列「ブロック内番号」は見出し7文字（全角）= 14、データ"1-1"等は3（半角）→ 14+2
        expected = {"A": 10, "B": 8, "C": 16, "D": 14, "E": 10, "F": 6, "G": 16, "H": 10, "I": 14}
        for col, width in expected.items():
            self.assertEqual(ws.column_dimensions[col].width, width, col)

    def test_resolved_clears_only_pending_pref(self):
        ws = self.export("--resolved", json.dumps(["C"]))["セットリスト"]
        self.assertIsNone(ws["K5"].value)
        r = run(EXPORT, "--input", self.result, "--output", self.dir / "x.xlsx",
                "--resolved", json.dumps(["=F!DL"]))
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("制約違反", r.stderr)

    def test_detail_sheets(self):
        # このテストのデータには曲・アーティストの重複が無いため、--detail-sheets を
        # 付けても増えない（希望時間帯チェックは --detail-sheets 無しでも常に出る）
        self.assertEqual(self.export("--detail-sheets").sheetnames, self.export().sheetnames)

    def test_pref_check_sheet(self):
        wb = self.export("--notes", json.dumps({"C": ["曲未確定"]}))
        ws = wb["希望時間帯チェック"]
        headers = ["チーム名", "希望時間帯（原文）", "解釈した制約", "実際の結果", "判定"]
        self.assertEqual([c.value for c in ws[1]], headers)
        # "=F!DL" は「前半」希望で、3チーム2ブロック中1部1番目に配置されるのでOK
        self.assertEqual([c.value for c in ws[2]],
                         ["=F!DL", "前半", "前半希望", "10:00-10:01、1部の1番目・全体1/3", "OK"])

    def test_pref_check_sheet_block_mismatch_shows_gap(self):
        songs = self.dir / "songs2.csv"
        pd.DataFrame({
            "受付番号": ["10", "11"], "チーム名": ["X", "Y"],
            "曲名": ["sx", "sy"], "アーティスト名": ["arx", "ary"],
            "掛け持ちチーム": ["", ""], "希望時間帯": ["2部がいい", "特になし"],
        }).to_csv(songs, index=False)
        order = self.dir / "order2.json"
        order.write_text(json.dumps(["X", "Y"]), encoding="utf-8")
        result = self.dir / "result2.json"
        r = run(CREATE, "--input", songs, "--start-time", "10:00", "--n-blocks", "2",
                "--duration-overrides", json.dumps({"X": 60, "Y": 60}),
                "--pref-overrides", json.dumps({"X": {"type": "block", "block": 2}}),
                "--fixed-order-file", order, "--output", result)
        self.assertEqual(r.returncode, 0, r.stderr)
        out = self.dir / "out2.xlsx"
        r = run(EXPORT, "--input", result, "--output", out)
        self.assertEqual(r.returncode, 0, r.stderr)
        row = [c.value for c in load_workbook(out)["希望時間帯チェック"][2]]
        self.assertEqual(row[0], "X")
        self.assertIn("希望2部より1部ズレ", row[3])
        self.assertEqual(row[4], "要確認")

    def test_reordered_excel_round_trip(self):
        wb = self.export()
        ws = wb["セットリスト"]
        for row, name in ((2, "C"), (3, "B"), (5, "=F!DL")):
            ws.cell(row, 5).value = name
            ws.cell(row, 5).data_type = "s"
        edited = self.dir / "edited.xlsx"
        wb.save(edited)
        self.result = self.create(edited)
        self.export()
        ws = load_workbook(self.dir / "out.xlsx", data_only=True)["セットリスト"]
        self.assertEqual([ws.cell(r, 5).value for r in (2, 3, 5)], ["C", "B", "=F!DL"])
        self.assertEqual(ws["D3"].value.strftime("%H:%M:%S"), "10:02:00")

    def test_bad_inputs_fail(self):
        for args, message in (
                (["--input", self.input], "結果データ"),
                (["--input", self.order], "結果データ"),
                (["--input", self.result, "--notes", json.dumps({"Z": ["x"]})], "--notes")):
            r = run(EXPORT, "--output", self.dir / "x.xlsx", *args)
            self.assertNotEqual(r.returncode, 0)
            self.assertIn(message, r.stderr)


if __name__ == "__main__":
    unittest.main()
