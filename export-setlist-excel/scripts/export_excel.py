#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""create-setlist が出力した結果データ(JSON)を、固定フォーマットのExcelに書き出す。

出演順・時刻・制約の判定は行わない（すべて結果データの値をそのまま載せる）。
判定を両方のスキルに持たせると、基準がずれて食い違う恐れがあるため。
"""
import argparse, json, sys
from datetime import timedelta
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SUPPORTED_VERSION = 1

def load_result(path):
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError):
        data = None
    if not isinstance(data, dict) or "teams" not in data:
        sys.exit("[ERROR] {} は create-setlist の結果データ(JSON)ではありません。"
                 "先に create-setlist で出演順を作成してください。".format(path))
    if data.get("version") != SUPPORTED_VERSION:
        sys.exit("[ERROR] 結果データの形式(version={})に対応していません。create-setlist と "
                 "export-setlist-excel の両方を最新版にしてください。".format(data.get("version")))
    return data

def check_known_teams(option, names, teams):
    """チーム名の誤記は、黙って無視されると気づけないため止める。"""
    unknown = sorted(set(names) - {t["name"] for t in teams})
    if unknown:
        sys.exit("[ERROR] {} に、結果データに存在しないチーム名があります: {}".format(
            option, ", ".join(unknown)))

def apply_notes(teams, notes, resolved):
    """確認済みの「自動判定できていない」備考を外し、注意事項を追記する。"""
    not_pending = [name for name in resolved
                   if not any(r["kind"] == "unresolved_pref"
                              for t in teams if t["name"] == name for r in t["remarks"])]
    if not_pending:
        sys.exit("[ERROR] --resolved に、要確認の希望が残っていないチームがあります: {}。"
                 "制約違反や希望の未達は消せません。".format(", ".join(not_pending)))
    for t in teams:
        if t["name"] in resolved:
            t["remarks"] = [r for r in t["remarks"] if r["kind"] != "unresolved_pref"]
        for text in notes.get(t["name"], []):
            t["remarks"].append({"text": text, "severity": "note", "kind": "manual"})

# ── Excel Output ─────────────────────────────────────────────────────────────

HDR_FILL    = PatternFill("solid", start_color="1F3864")
HDR_FONT    = Font(color="FFFFFF", bold=True, name="Arial")
BLKHDR_FILL = PatternFill("solid", start_color="2E5FA3")
WARN_FILL   = PatternFill("solid", start_color="FFF2CC")
ALT_FILL    = PatternFill("solid", start_color="F3F3F3")
THIN        = Side(style="thin", color="CCCCCC")

BASE_HEADERS    = ["受付番号","出演順","ブロック内番号","出演開始時間","チーム名","曲名","アーティスト名","出演時間","入りはけ時間"]
BASE_COL_WIDTHS = [10, 9, 13, 16, 18, 22, 18, 11, 13]
TEAM_COL        = BASE_HEADERS.index("チーム名") + 1
REMARK_WIDTH    = 55
REMARK_SEP      = " / "

def bdr():
    return Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def neutralize_formula_cells(ws, row_idx, num_cols):
    """アーティスト名等が =LOVE のように =+-@ で始まると、Excel/openpyxlが
    数式と誤解釈して値が消えることがある。該当セルは明示的に文字列型にする。"""
    for col in range(1, num_cols + 1):
        cell = ws.cell(row_idx, col)
        v = cell.value
        if isinstance(v, str) and v[:1] in ("=", "+", "-", "@"):
            cell.data_type = "s"

def fmt_dur(sec):
    m, s = divmod(int(sec), 60)
    return "{}:{:02d}".format(m, s)

def apply_hdr(ws, row_idx, fill, font, headers):
    for col, h in enumerate(headers, 1):
        c = ws.cell(row_idx, col)
        c.value = h; c.fill = fill; c.font = font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bdr()

def write_setlist(ws, teams):
    max_shared = max((len(t["shared_teams"]) for t in teams), default=0)
    if max_shared == 0:
        shared_headers = ["掛け持ちチーム"]
    else:
        shared_headers = ["掛け持ちチーム{}".format(i+1) for i in range(max_shared)]
    headers    = BASE_HEADERS + shared_headers + ["備考"]
    col_widths = BASE_COL_WIDTHS + [18] * len(shared_headers) + [REMARK_WIDTH]

    # Row 1: メインヘッダー
    apply_hdr(ws, 1, HDR_FILL, HDR_FONT, headers)

    current_block = 1
    for t in teams:
        # Block 2 以降の先頭にブロックヘッダー行を挿入（休憩行は出力しない）
        if t["block"] != current_block:
            current_block = t["block"]
            apply_hdr(ws, ws.max_row + 1, BLKHDR_FILL,
                      Font(color="FFFFFF", bold=True, name="Arial"), headers)
        # 列数に合わせてパディング
        shared_cells = t["shared_teams"] + [None] * (len(shared_headers) - len(t["shared_teams"]))
        ws.append([t["entry_id"], t["order"], "{}-{}".format(t["block"], t["block_order"]), t["start"],
                   t["name"], t["song"], t["artist"],
                   fmt_dur(t["duration_sec"]), fmt_dur(t["interval_sec"])]
                  + shared_cells
                  + [REMARK_SEP.join(r["text"] for r in t["remarks"]) or None])
        ri = ws.max_row
        neutralize_formula_cells(ws, ri, len(headers))
        # 制約違反(warn)があるチームだけ黄色で強調し、それ以外は1行おきの薄い灰色
        if any(r["severity"] == "warn" for r in t["remarks"]): fill = WARN_FILL
        else: fill = ALT_FILL if t["order"] % 2 == 0 else None
        for col in range(1, len(headers) + 1):
            c = ws.cell(ri, col)
            if fill: c.fill = fill
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(horizontal="left" if col in (TEAM_COL, len(headers)) else "center",
                                    vertical="center", wrap_text=True if col == len(headers) else None)
            c.border = bdr()

    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 18

def write_check(ws, checks):
    hdrs = ["チームA","チームB","実際の間隔","必要間隔","判定"]
    ws.append(hdrs)
    for col in range(1, len(hdrs)+1):
        c = ws.cell(1, col)
        c.fill = HDR_FILL; c.font = HDR_FONT
        c.alignment = Alignment(horizontal="center"); c.border = bdr()
    for chk in checks:
        ok = chk["ok"]
        ws.append([chk["team_a"], chk["team_b"], str(timedelta(seconds=chk["gap_sec"])),
                   "{}分以上".format(chk["required_sec"] // 60), "OK" if ok else "要確認"])
        ri = ws.max_row
        neutralize_formula_cells(ws, ri, len(hdrs))
        for col in range(1, len(hdrs)+1):
            c = ws.cell(ri, col)
            if not ok: c.fill = WARN_FILL
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(horizontal="center"); c.border = bdr()
    for i in range(1, len(hdrs)+1):
        ws.column_dimensions[get_column_letter(i)].width = 16

def write_similarity_check(ws, checks):
    hdrs = ["種別","チームA","チームB","間に挟まる組数","判定"]
    ws.append(hdrs)
    for col in range(1, len(hdrs)+1):
        c = ws.cell(1, col)
        c.fill = HDR_FILL; c.font = HDR_FONT
        c.alignment = Alignment(horizontal="center"); c.border = bdr()
    for chk in checks:
        ok = chk["ok"]
        ws.append([chk["kind"], chk["team_a"], chk["team_b"], chk["gap"], "OK" if ok else "要確認"])
        ri = ws.max_row
        neutralize_formula_cells(ws, ri, len(hdrs))
        for col in range(1, len(hdrs)+1):
            c = ws.cell(ri, col)
            if not ok: c.fill = WARN_FILL
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(horizontal="center"); c.border = bdr()
    for i in range(1, len(hdrs)+1):
        ws.column_dimensions[get_column_letter(i)].width = 18

def write_pref_check(ws, rows):
    hdrs = ["チーム名", "希望時間帯（原文）", "解釈した制約", "実際の結果", "判定"]
    ws.append(hdrs)
    for col in range(1, len(hdrs) + 1):
        c = ws.cell(1, col)
        c.fill = HDR_FILL; c.font = HDR_FONT
        c.alignment = Alignment(horizontal="center"); c.border = bdr()
    for row in rows:
        ok = row["ok"]
        judge = "OK" if ok else "要確認"
        values = [row["name"], row["raw"], row["label"], row["actual"], judge]
        ws.append(values)
        ri = ws.max_row
        neutralize_formula_cells(ws, ri, len(hdrs))
        for col in range(1, len(hdrs) + 1):
            c = ws.cell(ri, col)
            if not ok: c.fill = WARN_FILL
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(horizontal="left" if col in (1, 2, 3, 4) else "center", vertical="center")
            c.border = bdr()
    widths = [18, 30, 20, 36, 10]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--input", required=True, help="create-setlist の結果データ(JSON)")
    p.add_argument("--output", required=True, help="出力するExcelのパス(.xlsx)")
    p.add_argument("--notes", default="",
                   help='人が確認すべき注意事項を備考に追記する。例: \'{"TEAM_A":["曲が変更になる可能性あり"]}\'')
    p.add_argument("--resolved", default="",
                   help='希望を確認し終え、「自動判定できていないため要確認」を外すチーム。例: \'["TEAM_A"]\'')
    p.add_argument("--detail-sheets", action="store_true",
                   help="曲・アーティスト重複チェックと希望時間帯チェックのシートも出力する（検証用）。")
    args = p.parse_args()

    data = load_result(args.input)
    teams = data["teams"]
    notes = {k: [v] if isinstance(v, str) else list(v)
             for k, v in (json.loads(args.notes) if args.notes else {}).items()}
    resolved = set(json.loads(args.resolved)) if args.resolved else set()
    check_known_teams("--notes", notes, teams)
    check_known_teams("--resolved", resolved, teams)
    apply_notes(teams, notes, resolved)

    wb = Workbook()
    ws = wb.active; ws.title = "セットリスト"
    write_setlist(ws, teams)
    write_check(wb.create_sheet("掛け持ちチェック"), data["shared_checks"])
    if args.detail_sheets and data["similarity_checks"]:
        write_similarity_check(wb.create_sheet("曲・アーティスト重複チェック"), data["similarity_checks"])
    if args.detail_sheets and data["pref_checks"]:
        write_pref_check(wb.create_sheet("希望時間帯チェック"), data["pref_checks"])
    Path(args.output).parent.mkdir(parents=True, exist_ok=True)
    wb.save(args.output)

    print("EXCEL COMPLETE: {}".format(args.output))
    if any(t["remarks"] for t in teams):
        print("[備考一覧]")
        for t in teams:
            for r in t["remarks"]:
                print("  [{}] {}: {}".format(r["severity"], t["name"], r["text"]))

if __name__ == "__main__":
    main()
