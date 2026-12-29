#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""create-setlist が出力した結果データ(JSON)を、固定フォーマットのExcelに書き出す。

出演順・時刻・制約の判定は行わない（すべて結果データの値をそのまま載せる）。
開始時間だけは、手動で行を入れ替えても追従するよう同じ規則の数式で書き込む。
判定を両方のスキルに持たせると、基準がずれて食い違う恐れがあるため。
"""
import argparse, json, os, re, sys, unicodedata, zipfile
from datetime import timedelta
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SUPPORTED_VERSION = 2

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
START_COL       = BASE_HEADERS.index("出演開始時間") + 1
DURATION_COLS   = [BASE_HEADERS.index(h) + 1 for h in ("出演時間", "入りはけ時間")]
REMARK_WIDTH    = 55
REMARK_SEP      = " / "

def bdr():
    return Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def _display_width(s):
    """Excelの列幅相当の表示幅。全角文字は半角文字の2倍として概算する。"""
    return sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in s)

def _auto_col_widths(headers, rows, padding=2):
    """各列の幅を、見出しとその列に入る最長の文字列の表示幅に合わせて算出する。"""
    widths = []
    for i, h in enumerate(headers):
        longest = max([_display_width(h)] +
                      [_display_width(str(row[i])) for row in rows if row[i] is not None])
        widths.append(longest + padding)
    return widths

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

# 開始時間の数式。全行が同一の内容で、常に「今いる行の1つ上」を INDIRECT で参照する。
# =D2+H2+I2 のような直接参照だと、行を切り取って移動したときに参照先も一緒に動いて
# 時刻が崩れるため使わない。出演時間・入りはけ時間は "3:12" という文字列のまま扱う
# （時刻型にすると、手入力した 3:12 が3時間12分と解釈されるため）。
SETTINGS_SHEET = "設定"

def _end_of(offset):
    """offset 行上のチームの「開始+出演時間+入りはけ時間」を表す数式の断片。"""
    return ('INDIRECT("D"&ROW()-{0})+TIMEVALUE("0:"&INDIRECT("H"&ROW()-{0}))'
            '+TIMEVALUE("0:"&INDIRECT("I"&ROW()-{0}))').format(offset)

START_FORMULA = (
    '=IF(ROW()=2,{s}!$B$1,'
    'IF(INDIRECT("A"&ROW()-1)="受付番号",'
    # ブロックの先頭: 見出し行を飛ばして2行上から計算し、休憩後に5分単位へ切り上げる。
    # 秒の整数に丸めてから切り上げないと、小数誤差で5分余計に進むことがある
    'CEILING(ROUND(({e2})*86400,0)+{s}!$B$2*60,{s}!$B$3*60)/86400,'
    '{e1}))').format(s=SETTINGS_SHEET, e1=_end_of(1), e2=_end_of(2))

def day_fraction(hms):
    h, m, s = map(int, hms.split(":"))
    return (h * 3600 + m * 60 + s) / 86400

def write_settings(ws, timing):
    rows = [("イベント開始時間", day_fraction(timing["event_start"]), "変えると全チームの開始時間が変わる"),
            ("ブロック間の最低休憩（分）", timing["break_min"], ""),
            ("ブロック開始の切り上げ単位（分）", timing["round_min"], "")]
    for r, values in enumerate(rows, 1):
        for col, v in enumerate(values, 1):
            c = ws.cell(r, col, v or None)
            c.font = Font(name="Arial", size=10); c.border = bdr()
            c.alignment = Alignment(horizontal="center" if col == 2 else "left", vertical="center")
    ws["B1"].number_format = "hh:mm:ss"
    for col, w in zip("ABC", (32, 14, 38)):
        ws.column_dimensions[col].width = w

def embed_cached_values(path, cached_by_sheet_index):
    """数式セルに計算結果を書き込む。openpyxl は計算結果を保存しないため、これが無いと
    スマホやプレビュー等、再計算しないアプリで開始時間が空欄になる。
    cached_by_sheet_index: {シートの作成順(1始まり): {セル番地: 値}}"""
    tmp = str(path) + ".tmp"
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            body = src.read(item.filename)
            m = re.match(r"xl/worksheets/sheet(\d+)\.xml$", item.filename)
            values = cached_by_sheet_index.get(int(m.group(1))) if m else None
            if values:
                text, n = re.subn(
                    r'(<c r="(D\d+)"[^>]*><f>[^<]*</f>)<v\s*(?:/>|></v>)',
                    lambda mm: "{}<v>{!r}</v>".format(mm.group(1), values[mm.group(2)]),
                    body.decode("utf-8"))
                if n != len(values):
                    raise RuntimeError("開始時間の計算結果を埋め込めませんでした（{}/{}件）".format(n, len(values)))
                body = text.encode("utf-8")
            dst.writestr(item, body)
    os.replace(tmp, path)

def _write_team_sheet(ws, teams, headers, col_widths, extra_cells, has_remark_col, start_as_formula=True):
    """チーム行を書き込む共通処理（セットリスト・共有用シートの両方で使う）。
    extra_cells(t) は基本9列に続けて出す追加セル（掛け持ち欄・備考欄等）のリストを返す。
    start_as_formula=False の場合、出演開始時間は数式にせず、計算済みの時刻の文字列
    （appendで書き込んだ値）をそのまま残す。開始時間セルの {番地: 計算結果}
    （数式にしなかった場合は空）を返す。"""
    cached = {}

    # Row 1: メインヘッダー
    apply_hdr(ws, 1, HDR_FILL, HDR_FONT, headers)

    current_block = 1
    for t in teams:
        # Block 2 以降の先頭にブロックヘッダー行を挿入（休憩行は出力しない）
        if t["block"] != current_block:
            current_block = t["block"]
            apply_hdr(ws, ws.max_row + 1, BLKHDR_FILL,
                      Font(color="FFFFFF", bold=True, name="Arial"), headers)
        ws.append([t["entry_id"], t["order"], "{}-{}".format(t["block"], t["block_order"]), t["start"],
                   t["name"], t["song"], t["artist"],
                   fmt_dur(t["duration_sec"]), fmt_dur(t["interval_sec"])]
                  + extra_cells(t))
        ri = ws.max_row
        neutralize_formula_cells(ws, ri, len(headers))
        if start_as_formula:
            start = ws.cell(ri, START_COL, START_FORMULA)
            start.number_format = "hh:mm:ss"
            cached[start.coordinate] = day_fraction(t["start"])
        for col in DURATION_COLS:   # 手入力した 3:12 も文字列のまま保つ
            ws.cell(ri, col).number_format = "@"
        # 制約違反(warn)があるチームだけ黄色で強調し、それ以外は1行おきの薄い灰色
        if any(r["severity"] == "warn" for r in t["remarks"]): fill = WARN_FILL
        else: fill = ALT_FILL if t["order"] % 2 == 0 else None
        left_cols = {TEAM_COL, len(headers)} if has_remark_col else {TEAM_COL}
        for col in range(1, len(headers) + 1):
            c = ws.cell(ri, col)
            if fill: c.fill = fill
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(horizontal="left" if col in left_cols else "center",
                                    vertical="center",
                                    wrap_text=True if (has_remark_col and col == len(headers)) else None)
            c.border = bdr()

    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 18
    return cached

def write_setlist(ws, teams):
    """セットリストを書き込み、開始時間セルの {番地: 計算結果} を返す。"""
    max_shared = max((len(t["shared_teams"]) for t in teams), default=0)
    if max_shared == 0:
        shared_headers = ["掛け持ちチーム"]
    else:
        shared_headers = ["掛け持ちチーム{}".format(i+1) for i in range(max_shared)]
    headers    = BASE_HEADERS + shared_headers + ["備考"]
    col_widths = BASE_COL_WIDTHS + [18] * len(shared_headers) + [REMARK_WIDTH]

    def extra_cells(t):
        # 列数に合わせてパディング
        shared_cells = t["shared_teams"] + [None] * (len(shared_headers) - len(t["shared_teams"]))
        return shared_cells + [REMARK_SEP.join(r["text"] for r in t["remarks"]) or None]

    return _write_team_sheet(ws, teams, headers, col_widths, extra_cells, has_remark_col=True)

def write_shared(ws, teams):
    """出演者への共有用シートを書き込む。掛け持ちチーム欄・備考欄は運営内部の確認用
    のため含めない（それ以外はセットリストシートと同じ）。
    - 出演開始時間は数式ではなく、計算済みの時刻をそのまま文字列として書き込む
      （行を入れ替えても追従しないが、共有用は出演者に渡した後に編集しない前提のため）
    - 列幅はセットリストシートの固定幅ではなく、列ごとに見出しとデータの
      最長の文字列の表示幅に合わせて自動算出する
    """
    rows = [[t["entry_id"], t["order"], "{}-{}".format(t["block"], t["block_order"]), t["start"],
             t["name"], t["song"], t["artist"], fmt_dur(t["duration_sec"]), fmt_dur(t["interval_sec"])]
            for t in teams]
    col_widths = _auto_col_widths(BASE_HEADERS, rows)
    _write_team_sheet(ws, teams, BASE_HEADERS, col_widths, lambda t: [], has_remark_col=False,
                       start_as_formula=False)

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
    cached = write_setlist(ws, teams)
    write_check(wb.create_sheet("掛け持ちチェック"), data["shared_checks"])
    write_shared(wb.create_sheet("共有用"), teams)
    if args.detail_sheets and data["similarity_checks"]:
        write_similarity_check(wb.create_sheet("曲・アーティスト重複チェック"), data["similarity_checks"])
    if args.detail_sheets and data["pref_checks"]:
        write_pref_check(wb.create_sheet("希望時間帯チェック"), data["pref_checks"])
    write_settings(wb.create_sheet(SETTINGS_SHEET), data["timing"])
    Path(args.output).parent.mkdir(parents=True, exist_ok=True)
    wb.save(args.output)
    embed_cached_values(args.output, {1: cached})

    print("EXCEL COMPLETE: {}".format(args.output))
    if any(t["remarks"] for t in teams):
        print("[備考一覧]")
        for t in teams:
            for r in t["remarks"]:
                print("  [{}] {}: {}".format(r["severity"], t["name"], r["text"]))

if __name__ == "__main__":
    main()
