#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""dance-setlist: ダンスイベントセットリスト生成スクリプト"""
import os, sys
os.environ.setdefault('PYTHONIOENCODING', 'utf-8')
import argparse, difflib, json, math, random, re, time, unicodedata
try:
    from ortools.sat.python import cp_model
    HAS_ORTOOLS = True
except ImportError:
    HAS_ORTOOLS = False
from datetime import datetime, timedelta
from pathlib import Path
import requests
import pandas as pd
from openpyxl import load_workbook

# ── Spotify API ──────────────────────────────────────────────────────────────

def load_spotify_credentials():
    p = Path.home() / ".claude" / "spotify_credentials.json"
    if not p.exists(): return None, None
    c = json.load(open(p))
    return c.get("client_id"), c.get("client_secret")

def get_spotify_token(client_id, client_secret):
    r = requests.post("https://accounts.spotify.com/api/token",
        data={"grant_type": "client_credentials"}, auth=(client_id, client_secret), timeout=10)
    r.raise_for_status()
    return r.json()["access_token"]

def search_track_duration(token, track_name, artist_name, retries=3):
    q = "track:{} artist:{}".format(track_name, artist_name)
    for _ in range(retries):
        try:
            r = requests.get("https://api.spotify.com/v1/search",
                headers={"Authorization": "Bearer {}".format(token)},
                params={"q": q, "type": "track", "limit": 1}, timeout=10)
            if r.status_code == 429: time.sleep(1); continue
            r.raise_for_status()
            items = r.json().get("tracks", {}).get("items", [])
            return items[0]["duration_ms"] // 1000 if items else None
        except Exception: time.sleep(1)
    return None

# ── 入力検証 ──────────────────────────────────────────────────────────────────
#
# スケジューリングは全チームの名前を文字列キーとして扱うため、列の欠落・
# 重複チーム名・表記揺れ・掛け持ちチーム欄の誤記は、警告なく結果が壊れる
# （制約が静かに無視される、他チームのデータで上書きされる等）。
# 最適化を始める前に必ず検証し、致命的な問題は実行を止めて知らせる。

REQUIRED_COLUMNS = {"name": "チーム名", "song": "曲名", "artist": "アーティスト名"}
NAME_SIMILARITY_THRESHOLD = 0.85   # これ以上似ていれば表記揺れの可能性として警告

def validate_required_columns(df, col_args):
    """リネーム後のDataFrameに必須列(name/song/artist)が揃っているか確認する。
    不足している場合は (内部キー, 元の列名指定) のタプルのリストを返す（空なら問題なし）。"""
    missing = []
    for key, default_label in REQUIRED_COLUMNS.items():
        if key not in df.columns:
            missing.append((key, col_args.get(key, default_label)))
    return missing

def normalize_name_for_compare(s):
    """全角/半角・大文字小文字・前後空白の違いを吸収した比較用文字列を返す。"""
    return unicodedata.normalize("NFKC", str(s)).strip().lower()

def find_duplicate_team_names(names):
    """正規化後に一致するチーム名（完全一致または表記違いの同一チーム）をグループ化して返す。
    1件も重複が無ければ空リスト。"""
    groups = {}
    for n in names:
        groups.setdefault(normalize_name_for_compare(n), []).append(n)
    return [g for g in groups.values() if len(g) > 1]

def find_similar_team_name_pairs(names, threshold=NAME_SIMILARITY_THRESHOLD):
    """正規化しても完全一致はしないが、表記揺れの可能性がある程度似ているチーム名の
    ペアを (チームA, チームB, 類似度) のリストで返す。"""
    norm = {n: normalize_name_for_compare(n) for n in names}
    uniq = list(dict.fromkeys(names))  # 出現順を保った重複なしリスト
    pairs = []
    for i in range(len(uniq)):
        for j in range(i + 1, len(uniq)):
            a, b = uniq[i], uniq[j]
            na, nb = norm[a], norm[b]
            if na == nb:
                continue  # 完全一致(表記違いの重複)は find_duplicate_team_names 側で扱う
            ratio = difflib.SequenceMatcher(None, na, nb).ratio()
            if ratio >= threshold:
                pairs.append((a, b, ratio))
    return pairs

def validate_shared_team_refs(teams):
    """掛け持ちチーム欄が実在するチーム名を指しているか確認する。
    一致しない参照を (チーム名, 入力された参照, 近い候補またはNone) のリストで返す。"""
    names = [t["name"] for t in teams]
    name_set = set(names)
    by_norm = {normalize_name_for_compare(n): n for n in names}  # 候補検索は大小・全半角を無視
    out = []
    for t in teams:
        for ref in t.get("shared_teams", []):
            if ref in name_set:
                continue
            close = difflib.get_close_matches(normalize_name_for_compare(ref), list(by_norm), n=1, cutoff=0.6)
            out.append((t["name"], ref, by_norm[close[0]] if close else None))
    return out

# ── Scheduling ───────────────────────────────────────────────────────────────

def parse_shared(val, known_names=()):
    """カンマ区切りの掛け持ちチーム欄を分割する。チーム名自体がカンマを含む場合に
    壊れないよう、known_names に一致する最長のまとまりを優先する。"""
    if not val or (isinstance(val, float) and math.isnan(val)): return []
    parts, out, i = str(val).split(","), [], 0
    while i < len(parts):
        for j in range(len(parts), i, -1):
            text = ",".join(parts[i:j]).strip()
            if j == i + 1 or text in known_names:
                if text: out.append(text)
                i = j
                break
    return out

def strip_trailing_notes(df):
    """format-setlist-input が出力するExcelは、データ行の後に空行1行を挟んで
    注記行（※必須 等）が続く。全列が空の最初の行以降（注記行含む）を切り捨てる。"""
    def is_blank(row):
        return all(pd.isna(v) or str(v).strip() == "" for v in row)
    for pos in range(len(df)):
        if is_blank(df.iloc[pos]):
            return df.iloc[:pos].reset_index(drop=True)
    return df.reset_index(drop=True)

def pref_half(val):
    if not val or (isinstance(val, float) and math.isnan(val)): return None
    return "first" if "前半" in str(val) else ("second" if "後半" in str(val) else None)

# 希望時間帯の種別:
#   first/second = 前半/後半（従来どおり）
#   early/late   = できるだけ早め/遅めがいい（連続的な希望）
#   before/after = 指定時刻(HH:MM)より前/後に出演したい（"time"キーが必須）
#   between      = 指定した時間帯に出演したい（"from"/"to"キー(HH:MM)が必須）
#   none         = 希望なし、または人が別途確認済み（自動判定も備考への記載もしない）
#   block        = ○部を厳密に指定（"block"キー=1始まりの部番号が必須）。
#                  非推奨: ブロック数(n_blocks)を変更すると指定がズレて悪化するため、
#                  可能な限り first/second/early/late 等ブロック数に依存しない
#                  表現に変換すること。
#   block_last   = トリ希望（入ったブロックの中で最後の出演順になりたい。
#                  どのブロックに入るかは問わない）
#   show_last    = 大トリ希望（セットリスト全体の最後の出演順になりたい）
PREF_TYPES = ("first", "second", "early", "late", "before", "after", "between", "block",
              "block_last", "show_last")

NO_PREF_PATTERN = re.compile(
    r"(特に)?(希望|指定)?(は)?(特に)?(なし|無し|ない|ありません)(です)?"
    r"|(いつでも|何時でも|どこでも)(ok|可|良い|いい|大丈夫)?(です)?|問わない|[-ー―]+", re.IGNORECASE)

def is_valid_time(val):
    try:
        datetime.strptime(str(val), "%H:%M")
        return True
    except ValueError:
        return False

def pref_time_limits(pref):
    """時刻系の希望を [("after"|"before", "HH:MM"), ...] に展開する。"""
    if pref["type"] == "between":
        return [("after", pref["from"]), ("before", pref["to"])]
    if pref["type"] in ("before", "after"):
        return [(pref["type"], pref["time"])]
    return []

def is_unresolved_pref(override, raw_val):
    """希望の記述があるのに制約として解釈できていないかを返す。黙って無視すると
    備考が空欄になり「希望どおり」と誤読されるため、要確認として備考に載せる。"""
    if isinstance(override, dict) and override.get("type") == "none":
        return False
    if normalize_pref(override, raw_val):
        return False
    if override:
        return True
    if raw_val is None or (isinstance(raw_val, float) and math.isnan(raw_val)):
        return False
    text = re.sub(r"[\s。.!！、]", "", unicodedata.normalize("NFKC", str(raw_val)))
    return bool(text) and not NO_PREF_PATTERN.fullmatch(text)

def normalize_pref(override, raw_val):
    """--pref-overrides で渡された構造化データを優先し、なければ従来通り
    希望時間帯列の生テキストから前半/後半を簡易判定する。"""
    if isinstance(override, dict) and override.get("type") == "none":
        return None
    if isinstance(override, dict) and override.get("type") in PREF_TYPES:
        t = override["type"]
        if t in ("before", "after"):
            if not is_valid_time(override.get("time")):
                return None
            return {"type": t, "time": override["time"]}
        if t == "between":
            if not (is_valid_time(override.get("from")) and is_valid_time(override.get("to"))):
                return None
            return {"type": t, "from": override["from"], "to": override["to"]}
        if t == "block":
            if not override.get("block"):
                return None
            try:
                return {"type": t, "block": int(override["block"])}
            except (TypeError, ValueError):
                return None
        return {"type": t}
    half = pref_half(raw_val)
    return {"type": half} if half else None

def pref_label(pref):
    """希望時間帯の解釈結果を人間可読なラベルにする（チェックシート用）。"""
    t = pref["type"]
    return {
        "first": "前半希望",
        "second": "後半希望",
        "early": "できるだけ早め希望",
        "late": "できるだけ遅め希望",
        "before": "{}までに出演希望".format(pref.get("time", "?")),
        "after": "{}以降に出演希望".format(pref.get("time", "?")),
        "between": "{}〜{}に出演希望".format(pref.get("from", "?"), pref.get("to", "?")),
        "block": "{}部指定希望".format(pref.get("block", "?")),
        "block_last": "トリ希望（ブロック内最後）",
        "show_last": "大トリ希望（全体最後）",
    }.get(t, t)

def build_conflicts(teams):
    names = {t["name"] for t in teams}
    pairs = set()
    for t in teams:
        for o in t["shared_teams"]:
            if o in names and o != t["name"]:
                pairs.add(frozenset([t["name"], o]))
    return pairs

def build_similarity_conflicts(teams, key):
    """曲名/アーティスト名が同じチーム同士のペアを列挙する。"""
    groups = {}
    for t in teams:
        val = str(t.get(key) or "").strip()
        if not val:
            continue
        groups.setdefault(val, []).append(t["name"])
    pairs = set()
    for names in groups.values():
        for i in range(len(names)):
            for j in range(i + 1, len(names)):
                pairs.add(frozenset([names[i], names[j]]))
    return pairs

def position_gap(order, a, b):
    """a と b の間に挟まるチーム数を返す。"""
    ia, ib = order.index(a), order.index(b)
    return abs(ib - ia) - 1

def block_of_rank(n, n_blocks):
    """assign_blocks と同じ分割ルールで、各rank(0-indexed)が何番目のブロック
    (0-indexed)に属するかを表すリスト(長さn)を返す。"""
    if n_blocks <= 0:
        return [0] * n
    base, extra = divmod(n, n_blocks)
    out = []
    for b in range(n_blocks):
        size = base + (1 if b < extra else 0)
        out.extend([b] * size)
    return out

def compute_block_boundaries(n, n_blocks):
    """assign_blocks と同じ分割ルールで、休憩が入る位置（0-indexed、
    その位置の直前で休憩が発生する）のリストを返す。"""
    if n_blocks <= 1 or n <= 0:
        return []
    base, extra = divmod(n, n_blocks)
    boundaries, idx = [], 0
    for i in range(n_blocks - 1):
        idx += base + (1 if i < extra else 0)
        if idx >= n:
            break
        boundaries.append(idx)
    return boundaries

def block_last_ranks(n, boundaries):
    """各ブロックの最後の順位(0-indexed)の集合を返す（block_lastタイプ希望の判定用）。
    boundaries は compute_block_boundaries の出力（休憩が入る直前の位置）。"""
    ranks = {b - 1 for b in boundaries if b > 0}
    ranks.add(n - 1)
    return ranks

TEAM_INTERVAL_SEC = 30   # チーム間の入りはけ時間

# 優先度順: 1. 掛け持ち間隔 > 2. 曲・アーティストの連続回避 > 3. 希望時間帯
# 掛け持ち間隔は基本・最低ともに40分（以前は基本1時間だったが、希望時間帯の
# 反映余地を増やすため目標を40分まで緩和した。IDEALとMINを同値にすることで
# 「40分を超えて間隔を広げても追加のスコアは付かない」状態になり、その分
# 希望時間帯(PREF_WEIGHT)の重みが出演順の決定に効きやすくなる）
IDEAL_SHARED_GAP_SEC = 2400   # 基本目標: 40分
MIN_SHARED_GAP_SEC   = 2400   # 最低ライン: 40分
SHARED_WEIGHT         = 200
MIN_SIMILARITY_GAP    = 2     # 曲・アーティストは最低2組空ける
SIMILARITY_WEIGHT     = 40
PREF_WEIGHT           = 5
PREF_DEADLINE_DECAY_SEC = 3600   # 指定時刻(before/after)を外れた場合、1時間ズレで実質0点まで減衰

def elapsed_gap(ordered, a, b, durations, boundaries=(), break_sec=0):
    ia, ib = ordered.index(a), ordered.index(b)
    if ia > ib: ia, ib = ib, ia
    gap = sum(durations.get(ordered[i], 0) + TEAM_INTERVAL_SEC for i in range(ia, ib))
    # a-b の間にブロックの休憩が挟まる場合、その分の時間も間隔に加算する
    # （休憩は最低10分は確保される前提で見積もる）
    crossed = sum(1 for p in boundaries if ia < p <= ib)
    return gap + crossed * break_sec

def estimate_start_dt(order, i, durations, boundaries, break_sec, start_dt):
    """出演順 order の position i にいるチームの、開始時刻の見積もりを返す。"""
    if start_dt is None:
        return None
    cum = sum(durations.get(order[j], 0) + TEAM_INTERVAL_SEC for j in range(i))
    cum += break_sec * sum(1 for p in boundaries if p <= i)
    return start_dt + timedelta(seconds=cum)

def time_miss_sec(pref, start):
    """時刻系の希望からのズレ(秒)。負=希望より早い、正=希望より遅い、0=希望どおり。
    判定は出演開始時刻で行う。"""
    for kind, hhmm in pref_time_limits(pref):
        limit = datetime.strptime(hhmm, "%H:%M").replace(
            year=start.year, month=start.month, day=start.day)
        diff = (start - limit).total_seconds()
        if (kind == "after" and diff < 0) or (kind == "before" and diff > 0):
            return diff
    return 0

def pref_contribution(pref, i, n, order, durations, boundaries, break_sec, start_dt):
    if not pref:
        return 0
    t = pref["type"]
    if t == "first":
        return PREF_WEIGHT if i < n / 2 else 0
    if t == "second":
        return PREF_WEIGHT if i >= n / 2 else 0
    if t == "early":
        # 出演順が早いほど高スコア（連続的な希望）
        return PREF_WEIGHT * (1 - i / max(n - 1, 1))
    if t == "late":
        return PREF_WEIGHT * (i / max(n - 1, 1))
    if t == "show_last":
        return PREF_WEIGHT if i == n - 1 else 0
    if t == "block_last":
        return PREF_WEIGHT if i in block_last_ranks(n, boundaries) else 0
    if t in ("before", "after", "between"):
        est = estimate_start_dt(order, i, durations, boundaries, break_sec, start_dt)
        if est is None:
            return 0
        # 満たしていれば満点（余裕があっても加点しない）。外れている場合は
        # 反比例で減衰させ、ズレがどれだけ大きくても常に「近い方が高スコア」を維持する
        # （PREF_DEADLINE_DECAY_SEC ズレると満点の半分になる）。
        miss = abs(time_miss_sec(pref, est))
        return PREF_WEIGHT / (1 + miss / PREF_DEADLINE_DECAY_SEC)
    return 0

def score_order(order, durations, conflicts, prefs, n, n_blocks=1, break_sec=0,
                 similarity_pairs=(), start_dt=None):
    s = 0
    boundaries = compute_block_boundaries(len(order), n_blocks)
    for pair in conflicts:
        a, b = list(pair)
        if a in order and b in order:
            g = elapsed_gap(order, a, b, durations, boundaries, break_sec)
            # 凹関数(√)でギャップを評価する。
            # 凹関数はジェンセンの不等式により、同じ合計ギャップでも
            # 均等分散のほうが常に高スコアになる。
            # 例: A-B=10分・B-C=60分 → スコア合計 281.7
            #     A-B=35分・B-C=35分 → スコア合計 305.6 ← 均等ケースが勝つ
            s += (min(g, IDEAL_SHARED_GAP_SEC) / IDEAL_SHARED_GAP_SEC) ** 0.5 * SHARED_WEIGHT
    for pairs in similarity_pairs:
        for pair in pairs:
            a, b = list(pair)
            if a in order and b in order:
                gap = position_gap(order, a, b)
                s += min(gap, MIN_SIMILARITY_GAP) / MIN_SIMILARITY_GAP * SIMILARITY_WEIGHT
    for i, name in enumerate(order):
        s += pref_contribution(prefs.get(name), i, n, order, durations, boundaries, break_sec, start_dt)
    return s

def greedy_schedule_heuristic(teams, durations, conflicts, n_blocks=1, break_sec=0,
                               song_pairs=frozenset(), artist_pairs=frozenset(),
                               pref_overrides=None, start_dt=None, randomize=False):
    """貪欲法（近似解）。ortools が使えない環境向けのフォールバック。"""
    names = [t["name"] for t in teams]
    if randomize:
        # --seed 指定時: 処理順の同点タイブレークをランダム化し、
        # 複数回試して比較できるようにする（貪欲法の局所最適回避用）
        random.shuffle(names)
    pref_overrides = pref_overrides or {}
    prefs = {t["name"]: normalize_pref(pref_overrides.get(t["name"]), t.get("preferred_time")) for t in teams}
    similarity_pairs = (song_pairs, artist_pairs)
    # 処理順は制約の優先度を反映: 掛け持ちを重く、曲・アーティスト重複を軽く重み付け
    cc = {n: 0 for n in names}
    for pair in conflicts:
        for n in pair: cc[n] += 3
    for pairs in similarity_pairs:
        for pair in pairs:
            for n in pair: cc[n] += 1
    remaining = sorted(names, key=lambda x: -cc[x])
    ordered = []
    for name in remaining:
        best_pos, best_score = 0, -float("inf")
        for pos in range(len(ordered) + 1):
            cand = ordered[:pos] + [name] + ordered[pos:]
            sc = score_order(cand, durations, conflicts, prefs, len(names), n_blocks, break_sec,
                              similarity_pairs, start_dt)
            if sc > best_score: best_score, best_pos = sc, pos
        ordered.insert(best_pos, name)
    return ordered

# ── CP-SAT (OR-Tools) による厳密探索 ───────────────────────────────────────────
#
# 貪欲法は「一度確定した配置に後戻りしない」ため局所最適に陥り得る。CP-SATは
# 組み合わせを網羅的に探索する制約ソルバーで、時間内であれば最適解（または
# それに近い解、探索過程で目的関数の上下界が分かる）を返せる。
#
# モデル化の要点:
#   - team_at_rank[r] / rank_of_team[i]: 出演順(rank)とチームの相互変換（順列）
#   - dur_at_rank[r]:  rank r にいるチームの所要時間（AddElementで参照）
#   - start_at_rank[r]: rank r の開始時刻（秒。累積和で計算、ブロック休憩は
#     compute_block_boundaries と同じ位置で break_sec を加算する近似値）
#   - start_of_team[i]: チーム i の開始時刻（rank_of_team 経由でElement参照）
# これにより「掛け持ちペアの間隔」「曲/アーティストの順位差」「希望時間帯との
# 距離」を全てteam_at_rank/rank_of_teamの整数変数から一意に計算できる。

def _cpsat_build_and_solve(teams, durations, conflicts, n_blocks, break_sec,
                            song_pairs, artist_pairs, prefs, start_dt,
                            time_limit_sec, num_workers,
                            hard_min_shared_gap, hard_similarity, hard_pref,
                            shared_ideal_off):
    names = [t["name"] for t in teams]
    n = len(names)
    idx = {name: i for i, name in enumerate(names)}
    dur_list = [int(durations.get(name, 0)) for name in names]
    boundaries = compute_block_boundaries(n, n_blocks)
    boundary_set = set(boundaries)
    block_lookup = block_of_rank(n, n_blocks) if n_blocks else None

    model = cp_model.CpModel()

    team_at_rank = [model.NewIntVar(0, n - 1, "tar_{}".format(r)) for r in range(n)]
    rank_of_team = [model.NewIntVar(0, n - 1, "rot_{}".format(i)) for i in range(n)]
    model.AddInverse(team_at_rank, rank_of_team)

    max_dur = max(dur_list) if dur_list else 0
    dur_at_rank = [model.NewIntVar(0, max_dur, "dar_{}".format(r)) for r in range(n)]
    for r in range(n):
        model.AddElement(team_at_rank[r], dur_list, dur_at_rank[r])

    # 5分丸めにより休憩1回あたり最大300秒(5分)の余白が追加され得るため、
    # ブロック境界の数だけ余白を見込んでおく（過小だとINFEASIBLEになる）。
    horizon = sum(dur_list) + TEAM_INTERVAL_SEC * n + (break_sec + 300) * len(boundaries) + 10

    # 真夜中からの秒数（開始時刻が分かる場合のみ）。休憩終了時刻の5分丸めは
    # 「絶対時刻の分」に依存するため、相対秒数だけでは再現できない。
    midnight_offset = None
    if start_dt is not None:
        midnight_offset = start_dt.hour * 3600 + start_dt.minute * 60 + start_dt.second

    start_at_rank = [model.NewIntVar(0, horizon, "sar_{}".format(r)) for r in range(n)]
    model.Add(start_at_rank[0] == 0)
    for r in range(1, n):
        if r not in boundary_set:
            model.Add(start_at_rank[r] == start_at_rank[r - 1] + dur_at_rank[r - 1] + TEAM_INTERVAL_SEC)
            continue
        rel_break_start = model.NewIntVar(0, horizon, "relbs_{}".format(r))
        model.Add(rel_break_start == start_at_rank[r - 1] + dur_at_rank[r - 1] + TEAM_INTERVAL_SEC)
        if midnight_offset is None:
            # 開始時刻が不明な場合は従来通り固定break_secで近似する。
            model.Add(start_at_rank[r] == rel_break_start + break_sec)
            continue
        # 最終出力(round_up_5)と一致させる: 休憩開始+最低休憩時間の「絶対秒数」を
        # 300秒(5分)単位に切り上げる。300は60の倍数のため、round_up_5が行う
        # 「まず分単位に切り上げ→次に5分単位に切り上げ」と結果が一致する。
        abs_x = model.NewIntVar(0, horizon + midnight_offset + break_sec + 10,
                                 "absx_{}".format(r))
        model.Add(abs_x == rel_break_start + break_sec + midnight_offset)
        rem300 = model.NewIntVar(0, 299, "rem300_{}".format(r))
        model.AddModuloEquality(rem300, abs_x, 300)
        is_exact = model.NewBoolVar("isexact_{}".format(r))
        model.Add(rem300 == 0).OnlyEnforceIf(is_exact)
        model.Add(rem300 != 0).OnlyEnforceIf(is_exact.Not())
        pad = model.NewIntVar(0, 300, "pad_{}".format(r))
        model.Add(pad == 0).OnlyEnforceIf(is_exact)
        model.Add(pad == 300 - rem300).OnlyEnforceIf(is_exact.Not())
        abs_break_end = model.NewIntVar(0, horizon + midnight_offset + 400, "abe_{}".format(r))
        model.Add(abs_break_end == abs_x + pad)
        model.Add(start_at_rank[r] == abs_break_end - midnight_offset)

    start_of_team = [model.NewIntVar(0, horizon, "sot_{}".format(i)) for i in range(n)]
    for i in range(n):
        model.AddElement(rank_of_team[i], start_at_rank, start_of_team[i])

    objective_terms = []

    # 1. 掛け持ち間隔（最優先）: 40分未満は強く回避しつつ、40分到達を目指す。
    #    さらに「一番厳しいペア」を直接押し上げる項を加え、片方だけ40分に達し
    #    もう片方が極端に短くなる不均衡を避ける。
    gap_vars = []
    for pair in conflicts:
        a, b = list(pair)
        ia, ib = idx[a], idx[b]
        diff = model.NewIntVar(-horizon, horizon, "diff_{}_{}".format(a, b))
        model.Add(diff == start_of_team[ia] - start_of_team[ib])
        gap = model.NewIntVar(0, horizon, "gap_{}_{}".format(a, b))
        # real_gap（出力時の判定）と同じく「先の出番の終了〜後の出番の開始」で測る。
        # 開始同士の差で測ると1曲分だけ甘くなり、40分未満の配置を許してしまう。
        model.AddMaxEquality(gap, [diff - dur_list[ib], -diff - dur_list[ia]])
        gap_vars.append(gap)
        if hard_min_shared_gap:
            model.Add(gap >= MIN_SHARED_GAP_SEC)
        if not shared_ideal_off:
            capped = model.NewIntVar(0, IDEAL_SHARED_GAP_SEC, "capped_{}_{}".format(a, b))
            model.Add(capped <= gap)
            model.Add(capped <= IDEAL_SHARED_GAP_SEC)
            objective_terms.append((SHARED_WEIGHT, capped))
    if gap_vars:
        min_gap = model.NewIntVar(0, horizon, "min_shared_gap")
        model.AddMinEquality(min_gap, gap_vars)
        # 最も厳しいペアの底上げを重視（不均衡回避）。40分に達すれば頭打ち。
        min_gap_capped = model.NewIntVar(0, MIN_SHARED_GAP_SEC, "min_shared_gap_capped")
        model.Add(min_gap_capped <= min_gap)
        model.Add(min_gap_capped <= MIN_SHARED_GAP_SEC)
        objective_terms.append((SHARED_WEIGHT * 3, min_gap_capped))

    # 2. 曲・アーティストの連続回避（2番目）: 順位差(-1)を最低2組まで評価
    for pairs in (song_pairs, artist_pairs):
        for pair in pairs:
            a, b = list(pair)
            ia, ib = idx[a], idx[b]
            rdiff = model.NewIntVar(-n, n, "rdiff_{}_{}".format(a, b))
            model.Add(rdiff == rank_of_team[ia] - rank_of_team[ib])
            rabs = model.NewIntVar(0, n, "rabs_{}_{}".format(a, b))
            model.AddAbsEquality(rabs, rdiff)
            pos_gap = model.NewIntVar(0, n, "posgap_{}_{}".format(a, b))
            model.Add(pos_gap == rabs - 1)
            if hard_similarity:
                model.Add(pos_gap >= MIN_SIMILARITY_GAP)
            capped_sim = model.NewIntVar(0, MIN_SIMILARITY_GAP, "cappedsim_{}_{}".format(a, b))
            model.Add(capped_sim <= pos_gap)
            model.Add(capped_sim <= MIN_SIMILARITY_GAP)
            objective_terms.append((SIMILARITY_WEIGHT // MIN_SIMILARITY_GAP, capped_sim))

    # 3. 希望時間帯（最下位）。early/lateは連続的な希望のためハード化しない。
    half = n // 2
    for i, name in enumerate(names):
        pref = prefs.get(name)
        if not pref:
            continue
        t = pref["type"]
        if t == "first":
            b = model.NewBoolVar("pref_first_{}".format(i))
            model.Add(rank_of_team[i] < half).OnlyEnforceIf(b)
            model.Add(rank_of_team[i] >= half).OnlyEnforceIf(b.Not())
            objective_terms.append((PREF_WEIGHT, b))
            if hard_pref:
                model.Add(rank_of_team[i] < half)
        elif t == "second":
            b = model.NewBoolVar("pref_second_{}".format(i))
            model.Add(rank_of_team[i] >= half).OnlyEnforceIf(b)
            model.Add(rank_of_team[i] < half).OnlyEnforceIf(b.Not())
            objective_terms.append((PREF_WEIGHT, b))
            if hard_pref:
                model.Add(rank_of_team[i] >= half)
        elif t == "early":
            # rank が小さいほど良い → -rank を最大化（重みは元の連続評価と概ね揃える）
            objective_terms.append((-1, rank_of_team[i]))
        elif t == "late":
            objective_terms.append((1, rank_of_team[i]))
        elif t == "show_last":
            b = model.NewBoolVar("pref_showlast_{}".format(i))
            model.Add(rank_of_team[i] == n - 1).OnlyEnforceIf(b)
            model.Add(rank_of_team[i] != n - 1).OnlyEnforceIf(b.Not())
            objective_terms.append((PREF_WEIGHT, b))
            if hard_pref:
                model.Add(rank_of_team[i] == n - 1)
        elif t == "block_last":
            valid_ranks = sorted(block_last_ranks(n, boundaries))
            if valid_ranks:
                eq_vars = []
                for r in valid_ranks:
                    eq = model.NewBoolVar("pref_blocklast_eq_{}_{}".format(i, r))
                    model.Add(rank_of_team[i] == r).OnlyEnforceIf(eq)
                    model.Add(rank_of_team[i] != r).OnlyEnforceIf(eq.Not())
                    eq_vars.append(eq)
                b = model.NewBoolVar("pref_blocklast_{}".format(i))
                model.AddMaxEquality(b, eq_vars)
                objective_terms.append((PREF_WEIGHT, b))
                if hard_pref:
                    model.AddAllowedAssignments([rank_of_team[i]], [[r] for r in valid_ranks])
        elif t == "block" and block_lookup is not None:
            blk = pref.get("block", 0) - 1
            if 0 <= blk < n_blocks:
                block_of_i = model.NewIntVar(0, n_blocks - 1, "blockof_{}".format(i))
                model.AddElement(rank_of_team[i], block_lookup, block_of_i)
                b = model.NewBoolVar("pref_block_{}".format(i))
                model.Add(block_of_i == blk).OnlyEnforceIf(b)
                model.Add(block_of_i != blk).OnlyEnforceIf(b.Not())
                objective_terms.append((PREF_WEIGHT, b))
                if hard_pref:
                    model.Add(block_of_i == blk)
        elif t in ("before", "after", "between") and start_dt is not None:
            for kind, hhmm in pref_time_limits(pref):
                deadline_dt = datetime.strptime(hhmm, "%H:%M").replace(
                    year=start_dt.year, month=start_dt.month, day=start_dt.day)
                deadline_sec = int((deadline_dt - start_dt).total_seconds())
                if deadline_sec < 0:
                    continue
                # 未達の場合は線形にペナルティ（際限なく差を評価し続ける。
                # CP-SATは厳密探索のため、貪欲法のような「反比例で減衰」の
                # 工夫がなくても、際限のない線形差で十分「近い方を優先」できる）
                penalty_rate = PREF_WEIGHT / (2.0 * PREF_DEADLINE_DECAY_SEC)
                # over/short は「開始時刻 - 指定時刻」の差なので、horizon（総所要時間）
                # だけでなく deadline_sec 自体も超え得る。両方をカバーする上限にする。
                deadline_slack = horizon + deadline_sec + 10
                if kind == "before":
                    over = model.NewIntVar(0, deadline_slack, "over_{}".format(i))
                    model.AddMaxEquality(over, [start_of_team[i] - deadline_sec, 0])
                    objective_terms.append((-penalty_rate, over))
                    if hard_pref:
                        model.Add(start_of_team[i] <= deadline_sec)
                else:
                    short = model.NewIntVar(0, deadline_slack, "short_{}".format(i))
                    model.AddMaxEquality(short, [deadline_sec - start_of_team[i], 0])
                    objective_terms.append((-penalty_rate, short))
                    if hard_pref:
                        model.Add(start_of_team[i] >= deadline_sec)

    # 目的関数の重みには小数(penalty_rate)が混在するため、全体を整数スケールに統一する。
    OBJ_SCALE = 10000
    if objective_terms:
        model.Maximize(sum(int(round(w * OBJ_SCALE)) * v for w, v in objective_terms))

    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = time_limit_sec
    solver.parameters.num_search_workers = num_workers
    status = solver.Solve(model)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return None, status
    order_by_rank = [names[solver.Value(team_at_rank[r])] for r in range(n)]
    return order_by_rank, status

def _cpsat_solve(teams, durations, conflicts, n_blocks, break_sec,
                  song_pairs, artist_pairs, pref_overrides, start_dt,
                  time_limit_sec=60, num_workers=8,
                  hard_min_shared_gap=False, hard_similarity=False, hard_pref=False,
                  shared_ideal_off=False):
    names = [t["name"] for t in teams]
    n = len(names)
    if n == 0:
        return []
    if n == 1:
        return names[:]
    pref_overrides = pref_overrides or {}
    prefs = {name: normalize_pref(pref_overrides.get(name), t.get("preferred_time"))
             for name, t in zip(names, teams)}

    # 優先度順（掛け持ち間隔 > 曲/アーティスト連続 > 希望時間帯）に従い、
    # 要求されたハード制約を全て満たす解をまず試み、見つからなければ
    # 優先度の低いものから自動的にソフト制約へ緩和して再探索する。
    attempts = [(hard_pref, hard_min_shared_gap, hard_similarity)]
    p, g, s = hard_pref, hard_min_shared_gap, hard_similarity
    if p:
        p = False
        attempts.append((p, g, s))
    if s:
        s = False
        attempts.append((p, g, s))
    if g:
        g = False
        attempts.append((p, g, s))

    for attempt_i, (p_i, g_i, s_i) in enumerate(attempts):
        result, status = _cpsat_build_and_solve(
            teams, durations, conflicts, n_blocks, break_sec, song_pairs, artist_pairs,
            prefs, start_dt, time_limit_sec, num_workers,
            g_i, s_i, p_i, shared_ideal_off)
        if result is not None:
            if attempt_i > 0:
                relaxed = []
                if hard_pref and not p_i: relaxed.append("希望時間帯")
                if hard_similarity and not s_i: relaxed.append("曲/アーティスト連続")
                if hard_min_shared_gap and not g_i: relaxed.append("掛け持ち間隔")
                sys.stderr.write(
                    "[CP-SAT] 要求された全ハード制約では解が見つからなかったため、"
                    "優先度の低い順にソフト制約へ緩和しました（緩和した項目: {}）\n".format(
                        "、".join(relaxed)))
            return result

    return None

def greedy_schedule(teams, durations, conflicts, n_blocks=1, break_sec=0,
                     song_pairs=frozenset(), artist_pairs=frozenset(),
                     pref_overrides=None, start_dt=None, randomize=False,
                     time_limit_sec=60, hard_min_shared_gap=False, hard_similarity=False,
                     hard_pref=False, shared_ideal_off=False):
    """出演順を決定する。ortools(CP-SAT)が使えれば厳密探索を優先し、
    使えない/失敗した場合は貪欲法(greedy_schedule_heuristic)にフォールバックする。"""
    if HAS_ORTOOLS:
        try:
            result = _cpsat_solve(teams, durations, conflicts, n_blocks, break_sec,
                                   song_pairs, artist_pairs, pref_overrides, start_dt,
                                   time_limit_sec=time_limit_sec,
                                   hard_min_shared_gap=hard_min_shared_gap,
                                   hard_similarity=hard_similarity,
                                   hard_pref=hard_pref,
                                   shared_ideal_off=shared_ideal_off)
            if result is not None:
                return result
            sys.stderr.write("[CP-SAT] 実行可能解が見つからなかったため貪欲法にフォールバックします"
                              "（--hard-min-shared-gap/--hard-similarity 指定時はこれらを外すと"
                              "解けることがあります）\n")
        except Exception as e:
            sys.stderr.write("[CP-SAT Error] {} → 貪欲法にフォールバックします\n".format(e))
    else:
        sys.stderr.write("[Info] ortools が未インストールのため貪欲法（近似解）を使用します\n")
    return greedy_schedule_heuristic(teams, durations, conflicts, n_blocks, break_sec,
                                      song_pairs, artist_pairs, pref_overrides, start_dt, randomize)

def assign_blocks(ordered, n_blocks):
    n = len(ordered)
    base, extra = divmod(n, n_blocks)
    blocks, idx = [], 0
    for i in range(n_blocks):
        size = base + (1 if i < extra else 0)
        blocks.append(ordered[idx:idx+size])
        idx += size
    return blocks

def round_up_5(dt):
    """次の5分刻み (00/05/10/.../55分) に切り上げる。"""
    if dt.second > 0:
        dt = dt.replace(second=0) + timedelta(minutes=1)
    rem = dt.minute % 5
    return dt if rem == 0 else dt + timedelta(minutes=(5 - rem))

MIN_BREAK_MINUTES = 10

def next_team_start(prev_start, prev_duration_sec, interval_sec=TEAM_INTERVAL_SEC):
    """次チームの出演開始時刻 = 前チームの開始時刻 + 出演時間 + 入りはけ時間。
    各ブロックの先頭チームの開始時刻はブロック休憩側（round_up_5）で決まるため、
    この関数はブロック内の2番目以降のチームにのみ使う。"""
    return prev_start + timedelta(seconds=prev_duration_sec + interval_sec)

def calc_schedule(blocks, durations, start_time_str):
    current = datetime.strptime(start_time_str, "%H:%M")
    schedule = []
    for block_idx, block in enumerate(blocks):
        if block_idx > 0:
            break_start = current
            # 休憩は最低10分確保しつつ、次ブロックの開始は5分刻みに切り上げる
            # （切り上げ幅は最大4分のため、実際の休憩時間は10〜14分に収まる）
            break_end = round_up_5(break_start + timedelta(minutes=MIN_BREAK_MINUTES))
            schedule.append({"type":"break","block":block_idx+1,
                "start":break_start,"end":break_end,
                "duration_sec":int((break_end-break_start).total_seconds())})
            current = break_end
        for name in block:
            dur = durations.get(name, 0)
            end = current + timedelta(seconds=dur)
            schedule.append({"type":"team","block":block_idx+1,"name":name,
                "start":current,"end":end,"duration_sec":dur})
            current = next_team_start(current, dur)
    return schedule

def real_gap(schedule, a, b):
    times = {e["name"]:(e["start"],e["end"]) for e in schedule if e["type"]=="team"}
    if a not in times or b not in times: return 0
    sa, ea = times[a]; sb, eb = times[b]
    return int((sb - ea).total_seconds()) if sa <= sb else int((sa - eb).total_seconds())

def check_violations(ordered, durations, conflicts, schedule=None):
    """掛け持ち間隔が最低ライン(40分)を下回っている(=違反)ペアを抽出する。"""
    out = []
    for pair in conflicts:
        a, b = list(pair)
        if a in ordered and b in ordered:
            g = real_gap(schedule, a, b) if schedule else elapsed_gap(ordered, a, b, durations)
            if g < MIN_SHARED_GAP_SEC:
                out.append({"team_a":a,"team_b":b,"gap_sec":g,"gap_str":str(timedelta(seconds=g))})
    return out

def check_shared_notes(ordered, durations, conflicts, schedule=None):
    """掛け持ち間隔が最低ライン(40分)は満たすが基本目標には届いていないペアを抽出する。
    現在は基本目標=最低ラインのため常に空リストになるが、両者を再び分ける
    チューニングに備えて関数は残す。"""
    out = []
    for pair in conflicts:
        a, b = list(pair)
        if a in ordered and b in ordered:
            g = real_gap(schedule, a, b) if schedule else elapsed_gap(ordered, a, b, durations)
            if MIN_SHARED_GAP_SEC <= g < IDEAL_SHARED_GAP_SEC:
                out.append({"team_a":a,"team_b":b,"gap_sec":g,"gap_str":str(timedelta(seconds=g))})
    return out

def check_similarity_violations(ordered, pairs):
    """曲/アーティストが同じチーム同士が2組未満しか空いていないペアを抽出する。"""
    out = []
    for pair in pairs:
        a, b = list(pair)
        if a in ordered and b in ordered:
            gap = position_gap(ordered, a, b)
            if gap < MIN_SIMILARITY_GAP:
                out.append({"team_a":a,"team_b":b,"gap":gap})
    return out

def build_remarks(ordered, violations, shared_notes, song_violations, artist_violations,
                  pref_checks=(), missing_durations=(), unresolved_prefs=None):
    """備考に載せるメッセージを組み立てる。載せるのは「守れなかった制約」と
    「人が確認すべき事項」だけで、守れた制約は書かない（空欄＝確認不要）。
    severity: 'warn' = ルール違反（要対応・黄色）, 'note' = 希望未達・要確認事項"""
    remarks = {name: [] for name in ordered}

    def add(name, text, severity, kind):
        remarks[name].append({"text": text, "severity": severity, "kind": kind})

    def add_pair(v, fmt, value, severity, kind):
        a, b = v["team_a"], v["team_b"]
        add(a, fmt.format(b, value), severity, kind)
        add(b, fmt.format(a, value), severity, kind)

    for v in violations:
        add_pair(v, "掛け持ち間隔不足: {}と{}（基準40分）", v["gap_str"], "warn", "shared_gap")
    for v in shared_notes:
        add_pair(v, "掛け持ち間隔が基本目標未達: {}と{}", v["gap_str"], "note", "shared_gap")
    for v in song_violations:
        add_pair(v, "曲の連続: {}との間が{}組（最低2組空け）", v["gap"], "warn", "similarity")
    for v in artist_violations:
        add_pair(v, "アーティストの連続: {}との間が{}組（最低2組空け）", v["gap"], "warn", "similarity")
    for name in missing_durations:
        add(name, "再生時間が不明のため0:00で計算。確定後に全体の時刻の再計算が必要", "note", "missing_duration")
    for name, raw in (unresolved_prefs or {}).items():
        add(name, "希望時間帯「{}」は自動判定できていないため要確認".format(raw), "note", "unresolved_pref")
    for row in pref_checks:
        if not row["ok"]:
            add(row["name"], "希望時間帯「{}」を満たせていません（実際 {}）".format(
                row["raw"] or row["label"], row["actual"]), "note", "unmet_pref")
    return remarks

def build_pref_checks(ordered, prefs, raw_pref_text, schedule, n_blocks):
    """各チームの希望時間帯と実際の結果を突き合わせる。備考と希望時間帯チェック
    シートの両方がこの結果を使う。"""
    n = len(ordered)
    block_lookup = block_of_rank(n, n_blocks)
    last_ranks = block_last_ranks(n, compute_block_boundaries(n, n_blocks))
    times = {e["name"]: (e["start"], e["end"]) for e in schedule if e["type"] == "team"}
    rows = []
    for i, name in enumerate(ordered):
        pref = prefs.get(name)
        if not pref:
            continue
        t = pref["type"]
        raw = raw_pref_text.get(name)
        raw = "" if raw is None or pd.isna(raw) else str(raw).strip()
        start, end = times[name]
        block = block_lookup[i]
        detail = "{}部の{}番目・全体{}/{}".format(
            block + 1, i - list(block_lookup).index(block) + 1, i + 1, n)
        if t == "first":
            ok = i < n / 2
        elif t == "second":
            ok = i >= n // 2   # 奇数組のちょうど中央は前半・後半どちらの希望も満たすとみなす
        elif t == "early":
            ok = i < n / 2
        elif t == "late":
            ok = i >= n // 2
        elif t == "show_last":
            ok = i == n - 1
        elif t == "block_last":
            ok = i in last_ranks
        elif t == "block":
            ok = block + 1 == pref["block"]
            if not ok:
                detail += "（希望{}部より{}部ズレ）".format(
                    pref["block"], abs(block + 1 - pref["block"]))
        else:
            miss = time_miss_sec(pref, start)
            ok = miss == 0
            if not ok:
                detail = "希望より約{}分{}".format(
                    max(1, round(abs(miss) / 60)), "早い" if miss < 0 else "遅い")
        actual = "{}-{}、{}".format(start.strftime("%H:%M"), end.strftime("%H:%M"), detail)
        rows.append({"name": name, "raw": raw, "label": pref_label(pref), "actual": actual, "ok": ok})
    return rows

def read_fixed_order(path):
    """出演順を読む。JSON配列、本スクリプトの結果データ、または export-setlist-excel が
    出力した(手で行を入れ替えた)Excelを受け付ける。"""
    if Path(path).suffix.lower() != ".xlsx":
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return [t["name"] for t in data["teams"]] if isinstance(data, dict) else data
    rows = list(load_workbook(path)["セットリスト"].iter_rows(values_only=True))
    col = rows[0].index("チーム名")
    # ブロックの見出し行（1行目と同じ内容）と空行は飛ばす
    return [r[col] for r in rows[1:] if r[col] not in (None, "", "チーム名")]

def check_known_teams(option, data, team_names):
    """チーム名をキーに持つオプションの誤記は、黙って無視されると気づけないため止める。"""
    unknown = sorted(set(data) - set(team_names))
    if unknown:
        sys.exit("[ERROR] {} に、入力ファイルに存在しないチーム名があります: {}".format(
            option, ", ".join(unknown)))

# ── 結果データ出力 ───────────────────────────────────────────────────────────
#
# Excelへの書き出しは export-setlist-excel スキルが担当する。ここで出力するJSONが
# 両スキルの受け渡し形式なので、項目を変える場合は RESULT_VERSION を上げて両方直すこと。
RESULT_VERSION = 2

def fmt_time(dt): return dt.strftime("%H:%M:%S")

def as_text(val):
    return None if val is None or pd.isna(val) or val == "" else str(val)

def build_result(schedule, teams, conflicts, song_pairs, artist_pairs, remarks, pref_checks):
    info = {t["name"]: t for t in teams}
    entries = [e for e in schedule if e["type"] == "team"]
    ordered = [e["name"] for e in entries]
    rank = {name: i for i, name in enumerate(ordered)}
    def in_order(pairs):
        return sorted((sorted(p, key=rank.get) for p in pairs), key=lambda p: (rank[p[0]], rank[p[1]]))
    out, block_count = [], {}
    for i, e in enumerate(entries, 1):
        t = info[e["name"]]
        block_count[e["block"]] = block_count.get(e["block"], 0) + 1
        out.append({
            "entry_id": as_text(t.get("entry_id")), "order": i,
            "block": e["block"], "block_order": block_count[e["block"]],
            "start": fmt_time(e["start"]), "name": e["name"],
            "song": as_text(t["song"]), "artist": as_text(t["artist"]),
            "duration_sec": int(e["duration_sec"]), "interval_sec": TEAM_INTERVAL_SEC,
            "shared_teams": t["shared_teams"], "remarks": remarks[e["name"]]})
    shared_checks = []
    for a, b in in_order(conflicts):
        gap = real_gap(schedule, a, b)
        shared_checks.append({"team_a": a, "team_b": b, "gap_sec": gap,
                              "required_sec": MIN_SHARED_GAP_SEC, "ok": gap >= MIN_SHARED_GAP_SEC})
    similarity_checks = []
    for kind, pairs in (("曲", song_pairs), ("アーティスト", artist_pairs)):
        for a, b in in_order(pairs):
            gap = position_gap(ordered, a, b)
            similarity_checks.append({"kind": kind, "team_a": a, "team_b": b, "gap": gap,
                                      "ok": gap >= MIN_SIMILARITY_GAP})
    # Excel側で開始時間を数式にするための前提（calc_schedule と同じ規則）
    timing = {"event_start": out[0]["start"] if out else None,
              "break_min": MIN_BREAK_MINUTES, "round_min": 5}
    return {"version": RESULT_VERSION, "timing": timing, "teams": out, "shared_checks": shared_checks,
            "similarity_checks": similarity_checks, "pref_checks": pref_checks}

# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    p = argparse.ArgumentParser()
    p.add_argument("--input", required=True)
    p.add_argument("--start-time", required=True)
    p.add_argument("--output", required=True, help="結果データ(.json)の出力先")
    p.add_argument("--n-blocks", type=int, default=0)
    p.add_argument("--col-id",     default="受付番号")
    p.add_argument("--col-team",   default="チーム名")
    p.add_argument("--col-song",   default="曲名")
    p.add_argument("--col-artist", default="アーティスト名")
    p.add_argument("--col-shared", default="掛け持ちチーム")
    p.add_argument("--col-pref",   default="希望時間帯")
    p.add_argument("--duration-overrides", default="")
    p.add_argument("--allow-missing-durations", action="store_true",
                   help="Spotifyで見つからず再生時間が不明なチームがいても0秒のまま続行する。"
                        "通常は使わず、--duration-overridesでユーザーに確認した秒数を指定すること。")
    p.add_argument("--pref-overrides", default="",
                   help='希望時間帯の構造化上書き。例: \'{"TEAM_A":{"type":"early"},"TEAM_B":{"type":"before","time":"15:00"}}\'')
    p.add_argument("--seed", type=int, default=None,
                   help="出演順タイブレークをランダム化する乱数シード。同じ入力に対し--seedを変えて"
                        "複数回実行し、末尾に出力される QUALITY_SUMMARY を比較することで、"
                        "貪欲法が局所最適に陥った場合の代替案を探索できる。省略時は従来通り決定的。")
    p.add_argument("--time-limit-sec", type=int, default=60,
                   help="CP-SATの1回あたり探索時間(秒)。デフォルト60。70チーム超では"
                        "120〜270秒程度確保することを推奨（短いと明らかに悪い解になりやすい）。")
    p.add_argument("--hard-pref", action="store_true",
                   help="希望時間帯(first/second/before/after/block/block_last/show_last)を"
                        "ハード制約として先に解を試み、実行不可能な場合のみ自動でソフト制約に"
                        "フォールバックする。early/lateは連続的な希望のためハード化されない。")
    p.add_argument("--hard-min-shared-gap", action="store_true",
                   help="掛け持ち間隔の最低ライン(40分)をハード制約にする。"
                        "実行不可能な場合は自動フォールバックせずCP-SATが解なしを返し、"
                        "貪欲法にフォールバックする（このオプションを外して再実行することを検討）。")
    p.add_argument("--hard-similarity", action="store_true",
                   help="曲・アーティストの最低間隔(2組)をハード制約にする。挙動は--hard-min-shared-gapと同様。")
    p.add_argument("--shared-ideal-off", action="store_true",
                   help="掛け持ち間隔ペアごとに付く40分到達の上乗せ目的関数項を無効化し、"
                        "最も厳しいペアの底上げ（全体の最低ラインの引き上げ）のみを目的にする。")
    p.add_argument("--fixed-order-file", default="",
                   help="事前に決定済みの出演順(チーム名のJSON配列、本スクリプトの結果データ、または"
                        "export-setlist-excel が出力したExcel)のパス。"
                        "指定時は最適化をスキップし、時刻計算と制約チェックのみ行う"
                        "（手動で決めた順番や、Excel上で入れ替えた順番の再計算用）。")
    args = p.parse_args()
    if Path(args.output).suffix.lower() != ".json":
        sys.exit("[ERROR] --output には .json を指定してください。Excelへの書き出しは、"
                 "このJSONを export-setlist-excel スキルに渡して行います。")
    if args.seed is not None:
        random.seed(args.seed)

    path = Path(args.input)
    # 数値と推測されると受付番号「01」が「1」になったり、数字だけのチーム名が
    # 掛け持ち欄の文字列と一致しなくなったりするため、これらの列は文字列で読む
    text_cols = {c: str for c in (args.col_id, args.col_team, args.col_song, args.col_artist, args.col_shared)}
    reader = pd.read_excel if path.suffix in (".xlsx",".xls") else pd.read_csv
    df = reader(path, dtype=text_cols)
    df = strip_trailing_notes(df)
    col_map = {args.col_id:"entry_id", args.col_team:"name", args.col_song:"song", args.col_artist:"artist",
               args.col_shared:"shared_teams_raw", args.col_pref:"preferred_time"}
    df = df.rename(columns={k:v for k,v in col_map.items() if k in df.columns})

    missing_cols = validate_required_columns(df, {
        "name": args.col_team, "song": args.col_song, "artist": args.col_artist})
    if missing_cols:
        sys.exit("[ERROR] 入力ファイルに必須列が見つかりません: {}。"
                  "実際の列名を確認し、違う場合は --col-team/--col-song/--col-artist で指定してください。"
                  .format(", ".join("{}(--col-*)".format(label) for _, label in missing_cols)))

    if "shared_teams_raw" in df.columns:
        df["shared_teams"] = df["shared_teams_raw"].apply(parse_shared, known_names=set(df["name"]))
    else:
        df["shared_teams"] = [[] for _ in range(len(df))]
    if "entry_id" not in df.columns:
        df["entry_id"] = ""
    teams = df.to_dict("records")

    names = [t["name"] for t in teams]
    dup_groups = find_duplicate_team_names(names)
    if dup_groups:
        sys.exit("[ERROR] チーム名が重複（表記違いの同一名含む）しています: {}。"
                  "出演順・時刻・希望時間帯などが正しく区別できなくなるため、"
                  "入力ファイル側でチーム名を一意にしてから再実行してください。"
                  .format(" / ".join("{{{}}}".format(", ".join(g)) for g in dup_groups)))

    similar_pairs = find_similar_team_name_pairs(names)
    if similar_pairs:
        sys.stderr.write("WARNING: 表記揺れの可能性があるチーム名のペアがあります（別チームなら無視して構いません）:\n")
        for a, b, ratio in similar_pairs:
            sys.stderr.write("  「{}」 と 「{}」（類似度 {:.0%}）\n".format(a, b, ratio))

    bad_shared_refs = validate_shared_team_refs(teams)
    if bad_shared_refs:
        lines = []
        for name, ref, suggestion in bad_shared_refs:
            if suggestion:
                lines.append("  チーム「{}」の掛け持ちチーム欄「{}」→ 該当するチームが見つかりません（もしかして「{}」？）".format(name, ref, suggestion))
            else:
                lines.append("  チーム「{}」の掛け持ちチーム欄「{}」→ 該当するチームが見つかりません".format(name, ref))
        sys.exit("[ERROR] 掛け持ちチーム欄に、実在するチーム名と一致しない記述があります。"
                  "このまま進めると掛け持ち間隔の制約が静かに無視され、出演時間の重複事故に"
                  "つながる恐れがあるため停止します。入力ファイルの表記を修正してください:\n"
                  + "\n".join(lines))

    overrides = json.loads(args.duration_overrides) if args.duration_overrides else {}
    for name, val in overrides.items():
        try:
            v = int(val)
        except (TypeError, ValueError):
            continue
        if v > 1200:
            # ダンス出演時間として20分超は非現実的 → Spotifyのduration_ms(ミリ秒)を
            # そのまま渡してしまっている(1000で割り忘れ)可能性が高い。
            sys.stderr.write(
                "WARNING: {} の再生時間 {} 秒は異常に長い可能性があります。"
                "Spotify等から取得した duration_ms（ミリ秒）をそのまま渡していないか確認してください"
                "（1000で割って秒に変換する必要があります）。\n".format(name, v))
    client_id, client_secret = load_spotify_credentials()
    durations = {}; missing = []

    if client_id and client_secret:
        try:
            token = get_spotify_token(client_id, client_secret)
            for t in teams:
                if t["name"] in overrides:
                    durations[t["name"]] = int(overrides[t["name"]]); continue
                sec = search_track_duration(token, t["song"], t["artist"])
                if sec: durations[t["name"]] = sec
                else: missing.append(t); durations[t["name"]] = overrides.get(t["name"],0)
        except Exception as e:
            sys.stderr.write("[Spotify Error] {}\n".format(e))
            missing = [t for t in teams if t["name"] not in overrides]
            for t in teams: durations[t["name"]] = overrides.get(t["name"],0)
    else:
        sys.stderr.write("Spotify認証情報なし\n")
        missing = [t for t in teams if t["name"] not in overrides]
        for t in teams: durations[t["name"]] = overrides.get(t["name"],0)

    if missing and not args.allow_missing_durations:
        lines = ["  {}: {} / {}".format(t["name"], t["song"], t["artist"]) for t in missing]
        sys.exit("[ERROR] 以下のチームはSpotifyで曲が見つからず、再生時間が不明です。"
                  "このまま進めると出演時間が0秒扱いになり、スケジュール全体の時刻がずれます。"
                  "ユーザーに再生時間（分:秒）を確認し、--duration-overrides "
                  "'{{\"チーム名\": 秒数, ...}}' で指定して再実行してください"
                  "（やむを得ず0秒のまま進める場合のみ --allow-missing-durations を付ける）:\n"
                  + "\n".join(lines))
    if missing:
        print("[手動入力が必要な曲（--allow-missing-durationsにより0秒として続行）]")
        for t in missing:
            print("  {}: {} / {}".format(t["name"], t["song"], t["artist"]))

    conflicts = build_conflicts(teams)
    song_pairs = build_similarity_conflicts(teams, "song")
    artist_pairs = build_similarity_conflicts(teams, "artist")
    pref_overrides = json.loads(args.pref_overrides) if args.pref_overrides else {}
    check_known_teams("--pref-overrides", pref_overrides, names)
    unresolved = {t["name"]: as_text(t.get("preferred_time")) or "" for t in teams
                  if is_unresolved_pref(pref_overrides.get(t["name"]), t.get("preferred_time"))}
    n_blocks = args.n_blocks if args.n_blocks > 0 else (5 if len(teams) > 15 else 4)
    start_dt = datetime.strptime(args.start_time, "%H:%M")

    if args.fixed_order_file:
        ordered = read_fixed_order(args.fixed_order_file)
        team_names = {t["name"] for t in teams}
        fixed_names = set(ordered)
        if len(ordered) != len(fixed_names):
            sys.exit("[ERROR] --fixed-order-file に同じチームが複数回含まれています: {}".format(
                sorted({x for x in ordered if ordered.count(x) > 1})))
        if fixed_names != team_names:
            missing_names = team_names - fixed_names
            extra_names = fixed_names - team_names
            sys.exit("[ERROR] --fixed-order-file の出演順が入力チーム一覧と一致しません。"
                      "不足: {} / 余分: {}".format(sorted(missing_names), sorted(extra_names)))
    else:
        ordered = greedy_schedule(teams, durations, conflicts, n_blocks=n_blocks, break_sec=MIN_BREAK_MINUTES * 60,
                                   song_pairs=song_pairs, artist_pairs=artist_pairs,
                                   pref_overrides=pref_overrides, start_dt=start_dt,
                                   randomize=(args.seed is not None),
                                   time_limit_sec=args.time_limit_sec,
                                   hard_min_shared_gap=args.hard_min_shared_gap,
                                   hard_similarity=args.hard_similarity,
                                   hard_pref=args.hard_pref,
                                   shared_ideal_off=args.shared_ideal_off)
    blocks = assign_blocks(ordered, n_blocks)
    schedule = calc_schedule(blocks, durations, args.start_time)
    violations = check_violations(ordered, durations, conflicts, schedule=schedule)
    shared_notes = check_shared_notes(ordered, durations, conflicts, schedule=schedule)
    song_violations = check_similarity_violations(ordered, song_pairs)
    artist_violations = check_similarity_violations(ordered, artist_pairs)
    prefs = {t["name"]: normalize_pref(pref_overrides.get(t["name"]), t.get("preferred_time")) for t in teams}
    raw_pref_text = {t["name"]: t.get("preferred_time") for t in teams}
    pref_checks = build_pref_checks(ordered, prefs, raw_pref_text, schedule, n_blocks)
    remarks = build_remarks(ordered, violations, shared_notes, song_violations, artist_violations,
                            pref_checks, [t["name"] for t in missing], unresolved)

    result = build_result(schedule, teams, conflicts, song_pairs, artist_pairs, remarks, pref_checks)
    Path(args.output).parent.mkdir(parents=True, exist_ok=True)
    Path(args.output).write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")

    team_entries = [e for e in schedule if e["type"]=="team"]
    print("SETLIST COMPLETE: {}".format(args.output))
    print("  Teams:{} Blocks:{}".format(len(teams), n_blocks))
    if team_entries:
        print("  End time: {}".format(fmt_time(team_entries[-1]["end"])))
    if violations:
        print("WARNING: {} conflict(s):".format(len(violations)))
        for v in violations:
            print("  {} <-> {}: {}".format(v["team_a"], v["team_b"], v["gap_str"]))
    if song_violations:
        print("WARNING: {} song repeat(s) within 2 slots".format(len(song_violations)))
    if artist_violations:
        print("WARNING: {} artist repeat(s) within 2 slots".format(len(artist_violations)))

    if any(remarks.values()):
        print("[備考一覧]")
        for name in ordered:
            for r in remarks[name]:
                print("  [{}] {}: {}".format(r["severity"], name, r["text"]))
    if unresolved:
        print("[希望時間帯を自動判定できていないチーム] {}".format(
            ", ".join(unresolved)))

    # --seed を変えて複数回実行し比較するための定量サマリー。
    # warn: 要対応の違反件数(少ないほど良い) / note: 許容範囲の参考件数(少ないほど良い)
    # min_shared_gap_sec: 掛け持ちペアの中で最も短い間隔(秒、大きいほど良い＝偏りが少ない)
    warn_count = sum(1 for msgs in remarks.values() if any(r["severity"] == "warn" for r in msgs))
    note_count = sum(1 for msgs in remarks.values() if msgs and not any(r["severity"] == "warn" for r in msgs))
    if conflicts:
        min_shared_gap = min(real_gap(schedule, *list(pair)) for pair in conflicts)
    else:
        min_shared_gap = None
    print("QUALITY_SUMMARY: warn={} note={} min_shared_gap_sec={}".format(
        warn_count, note_count, min_shared_gap if min_shared_gap is not None else "NA"))
    if missing:
        print("WARNING: {} song(s) not found".format(len(missing)))

if __name__ == "__main__":
    main()
