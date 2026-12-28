#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
dance-setlist-formatter: 申込CSVを dance-setlist 入力Excelに整形するスクリプト
"""
import os, sys
os.environ.setdefault('PYTHONIOENCODING', 'utf-8')

import argparse
import difflib
import json
import re
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ── Helpers ──────────────────────────────────────────────────────────────────

def read_csv_auto(path):
    """エンコーディングを自動判別して CSV を読み込む。"""
    for enc in ("utf-8-sig", "utf-8", "shift_jis", "cp932"):
        try:
            df = pd.read_csv(path, encoding=enc, dtype=str).fillna("")
            return df.apply(lambda col: col.str.strip() if col.dtype == object else col)
        except (UnicodeDecodeError, Exception):
            continue
    raise ValueError("CSVファイルの読み込みに失敗しました: {}".format(path))


def find_col(df, candidates):
    """候補列名リストから最初にマッチした列名を返す。なければ None。"""
    for c in candidates:
        if c in df.columns:
            return c
    # 部分一致フォールバック
    for c in candidates:
        matches = [col for col in df.columns if c in col]
        if matches:
            return matches[0]
    return None


def find_id_col(df, override=""):
    """受付番号列を選ぶ。--col-id の明示指定 > 「受付番号(数値)」 > 「受付番号」等の順。
    「受付番号」と「受付番号(数値)」が併存する場合に前者を拾わないようにする
    （カッコの全角半角・空白の違いは無視する）。"""
    if override and override in df.columns:
        return override
    for col in df.columns:
        if re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(col))) == "受付番号(数値)":
            return col
    return find_col(df, ["受付番号", "受付No", "No", "番号", "ID"])


_TIMESTAMP_RE = re.compile(
    r"(\d{4})\s*[/\-.年]\s*(\d{1,2})\s*[/\-.月]\s*(\d{1,2})\s*日?"
    r"(?:[T\s]*(?:午前|午後|AM|PM)?\s*(\d{1,2}):(\d{1,2})(?::(\d{1,2})(\.\d+)?)?)?",
    re.IGNORECASE)


def parse_timestamp(val):
    """回答日時を1件ずつ解析する（列内の書式混在・午前/午後表記に対応）。
    同じフォーム内の比較に使うため、GMT+9等のタイムゾーン表記は無視する。
    解析できなければ NaT を返す。"""
    v = unicodedata.normalize("NFKC", str(val)).strip()
    m = _TIMESTAMP_RE.match(v)
    try:
        if m:
            year, month, day, hour, minute, sec, frac = m.groups()
            hour = int(hour or 0)
            if re.search(r"午後|PM", v, re.IGNORECASE) and hour < 12:
                hour += 12
            elif re.search(r"午前|AM", v, re.IGNORECASE) and hour == 12:
                hour = 0
            return pd.Timestamp(year=int(year), month=int(month), day=int(day), hour=hour,
                                minute=int(minute or 0), second=int(sec or 0),
                                microsecond=int(float(frac or 0) * 1000000))
        ts = pd.to_datetime(v, errors="coerce")
        return ts if pd.isna(ts) else ts.tz_localize(None)
    except (ValueError, OverflowError):
        return pd.NaT


def drop_blank_ids(df, id_col, label):
    """受付番号が空欄の行は同じチームかどうか判定できないため、警告して除外する。"""
    blank = df[id_col].astype(str).str.strip() == ""
    if blank.any():
        print("WARNING: [{}] 受付番号が空欄の行を {} 件除外しました（データ{}行目）".format(
            label, int(blank.sum()), "・".join(str(i + 1) for i in df.index[blank])))
    return df[~blank]


def dedup_by_latest_timestamp(df, id_col, ts_col, label):
    """同じ受付番号の行が複数ある場合、最後に提出された1行だけを残す。
    タイムスタンプが最新の行を採用し、同時刻なら下にある行を採用する。
    タイムスタンプ列が無い、または解析できない日時を含む受付番号では、
    新旧を比較できないため最も下にある行を採用する。"""
    has_ts = ts_col is not None and ts_col in df.columns
    drop_idx, dup_ids, unreadable_ids = [], [], []
    for _, group in df.groupby(df[id_col].map(entry_id_key), sort=False):
        if len(group) == 1:
            continue
        keep = group.index[-1]
        if has_ts:
            parsed = [parse_timestamp(v) for v in group[ts_col]]
            if any(pd.isna(t) for t in parsed):
                unreadable_ids.append(group.at[keep, id_col])
            else:
                keep = max(zip(parsed, group.index))[1]
        dup_ids.append(group.at[keep, id_col])
        drop_idx.extend(i for i in group.index if i != keep)
    if dup_ids:
        print("[{}] 受付番号の重複を検出: {} 件（{}）→ 最後に提出された回答を採用し、{} 行を不採用".format(
            label, len(dup_ids), ", ".join(dup_ids), len(drop_idx)))
        if not has_ts:
            print("WARNING: [{}] タイムスタンプ列がないため、最も下の行を最後の回答とみなしました".format(label))
    if unreadable_ids:
        print("WARNING: [{}] 日時を読み取れない回答があるため、最も下の行を最後の回答とみなしました: {}".format(
            label, ", ".join(unreadable_ids)))
    return df.drop(index=drop_idx)


def normalize_entry_id(val):
    """受付番号列の書式ゆれ（「01 チーム名」等の余分な文字列付与）に対応し、
    先頭の数字部分だけを抽出する。数字が見つからなければ元の値をそのまま使う。"""
    v = str(val).strip()
    m = re.match(r"\s*(\d+)", v)
    return m.group(1) if m else v


def entry_id_key(val):
    """受付番号の照合用キー。「01」「1」「１」を同じ番号とみなす。"""
    v = unicodedata.normalize("NFKC", normalize_entry_id(val))
    return str(int(v)) if re.fullmatch(r"\d+", v) else v


PLACEHOLDER_TEAM_NAMES = {"", "未定", "tbd", "未確定", "調整中", "なし"}


def resolve_placeholder_name(name, entry_id):
    """出演者情報フォーム未提出等でチーム名が未定のまま複数チームがいると
    仮名が衝突するため、受付番号を付記した一意な仮名にする。"""
    n = str(name).strip()
    if n.lower() in PLACEHOLDER_TEAM_NAMES:
        return "未定(No.{})".format(entry_id)
    return n


def _cut_before_marker(val):
    """「チーム名/曲名」「チーム名（備考）」のような形式から、前半のチーム名候補を取り出す。"""
    m = re.search(r"[／/（(]", val)
    return (val[:m.start()].strip() or val) if m else val


# ── 掛け持ち欄の照合 ──────────────────────────────────────────────────────────
#
# 掛け持ち欄は自由記述のため「03 TEAM_A」「team_a」「03」等の揺れが起きる。
# 確実に1チームへ決まるものだけ自動修正し、推測が必要なものは元の記載を残して
# 「要確認」にする（誤った相手に直すと、本来の相手との間隔制約が静かに消えるため）。

ST_EXACT, ST_FIXED, ST_NONE, ST_CONFIRMED, ST_REVIEW = "一致", "自動修正", "空欄扱い", "確認済み", "要確認"

NO_SHARED_WORDS = {"なし", "無し", "無", "ナシ", "特になし", "特に無し", "ありません", "特にありません",
                   "掛け持ちなし", "掛け持ち無し", "なしです", "いません", "none", "n/a",
                   "-", "ー", "―", "—", "–", "×"}

NO_TEAM = "該当するチームがない"
_SEPARATOR = r"[,，、､;；・･\r\n]"
REVIEW_MARK = "【要確認】"
_MAX_READINGS = 16   # 読み方の組み合わせ爆発を防ぐ上限（2通り以上あれば要確認になる）

# 括弧内（備考）の区切り文字では分割しない
_SPLIT_RE = re.compile(r"((?:[（(][^（）()]*[）)]|[^,，、､;；・･\r\n])+)|([,，、､;；・･\r\n])")
_NUMBERED_RE = re.compile(
    r"^[(\[【]?\s*(?:受付番号|受付No\.?|No\.?|#)?\s*(\d+)\s*番?\s*[)\]】]?\s*[.:_\-]?\s*(.*)$",
    re.IGNORECASE | re.DOTALL)


def _match_key(s):
    """全角/半角・大文字小文字・空白・「、」と「,」の違いを無視した照合用キー。"""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(s))).lower().replace("、", ",")


_NONE_KEYS = {_match_key(w) for w in NO_SHARED_WORDS}


class SharedTeamResolver:
    """掛け持ち欄の記載を、出力対象のチーム名に照合する。

    teams: [(受付番号, チーム名), ...]（出力するチームのみ）
    excluded: 曲情報がない等で出力されないチーム（要確認の理由表示にだけ使う）
    overrides: {記入元の受付番号: {元の記載: チーム名 / チーム名のリスト / ""(除外)}}
    """

    def __init__(self, teams, excluded=(), overrides=None):
        self.names = {name for _, name in teams}
        self.by_id = {entry_id_key(i): name for i, name in teams}
        self.by_key = {}
        for _, name in teams:
            group = self.by_key.setdefault(_match_key(name), [])
            if name not in group:
                group.append(name)
        self.excluded_ids = {entry_id_key(i) for i, _ in excluded}
        self.excluded_keys = {_match_key(n) for _, n in excluded}
        self.overrides, self.used_overrides = {}, set()
        for entry_id, mapping in (overrides or {}).items():
            if not isinstance(mapping, dict):
                raise ValueError("受付番号「{}」の値は {{元の記載: チーム名}} の形で指定してください".format(entry_id))
            for raw, target in mapping.items():
                targets = target if isinstance(target, list) else [target]
                resolved = []
                for t in targets:
                    if t is None or str(t).strip() == "":
                        continue
                    status, names, _ = self._match(str(t).strip())
                    if status not in (ST_EXACT, ST_FIXED):
                        raise ValueError("「{}」に該当するチームがありません".format(t))
                    resolved.extend(names)
                self.overrides[(entry_id_key(entry_id), _match_key(raw))] = (resolved, entry_id, raw)

    # --- 1件の照合。(状態, チーム名リスト, 理由) を返す ---

    def _match_name(self, text):
        if text in self.names:
            return ST_EXACT, [text], ""
        group = self.by_key.get(_match_key(text), [])
        if len(group) == 1:
            return ST_FIXED, list(group), "全角半角・大文字小文字・空白・「、」と「,」の違い"
        if group:
            return ST_REVIEW, [], "表記違いの同名チームが複数ある"
        return None

    def _numbered(self, text):
        m = _NUMBERED_RE.match(unicodedata.normalize("NFKC", text).strip())
        return (entry_id_key(m.group(1)), m.group(2).strip()) if m else None

    def _match(self, text):
        hit = self._match_name(text)
        if hit:
            return hit
        if _match_key(text) in _NONE_KEYS:
            return ST_NONE, [], "掛け持ちなしの意味の記載"
        numbered = self._numbered(text)
        if numbered:
            num, rest = numbered
            owner = self.by_id.get(num)
            if owner and not rest:
                return ST_FIXED, [owner], "受付番号のみの記載"
            if owner and (_match_key(rest) == _match_key(owner) or (
                    owner.startswith("未定(No.") and rest.lower() in PLACEHOLDER_TEAM_NAMES)):
                return ST_FIXED, [owner], "受付番号つきの記載（番号とチーム名が一致）"
            if _match_key(rest) in self.by_key:
                return ST_REVIEW, [], ("受付番号とチーム名が別のチームを指している" if owner
                                       else "チーム名は一致するが、受付番号に該当するチームがない")
            if owner:
                return ST_REVIEW, [], "受付番号は実在するが、チーム名が一致しない"
            if num in self.excluded_ids:
                return ST_REVIEW, [], "曲情報がなく出力対象外のチームを指している"
        if _match_key(text) in self.excluded_keys:
            return ST_REVIEW, [], "曲情報がなく出力対象外のチームを指している"
        return ST_REVIEW, [], NO_TEAM

    def _match_spaced(self, text):
        """「TEAM_A TEAM_B」のような空白区切り。全体が余りなくチーム名に分かれる場合だけ採用する。"""
        words = text.split()
        names, i = [], 0
        while i < len(words):
            for j in range(len(words), i, -1):
                piece = " ".join(words[i:j])
                if j - i == 1 and piece not in self.names and re.fullmatch(
                        r"\d+", unicodedata.normalize("NFKC", piece)):
                    continue  # 「TEAM 3」の3等を受付番号と誤解しない
                status, found, _ = self._match(piece)
                if status in (ST_EXACT, ST_FIXED):
                    names.extend(found)
                    i = j
                    break
            else:
                break
        if words and i == len(words):
            return names
        numbers = [unicodedata.normalize("NFKC", w) for w in words]
        if len(words) > 1 and not self.names & set(words) and all(
                re.fullmatch(r"\d+", n) and entry_id_key(n) in self.by_id for n in numbers):
            return [self.by_id[entry_id_key(n)] for n in numbers]
        return None

    def _match_segment(self, text):
        first = self._match(text)
        if first[0] != ST_REVIEW:
            return first
        # 「チーム名/曲名」「チーム名（備考）」は前半で照合する
        head = _cut_before_marker(text)
        if head != text:
            status, names, reason = self._match(head)
            if status in (ST_EXACT, ST_FIXED):
                rest = text[text.index(head) + len(head):]
                mentioned = set()
                pieces = re.split(r"[／/（）(),，、､;；・･\r\n]", rest)
                for piece in pieces + re.split(r"[／/（）()]", rest):
                    if piece.strip():
                        s, found, _ = self._match(piece.strip())
                        if s in (ST_EXACT, ST_FIXED):
                            mentioned.update(found)
                if mentioned - set(names):
                    return ST_REVIEW, [], "1つの記載に複数のチームが含まれている"
                if reason == "受付番号のみの記載" and not mentioned:
                    return ST_REVIEW, [], "受付番号は実在するが、チーム名が一致しない"
                return ST_FIXED, names, "曲名・備考つきの記載" + ("／" + reason if reason else "")
            if reason != NO_TEAM:
                return ST_REVIEW, [], reason
            return first
        names = self._match_spaced(text)
        if names:
            return ST_FIXED, names, "空白区切りの複数記載"
        return first

    def candidates(self, text):
        """要確認の記載について、番号・名前・類似度から候補を最大3件返す。"""
        out = []
        texts = [text, _cut_before_marker(text)]
        for t in list(texts):
            numbered = self._numbered(t)
            if numbered:
                if numbered[0] in self.by_id:
                    out.append(self.by_id[numbered[0]])
                if numbered[1]:
                    texts.append(numbered[1])
        for t in texts:
            out.extend(self.by_key.get(_match_key(t), []))
        for t in texts:
            for key in difflib.get_close_matches(_match_key(t), list(self.by_key), n=3, cutoff=0.6):
                out.extend(self.by_key[key])
        return list(dict.fromkeys(out))[:3]

    # --- セル・行単位の照合 ---

    def _override(self, entry_id, text):
        key = (entry_id_key(entry_id), _match_key(text))
        if key not in self.overrides:
            return None
        self.used_overrides.add(key)
        return ST_CONFIRMED, list(self.overrides[key][0]), "ユーザー確認済みの指定"

    def _match_span(self, parts, start, end):
        """parts[start:end]（区切り文字を挟む場合もある）を1つの記載として照合する。"""
        text = "".join(parts[start:end]).strip()
        # 「花、鳥、風（曲名）」の備考は末尾にある場合だけ外す。途中にあるなら複数の記載が並んでいる
        if re.search(r"[／/（(]", "".join(parts[start:end - 1])):
            hit = self._match(text)
        else:
            hit = self._match_segment(text)
        if hit[0] == ST_REVIEW:
            # チーム名自体の先頭・末尾が区切り文字の場合（例:「Wow、」）
            for a, b in ((start, end + 1), (start - 1, end), (start - 1, end + 1)):
                if a >= 0 and b <= len(parts):
                    named = self._match_name("".join(parts[a:b]).strip())
                    if named and named[0] != ST_REVIEW:
                        return named
        return hit

    def _resolve_cell(self, entry_id, cell):
        """1セルを [(元の記載, 状態, チーム名リスト, 理由, 候補), ...] に分解する。"""
        parts = [m.group(0) for m in _SPLIT_RE.finditer(cell)]
        # 括弧が閉じていない等で拾えない文字があっても、内容を落とさない
        if "".join(parts) != cell:
            parts = [cell]
        tokens = [i for i, p in enumerate(parts) if p.strip() and not re.fullmatch(_SEPARATOR, p)]

        # ユーザー確認済みの指定を最優先で当て、残った区間だけを照合する
        out, i, begin = [], 0, 0
        while i < len(tokens):
            for j in range(len(tokens), i, -1):
                text = "".join(parts[tokens[i]:tokens[j - 1] + 1]).strip()
                hit = self._override(entry_id, text)
                if hit:
                    out.extend(self._resolve_tokens(parts, tokens[begin:i]))
                    out.append((text,) + hit + ([],))
                    i = begin = j
                    break
            else:
                i += 1
        out.extend(self._resolve_tokens(parts, tokens[begin:]))
        return out

    def _resolve_tokens(self, parts, tokens):
        """区切り文字で分けた断片の並びを、チーム名の一覧と照合しながらまとめ直す。

        チーム名自体が「、」「,」等を含む場合があるため、断片のあらゆるつなぎ方を照合する。
        余りなく読める方法が1通りなら採用し、2通り以上あれば要確認にする。"""
        n = len(tokens)

        def text_of(a, b):
            return "".join(parts[tokens[a]:tokens[b - 1] + 1]).strip()

        hits = {(a, b): self._match_span(parts, tokens[a], tokens[b - 1] + 1)
                for a in range(n) for b in range(a + 1, n + 1)}
        valid = {span: hit for span, hit in hits.items() if hit[0] != ST_REVIEW}

        items, a = [], 0   # items: (開始, 終了, 状態, チーム名リスト, 理由, 候補)
        while a < n:
            # 重なり合う照合結果をひとまとまりの範囲 [a, end) として扱う
            end, k = a + 1, a
            while k < end:
                end = max([end] + [y for x, y in valid if x == k])
                k += 1
            # 範囲を余りなく読む方法を、チーム名の集合ごとに集める
            readings = {a: {frozenset(): []}}
            for k in range(a + 1, end + 1):
                found = {}
                for (x, y), hit in valid.items():
                    if y == k and x in readings:
                        for names, spans in readings[x].items():
                            found.setdefault(names | frozenset(hit[1]), spans + [(x, y)])
                readings[k] = dict(list(found.items())[:_MAX_READINGS])
            full = readings[end]
            if len(full) > 1:
                names = [t for spans in sorted(full.values(), key=len) for s in spans for t in valid[s][1]]
                items.append((a, end, ST_REVIEW, [], "区切り文字を含む1つのチーム名とも、複数のチームとも読める",
                              list(dict.fromkeys(names))))
            elif full:
                items.extend(s + tuple(valid[s]) + ([],) for s in next(iter(full.values())))
            else:
                # 余りが出る場合は、長く一致するものから採用し、残りを要確認にする
                k = a
                while k < end:
                    y = max([y for x, y in valid if x == k and y <= end] or [k + 1])
                    items.append((k, y) + tuple(hits[(k, y)]) + (None,))
                    k = y
            a = end

        items = self._group_fragments(items, text_of, hits)
        return [(text_of(x, y), status, names, reason,
                 self.candidates(text_of(x, y)) if status == ST_REVIEW and not cands else cands or [])
                for x, y, status, names, reason, cands in items]

    def _name_similarity(self, text):
        """区切り文字を含むチーム名のうち、最も近いものとの類似度を返す。"""
        texts = [text, _cut_before_marker(text)]
        texts += [num[1] for num in map(self._numbered, texts) if num and num[1]]
        return max([difflib.SequenceMatcher(None, _match_key(t), key).ratio()
                    for t in texts for key in self.by_key if re.search(_SEPARATOR, key)] or [0])

    def _group_fragments(self, items, text_of, hits):
        """「花、鳥、凧」のように、区切り文字を含むチーム名の誤記が断片に分かれたものを
        1件の要確認にまとめる。似たチーム名がない断片は、別々の要確認のまま残す。"""
        best = None
        for i in range(len(items)):
            for j in range(i + 2, len(items) + 1):
                group = items[i:j]
                # 確実に照合できた複数断片の名前や、候補の決まった要確認は崩さない
                if any(g[1] - g[0] > 1 for g in group):
                    break
                if all(g[2] != ST_REVIEW for g in group):
                    continue
                ratio = self._name_similarity(text_of(group[0][0], group[-1][1]))
                # 同点なら短いまとまりを優先し、無関係な記載を巻き込まない
                if ratio >= 0.6 and (best is None or (ratio, i - j) > best[0]):
                    best = ((ratio, i - j), i, j)
        if not best:
            return items
        _, i, j = best
        x, y = items[i][0], items[j - 1][1]
        reason = hits[(x, y)][2]
        if reason == NO_TEAM:
            reason = "区切り文字を含むチーム名の誤記の可能性がある"
        return (self._group_fragments(items[:i], text_of, hits) + [(x, y, ST_REVIEW, [], reason, None)]
                + self._group_fragments(items[j:], text_of, hits))

    def resolve_row(self, entry_id, own_name, cells):
        """1チーム分の掛け持ち欄を照合し、(出力文字列, 記録のリスト) を返す。"""
        values, records = [], []
        for cell in cells:
            cell = str(cell).strip()
            if not cell:
                continue
            for raw, status, names, reason, cands in self._resolve_cell(entry_id, cell):
                if own_name in names and status != ST_CONFIRMED:
                    # 自分自身への参照は後工程で黙って無視されるため、ここで確認を促す
                    status, reason = ST_REVIEW, "記入元と同じチームを指している"
                    names, cands = [], self.candidates(raw)
                if status == ST_REVIEW:
                    # 元の記載（やカンマで分かれた断片）が実在チーム名として通ると
                    # 後工程で止まらないため、その恐れがある場合は印を付ける
                    values.append(REVIEW_MARK + raw if raw in self.names or "," in raw else raw)
                else:
                    values.extend(names)
                if status != ST_EXACT:
                    cands = [c for c in cands if c != own_name]
                    records.append({"受付番号": entry_id, "チーム名": own_name, "セル": cell, "元の記載": raw,
                                    "状態": status, "修正後": ", ".join(names), "理由": reason,
                                    "候補": ", ".join(cands)})
        values = list(dict.fromkeys(values))
        joined = ", ".join(values)
        # 別々の「X」「Y」が、後工程で「X, Y」という1チームに読まれるのを防ぐ
        if any(", " in n and n in joined and n not in values for n in self.names):
            joined = ",".join(values)
        return joined, records

    def unused_overrides(self):
        return [(v[1], v[2]) for k, v in self.overrides.items() if k not in self.used_overrides]


def load_shared_overrides(arg):
    """--shared-overrides の値（JSON文字列、またはJSONファイルのパス）を読み込む。"""
    if not arg:
        return {}
    text = arg if arg.lstrip().startswith("{") else Path(arg).read_text(encoding="utf-8-sig")
    data = json.loads(text)
    if not isinstance(data, dict):
        raise ValueError("{受付番号: {元の記載: チーム名}} の形で指定してください")
    return data


NAME_SIMILARITY_THRESHOLD = 0.85   # これ以上似ていれば表記揺れの可能性として警告


def _normalize_name_for_compare(s):
    """全角/半角・大文字小文字・前後空白の違いを吸収した比較用文字列を返す。"""
    return unicodedata.normalize("NFKC", str(s)).strip().lower()


def find_similar_team_names(result_df, threshold=NAME_SIMILARITY_THRESHOLD):
    """チーム名欄の表記揺れ（別表記の同一チーム、または似すぎて紛らわしい別チーム）の
    可能性があるペアを (チームA, 受付番号A, チームB, 受付番号B, 類似度) のリストで返す。
    dance-setlistスキル側はチーム名を一意のキーとして扱うため、ここで検出しておかないと
    掛け持ち制約が静かに効かなくなる等の事故につながる。"""
    rows = [(str(r["チーム名"]).strip(), r["受付番号"]) for _, r in result_df.iterrows()
            if str(r["チーム名"]).strip()]
    norm = {name: _normalize_name_for_compare(name) for name, _ in rows}
    pairs = []
    for i in range(len(rows)):
        for j in range(i + 1, len(rows)):
            name_a, id_a = rows[i]
            name_b, id_b = rows[j]
            if name_a == name_b:
                continue
            na, nb = norm[name_a], norm[name_b]
            ratio = 1.0 if na == nb else difflib.SequenceMatcher(None, na, nb).ratio()
            if ratio >= threshold:
                pairs.append((name_a, id_a, name_b, id_b, ratio))
    return pairs


def find_duplicate_suspects(result_df):
    """曲名・アーティスト名が完全一致する行が複数の受付番号にまたがっている場合、
    重複申込の疑いとして検出する（氏名・メールは本スクリプトの入力に含まれないため、
    曲・アーティストの一致のみで判定する簡易版）。"""
    groups = {}
    for _, row in result_df.iterrows():
        key = (row["曲名"], row["アーティスト名"])
        if not key[0] and not key[1]:
            continue
        groups.setdefault(key, []).append(row["受付番号"])
    return {k: v for k, v in groups.items() if len(v) > 1}


# ── Excel Output ─────────────────────────────────────────────────────────────

HDR_FILL = PatternFill("solid", start_color="1F3864")
HDR_FONT = Font(color="FFFFFF", bold=True, name="Arial", size=11)
NOTE_FILL = PatternFill("solid", start_color="E8F4FD")
NOTE_FONT = Font(color="1A5276", italic=True, name="Arial", size=9)
REVIEW_FILL = PatternFill("solid", start_color="FFF2CC")
ALT_FILL  = PatternFill("solid", start_color="F5F5F5")
THIN = Side(style="thin", color="BBBBBB")

OUTPUT_COLS = ["受付番号", "チーム名", "曲名", "アーティスト名", "掛け持ちチーム", "希望時間帯"]
COL_WIDTHS  = [12, 18, 24, 20, 32, 14]
NOTE_TEXTS  = [
    "",
    "※ 必須",
    "※ 必須（Spotify検索）",
    "※ 必須（Spotify検索）",
    "掛け持ちメンバーがいる場合\n複数はカンマ区切り",
    "前半 / 後半 / 指定なし",
]


def bdr():
    return Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def neutralize_formula_cell(cell):
    """アーティスト名等が =LOVE のように =+-@ で始まると、Excel/openpyxlが
    数式と誤解釈して値が消えることがある。該当セルは明示的に文字列型にする。"""
    v = cell.value
    if isinstance(v, str) and v[:1] in ("=", "+", "-", "@"):
        cell.data_type = "s"


def write_excel(output_path, result_df, missing_ids, duplicate_suspects=None, similar_team_names=None,
                shared_records=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "出演チームリスト"

    # Header row
    for col, h in enumerate(OUTPUT_COLS, 1):
        c = ws.cell(1, col, h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bdr()
    ws.row_dimensions[1].height = 20

    # Data rows
    for i, row in enumerate(result_df.itertuples(index=False), 2):
        values = [row.受付番号, row.チーム名, row.曲名, row.アーティスト名, row.掛け持ちチーム, row.希望時間帯]
        for col, val in enumerate(values, 1):
            c = ws.cell(i, col, val)
            if i % 2 == 0:
                c.fill = ALT_FILL
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(
                horizontal="left" if col in (2, 3, 4, 5) else "center",
                vertical="center"
            )
            c.border = bdr()
            neutralize_formula_cell(c)
        ws.row_dimensions[i].height = 16

    # Notes row
    note_row = ws.max_row + 2
    for col, note in enumerate(NOTE_TEXTS, 1):
        c = ws.cell(note_row, col, note)
        c.fill = NOTE_FILL
        c.font = NOTE_FONT
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c.border = bdr()
    ws.row_dimensions[note_row].height = 48

    # Warning sheet for unmatched IDs
    if missing_ids:
        ws2 = wb.create_sheet("結合エラー")
        ws2.cell(1, 1, "結合できなかった受付番号")
        ws2.cell(1, 1).font = Font(bold=True, name="Arial")
        for i, mid in enumerate(missing_ids, 2):
            ws2.cell(i, 1, mid)
        ws2.column_dimensions["A"].width = 30

    # Warning sheet for suspected duplicate submissions
    if duplicate_suspects:
        ws3 = wb.create_sheet("重複疑いチェック")
        hdrs = ["曲名", "アーティスト名", "該当受付番号", "備考"]
        ws3.append(hdrs)
        for col in range(1, len(hdrs) + 1):
            c = ws3.cell(1, col)
            c.fill = HDR_FILL; c.font = HDR_FONT
            c.alignment = Alignment(horizontal="center"); c.border = bdr()
        for (song, artist), ids in duplicate_suspects.items():
            row = [song, artist, ", ".join(str(i) for i in ids),
                   "曲・アーティストが一致（氏名/メールは未照合）。出演者情報フォーム提出済みの方を正としてください"]
            ws3.append(row)
            ri = ws3.max_row
            for col in range(1, len(hdrs) + 1):
                c = ws3.cell(ri, col)
                c.fill = NOTE_FILL
                c.font = Font(name="Arial", size=10)
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                c.border = bdr()
                neutralize_formula_cell(c)
        widths = [24, 20, 24, 40]
        for i, w in enumerate(widths, 1):
            ws3.column_dimensions[get_column_letter(i)].width = w

    # Warning sheet for near-duplicate team names (表記揺れ)
    if similar_team_names:
        ws4 = wb.create_sheet("チーム名表記揺れチェック")
        hdrs = ["チーム名A", "受付番号A", "チーム名B", "受付番号B", "類似度", "備考"]
        ws4.append(hdrs)
        for col in range(1, len(hdrs) + 1):
            c = ws4.cell(1, col)
            c.fill = HDR_FILL; c.font = HDR_FONT
            c.alignment = Alignment(horizontal="center"); c.border = bdr()
        for name_a, id_a, name_b, id_b, ratio in similar_team_names:
            row = [name_a, id_a, name_b, id_b, "{:.0%}".format(ratio),
                   "同一チームの表記ゆれ、または紛らわしい別チームの可能性。要確認"]
            ws4.append(row)
            ri = ws4.max_row
            for col in range(1, len(hdrs) + 1):
                c = ws4.cell(ri, col)
                c.fill = NOTE_FILL
                c.font = Font(name="Arial", size=10)
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                c.border = bdr()
                neutralize_formula_cell(c)
        widths4 = [22, 12, 22, 12, 10, 40]
        for i, w in enumerate(widths4, 1):
            ws4.column_dimensions[get_column_letter(i)].width = w

    # 掛け持ち欄の自動修正・要確認の一覧（要確認を先頭にまとめる）
    if shared_records:
        ws5 = wb.create_sheet("掛け持ち照合チェック")
        hdrs = ["状態", "記入元の受付番号", "記入元チーム", "セル全体の記載", "元の記載", "修正後", "理由", "候補"]
        ws5.append(hdrs)
        for rec in sorted(shared_records, key=lambda r: r["状態"] != ST_REVIEW):
            ws5.append([rec["状態"], rec["受付番号"], rec["チーム名"], rec["セル"], rec["元の記載"],
                        rec["修正後"], rec["理由"], rec["候補"]])
        for ri, cells in enumerate(ws5.iter_rows(), 1):
            for c in cells:
                c.border = bdr()
                if ri == 1:
                    c.fill = HDR_FILL; c.font = HDR_FONT
                    c.alignment = Alignment(horizontal="center")
                    continue
                c.fill = REVIEW_FILL if cells[0].value == ST_REVIEW else NOTE_FILL
                c.font = Font(name="Arial", size=10)
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                neutralize_formula_cell(c)
        for i, w in enumerate([12, 18, 22, 32, 24, 24, 40, 32], 1):
            ws5.column_dimensions[get_column_letter(i)].width = w

    # Column widths (main sheet)
    for i, w in enumerate(COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(output_path)


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    p = argparse.ArgumentParser(description="申込CSV → dance-setlist 入力Excel 整形スクリプト")
    p.add_argument("--songs",  required=True,  help="曲情報CSVのパス（受付番号・曲名・アーティスト名）")
    p.add_argument("--teams",  required=True,  help="チーム情報CSVのパス（受付番号・チーム名・掛け持ち列・希望時間帯）")
    p.add_argument("--output", default="",     help="出力Excelのパス（省略時は自動命名）")
    # Column name overrides
    p.add_argument("--col-id",            default="",
                   help="受付番号列の名前（省略時: 受付番号(数値) → 受付番号 の順に自動検出）")
    p.add_argument("--col-song",          default="曲名")
    p.add_argument("--col-artist",        default="アーティスト名")
    p.add_argument("--col-team",          default="チーム名")
    p.add_argument("--col-pref",          default="希望時間帯")
    p.add_argument("--col-shared-prefix", default="掛け持ち",
                   help="掛け持ち列のプレフィックス（デフォルト: 掛け持ち）")
    p.add_argument("--col-timestamp", default="タイムスタンプ",
                   help="タイムスタンプ列の名前（デフォルト: タイムスタンプ）")
    p.add_argument("--shared-overrides", default="",
                   help="掛け持ち欄の確認結果。JSON文字列またはJSONファイルのパス。"
                        "例: '{\"05\": {\"TEAM_X\": \"TEAM_A\", \"TEAM_Y\": \"\"}}'"
                        "（記入元の受付番号 → 元の記載 → 正しいチーム名。空文字は除外、複数はリスト）")
    args = p.parse_args()
    try:
        shared_overrides = load_shared_overrides(args.shared_overrides)
    except (OSError, ValueError) as e:
        sys.exit("[ERROR] --shared-overrides を読み込めません: {}".format(e))

    # --- Load ---
    df_songs = read_csv_auto(args.songs)
    df_teams = read_csv_auto(args.teams)

    # --- Detect key columns ---
    id_col_s = find_id_col(df_songs, args.col_id)
    id_col_t = find_id_col(df_teams, args.col_id)
    song_col   = find_col(df_songs, [args.col_song,   "曲名", "楽曲名", "曲"])
    artist_col = find_col(df_songs, [args.col_artist, "アーティスト名", "アーティスト", "歌手"])
    team_col   = find_col(df_teams, [args.col_team,   "チーム名", "チーム", "団体名"])
    pref_col   = find_col(df_teams, [args.col_pref,   "希望時間帯", "希望", "時間帯"])
    ts_col_s   = find_col(df_songs, [args.col_timestamp, "タイムスタンプ", "Timestamp"])
    ts_col_t   = find_col(df_teams, [args.col_timestamp, "タイムスタンプ", "Timestamp"])

    for name, val in [("受付番号(曲情報)", id_col_s), ("受付番号(チーム情報)", id_col_t),
                       ("曲名", song_col), ("アーティスト名", artist_col), ("チーム名", team_col)]:
        if val is None:
            sys.exit("[ERROR] 列が見つかりません: {}".format(name))

    # --- 受付番号の書式ゆれ（「01 チーム名」等）を吸収し、先頭の数字だけに正規化 ---
    df_songs[id_col_s] = df_songs[id_col_s].apply(normalize_entry_id)
    df_teams[id_col_t] = df_teams[id_col_t].apply(normalize_entry_id)

    print("受付番号の列: 曲情報「{}」 / チーム情報「{}」".format(id_col_s, id_col_t))
    df_songs = drop_blank_ids(df_songs, id_col_s, "曲情報")
    df_teams = drop_blank_ids(df_teams, id_col_t, "チーム情報")

    # --- 同じ受付番号の回答は最後に提出されたものだけを採用 ---
    df_songs = dedup_by_latest_timestamp(df_songs, id_col_s, ts_col_s, "曲情報")
    df_teams = dedup_by_latest_timestamp(df_teams, id_col_t, ts_col_t, "チーム情報")

    # --- Detect shared-team columns ---
    shared_cols = [col for col in df_teams.columns if args.col_shared_prefix in col]
    if shared_cols:
        print("掛け持ち列を検出: {}".format(shared_cols))
    else:
        print("掛け持ち列なし（掛け持ちチーム列は空欄で出力します）")

    # 列名の付け替え前に、掛け持ち欄の値を行ごとにまとめておく
    df_teams["__shared__"] = [[row[c] for c in shared_cols] for _, row in df_teams.iterrows()]

    # --- Rename to canonical names ---
    df_songs = df_songs.rename(columns={id_col_s: "__id__", song_col: "曲名", artist_col: "アーティスト名"})
    df_teams = df_teams.rename(columns={id_col_t: "__id__", team_col: "チーム名"})
    if pref_col:
        df_teams = df_teams.rename(columns={pref_col: "希望時間帯"})
    else:
        df_teams["希望時間帯"] = ""

    # --- チーム名未定の申込は受付番号を付記した一意な仮名にする ---
    df_teams["チーム名"] = [resolve_placeholder_name(n, i)
                           for n, i in zip(df_teams["チーム名"], df_teams["__id__"])]

    # --- Join（「01」と「1」等の表記差は照合キーで吸収し、出力は曲情報側の表記を使う） ---
    df_songs["__key__"] = df_songs["__id__"].map(entry_id_key)
    df_teams["__key__"] = df_teams["__id__"].map(entry_id_key)
    songs_slim = df_songs[["__key__", "__id__", "曲名", "アーティスト名"]]
    teams_slim = df_teams[["__key__", "チーム名", "__shared__", "希望時間帯"]]

    merged = pd.merge(songs_slim, teams_slim, on="__key__", how="inner")

    # Detect unmatched
    matched_keys = set(merged["__key__"])
    missing_ids = sorted(i for d in (df_songs, df_teams)
                         for i, k in zip(d["__id__"], d["__key__"]) if k not in matched_keys)

    # --- 掛け持ち欄の照合（後工程に存在するチームだけを相手にするため、結合後に行う） ---
    excluded = [(i, n) for i, n, k in zip(df_teams["__id__"], df_teams["チーム名"], df_teams["__key__"])
                if k not in matched_keys]
    try:
        resolver = SharedTeamResolver(list(zip(merged["__id__"], merged["チーム名"])), excluded, shared_overrides)
    except ValueError as e:
        sys.exit("[ERROR] --shared-overrides の指定が正しくありません: {}".format(e))
    shared_values, shared_records = [], []
    for entry_id, name, cells in zip(merged["__id__"], merged["チーム名"], merged["__shared__"]):
        value, records = resolver.resolve_row(entry_id, name, cells)
        shared_values.append(value)
        shared_records.extend(records)
    merged["掛け持ちチーム"] = shared_values

    # Final column order
    result = merged.rename(columns={"__id__": "受付番号"})
    result = result[["受付番号", "チーム名", "曲名", "アーティスト名", "掛け持ちチーム", "希望時間帯"]].copy()
    result = result.reset_index(drop=True)

    # --- Output ---
    if args.output:
        out_path = args.output
    else:
        out_path = "setlist_input_{}.xlsx".format(datetime.now().strftime("%Y%m%d"))

    duplicate_suspects = find_duplicate_suspects(result)
    similar_team_names = find_similar_team_names(result)
    write_excel(out_path, result, missing_ids, duplicate_suspects, similar_team_names, shared_records)

    print("FORMATTER COMPLETE: {}".format(out_path))
    print("  {} チームを出力しました".format(len(result)))
    if missing_ids:
        print("WARNING: 結合できなかった受付番号 {} 件 → 「結合エラー」シートを確認してください".format(len(missing_ids)))
        for mid in missing_ids[:5]:
            print("  - {}".format(mid))
        if len(missing_ids) > 5:
            print("  ... 他 {} 件".format(len(missing_ids) - 5))
    if duplicate_suspects:
        print("WARNING: 重複申込の疑いが {} 組 → 「重複疑いチェック」シートを確認してください".format(
            len(duplicate_suspects)))
    if similar_team_names:
        print("WARNING: 表記揺れの可能性があるチーム名が {} 組 → 「チーム名表記揺れチェック」シートを確認してください。"
              "掛け持ちチーム欄に影響する場合、dance-setlistスキル実行時に制約が静かに無視される恐れがあります".format(
            len(similar_team_names)))
    def print_records(records):
        for rec in records:
            print("  - 受付番号{}「{}」の記載「{}」→ {}（{}）{}".format(
                rec["受付番号"], rec["チーム名"], rec["元の記載"], rec["修正後"] or
                ("未解決" if rec["状態"] == ST_REVIEW else "除外"), rec["理由"],
                " 候補: " + rec["候補"] if rec["候補"] else ""))

    review = [rec for rec in shared_records if rec["状態"] == ST_REVIEW]
    fixed = [rec for rec in shared_records if rec["状態"] != ST_REVIEW]
    if fixed:
        print("掛け持ち欄の修正 {} 件（「掛け持ち照合チェック」シートに記録）:".format(len(fixed)))
        print_records(fixed)
    for entry_id, raw in resolver.unused_overrides():
        print("WARNING: --shared-overrides の指定が使われませんでした（受付番号{}「{}」）。"
              "受付番号と元の記載を確認してください".format(entry_id, raw))
    if review:
        print("WARNING: 掛け持ち欄に要確認の記載が {} 件あります → 「掛け持ち照合チェック」シート".format(len(review)))
        print_records(review)
        print("次のステップ: 要確認の相手チームをユーザーに確認し、--shared-overrides で指定して再実行してください")
    else:
        print("次のステップ: このファイルを dance-setlist スキルの入力として使用できます")


if __name__ == "__main__":
    main()
