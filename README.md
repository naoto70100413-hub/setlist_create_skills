# claude-code-skills

Claude Code 用の自作スキル集。

## スキル一覧

`format-setlist-input`（申込 CSV の整形）→ `create-setlist`（出演順の決定）→ `export-setlist-excel`（Excel 書き出し）の順に使う。

### create-setlist

ダンスイベントのセットリスト・スケジュール表を自動作成する。

- 掛け持ちメンバーの制約・ブロック割り・休憩時間を考慮して出演順を最適化
- Spotify API で再生時間を自動取得
- 時刻と制約チェックの結果をデータ（JSON）で出力（Excelは作らない）
- Excel 上で行を入れ替えたファイルを読み込み、時刻と制約を再計算できる

### export-setlist-excel

create-setlist の結果データを、固定フォーマットの Excel に書き出す。

- 「セットリスト」「掛け持ちチェック」「共有用」「設定」の 4 シート構成（共有用は掛け持ち・備考を除いた出演者向け）
- 出演開始時間は数式のため、行の入れ替えや出演時間の変更に自動で追従
- 備考には守れなかった制約と人が確認すべき事項だけを記載（空欄＝確認不要）

### format-setlist-input

ダンスイベントの申込 CSV を create-setlist スキル用の入力 Excel に整形する。

- 曲情報 CSV とチーム情報 CSV の 2 ファイルを受け取り受付番号をキーに結合
- 掛け持ち列を自動統合して所定の 6 列 Excel を出力
- 掛け持ち列の表記揺れ（受付番号つき・全角半角違い等）を自動修正し、判断が必要なものは要確認として一覧化

## インストール

```bash
mkdir -p ~/.claude/skills
cp -r format-setlist-input create-setlist export-setlist-excel ~/.claude/skills/
```

## テスト

```bash
pip install pandas openpyxl requests ortools
python -m unittest discover -s tests -p "test_*.py" -v
```

`main` へのプッシュ・PR時に GitHub Actions (`.github/workflows/tests.yml`) で自動実行される。
