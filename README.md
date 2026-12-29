# claude-code-skills

Claude Code 用の自作スキル集。

## スキル一覧

### create-setlist

ダンスイベントのセットリスト・スケジュール表を自動作成する。

- 掛け持ちメンバーの制約・ブロック割り・休憩時間を考慮して出演順を最適化
- Spotify API で再生時間を自動取得
- 時刻入りのスケジュール表を Excel で出力

### format-setlist-input

ダンスイベントの申込 CSV を create-setlist スキル用の入力 Excel に整形する。

- 曲情報 CSV とチーム情報 CSV の 2 ファイルを受け取り受付番号をキーに結合
- 掛け持ち列を自動統合して所定の 6 列 Excel を出力
- 掛け持ち列の表記揺れ（受付番号つき・全角半角違い等）を自動修正し、判断が必要なものは要確認として一覧化

## インストール

```bash
mkdir -p ~/.claude/skills
cp -r create-setlist format-setlist-input ~/.claude/skills/
```

## テスト

```bash
pip install pandas openpyxl requests ortools
python -m unittest discover -s tests -p "test_*.py" -v
```

`main` へのプッシュ・PR時に GitHub Actions (`.github/workflows/tests.yml`) で自動実行される。
