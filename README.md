# setlist_checker

ダンスイベントのセットリスト作成スキル `create-setlist`（[setlist_create_skills](https://github.com/naoto70100413-hub/setlist_create_skills)）が
生成したセットリストExcelを、独立した実装で検算・検証するスキル `check-setlist` を管理するリポジトリ。

```
check-setlist/
├── SKILL.md                  # スキル定義（トリガー・手順・検証ルール・出力シート）
├── scripts/check_setlist.py  # 検証本体（generate_setlist.py に依存しない独立実装）
└── tests/test_check_setlist.py
```

## 使い方

```bash
python3 check-setlist/scripts/check_setlist.py --input setlist.xlsx --output setlist_checked.xlsx
```

検証基準の既定値は `create-setlist` の最新 main（休憩10分以上・5分刻み、掛け持ち間隔40分）。
旧版の出力を検証する場合は `--break-grid-min 15 --shared-ideal-min 60` を付ける。

詳細は [check-setlist/SKILL.md](check-setlist/SKILL.md) を参照。

## テスト

```bash
python3 -m pytest check-setlist/tests -q
```
