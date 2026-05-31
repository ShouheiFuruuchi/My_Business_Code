# 業界四季報システム（アパレル）

公開IR（決算）を入力すると、経営会議用の**企業別分析カード・業界ポジショニングマップ・インデックス・PPTX/PDF** を四半期ごとに自動生成します。

---

## 前提環境

- Python 3.11+
- 依存: `requests pdfplumber pytest python-pptx reportlab`
- EDINET API キー（無料。[EDINET](https://disclosure2.edinet-fsa.go.jp/) でアカウント作成後に取得）

```bash
pip install requests pdfplumber pytest python-pptx reportlab
export EDINET_API_KEY="your-key-here"
```

---

## ファイル構成

```
shikiho_system/
  schema.py              # データモデル（Period / Company / validate）
  engine.py              # 指標計算・単体評価・偏差スコア・アノマリー検知
  render.py              # HTML カード / SVG マップ / インデックス
  export.py              # PPTX / PDF 出力
  build.py               # 全社一括ビルド → out/
  run.py                 # 1社取得（EDINET + スクレイピング）
  data/seed.py           # 手入力ユニバース（初期値）
  ingestion/
    edinet_client.py     # L1: EDINET API v2
    ir_scraper.py        # L2: IR PDF スクレイピング
    edinet_adapter.py    # L1+L2 統合入口
  tests/
    test_engine.py       # エンジン受け入れテスト（UA基準値）
    test_parser.py       # EDINET CSV パーサーテスト
    test_scraper.py      # スクレイパー抽出テスト
  out/                   # 生成物（.gitignore 推奨）
```

---

## クイックスタート

### 手入力データで一括ビルド

```bash
cd shikiho_system
python build.py
# → out/cards.html  out/map.html  out/index.html  out/shikiho.pptx  out/cards.pdf
```

### 1社をEDINETから取得して追加

```bash
python run.py 7606 2025-06-01 2025-09-30 --pdf-url https://example.com/ir.pdf
# → out/7606_card.html
```

### テスト実行

```bash
python -m pytest tests/ -v
# 45 passed
```

---

## 四半期自動実行

### Linux（cron）

```cron
# 毎四半期末の翌月5日 8:00 に実行
0 8 5 4,7,10,1 * cd /path/to/shikiho_system && python build.py >> /var/log/shikiho.log 2>&1
```

### Windows（タスクスケジューラ）

```
プログラム: C:\Python311\python.exe
引数: C:\path\to\shikiho_system\build.py
開始: C:\path\to\shikiho_system
トリガー: 毎四半期（4月・7月・10月・1月 の第1月曜日 8:00）
```

---

## 設計原則

| 層 | 内容 | 実施者 |
|----|------|--------|
| 第1層 | 定量自動（本システム） | システム |
| 第2層 | 開示文脈・半自動補完（L2スクレイピング） | 担当者＋システム |
| 第3層 | 外部解釈・最終判断 | 担当者 |

- **数値を捏造しない**: 取得不能は `None`・「方向性のみ」・「算出不可」と明示
- **is_dummy=True**: デモ用架空データはカードに `[DUMMY]` 表示
- **is_benchmark=True**: FUN（自社）は偏差スコア母集団から除外
- **FUN財務**: `fun_finance.db` に差し替えた後に `build.py` を再実行すること

---

## 主要数式（engine.py）

```
売上成長率    = (当期 - 前期) / 前期
営業利益率    = 営業利益 / 売上高
EC比率        = EC売上 / 売上高
在庫回転率    = 売上原価 / 棚卸資産
偏差スコア    = 50 + 10 × (企業値 - 業界中央値) / σ（母標準偏差）
```

しきい値は `engine.py::SCORE_BANDS` に集約（変更箇所を一元管理）。
