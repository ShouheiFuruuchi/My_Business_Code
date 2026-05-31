"""
test_parser.py — EDINET CSV パーサーの受け入れテスト

合成 CSV（タブ区切り・UTF-16 想定）を使い:
  cur.revenue == 1646.03
  prev.revenue == 1509.10
  cur.operating_profit == 91.26
  連結優先（個別 1200億を採用しない）
  inventory == 200.0（instant コンテキスト）
  equity_ratio 50.5% → 0.505
"""
import sys
import os
import pytest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "ingestion"))

from edinet_client import parse_financials_csv


# ── 合成 CSV テキスト ────────────────────────────────────────────────
# 列: 要素ID\t項目名\tコンテキストID\t相対年度\t連結個別\t期間時点\tユニット\t単位\t値

SYNTHETIC_CSV = "\t".join([
    "要素ID", "項目名", "コンテキストID", "相対年度", "連結個別", "期間時点", "ユニット", "単位", "値"
]) + "\n" + "\n".join([
    # ── 売上高（連結）当期 ──
    "\t".join([
        "jpcrp030000-asr:NetSales",
        "売上高",
        "CurrentYearDuration_NonConsolidatedMember",   # 個別（劣後）
        "0", "個別", "duration", "JPY", "円",
        "120000000000",   # 1,200億 → 1200.00 億
    ]),
    "\t".join([
        "jpcrp030000-asr:NetSales",
        "売上高",
        "CurrentYearDuration",                         # 連結（優先）
        "0", "連結", "duration", "JPY", "円",
        "164603000000",   # 1,646.03億
    ]),
    # ── 売上高（連結）前期 ──
    "\t".join([
        "jpcrp030000-asr:NetSales",
        "売上高",
        "Prior1YearDuration",
        "-1", "連結", "duration", "JPY", "円",
        "150910000000",   # 1,509.10億
    ]),
    # ── 営業利益（連結）当期 ──
    "\t".join([
        "jpcrp030000-asr:OperatingIncome",
        "営業利益",
        "CurrentYearDuration",
        "0", "連結", "duration", "JPY", "円",
        "9126000000",    # 91.26億
    ]),
    # ── 棚卸資産（instant）当期 ──
    "\t".join([
        "jpcrp030000-asr:Inventories",
        "棚卸資産",
        "CurrentYearInstant",
        "0", "連結", "instant", "JPY", "円",
        "20000000000",   # 200.0億
    ]),
    # ── 自己資本比率（当期 / %形式）──
    "\t".join([
        "jpcrp030000-asr:EquityToAssetRatio",
        "自己資本比率",
        "CurrentYearInstant",
        "0", "連結", "instant", "pure", "無次元",
        "50.5",          # 50.5% → 0.505
    ]),
    # ── 自己資本比率（前期）──
    "\t".join([
        "jpcrp030000-asr:EquityToAssetRatio",
        "自己資本比率",
        "Prior1YearInstant",
        "-1", "連結", "instant", "pure", "無次元",
        "48.2",
    ]),
])


class TestParseFinancialsCSV:
    @pytest.fixture
    def parsed(self):
        return parse_financials_csv(SYNTHETIC_CSV)

    def test_cur_revenue(self, parsed):
        cur, prev = parsed
        assert cur.revenue == pytest.approx(1646.03, rel=1e-4), \
            f"当期売上={cur.revenue}, 期待=1646.03"

    def test_prev_revenue(self, parsed):
        cur, prev = parsed
        assert prev.revenue == pytest.approx(1509.10, rel=1e-4), \
            f"前期売上={prev.revenue}, 期待=1509.10"

    def test_cur_operating_profit(self, parsed):
        cur, prev = parsed
        assert cur.operating_profit == pytest.approx(91.26, rel=1e-4), \
            f"当期営利={cur.operating_profit}, 期待=91.26"

    def test_consolidated_priority(self, parsed):
        """個別 1200億を採用せず連結 1646.03億を優先すること"""
        cur, prev = parsed
        assert cur.revenue != pytest.approx(1200.0, rel=1e-4), \
            "個別値（1200億）が採用されている（連結優先が効いていない）"
        assert cur.revenue == pytest.approx(1646.03, rel=1e-4)

    def test_inventory_instant(self, parsed):
        """instant コンテキストの棚卸資産が取得できること"""
        cur, prev = parsed
        assert cur.inventory == pytest.approx(200.0, rel=1e-4), \
            f"棚卸資産={cur.inventory}, 期待=200.0"

    def test_equity_ratio_percent_conversion(self, parsed):
        """50.5 → 0.505 に変換されること（% → 比率）"""
        cur, prev = parsed
        assert cur.equity_ratio == pytest.approx(0.505, rel=1e-4), \
            f"自己資本比率={cur.equity_ratio}, 期待=0.505"

    def test_prev_equity_ratio(self, parsed):
        """前期自己資本比率が取得できること"""
        cur, prev = parsed
        assert prev.equity_ratio == pytest.approx(0.482, rel=1e-4)

    def test_missing_fields_are_none(self, parsed):
        """取得されなかった項目は None であること"""
        cur, prev = parsed
        assert cur.ec_sales is None
        assert cur.cash is None

    def test_none_value_handling(self):
        """値が '－' の行を None として扱うこと"""
        csv = "\t".join([
            "jpcrp030000-asr:NetSales", "売上高", "CurrentYearDuration",
            "0", "連結", "duration", "JPY", "円", "－"
        ])
        cur, prev = parse_financials_csv(csv)
        assert cur.revenue is None
