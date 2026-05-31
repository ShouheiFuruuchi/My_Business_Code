"""
engine.py の受け入れテスト

UA 実データ基準値:
    revenue=1646.03（前1509.10）, op=91.26（前79.84）, ec=405.64（前373.07）
    → revenue_yoy=+9.07%  op_yoy=+14.30%  op_margin_cur=5.54%（前5.29%, Δ+0.25pt）
    → ec_yoy=+8.73%       ec_ratio_cur=24.64%（前24.72%, Δ−0.08pt）
    → アノマリー: R1(coen 売却) R3(EC頭打ち) を検知

偏差スコア（ダミー3社＋UAの4社母集団）:
    UA 成長性≈68, 収益性≈45
"""
import sys
import os
import pytest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from schema import Company, Period
from engine import (
    calc_metrics,
    evaluate_single,
    detect_anomalies,
    calc_deviation_scores,
    analyze,
)


# ── フィクスチャ ────────────────────────────────────────────────────

@pytest.fixture
def ua_company():
    """UA 実データ（2025/3期）"""
    return Company(
        name="ユナイテッドアローズ",
        ticker="7606",
        market="東証プライム",
        fiscal_label="2025/3期",
        tags=["セレクトショップ", "マルチブランド"],
        is_benchmark=False,
        is_dummy=False,
        cur=Period(
            revenue=1646.03,
            operating_profit=91.26,
            ec_sales=405.64,
            gross_profit=None,
            cost_of_sales=None,
            inventory=None,
            equity_ratio=None,
            cash=None,
            investing_cf=None,
        ),
        prev=Period(
            revenue=1509.10,
            operating_profit=79.84,
            ec_sales=373.07,
        ),
        divested_unit="coen",  # R1 発火用
    )


@pytest.fixture
def universe_with_dummies(ua_company):
    """
    UA + ダミー3社 の母集団（偏差スコア検証用）

    ダミー値の設計根拠（逆算）:
        4社の成長率 [1%, 3%, 4%, 9.07%]
            → 中央値=(3%+4%)/2=3.5%, σ≈3.07%
            → UA成長性偏差=50+10*(9.07%-3.5%)/3.07%≈68.1 ✓

        4社の利益率 [3%, 5.54%, 8%, 12%]
            → 中央値=(5.54%+8%)/2=6.77%, σ≈3.34%
            → UA収益性偏差=50+10*(5.54%-6.77%)/3.34%≈46.3 ✓
    """
    # DummyA: 成長率1%, 利益率3%
    dummy_a = Company(
        name="ダミーA社", ticker="D001", is_dummy=True,
        cur=Period(revenue=505.0, operating_profit=15.15, ec_sales=50.0),
        prev=Period(revenue=500.0, operating_profit=15.0, ec_sales=48.0),
    )
    # DummyB: 成長率3%, 利益率8%
    dummy_b = Company(
        name="ダミーB社", ticker="D002", is_dummy=True,
        cur=Period(revenue=824.0, operating_profit=65.92, ec_sales=120.0),
        prev=Period(revenue=800.0, operating_profit=64.0, ec_sales=115.0),
    )
    # DummyC: 成長率4%, 利益率12%
    dummy_c = Company(
        name="ダミーC社", ticker="D003", is_dummy=True,
        cur=Period(revenue=1248.0, operating_profit=149.76, ec_sales=200.0),
        prev=Period(revenue=1200.0, operating_profit=144.0, ec_sales=195.0),
    )
    return [ua_company, dummy_a, dummy_b, dummy_c]


# ── テスト: 派生指標（UA基準値） ────────────────────────────────────

class TestCalcMetrics:
    def test_revenue_yoy(self, ua_company):
        m = calc_metrics(ua_company)
        # (1646.03 - 1509.10) / 1509.10 = 0.09073... ≈ 9.07%
        assert m["revenue_yoy"] == pytest.approx(0.0907, abs=1e-3)

    def test_op_yoy(self, ua_company):
        m = calc_metrics(ua_company)
        # (91.26 - 79.84) / 79.84 = 0.14302... ≈ 14.30%
        assert m["op_yoy"] == pytest.approx(0.1430, abs=1e-3)

    def test_op_margin_cur(self, ua_company):
        m = calc_metrics(ua_company)
        # 91.26 / 1646.03 = 0.055441... ≈ 5.54%
        assert m["op_margin_cur"] == pytest.approx(0.0554, abs=1e-3)

    def test_op_margin_prev(self, ua_company):
        m = calc_metrics(ua_company)
        # 79.84 / 1509.10 = 0.052906... ≈ 5.29%
        assert m["op_margin_prev"] == pytest.approx(0.0529, abs=1e-3)

    def test_op_margin_delta(self, ua_company):
        m = calc_metrics(ua_company)
        # 5.54% - 5.29% = +0.25pt
        assert m["op_margin_delta"] == pytest.approx(0.0025, abs=5e-4)

    def test_ec_yoy(self, ua_company):
        m = calc_metrics(ua_company)
        # (405.64 - 373.07) / 373.07 = 0.08729... ≈ 8.73%
        assert m["ec_yoy"] == pytest.approx(0.0873, abs=1e-3)

    def test_ec_ratio_cur(self, ua_company):
        m = calc_metrics(ua_company)
        # 405.64 / 1646.03 = 0.24643... ≈ 24.64%
        assert m["ec_ratio_cur"] == pytest.approx(0.2464, abs=1e-3)

    def test_ec_ratio_prev(self, ua_company):
        m = calc_metrics(ua_company)
        # 373.07 / 1509.10 = 0.24721... ≈ 24.72%
        assert m["ec_ratio_prev"] == pytest.approx(0.2472, abs=1e-3)

    def test_ec_ratio_delta(self, ua_company):
        m = calc_metrics(ua_company)
        # 24.64% - 24.72% = −0.08pt
        assert m["ec_ratio_delta"] == pytest.approx(-0.0008, abs=5e-4)

    def test_none_propagation(self):
        """両期の一方が None なら YoY も None"""
        c = Company(
            name="テスト", ticker="T000",
            cur=Period(revenue=100.0),
            prev=Period(revenue=None),
        )
        m = calc_metrics(c)
        assert m["revenue_yoy"] is None


# ── テスト: アノマリー検知 ──────────────────────────────────────────

class TestDetectAnomalies:
    def test_r1_divested_unit(self, ua_company):
        m = calc_metrics(ua_company)
        flags = detect_anomalies(ua_company, m)
        codes = [f["code"] for f in flags]
        assert "R1" in codes, "R1（剥落事業リスク）が検知されること"

    def test_r3_ec_ceiling(self, ua_company):
        """EC成長率(8.73%) < 全体成長率(9.07%) → R3 発火"""
        m = calc_metrics(ua_company)
        flags = detect_anomalies(ua_company, m)
        codes = [f["code"] for f in flags]
        assert "R3" in codes, "R3（EC頭打ち）が検知されること"

    def test_r2_not_fired_without_data(self, ua_company):
        """在庫・出店データ無しでは R2 は発火しない"""
        m = calc_metrics(ua_company)
        flags = detect_anomalies(ua_company, m)
        codes = [f["code"] for f in flags]
        assert "R2" not in codes

    def test_r4_fires_when_cash_drops_and_investment_increases(self):
        c = Company(
            name="テスト", ticker="T001",
            cur=Period(revenue=100.0, operating_profit=5.0,
                       cash=10.0, investing_cf=-20.0),
            prev=Period(revenue=95.0, operating_profit=4.5,
                       cash=30.0),
        )
        m = calc_metrics(c)
        flags = detect_anomalies(c, m)
        codes = [f["code"] for f in flags]
        assert "R4" in codes

    def test_r2_fires_on_inventory_store_mismatch(self):
        c = Company(
            name="テスト", ticker="T002",
            cur=Period(revenue=100.0, operating_profit=5.0,
                       inventory=50.0),
            prev=Period(revenue=95.0, operating_profit=4.5,
                       inventory=40.0),
            net_store_change=5,
            net_store_change_prev=20,
        )
        m = calc_metrics(c)
        flags = detect_anomalies(c, m)
        codes = [f["code"] for f in flags]
        assert "R2" in codes


# ── テスト: 偏差スコア ─────────────────────────────────────────────

class TestDeviationScores:
    def test_ua_growth_score(self, universe_with_dummies):
        """UA の成長性偏差スコア ≈ 68（許容範囲 ±5）"""
        dev = calc_deviation_scores(universe_with_dummies)
        ua_scores = dev["7606"]["scores"]
        score = ua_scores.get("revenue_yoy")
        assert score is not None, "UAの成長性偏差スコアが算出されること"
        assert 63 <= score <= 73, f"UA成長性スコア={score:.1f} は68±5の範囲外"

    def test_ua_profitability_score(self, universe_with_dummies):
        """UA の収益性偏差スコア ≈ 45（許容範囲 ±5）"""
        dev = calc_deviation_scores(universe_with_dummies)
        ua_scores = dev["7606"]["scores"]
        score = ua_scores.get("op_margin_cur")
        assert score is not None, "UAの収益性偏差スコアが算出されること"
        assert 40 <= score <= 50, f"UA収益性スコア={score:.1f} は45±5の範囲外"

    def test_benchmark_excluded_from_pool(self, universe_with_dummies):
        """is_benchmark=True の企業は母集団から除外される"""
        bench = Company(
            name="FUN", ticker="FUN",
            is_benchmark=True,
            cur=Period(revenue=9999.0, operating_profit=999.0),
            prev=Period(revenue=1000.0, operating_profit=100.0),
        )
        universe = universe_with_dummies + [bench]
        dev = calc_deviation_scores(universe)
        # FUN が母集団に入ると中央値・σが大きく変わり UA スコアが極端になるはず
        # 除外されていれば UA スコアが想定範囲に留まる
        ua_score = dev["7606"]["scores"].get("revenue_yoy")
        assert ua_score is not None
        assert 63 <= ua_score <= 73, "benchmark 除外後も UA スコアが正常範囲"


# ── テスト: 単体評価 ─────────────────────────────────────────────

class TestEvaluateSingle:
    def test_ua_growth_label(self, ua_company):
        m = calc_metrics(ua_company)
        s = evaluate_single(ua_company, m)
        # 9.07% → "高"（0.05〜0.10）
        assert "高" in s["growth"]["label"]

    def test_ua_profitability_label(self, ua_company):
        m = calc_metrics(ua_company)
        s = evaluate_single(ua_company, m)
        # 5.54% → "中"（0.03〜0.06）。かつ利益率改善 → "中（改善）"
        assert "中" in s["profitability"]["label"]
        assert s["profitability"]["improved"] is True

    def test_missing_equity_ratio_uses_trend(self):
        c = Company(
            name="テスト", ticker="T003",
            cur=Period(revenue=100.0, operating_profit=5.0),
            prev=Period(revenue=90.0),
            trend_overrides={"equity_ratio": "up"},
        )
        m = calc_metrics(c)
        s = evaluate_single(c, m)
        assert "up" in s["safety"]["label"]

    def test_analyze_returns_full_structure(self, ua_company):
        result = analyze(ua_company)
        assert "company" in result
        assert "metrics" in result
        assert "scores" in result
        assert "flags" in result
        assert result["name"] == "ユナイテッドアローズ"
