"""
test_scraper.py — IR スクレイパー抽出関数の受け入れテスト

合成テキスト「店舗数1,234店／出店30退店13／自社EC170億モール203億」から:
  店舗数: 1234
  純増: 17 (30-13)
  EC内訳: {"self": 170, "mall": 203}
"""
import sys
import os
import pytest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "ingestion"))

from ir_scraper import (
    extract_store_count,
    extract_net_store_change,
    extract_ec_breakdown,
)


# ── 合成テキスト ────────────────────────────────────────────────────

SAMPLE_TEXT_A = """
当期の店舗数1,234店となりました。
出店30退店13の結果、前期末比 純増17店となっています。
EC売上の内訳は、自社EC 170億 モール 203億 です。
"""

SAMPLE_TEXT_B = """
店舗数：1234店
出店 30店 退店 13店
自社EC：170億円 モール：203億円
"""

SAMPLE_TEXT_C = """
総店舗数 1,234
EC（自社）170億円 EC（モール）203億円
出店30/退店13
"""


class TestExtractStoreCount:
    def test_pattern_with_comma(self):
        assert extract_store_count(SAMPLE_TEXT_A) == 1234

    def test_pattern_colon(self):
        assert extract_store_count(SAMPLE_TEXT_B) == 1234

    def test_pattern_total(self):
        assert extract_store_count(SAMPLE_TEXT_C) == 1234

    def test_no_match_returns_none(self):
        assert extract_store_count("売上高は1,000億円でした。") is None


class TestExtractNetStoreChange:
    def test_net_store_from_pure_zoka(self):
        """「純増17店」を直接パース"""
        assert extract_net_store_change(SAMPLE_TEXT_A) == 17

    def test_net_store_from_open_close(self):
        """「出店30退店13」から差分を計算"""
        assert extract_net_store_change(SAMPLE_TEXT_B) == 17

    def test_slash_separator(self):
        """「出店30/退店13」スラッシュ区切り"""
        assert extract_net_store_change(SAMPLE_TEXT_C) == 17

    def test_net_decrease(self):
        """閉店が多い場合は負値を返す"""
        text = "出店5退店20"
        assert extract_net_store_change(text) == -15

    def test_no_match_returns_none(self):
        assert extract_net_store_change("売上高は1,000億円でした。") is None


class TestExtractEcBreakdown:
    def test_pattern_a(self):
        result = extract_ec_breakdown(SAMPLE_TEXT_A)
        assert result == {"self": 170.0, "mall": 203.0}

    def test_pattern_b(self):
        result = extract_ec_breakdown(SAMPLE_TEXT_B)
        assert result == {"self": 170.0, "mall": 203.0}

    def test_pattern_parenthesis(self):
        result = extract_ec_breakdown(SAMPLE_TEXT_C)
        assert result == {"self": 170.0, "mall": 203.0}

    def test_no_match_returns_none(self):
        assert extract_ec_breakdown("売上高は1,000億円でした。") is None

    def test_large_values(self):
        text = "自社EC 1,234億 モール 5,678億"
        result = extract_ec_breakdown(text)
        assert result == {"self": 1234.0, "mall": 5678.0}
