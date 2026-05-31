"""
L1 — EDINET API v2 クライアント

仕様準拠（2026-05時点）:
  ベース     : https://api.edinet-fsa.go.jp/api/v2
  書類一覧   : GET /documents.json?date=YYYY-MM-DD&type=2&Subscription-Key=KEY
  書類取得   : GET /documents/{docID}?type=5&Subscription-Key=KEY
               → XBRL→CSV 変換 ZIP（type=5）
  CSV形式    : UTF-16・タブ区切り
               列: 要素ID/項目名/コンテキストID/相対年度/連結個別/期間時点/ユニット/単位/値
"""
from __future__ import annotations
import io
import os
import time
import zipfile
from datetime import date, timedelta
from typing import Optional

import requests

from schema import Period

EDINET_BASE = "https://api.edinet-fsa.go.jp/api/v2"

# EDINET docTypeCode
DOC_TYPE_YUHO = "120"       # 有価証券報告書
DOC_TYPE_HANKI = "160"      # 半期報告書

# 要素ID→フィールド対応（末尾一致で判定。名前空間prefix の揺れに対応）
_FIELD_PATTERNS: dict[str, list[str]] = {
    "revenue": [
        "NetSalesSummaryOfBusinessResults",
        "NetSales",
        "RevenueIFRSSummaryOfBusinessResults",
        "RevenueIFRS",
        "OperatingRevenue1SummaryOfBusinessResults",
    ],
    "operating_profit": [
        "OperatingIncomeSummaryOfBusinessResults",
        "OperatingIncome",
        "OperatingProfitLossIFRS",
    ],
    "gross_profit": ["GrossProfit"],
    "cost_of_sales": ["CostOfSales"],
    "inventory": ["Inventories", "MerchandiseAndFinishedGoods"],
    "cash": ["CashAndCashEquivalents", "CashAndDeposits"],
    "investing_cf": ["NetCashProvidedByUsedInInvestingActivities"],
    "equity_ratio": [
        "CapitalAdequacyRatioSummaryOfBusinessResults",
        "EquityToAssetRatio",
    ],
}

# コンテキストID → 当期/前期の判定
# CurrentYear* → 当期, Prior1Year* → 前期
# NonConsolidated を含む文脈は劣後（連結優先）

_SESSION = requests.Session()
_SESSION.headers.update({"User-Agent": "shikiho-system/1.0 (private-research)"})


def _api_key() -> str:
    key = os.environ.get("EDINET_API_KEY", "")
    if not key:
        raise EnvironmentError(
            "環境変数 EDINET_API_KEY が未設定です。"
            "EDINET でアカウント作成後にAPIキーを取得してください。"
        )
    return key


# ── 書類一覧検索 ────────────────────────────────────────────────────

def find_document(
    sec_code: str,
    date_from: str,
    date_to: str,
    doc_types: list[str] | None = None,
    sleep_sec: float = 0.5,
) -> Optional[dict]:
    """
    期間内を日次走査し、対象会社の最初の該当書類情報を返す。

    Parameters
    ----------
    sec_code : str
        4桁ティッカー（例: "7606"）。API では末尾0の5桁で照合。
    date_from : str
        開始日 "YYYY-MM-DD"
    date_to : str
        終了日 "YYYY-MM-DD"
    doc_types : list[str]
        書類種別コード（デフォルト: ["120", "160"]）

    Returns
    -------
    dict or None
        該当書類の情報辞書、またはNone
    """
    if doc_types is None:
        doc_types = [DOC_TYPE_YUHO, DOC_TYPE_HANKI]

    # 5桁コードに正規化（例: "7606" → "76060"）
    sec_code_5 = sec_code.ljust(5, "0")[:5] if len(sec_code) == 4 else sec_code

    key = _api_key()
    d = date.fromisoformat(date_from)
    end = date.fromisoformat(date_to)

    while d <= end:
        date_str = d.isoformat()
        url = f"{EDINET_BASE}/documents.json"
        try:
            resp = _SESSION.get(
                url,
                params={"date": date_str, "type": 2, "Subscription-Key": key},
                timeout=30,
            )
            resp.raise_for_status()
            data = resp.json()
        except Exception as e:
            print(f"  [WARN] {date_str} 書類一覧取得失敗: {e}")
            d += timedelta(days=1)
            time.sleep(sleep_sec)
            continue

        for doc in data.get("results", []):
            if (
                doc.get("secCode") == sec_code_5
                and doc.get("docTypeCode") in doc_types
            ):
                return doc

        d += timedelta(days=1)
        time.sleep(sleep_sec)

    return None


# ── ZIP ダウンロード・CSV 抽出 ───────────────────────────────────────

def download_csv_zip(doc_id: str) -> bytes:
    """EDINET から type=5 の ZIP バイト列を取得する。"""
    key = _api_key()
    url = f"{EDINET_BASE}/documents/{doc_id}"
    resp = _SESSION.get(
        url,
        params={"type": 5, "Subscription-Key": key},
        timeout=60,
    )
    resp.raise_for_status()
    return resp.content


def extract_csv_text(zip_bytes: bytes) -> str:
    """
    ZIP から最初の CSV ファイルを取り出しテキストとして返す。
    エンコード: UTF-16 優先、失敗時は cp932 フォールバック。
    """
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        csv_names = [n for n in zf.namelist() if n.lower().endswith(".csv")]
        if not csv_names:
            raise ValueError("ZIP内に CSV ファイルが見つかりません")
        raw = zf.read(csv_names[0])

    for enc in ("utf-16", "cp932", "utf-8"):
        try:
            return raw.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue

    raise ValueError("CSV のエンコードを判別できませんでした")


# ── CSV パース ─────────────────────────────────────────────────────

def _ends_with_any(element_id: str, patterns: list[str]) -> bool:
    """名前空間prefix を除いた末尾一致で判定する。"""
    # EDINET の要素IDは "jpcrp030000-asr_E01234-000:NetSales" のような形式
    # コロン以降またはそのまま末尾一致
    bare = element_id.rsplit(":", 1)[-1]
    for pat in patterns:
        if bare.endswith(pat):
            return True
    return False


def _is_current(ctx_id: str) -> Optional[bool]:
    """
    コンテキストID から当期/前期を判定。
    CurrentYear* → True, Prior1Year* → False, それ以外 → None
    """
    u = ctx_id.upper()
    if "CURRENTYEAR" in u:
        return True
    if "PRIOR1YEAR" in u:
        return False
    return None


def _is_consolidated(ctx_id: str) -> bool:
    """非連結（NonConsolidated）を含む場合 False。連結優先。"""
    return "NONCONSOLIDATED" not in ctx_id.upper()


def _parse_value(raw: str) -> Optional[float]:
    """
    生値を float に変換。
    - 円→億円（/1e8, 小数2桁）
    - 比率は >1 なら % とみなし /100
    - "－" / 空文字列 → None
    """
    s = raw.strip()
    if not s or s in ("－", "-", "N/A", "―"):
        return None
    try:
        v = float(s.replace(",", ""))
    except ValueError:
        return None

    # 億円換算（1億未満は原単位が % や 倍率とみなす）
    if abs(v) >= 1e8:
        return round(v / 1e8, 2)
    if abs(v) > 1:
        return round(v / 100, 6)  # % → 比率
    return round(v, 6)


def parse_financials_csv(text: str) -> tuple[Period, Period]:
    """
    EDINET XBRL→CSV テキストをパースして (cur, prev) の Period ペアを返す。

    CSV 列順（タブ区切り）:
        要素ID / 項目名 / コンテキストID / 相対年度 / 連結個別 / 期間時点 / ユニット / 単位 / 値
    連結優先・当期優先でフィールドに代入する。
    """
    # フィールド × 連結有無 × 当期前期 のバッファ
    # {field: {is_cur: {is_consolidated: value}}}
    buf: dict[str, dict[bool, dict[bool, float]]] = {}

    lines = text.splitlines()
    header_skipped = False

    for line in lines:
        if not line.strip():
            continue

        cols = line.split("\t")
        if len(cols) < 9:
            continue

        element_id = cols[0].strip()
        ctx_id = cols[2].strip()
        value_str = cols[8].strip()

        # ヘッダー行スキップ（要素IDが文字列ラベルの場合）
        if not header_skipped:
            header_skipped = True
            if element_id in ("要素ID", "ElementID", "element_id"):
                continue

        # どのフィールドか判定
        matched_field = None
        for field, patterns in _FIELD_PATTERNS.items():
            if _ends_with_any(element_id, patterns):
                matched_field = field
                break
        if matched_field is None:
            continue

        is_cur = _is_current(ctx_id)
        if is_cur is None:
            continue

        is_cons = _is_consolidated(ctx_id)
        v = _parse_value(value_str)
        if v is None:
            continue

        buf.setdefault(matched_field, {}).setdefault(is_cur, {})[is_cons] = v

    def _pick(field: str, is_cur: bool) -> Optional[float]:
        """連結優先で値を取り出す。"""
        d = buf.get(field, {}).get(is_cur, {})
        if True in d:
            return d[True]   # 連結値
        if False in d:
            return d[False]  # 個別値（連結が無い場合）
        return None

    cur = Period(
        revenue=_pick("revenue", True),
        operating_profit=_pick("operating_profit", True),
        gross_profit=_pick("gross_profit", True),
        cost_of_sales=_pick("cost_of_sales", True),
        inventory=_pick("inventory", True),
        cash=_pick("cash", True),
        investing_cf=_pick("investing_cf", True),
        equity_ratio=_pick("equity_ratio", True),
    )
    prev = Period(
        revenue=_pick("revenue", False),
        operating_profit=_pick("operating_profit", False),
        gross_profit=_pick("gross_profit", False),
        cost_of_sales=_pick("cost_of_sales", False),
        inventory=_pick("inventory", False),
        cash=_pick("cash", False),
        investing_cf=_pick("investing_cf", False),
        equity_ratio=_pick("equity_ratio", False),
    )

    return cur, prev
