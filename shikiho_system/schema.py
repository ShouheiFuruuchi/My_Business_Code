"""
データモデル定義
Period: 1期分の財務データ（単位: 億円、比率は 0〜1）
Company: 企業メタ＋当期/前期 Period＋定性情報
"""
from __future__ import annotations
from dataclasses import dataclass, field
from typing import Optional


@dataclass
class Period:
    """1会計期間の財務データ。取得不能項目は None。"""
    revenue: Optional[float] = None            # 売上高（億円）
    operating_profit: Optional[float] = None   # 営業利益（億円）
    ec_sales: Optional[float] = None           # EC売上（億円）
    gross_profit: Optional[float] = None       # 売上総利益（億円）
    cost_of_sales: Optional[float] = None      # 売上原価（億円）
    inventory: Optional[float] = None          # 棚卸資産（億円）
    equity_ratio: Optional[float] = None       # 自己資本比率（0〜1）
    cash: Optional[float] = None               # 現預金（億円）
    investing_cf: Optional[float] = None       # 投資活動CF（億円）


@dataclass
class Company:
    """企業1社分の全データ。"""
    # ── メタ ──────────────────────────────
    name: str = ""
    ticker: str = ""
    market: str = ""
    fiscal_label: str = ""              # 例: "2025/3期"
    tags: list[str] = field(default_factory=list)
    is_benchmark: bool = False          # True = FUN（自社）= 偏差スコア母集団から除外
    is_dummy: bool = False              # True = デモ用架空データ

    # ── 財務 ──────────────────────────────
    cur: Optional[Period] = None        # 当期
    prev: Optional[Period] = None       # 前期

    # ── 方向性のみ判明する項目 ─────────────
    # キー: Period フィールド名、値: "up"/"down"/"up_slight"/"down_slight"
    trend_overrides: dict = field(default_factory=dict)

    # ── 構造/定性 ─────────────────────────
    net_store_change: Optional[int] = None       # 当期店舗純増数
    net_store_change_prev: Optional[int] = None  # 前期店舗純増数
    divested_unit: Optional[str] = None          # 売却・撤退事業名
    target: str = ""                             # ターゲット顧客像
    price_band: str = ""                         # 価格帯
    notes: list[str] = field(default_factory=list)  # 示唆・FUNへのメモ


# ── バリデーション ──────────────────────────────────────────────────

def validate(c: Company) -> list[str]:
    """
    最低要件（両期の revenue）を確認し、不足を警告リストで返す。
    致命エラーにしない = 部分出力を許容する。
    """
    warnings: list[str] = []

    if c.cur is None or c.cur.revenue is None:
        warnings.append(f"[{c.name}] 当期 revenue が未取得です（部分出力）")
    if c.prev is None or c.prev.revenue is None:
        warnings.append(f"[{c.name}] 前期 revenue が未取得です（YoY算出不可）")

    if c.is_dummy:
        warnings.append(f"[{c.name}] DUMMY データです。出力に [DUMMY] を表示します")
    if c.is_benchmark:
        warnings.append(f"[{c.name}] 基準（benchmark）企業です。偏差スコア母集団から除外します")

    return warnings
