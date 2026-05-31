"""
指標計算・単体評価・偏差スコア・アノマリー検知

設計原則:
  - 数式としきい値をコードに明示する（感覚論を排除）
  - 「検知（システム）と判断（人）」を分離した文言
  - データ不足は None を伝播させ、算出不可と明示する
"""
from __future__ import annotations
import math
from typing import Optional
from schema import Company, Period


# ══════════════════════════════════════════════════════════
# 1. 派生指標の計算
# ══════════════════════════════════════════════════════════

def safe_div(numerator: Optional[float], denominator: Optional[float]) -> Optional[float]:
    """ゼロ除算・None を安全に処理。"""
    if numerator is None or denominator is None or denominator == 0:
        return None
    return numerator / denominator


def calc_metrics(c: Company) -> dict:
    """
    派生指標を計算して辞書で返す。

    数式:
        売上成長率     = (当期売上 − 前期売上) / 前期売上
        営業利益率     = 営業利益 / 売上高
        EC比率         = EC売上 / 売上高
        在庫回転率     = 売上原価 / 棚卸資産  （回/年）
        EC売上成長率   = (当期EC − 前期EC) / 前期EC
        利益率変化     = 当期利益率 − 前期利益率
    """
    cur = c.cur or Period()
    prev = c.prev or Period()

    revenue_yoy = safe_div(
        (cur.revenue - prev.revenue) if (cur.revenue is not None and prev.revenue is not None) else None,
        prev.revenue,
    )

    op_margin_cur = safe_div(cur.operating_profit, cur.revenue)
    op_margin_prev = safe_div(prev.operating_profit, prev.revenue)
    op_margin_delta = (
        (op_margin_cur - op_margin_prev)
        if (op_margin_cur is not None and op_margin_prev is not None)
        else None
    )

    op_yoy = safe_div(
        (cur.operating_profit - prev.operating_profit)
        if (cur.operating_profit is not None and prev.operating_profit is not None)
        else None,
        prev.operating_profit,
    )

    ec_ratio_cur = safe_div(cur.ec_sales, cur.revenue)
    ec_ratio_prev = safe_div(prev.ec_sales, prev.revenue)
    ec_ratio_delta = (
        (ec_ratio_cur - ec_ratio_prev)
        if (ec_ratio_cur is not None and ec_ratio_prev is not None)
        else None
    )

    ec_yoy = safe_div(
        (cur.ec_sales - prev.ec_sales)
        if (cur.ec_sales is not None and prev.ec_sales is not None)
        else None,
        prev.ec_sales,
    )

    # 在庫回転率 = 売上原価 / 棚卸資産
    inventory_turnover = safe_div(cur.cost_of_sales, cur.inventory)

    return {
        "revenue_yoy": revenue_yoy,
        "op_yoy": op_yoy,
        "op_margin_cur": op_margin_cur,
        "op_margin_prev": op_margin_prev,
        "op_margin_delta": op_margin_delta,
        "ec_yoy": ec_yoy,
        "ec_ratio_cur": ec_ratio_cur,
        "ec_ratio_prev": ec_ratio_prev,
        "ec_ratio_delta": ec_ratio_delta,
        "inventory_turnover": inventory_turnover,
    }


# ══════════════════════════════════════════════════════════
# 2. 単体評価（絶対基準バンド）
# ══════════════════════════════════════════════════════════

# しきい値・ラベルを定数として集約（変更箇所を一元管理）
SCORE_BANDS = {
    "growth": [
        (0.10, "非常に高"),
        (0.05, "高"),
        (0.03, "中"),
        (0.00, "やや低"),
        (None, "低"),
    ],
    "profitability": [
        (0.10, "非常に高"),
        (0.06, "高"),
        (0.03, "中"),
        (None, "低"),
    ],
    "safety": [
        (0.70, "非常に高"),
        (0.50, "高"),
        (0.30, "中"),
        (None, "低"),
    ],
    "inventory_turnover": [
        (6.0, "非常に高"),
        (4.0, "高"),
        (2.5, "中"),
        (None, "低"),
    ],
}

SCORE_TO_DOT = {
    "非常に高": 5,
    "高": 4,
    "中": 3,
    "やや低": 2,
    "低": 1,
}


def _band_label(value: float, bands: list) -> str:
    """値をバンドに当てはめてラベルを返す。"""
    for threshold, label in bands:
        if threshold is None or value >= threshold:
            return label
    return "低"


def evaluate_single(c: Company, metrics: dict) -> dict:
    """
    単体評価（絶対基準）を返す。

    各指標の評価軸:
        成長性  : 売上YoY のバンド（SCORE_BANDS["growth"]）
        収益性  : 営業利益率のバンド（SCORE_BANDS["profitability"]）＋改善フラグ
        安全性  : 自己資本比率のバンド（SCORE_BANDS["safety"]）
        効率性  : 在庫回転率のバンド（SCORE_BANDS["inventory_turnover"]）
                  回転率不明時は「在庫増 vs 売上増」で代替（warn フラグ付き）
    """
    scores = {}

    # ── 成長性 ──────────────────────────────
    rv = metrics["revenue_yoy"]
    if rv is not None:
        label = _band_label(rv, SCORE_BANDS["growth"])
        scores["growth"] = {"label": label, "dot": SCORE_TO_DOT[label], "value": rv}
    else:
        scores["growth"] = {"label": "算出不可", "dot": None, "value": None}

    # ── 収益性 ──────────────────────────────
    om = metrics["op_margin_cur"]
    if om is not None:
        label = _band_label(om, SCORE_BANDS["profitability"])
        improved = (metrics["op_margin_delta"] or 0) > 0
        if improved and label != "非常に高":
            label_display = f"{label}（改善）"
        else:
            label_display = label
        scores["profitability"] = {
            "label": label_display,
            "dot": SCORE_TO_DOT[label],
            "value": om,
            "improved": improved,
        }
    else:
        scores["profitability"] = {"label": "算出不可", "dot": None, "value": None}

    # ── 安全性 ──────────────────────────────
    er = c.cur.equity_ratio if c.cur else None
    # trend_override があれば方向を補足
    er_trend = c.trend_overrides.get("equity_ratio")
    if er is not None:
        label = _band_label(er, SCORE_BANDS["safety"])
        scores["safety"] = {
            "label": label,
            "dot": SCORE_TO_DOT.get(label, 3),
            "value": er,
        }
    elif er_trend:
        scores["safety"] = {
            "label": f"方向性のみ（{er_trend}）",
            "dot": None,
            "value": None,
        }
    else:
        scores["safety"] = {"label": "算出不可", "dot": None, "value": None}

    # ── 効率性 ──────────────────────────────
    it = metrics["inventory_turnover"]
    warn = False
    if it is not None:
        label = _band_label(it, SCORE_BANDS["inventory_turnover"])
        scores["efficiency"] = {
            "label": label,
            "dot": SCORE_TO_DOT.get(label, 3),
            "value": it,
            "warn": False,
        }
    else:
        # 代替: 在庫増 vs 売上増 で判定
        cur_inv = c.cur.inventory if c.cur else None
        prev_inv = c.prev.inventory if c.prev else None
        rv = metrics["revenue_yoy"]
        if cur_inv is not None and prev_inv is not None and prev_inv > 0:
            inv_growth = (cur_inv - prev_inv) / prev_inv
            if rv is not None and inv_growth > rv:
                label = "低（在庫増 > 売上増）"
                dot = 2
            else:
                label = "中（在庫増 ≦ 売上増）"
                dot = 3
            warn = True
        else:
            label = "算出不可"
            dot = None
            warn = True
        scores["efficiency"] = {"label": label, "dot": dot, "value": it, "warn": warn}

    return scores


# ══════════════════════════════════════════════════════════
# 3. 相対偏差スコア（業界内比較）
# ══════════════════════════════════════════════════════════
# 数式: 偏差 = 50 + 10 × (企業値 − 業界中央値) / σ
#       σ = 母標準偏差（n ≥ 2 かつ σ > 0 のときのみ算出）
# 基準（is_benchmark=True）は母集団から除外する

def calc_deviation_scores(universe: list[Company]) -> dict[str, dict]:
    """
    全社の偏差スコアを計算して返す。
    キー: company.ticker、値: {field: 偏差スコア or None}
    """
    # is_benchmark=True（自社FUN等）のみを母集団から除外する
    # is_dummy はデモ用架空データだが比較対象として母集団に含める
    pool = [c for c in universe if not c.is_benchmark]
    all_metrics = {c.ticker: calc_metrics(c) for c in universe}

    fields = ["revenue_yoy", "op_margin_cur"]
    field_label = {"revenue_yoy": "成長性", "op_margin_cur": "収益性"}

    # 母集団の値を収集
    pool_values: dict[str, list[float]] = {f: [] for f in fields}
    for c in pool:
        m = all_metrics[c.ticker]
        for f in fields:
            v = m.get(f)
            if v is not None:
                pool_values[f].append(v)

    # 統計量（中央値・母標準偏差）
    def median(lst: list[float]) -> float:
        s = sorted(lst)
        n = len(s)
        return (s[n // 2 - 1] + s[n // 2]) / 2 if n % 2 == 0 else s[n // 2]

    def pop_std(lst: list[float], med: float) -> float:
        return math.sqrt(sum((x - med) ** 2 for x in lst) / len(lst))

    stats: dict[str, dict] = {}
    for f in fields:
        vals = pool_values[f]
        if len(vals) >= 2:
            med = median(vals)
            std = pop_std(vals, med)
            stats[f] = {"median": med, "std": std, "n": len(vals)}
        else:
            stats[f] = None  # 算出不可（n < 2）

    # 各社のスコアを計算
    result: dict[str, dict] = {}
    for c in universe:
        m = all_metrics[c.ticker]
        company_scores: dict[str, Optional[float]] = {}
        for f in fields:
            s = stats.get(f)
            v = m.get(f)
            if s is None:
                company_scores[f] = None  # n < 2
            elif v is None:
                company_scores[f] = None  # 値不明
            elif s["std"] == 0:
                company_scores[f] = 50.0  # 全員同値
            else:
                company_scores[f] = 50 + 10 * (v - s["median"]) / s["std"]
        result[c.ticker] = {
            "scores": company_scores,
            "stats": {f: stats[f] for f in fields},
            "labels": field_label,
        }

    return result


# ══════════════════════════════════════════════════════════
# 4. アノマリー検知
# ══════════════════════════════════════════════════════════

def detect_anomalies(c: Company, metrics: dict) -> list[dict]:
    """
    データ駆動のアノマリーを検知してフラグリストを返す。

    各フラグは {code, label, detail} を持つ。
    文言は「検知（システム）と判断（人）」を分離している。
    最終解釈は担当者が行うこと。
    """
    flags: list[dict] = []
    cur = c.cur or Period()
    prev = c.prev or Period()

    # R1: 剥落事業リスク
    if c.divested_unit:
        flags.append({
            "code": "R1",
            "label": "剥落事業リスク",
            "detail": (
                f"「{c.divested_unit}」の売却・撤退を検知。"
                "来期以降の収益剥落幅・利益率構造の変化を人手で精査してください。"
            ),
        })

    # R2: 在庫×出店の不一致
    nsc = c.net_store_change
    nsc_prev = c.net_store_change_prev
    cur_inv = cur.inventory
    prev_inv = prev.inventory
    rv = metrics.get("revenue_yoy")

    if cur_inv is not None and prev_inv is not None and prev_inv > 0:
        inv_grew = cur_inv > prev_inv
        store_decel = (nsc is not None and nsc_prev is not None and nsc < nsc_prev)
        if inv_grew and store_decel:
            flags.append({
                "code": "R2",
                "label": "在庫×出店不一致",
                "detail": (
                    f"棚卸資産が増加（{prev_inv:.1f}→{cur_inv:.1f}億円）しているにもかかわらず、"
                    f"出店純増が前期比減速（{nsc_prev}→{nsc}店）を検知。"
                    "季節在庫の滞留リスクを担当者が確認してください。"
                ),
            })

    # R3: EC構成比の頭打ち
    ec_yoy = metrics.get("ec_yoy")
    if ec_yoy is not None and rv is not None:
        if ec_yoy < rv:
            flags.append({
                "code": "R3",
                "label": "EC構成比の頭打ち",
                "detail": (
                    f"EC売上成長率（{ec_yoy:.1%}）が全体成長率（{rv:.1%}）を下回りを検知。"
                    "EC比率の低下傾向が継続する可能性を担当者が評価してください。"
                ),
            })

    # R4: 投資先行でCF悪化
    cash_cur = cur.cash
    cash_prev = prev.cash
    inv_cf = cur.investing_cf

    if cash_cur is not None and cash_prev is not None and inv_cf is not None:
        cash_declined = cash_cur < cash_prev
        investment_increased = inv_cf < 0  # 支出超過
        if cash_declined and investment_increased:
            flags.append({
                "code": "R4",
                "label": "投資先行・CF悪化",
                "detail": (
                    f"現預金が減少（{cash_prev:.1f}→{cash_cur:.1f}億円）かつ"
                    f"投資CF がマイナス（{inv_cf:.1f}億円）を検知。"
                    "投資回収サイクルと財務余力を担当者が確認してください。"
                ),
            })

    return flags


# ══════════════════════════════════════════════════════════
# 5. 統合エントリポイント
# ══════════════════════════════════════════════════════════

def analyze(c: Company) -> dict:
    """
    1社を分析して結果辞書を返す。

    返却キー:
        company   : Company オブジェクト
        name      : 社名
        metrics   : 派生指標（calc_metrics の結果）
        scores    : 単体評価（evaluate_single の結果）
        flags     : アノマリーフラグリスト（detect_anomalies の結果）
    """
    metrics = calc_metrics(c)
    scores = evaluate_single(c, metrics)
    flags = detect_anomalies(c, metrics)
    return {
        "company": c,
        "name": c.name,
        "metrics": metrics,
        "scores": scores,
        "flags": flags,
    }


def analyze_universe(universe: list[Company]) -> tuple[list[dict], dict]:
    """
    全社を分析し（results, deviation_scores）を返す。
    deviation_scores は calc_deviation_scores の結果。
    """
    results = [analyze(c) for c in universe]
    deviation_scores = calc_deviation_scores(universe)
    return results, deviation_scores
