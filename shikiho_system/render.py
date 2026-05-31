"""
HTML 描画層

出力:
  - 企業別分析カード（HTML）
  - 業界ポジショニングマップ（SVG 埋め込み HTML）
  - インデックス（一覧 HTML）

デザイン方針（四季報トーン・AIっぽさを避ける）:
  フォント  : Noto Serif JP（日本語）/ Newsreader（数値）
  パレット  : 紙色 #f6f2e9 / インク #1c2230 / 正 #2f6b4f
              負 #9c3b2e / 注意 #9a6b16 / アクセント紺 #2b3a55
  構造      : 3重罫・small-caps 見出し・データ密度高め
"""
from __future__ import annotations
import html
import math
from typing import Optional
from schema import Company, Period
from engine import analyze, analyze_universe, calc_deviation_scores


# ══════════════════════════════════════════════════════════
# 共通ユーティリティ
# ══════════════════════════════════════════════════════════

PALETTE = {
    "paper": "#f6f2e9",
    "ink": "#1c2230",
    "pos": "#2f6b4f",
    "neg": "#9c3b2e",
    "warn": "#9a6b16",
    "accent": "#2b3a55",
    "gray": "#8a8a8a",
    "border": "#c8bfa0",
}

GOOGLE_FONTS = (
    "https://fonts.googleapis.com/css2?family=Noto+Serif+JP:wght@400;600;700"
    "&family=Newsreader:ital,wght@0,400;0,600;1,400&display=swap"
)

BASE_CSS = f"""
<style>
@import url('{GOOGLE_FONTS}');

*, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}

body {{
  background: {PALETTE['paper']};
  color: {PALETTE['ink']};
  font-family: 'Noto Serif JP', serif;
  font-size: 13px;
  line-height: 1.6;
}}

.card {{
  width: 820px;
  margin: 24px auto;
  border: 3px double {PALETTE['accent']};
  background: {PALETTE['paper']};
  padding: 0;
}}

.card-header {{
  background: {PALETTE['accent']};
  color: #fff;
  padding: 10px 16px 8px;
  border-bottom: 2px solid {PALETTE['border']};
}}

.card-header .company-name {{
  font-size: 18px;
  font-weight: 700;
  letter-spacing: 0.06em;
}}

.card-header .meta {{
  font-size: 11px;
  opacity: 0.82;
  letter-spacing: 0.04em;
}}

.card-header .one-line {{
  font-size: 12px;
  margin-top: 4px;
  font-style: italic;
  opacity: 0.9;
}}

.badge {{
  display: inline-block;
  font-size: 10px;
  padding: 1px 6px;
  border-radius: 2px;
  margin-right: 4px;
  font-variant: small-caps;
  letter-spacing: 0.08em;
}}

.badge-tag   {{ background: {PALETTE['accent']}; color: #dde; }}
.badge-dummy {{ background: {PALETTE['neg']};    color: #fff; }}
.badge-bench {{ background: {PALETTE['warn']};   color: #fff; }}

.section {{
  border-bottom: 1px solid {PALETTE['border']};
  padding: 10px 16px;
}}

.section:last-child {{ border-bottom: none; }}

.section-title {{
  font-size: 10px;
  font-variant: small-caps;
  letter-spacing: 0.15em;
  color: {PALETTE['accent']};
  border-bottom: 1px solid {PALETTE['border']};
  padding-bottom: 3px;
  margin-bottom: 6px;
}}

/* 業績表 */
table.perf {{
  width: 100%;
  border-collapse: collapse;
  font-family: 'Newsreader', serif;
  font-size: 12px;
}}
table.perf th {{
  background: {PALETTE['accent']}22;
  color: {PALETTE['accent']};
  text-align: center;
  padding: 3px 8px;
  font-size: 10px;
  font-variant: small-caps;
  letter-spacing: 0.08em;
  border: 1px solid {PALETTE['border']};
}}
table.perf td {{
  text-align: right;
  padding: 3px 10px;
  border: 1px solid {PALETTE['border']};
}}
table.perf td.label {{
  text-align: left;
  color: {PALETTE['accent']};
  font-size: 11px;
}}
.pos {{ color: {PALETTE['pos']}; font-weight: 600; }}
.neg {{ color: {PALETTE['neg']}; font-weight: 600; }}
.na  {{ color: {PALETTE['gray']}; font-style: italic; }}

/* ドット評価 */
.dot-row {{ display: flex; align-items: center; gap: 12px; margin: 3px 0; }}
.dot-label {{ width: 80px; font-size: 11px; color: {PALETTE['accent']}; }}
.dots {{ font-size: 14px; letter-spacing: 2px; }}
.dot-filled {{ color: {PALETTE['accent']}; }}
.dot-empty  {{ color: {PALETTE['border']}; }}
.dot-band   {{ font-size: 11px; color: {PALETTE['ink']}; margin-left: 4px; }}
.dot-warn   {{ font-size: 10px; color: {PALETTE['warn']}; margin-left: 4px; }}

/* 偏差スコア */
.dev-box {{
  background: {PALETTE['accent']}11;
  border: 1px dashed {PALETTE['border']};
  border-radius: 2px;
  padding: 6px 10px;
  font-size: 11px;
}}
.dev-score {{
  font-family: 'Newsreader', serif;
  font-size: 20px;
  font-weight: 600;
  color: {PALETTE['accent']};
}}

/* アノマリーフラグ */
.flag {{
  background: {PALETTE['warn']}18;
  border-left: 3px solid {PALETTE['warn']};
  padding: 5px 10px;
  margin: 4px 0;
  font-size: 11px;
}}
.flag .flag-code {{
  font-family: 'Newsreader', serif;
  font-weight: 600;
  color: {PALETTE['warn']};
  margin-right: 6px;
}}

/* ノート */
.note {{
  border-left: 2px solid {PALETTE['border']};
  padding: 3px 8px;
  margin: 3px 0;
  font-size: 11px;
  color: {PALETTE['ink']};
}}

/* フッター */
.card-footer {{
  background: {PALETTE['accent']}0a;
  border-top: 2px solid {PALETTE['border']};
  padding: 6px 16px;
  font-size: 10px;
  color: {PALETTE['gray']};
}}

/* インデックス表 */
table.index {{
  width: 100%;
  border-collapse: collapse;
  font-size: 12px;
}}
table.index th {{
  background: {PALETTE['accent']};
  color: #fff;
  padding: 5px 10px;
  text-align: left;
  font-size: 10px;
  font-variant: small-caps;
  letter-spacing: 0.08em;
}}
table.index td {{
  padding: 4px 10px;
  border-bottom: 1px solid {PALETTE['border']};
}}
table.index tr:nth-child(even) td {{
  background: {PALETTE['accent']}08;
}}

/* ポジショニングマップ */
.map-container {{
  width: 820px;
  margin: 24px auto;
  border: 3px double {PALETTE['accent']};
  padding: 16px;
  background: {PALETTE['paper']};
}}
.map-title {{
  font-size: 14px;
  font-weight: 700;
  color: {PALETTE['accent']};
  letter-spacing: 0.06em;
  margin-bottom: 10px;
  font-variant: small-caps;
}}
</style>
"""


def _pct(v: Optional[float], digits: int = 2) -> str:
    if v is None:
        return '<span class="na">―</span>'
    sign = "+" if v > 0 else ""
    css = "pos" if v > 0 else ("neg" if v < 0 else "")
    s = f"{sign}{v*100:.{digits}f}%"
    return f'<span class="{css}">{html.escape(s)}</span>' if css else html.escape(s)


def _oku(v: Optional[float]) -> str:
    if v is None:
        return '<span class="na">―</span>'
    return f"{v:,.2f}"


def _delta_pct(v: Optional[float]) -> str:
    if v is None:
        return '<span class="na">―</span>'
    sign = "+" if v > 0 else ""
    css = "pos" if v > 0 else ("neg" if v < 0 else "")
    s = f"{sign}{v*100:.2f}pt"
    return f'<span class="{css}">{html.escape(s)}</span>' if css else html.escape(s)


def _dots(filled: Optional[int], total: int = 5) -> str:
    if filled is None:
        return '<span class="na">算出不可</span>'
    f = "●" * min(filled, total)
    e = "○" * max(total - filled, 0)
    return (
        f'<span class="dot-filled">{f}</span>'
        f'<span class="dot-empty">{e}</span>'
    )


# ══════════════════════════════════════════════════════════
# カード生成
# ══════════════════════════════════════════════════════════

def render_card(result: dict, dev_scores: Optional[dict] = None) -> str:
    """1社分の分析カードを HTML 文字列で返す。"""
    c: Company = result["company"]
    m = result["metrics"]
    s = result["scores"]
    flags = result["flags"]

    # ── バッジ ──────────────────────────────────────────
    badges = ""
    if c.is_dummy:
        badges += '<span class="badge badge-dummy">[DUMMY]</span>'
    if c.is_benchmark:
        badges += '<span class="badge badge-bench">[基準]</span>'
    for tag in c.tags:
        badges += f'<span class="badge badge-tag">{html.escape(tag)}</span>'

    # ── 所見（1行）──────────────────────────────────────
    one_line = _build_one_line(c, m, flags)

    header = f"""
<div class="card-header">
  <div class="company-name">{html.escape(c.name)}
    <span style="font-size:13px;font-weight:400;margin-left:8px;">
      {html.escape(c.ticker)} / {html.escape(c.market)}
    </span>
  </div>
  <div class="meta">{html.escape(c.fiscal_label)}</div>
  <div style="margin-top:4px;">{badges}</div>
  <div class="one-line">{html.escape(one_line)}</div>
</div>
"""

    # ── 業績表 ──────────────────────────────────────────
    rows = [
        ("売上高（億円）", c.prev.revenue if c.prev else None,
         c.cur.revenue if c.cur else None, m["revenue_yoy"]),
        ("営業利益（億円）", c.prev.operating_profit if c.prev else None,
         c.cur.operating_profit if c.cur else None, m["op_yoy"]),
        ("EC売上（億円）", c.prev.ec_sales if c.prev else None,
         c.cur.ec_sales if c.cur else None, m["ec_yoy"]),
    ]

    table_rows = ""
    for label, prev_v, cur_v, yoy in rows:
        table_rows += f"""
<tr>
  <td class="label">{html.escape(label)}</td>
  <td>{_oku(prev_v)}</td>
  <td>{_oku(cur_v)}</td>
  <td>{_pct(yoy)}</td>
</tr>"""

    perf_section = f"""
<div class="section">
  <div class="section-title">業績（前期 / 当期 / 前期比）</div>
  <table class="perf">
    <thead>
      <tr>
        <th style="text-align:left;">項目</th>
        <th>前期</th><th>当期</th><th>YoY</th>
      </tr>
    </thead>
    <tbody>{table_rows}</tbody>
  </table>
</div>
"""

    # ── 財務トレンド（比率系） ───────────────────────────
    trend_rows = ""

    def _trend_row(label: str, cur_v: Optional[float], prev_v: Optional[float],
                   fmt: str = "pct", override_key: str = ""):
        nonlocal trend_rows
        if cur_v is not None and prev_v is not None:
            delta = cur_v - prev_v
            if fmt == "pct":
                cv = f"{cur_v*100:.2f}%"
                pv = f"{prev_v*100:.2f}%"
                dv = _delta_pct(delta)
            else:
                cv = f"{cur_v:,.1f}"
                pv = f"{prev_v:,.1f}"
                d_s = f"+{delta:,.1f}" if delta > 0 else f"{delta:,.1f}"
                css = "pos" if delta > 0 else ("neg" if delta < 0 else "")
                dv = f'<span class="{css}">{html.escape(d_s)}</span>'
        elif cur_v is not None:
            cv = f"{cur_v*100:.2f}%" if fmt == "pct" else f"{cur_v:,.1f}"
            pv = '<span class="na">―</span>'
            dv = '<span class="na">―</span>'
        elif override_key and override_key in c.trend_overrides:
            direction = c.trend_overrides[override_key]
            arrow = {"up": "↑", "down": "↓", "up_slight": "↗", "down_slight": "↘"}.get(direction, direction)
            cv = f'<span style="color:{PALETTE["warn"]}">{arrow}（方向性のみ）</span>'
            pv = '<span class="na">―</span>'
            dv = '<span class="na">―</span>'
        else:
            cv = '<span class="na">算出不可</span>'
            pv = '<span class="na">―</span>'
            dv = '<span class="na">―</span>'

        trend_rows += f"""
<tr>
  <td class="label">{html.escape(label)}</td>
  <td>{pv}</td><td>{cv}</td><td>{dv}</td>
</tr>"""

    _trend_row("営業利益率", m["op_margin_cur"], m["op_margin_prev"], "pct")
    _trend_row("EC構成比", m["ec_ratio_cur"], m["ec_ratio_prev"], "pct")

    cur_er = c.cur.equity_ratio if c.cur else None
    prev_er = c.prev.equity_ratio if c.prev else None
    _trend_row("自己資本比率", cur_er, prev_er, "pct", override_key="equity_ratio")

    trend_section = f"""
<div class="section">
  <div class="section-title">財務トレンド（前期→当期）</div>
  <table class="perf">
    <thead>
      <tr>
        <th style="text-align:left;">指標</th>
        <th>前期</th><th>当期</th><th>増減</th>
      </tr>
    </thead>
    <tbody>{trend_rows}</tbody>
  </table>
</div>
"""

    # ── 単体評価 ────────────────────────────────────────
    eval_dims = [
        ("成長性", "growth"),
        ("収益性", "profitability"),
        ("安全性", "safety"),
        ("効率性", "efficiency"),
    ]
    dot_rows = ""
    for label, key in eval_dims:
        sc = s.get(key, {})
        dot_html = _dots(sc.get("dot"))
        band_label = html.escape(sc.get("label", "―"))
        warn_html = ""
        if sc.get("warn"):
            warn_html = f'<span class="dot-warn">※在庫回転率代替推定</span>'
        dot_rows += f"""
<div class="dot-row">
  <span class="dot-label">{html.escape(label)}</span>
  <span class="dots">{dot_html}</span>
  <span class="dot-band">{band_label}</span>{warn_html}
</div>"""

    eval_section = f"""
<div class="section">
  <div class="section-title">単体評価（絶対基準 / ●5段階）</div>
  {dot_rows}
</div>
"""

    # ── 偏差スコア ──────────────────────────────────────
    if dev_scores and c.ticker in dev_scores:
        d = dev_scores[c.ticker]
        sc_growth = d["scores"].get("revenue_yoy")
        sc_prof = d["scores"].get("op_margin_cur")
        formula = "偏差 = 50 + 10 × (企業値 − 業界中央値) / σ（母標準偏差）"

        def _dev_str(v):
            if v is None:
                return '<span class="na">算出不可（n<2 または値未取得）</span>'
            css = "pos" if v >= 55 else ("neg" if v <= 45 else "")
            return f'<span class="dev-score {css}">{v:.1f}</span>'

        dev_section = f"""
<div class="section">
  <div class="section-title">相対偏差スコア（業界内比較）</div>
  <div class="dev-box">
    <span style="font-size:10px;color:{PALETTE['gray']}">{html.escape(formula)}</span><br>
    成長性: {_dev_str(sc_growth)} &nbsp;|&nbsp; 収益性: {_dev_str(sc_prof)}
  </div>
</div>
"""
    else:
        dev_section = f"""
<div class="section">
  <div class="section-title">相対偏差スコア（業界内比較）</div>
  <div class="dev-box">
    <span class="na">算出保留（母集団 n≥2 の確保後に再計算）</span><br>
    <span style="font-size:10px;color:{PALETTE['gray']}">
      算出式: 偏差 = 50 + 10 × (企業値 − 業界中央値) / σ
    </span>
  </div>
</div>
"""

    # ── アノマリーフラグ ─────────────────────────────────
    if flags:
        flag_items = ""
        for f in flags:
            flag_items += f"""
<div class="flag">
  <span class="flag-code">{html.escape(f['code'])} {html.escape(f['label'])}</span>
  {html.escape(f['detail'])}
</div>"""
        anomaly_section = f"""
<div class="section">
  <div class="section-title">アノマリー検知（第1層: 定量・自動）</div>
  {flag_items}
  <div style="font-size:10px;color:{PALETTE['gray']};margin-top:4px;">
    ※ 第2層（開示文脈・半自動）・第3層（外部解釈・最終判断）は担当者が実施してください
  </div>
</div>
"""
    else:
        anomaly_section = """
<div class="section">
  <div class="section-title">アノマリー検知（第1層: 定量・自動）</div>
  <span style="font-size:11px;">検知なし</span>
</div>
"""

    # ── FUNへの示唆（notes） ─────────────────────────────
    if c.notes:
        note_items = "".join(
            f'<div class="note">・{html.escape(n)}</div>' for n in c.notes
        )
        notes_section = f"""
<div class="section">
  <div class="section-title">示唆・メモ（FUN担当者向け）</div>
  {note_items}
</div>
"""
    else:
        notes_section = ""

    # ── フッター ─────────────────────────────────────────
    footer = f"""
<div class="card-footer">
  出所: EDINET（金融庁） / 各社IR開示資料 ／
  数式・基準値は engine.py の SCORE_BANDS を参照 ／
  [第1層=定量自動 / 第2層=半自動 / 第3層=人手判断]
</div>
"""

    return (
        '<div class="card">'
        + header
        + perf_section
        + trend_section
        + eval_section
        + dev_section
        + anomaly_section
        + notes_section
        + footer
        + "</div>"
    )


def _build_one_line(c: Company, m: dict, flags: list) -> str:
    """カードヘッダー用の1行所見を生成。"""
    parts = []
    rv = m.get("revenue_yoy")
    if rv is not None:
        sign = "+" if rv >= 0 else ""
        parts.append(f"売上 {sign}{rv*100:.1f}%")
    om = m.get("op_margin_cur")
    if om is not None:
        parts.append(f"営業利益率 {om*100:.1f}%")
    if flags:
        codes = " ".join(f["code"] for f in flags)
        parts.append(f"⚑ {codes}")
    return " ／ ".join(parts) if parts else "データ不足のため所見を生成できません"


# ══════════════════════════════════════════════════════════
# ポジショニングマップ（SVG）
# ══════════════════════════════════════════════════════════

def render_map(results: list[dict]) -> str:
    """X=営業利益率・Y=売上成長率 の SVG 散布図を HTML で返す。"""
    W, H = 640, 480
    PAD = {"top": 40, "bottom": 50, "left": 60, "right": 40}

    plot_w = W - PAD["left"] - PAD["right"]
    plot_h = H - PAD["top"] - PAD["bottom"]

    # データ収集
    points = []
    for r in results:
        c: Company = r["company"]
        m = r["metrics"]
        x = m.get("op_margin_cur")
        y = m.get("revenue_yoy")
        if x is None or y is None:
            continue
        points.append({"c": c, "x": x, "y": y})

    if not points:
        return "<p>ポジショニングマップ: データ不足のため生成できません。</p>"

    all_x = [p["x"] for p in points]
    all_y = [p["y"] for p in points]
    median_x = sorted(all_x)[len(all_x) // 2]
    median_y = sorted(all_y)[len(all_y) // 2]

    x_min = min(all_x) - 0.01
    x_max = max(all_x) + 0.01
    y_min = min(all_y) - 0.01
    y_max = max(all_y) + 0.01

    def to_svg_x(v):
        return PAD["left"] + (v - x_min) / (x_max - x_min) * plot_w

    def to_svg_y(v):
        return PAD["top"] + (y_max - v) / (y_max - y_min) * plot_h

    mid_sx = to_svg_x(median_x)
    mid_sy = to_svg_y(median_y)

    # 象限破線
    lines = f"""
<line x1="{mid_sx}" y1="{PAD['top']}" x2="{mid_sx}" y2="{H-PAD['bottom']}"
  stroke="{PALETTE['border']}" stroke-width="1" stroke-dasharray="4,3"/>
<line x1="{PAD['left']}" y1="{mid_sy}" x2="{W-PAD['right']}" y2="{mid_sy}"
  stroke="{PALETTE['border']}" stroke-width="1" stroke-dasharray="4,3"/>
"""

    # 散布点
    dots = ""
    for p in points:
        sx = to_svg_x(p["x"])
        sy = to_svg_y(p["y"])
        c = p["c"]

        if c.is_benchmark:
            color = PALETTE["accent"]
            r = 9
            stroke = "#fff"
            sw = 2
        elif c.is_dummy:
            color = PALETTE["gray"]
            r = 6
            stroke = PALETTE["paper"]
            sw = 1
        else:
            color = PALETTE["pos"]
            r = 7
            stroke = PALETTE["paper"]
            sw = 1.5

        label = c.ticker if not c.is_dummy else f"{c.ticker}[D]"
        dots += f"""
<circle cx="{sx:.1f}" cy="{sy:.1f}" r="{r}" fill="{color}"
  stroke="{stroke}" stroke-width="{sw}"/>
<text x="{sx+r+2:.1f}" y="{sy+4:.1f}" font-size="10"
  font-family="Noto Serif JP,sans-serif" fill="{PALETTE['ink']}">{html.escape(label)}</text>
"""

    # 軸ラベル
    axes = f"""
<text x="{W//2}" y="{H-8}" text-anchor="middle" font-size="11"
  font-family="Noto Serif JP,sans-serif" fill="{PALETTE['accent']}">
  → 営業利益率（X軸）
</text>
<text x="14" y="{H//2}" text-anchor="middle" font-size="11"
  font-family="Noto Serif JP,sans-serif" fill="{PALETTE['accent']}"
  transform="rotate(-90,14,{H//2})">
  ↑ 売上成長率（Y軸）
</text>
"""

    # 目盛り
    ticks = ""
    for i in range(5):
        vx = x_min + (x_max - x_min) * i / 4
        sx_ = to_svg_x(vx)
        ticks += f"""
<line x1="{sx_:.1f}" y1="{H-PAD['bottom']}" x2="{sx_:.1f}" y2="{H-PAD['bottom']+5}"
  stroke="{PALETTE['ink']}" stroke-width="1"/>
<text x="{sx_:.1f}" y="{H-PAD['bottom']+16}" text-anchor="middle" font-size="9"
  font-family="Newsreader,serif" fill="{PALETTE['ink']}">{vx*100:.1f}%</text>
"""
        vy = y_min + (y_max - y_min) * i / 4
        sy_ = to_svg_y(vy)
        ticks += f"""
<line x1="{PAD['left']-5}" y1="{sy_:.1f}" x2="{PAD['left']}" y2="{sy_:.1f}"
  stroke="{PALETTE['ink']}" stroke-width="1"/>
<text x="{PAD['left']-8}" y="{sy_+4:.1f}" text-anchor="end" font-size="9"
  font-family="Newsreader,serif" fill="{PALETTE['ink']}">{vy*100:.1f}%</text>
"""

    svg = f"""
<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}"
  style="background:{PALETTE['paper']};border:1px solid {PALETTE['border']};">
  <rect width="{W}" height="{H}" fill="{PALETTE['paper']}"/>
  <!-- プロット枠 -->
  <rect x="{PAD['left']}" y="{PAD['top']}"
    width="{plot_w}" height="{plot_h}"
    fill="none" stroke="{PALETTE['border']}" stroke-width="1"/>
  {lines}
  {ticks}
  {dots}
  {axes}
  <!-- 凡例 -->
  <circle cx="70" cy="18" r="7" fill="{PALETTE['accent']}"/>
  <text x="82" y="22" font-size="10" font-family="Noto Serif JP,sans-serif"
    fill="{PALETTE['ink']}">基準（FUN）</text>
  <circle cx="160" cy="18" r="6" fill="{PALETTE['pos']}"/>
  <text x="172" y="22" font-size="10" font-family="Noto Serif JP,sans-serif"
    fill="{PALETTE['ink']}">分析対象</text>
  <circle cx="240" cy="18" r="5" fill="{PALETTE['gray']}"/>
  <text x="252" y="22" font-size="10" font-family="Noto Serif JP,sans-serif"
    fill="{PALETTE['ink']}">DUMMY</text>
  <text x="{mid_sx+4:.1f}" y="{PAD['top']-4}" font-size="9"
    font-family="Noto Serif JP,sans-serif" fill="{PALETTE['gray']}">業界中央値</text>
</svg>
"""

    return f"""
<div class="map-container">
  <div class="map-title">業界ポジショニングマップ
    <span style="font-size:11px;font-weight:400;margin-left:8px;">
      X=営業利益率 / Y=売上成長率 / 破線=業界中央値
    </span>
  </div>
  {svg}
</div>
"""


# ══════════════════════════════════════════════════════════
# インデックス（一覧）
# ══════════════════════════════════════════════════════════

def render_index(results: list[dict]) -> str:
    """全社インデックス HTML を返す。"""
    rows = ""
    for r in results:
        c: Company = r["company"]
        m = r["metrics"]
        flags = r["flags"]

        rv = m.get("revenue_yoy")
        om = m.get("op_margin_cur")
        flag_count = len(flags)

        # ラベル
        suffix = ""
        if c.is_dummy:
            suffix = ' <span class="badge badge-dummy">[DUMMY]</span>'
        if c.is_benchmark:
            suffix = ' <span class="badge badge-bench">[基準]</span>'

        rows += f"""
<tr>
  <td>{html.escape(c.name)}{suffix}</td>
  <td style="font-family:Newsreader,serif;text-align:center;">{html.escape(c.ticker)}</td>
  <td style="font-family:Newsreader,serif;text-align:right;">{_pct(rv)}</td>
  <td style="font-family:Newsreader,serif;text-align:right;">{_pct(om)}</td>
  <td style="text-align:center;">{"⚑ " * flag_count if flag_count else "—"}</td>
</tr>"""

    return f"""
<div style="width:820px;margin:24px auto;border:3px double {PALETTE['accent']};
  background:{PALETTE['paper']};padding:16px;">
  <div style="font-size:14px;font-weight:700;color:{PALETTE['accent']};
    font-variant:small-caps;letter-spacing:0.1em;margin-bottom:10px;">
    業界インデックス — アパレル各社
  </div>
  <table class="index">
    <thead>
      <tr>
        <th>社名</th>
        <th>コード</th>
        <th>売上YoY</th>
        <th>営業利益率</th>
        <th>フラグ</th>
      </tr>
    </thead>
    <tbody>{rows}</tbody>
  </table>
</div>
"""


# ══════════════════════════════════════════════════════════
# 全体ページ生成
# ══════════════════════════════════════════════════════════

def render_all(universe: list[Company], out_dir: str = "out") -> dict[str, str]:
    """
    全社分析し、HTML 文字列の辞書を返す。
    キー: "cards", "map", "index"
    """
    results, dev_scores = analyze_universe(universe)

    # カード群
    cards_html = (
        f"<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>"
        f"<title>業界四季報 — 企業カード</title>{BASE_CSS}</head><body>"
    )
    for r in results:
        cards_html += render_card(r, dev_scores)
    cards_html += "</body></html>"

    # ポジショニングマップ
    map_html = (
        f"<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>"
        f"<title>業界四季報 — ポジショニングマップ</title>{BASE_CSS}</head><body>"
        + render_map(results)
        + "</body></html>"
    )

    # インデックス
    index_html = (
        f"<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>"
        f"<title>業界四季報 — インデックス</title>{BASE_CSS}</head><body>"
        + render_index(results)
        + "</body></html>"
    )

    return {"cards": cards_html, "map": map_html, "index": index_html}
