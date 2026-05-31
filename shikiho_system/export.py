"""
出力層 — PPTX / PDF

to_pptx(): python-pptx で 1社1スライド＋マップ1枚＋表紙
to_pdf():  weasyprint → 失敗時 reportlab でフォールバック
"""
from __future__ import annotations
import os
import textwrap
from typing import Optional

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

from schema import Company
from engine import calc_metrics, evaluate_single, detect_anomalies

# A4 横（プレゼン用）
SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)

# パレット（RGB）
C_ACCENT = RGBColor(0x2B, 0x3A, 0x55)
C_POS    = RGBColor(0x2F, 0x6B, 0x4F)
C_NEG    = RGBColor(0x9C, 0x3B, 0x2E)
C_WARN   = RGBColor(0x9A, 0x6B, 0x16)
C_PAPER  = RGBColor(0xF6, 0xF2, 0xE9)
C_INK    = RGBColor(0x1C, 0x22, 0x30)
C_GRAY   = RGBColor(0x8A, 0x8A, 0x8A)
C_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)


def _add_textbox(slide, left, top, width, height, text,
                 font_size=12, bold=False, color=None, align=PP_ALIGN.LEFT,
                 wrap=False):
    from pptx.util import Inches
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = color
    return txBox


def _add_rect(slide, left, top, width, height, fill_color, line_color=None):
    from pptx.util import Emu
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, height,
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(0.5)
    else:
        shape.line.fill.background()
    return shape


def _pct_str(v: Optional[float]) -> str:
    if v is None:
        return "―"
    sign = "+" if v >= 0 else ""
    return f"{sign}{v*100:.1f}%"


def _oku_str(v: Optional[float]) -> str:
    if v is None:
        return "―"
    return f"{v:,.1f}億円"


def _add_company_slide(prs: Presentation, result: dict, dev_scores: Optional[dict]) -> None:
    """1社分のスライドを追加する。"""
    slide_layout = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title  # アクセスして警告を抑止

    c: Company = result["company"]
    m = result["metrics"]
    s = result["scores"]
    flags = result["flags"]

    # ── 背景 ──
    _add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, C_PAPER)

    # ── ヘッダーバー ──
    header_h = Inches(0.8)
    _add_rect(slide, 0, 0, SLIDE_W, header_h, C_ACCENT)

    name_label = c.name
    if c.is_dummy:
        name_label += " [DUMMY]"
    if c.is_benchmark:
        name_label += " [基準]"

    _add_textbox(slide, Inches(0.2), Inches(0.05), Inches(8), Inches(0.45),
                 name_label, font_size=20, bold=True, color=C_WHITE)
    _add_textbox(slide, Inches(0.2), Inches(0.48), Inches(8), Inches(0.3),
                 f"{c.ticker} / {c.market} / {c.fiscal_label}",
                 font_size=10, color=C_WHITE)

    one_line = []
    if m.get("revenue_yoy") is not None:
        one_line.append(f"売上 {_pct_str(m['revenue_yoy'])}")
    if m.get("op_margin_cur") is not None:
        one_line.append(f"営業利益率 {m['op_margin_cur']*100:.1f}%")
    if flags:
        one_line.append("⚑ " + " ".join(f["code"] for f in flags))
    _add_textbox(slide, Inches(8.5), Inches(0.1), Inches(4.5), Inches(0.6),
                 "  /  ".join(one_line), font_size=10, color=C_WHITE, wrap=True)

    y0 = Inches(0.95)
    col1 = Inches(0.2)
    col2 = Inches(4.5)
    col3 = Inches(8.8)

    # ── 左列: 業績表 ──────────────────────────────────────
    _add_textbox(slide, col1, y0, Inches(4), Inches(0.25),
                 "業績（前期→当期）", font_size=9, bold=True, color=C_ACCENT)

    perf_data = [
        ("売上高", c.prev.revenue if c.prev else None,
         c.cur.revenue if c.cur else None, m.get("revenue_yoy")),
        ("営業利益", c.prev.operating_profit if c.prev else None,
         c.cur.operating_profit if c.cur else None, m.get("op_yoy")),
        ("EC売上", c.prev.ec_sales if c.prev else None,
         c.cur.ec_sales if c.cur else None, m.get("ec_yoy")),
    ]

    for i, (label, prev_v, cur_v, yoy) in enumerate(perf_data):
        row_y = y0 + Inches(0.32 + i * 0.4)
        _add_textbox(slide, col1, row_y, Inches(1.4), Inches(0.35),
                     label, font_size=10, color=C_INK)
        _add_textbox(slide, col1 + Inches(1.4), row_y, Inches(1.2), Inches(0.35),
                     _oku_str(prev_v), font_size=10, color=C_GRAY)
        _add_textbox(slide, col1 + Inches(2.6), row_y, Inches(1.2), Inches(0.35),
                     _oku_str(cur_v), font_size=10, color=C_INK, bold=True)
        yoy_color = C_POS if (yoy or 0) >= 0 else C_NEG
        _add_textbox(slide, col1 + Inches(3.8), row_y, Inches(0.8), Inches(0.35),
                     _pct_str(yoy), font_size=10, color=yoy_color, bold=True)

    # ── 中列: 単体評価 ────────────────────────────────────
    _add_textbox(slide, col2, y0, Inches(4), Inches(0.25),
                 "単体評価（絶対基準）", font_size=9, bold=True, color=C_ACCENT)

    eval_items = [
        ("成長性", s.get("growth", {})),
        ("収益性", s.get("profitability", {})),
        ("安全性", s.get("safety", {})),
        ("効率性", s.get("efficiency", {})),
    ]
    for i, (label, sc) in enumerate(eval_items):
        row_y = col2 + Inches(0) if False else y0 + Inches(0.32 + i * 0.4)
        dot = sc.get("dot")
        dots_str = ("●" * dot + "○" * (5 - dot)) if dot else "―"
        band = sc.get("label", "―")
        _add_textbox(slide, col2, row_y, Inches(1.2), Inches(0.35),
                     label, font_size=10, color=C_ACCENT)
        _add_textbox(slide, col2 + Inches(1.2), row_y, Inches(1.0), Inches(0.35),
                     dots_str, font_size=10, color=C_ACCENT)
        _add_textbox(slide, col2 + Inches(2.2), row_y, Inches(2.0), Inches(0.35),
                     band, font_size=9, color=C_INK)

    # ── 右列: 偏差スコア＋アノマリー ──────────────────────
    _add_textbox(slide, col3, y0, Inches(4.2), Inches(0.25),
                 "偏差スコア / アノマリー", font_size=9, bold=True, color=C_ACCENT)

    dev_y = y0 + Inches(0.3)
    if dev_scores and c.ticker in dev_scores:
        d = dev_scores[c.ticker]
        sc_g = d["scores"].get("revenue_yoy")
        sc_p = d["scores"].get("op_margin_cur")
        dev_text = (
            f"成長性: {sc_g:.1f}" if sc_g is not None else "成長性: ―"
        ) + "  /  " + (
            f"収益性: {sc_p:.1f}" if sc_p is not None else "収益性: ―"
        )
    else:
        dev_text = "偏差スコア: 算出保留（n < 2）"
    _add_textbox(slide, col3, dev_y, Inches(4.2), Inches(0.35),
                 dev_text, font_size=11, bold=True, color=C_ACCENT)

    flag_y = dev_y + Inches(0.45)
    for f in flags[:4]:
        _add_textbox(slide, col3, flag_y, Inches(4.2), Inches(0.4),
                     f"[{f['code']}] {f['label']}", font_size=9, color=C_WARN, wrap=True)
        flag_y += Inches(0.42)

    # ── 示唆（notes） ─────────────────────────────────────
    if c.notes:
        note_y = y0 + Inches(2.1)
        _add_textbox(slide, col1, note_y, Inches(13), Inches(0.25),
                     "示唆・メモ", font_size=9, bold=True, color=C_ACCENT)
        for i, note in enumerate(c.notes[:3]):
            _add_textbox(slide, col1, note_y + Inches(0.28 + i * 0.35),
                         Inches(13), Inches(0.32),
                         f"・{note}", font_size=9, color=C_INK, wrap=True)

    # ── フッター ──
    _add_textbox(slide, col1, Inches(7.1), Inches(13), Inches(0.3),
                 "出所: EDINET / 各社IR開示資料  ／  第1層=定量自動 / 第2層=半自動 / 第3層=人手判断",
                 font_size=8, color=C_GRAY)


def to_pptx(results: list[dict], out_path: str,
            dev_scores: Optional[dict] = None) -> None:
    """
    全社スライドを含む PPTX を生成して out_path に保存する。

    スライド構成:
        1. 表紙
        2. 業界ポジショニングマップ（テキストで代替）
        3〜N. 各社カード（1社1スライド）
    """
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    blank_layout = prs.slide_layouts[6]

    # ── 表紙 ──
    cover = prs.slides.add_slide(blank_layout)
    _add_rect(cover, 0, 0, SLIDE_W, SLIDE_H, C_ACCENT)
    _add_textbox(cover, Inches(1), Inches(2.5), Inches(11), Inches(1.2),
                 "業界四季報システム — アパレル", font_size=32, bold=True,
                 color=C_WHITE, align=PP_ALIGN.CENTER)

    # 期間を推定
    if results:
        labels = [r["company"].fiscal_label for r in results if r["company"].fiscal_label]
        label = labels[0] if labels else ""
    else:
        label = ""
    _add_textbox(cover, Inches(1), Inches(3.8), Inches(11), Inches(0.6),
                 label, font_size=16, color=C_WHITE, align=PP_ALIGN.CENTER)
    _add_textbox(cover, Inches(1), Inches(6.8), Inches(11), Inches(0.4),
                 "本資料は第1層（定量自動）の分析結果です。最終判断は担当者が行ってください。",
                 font_size=9, color=C_WHITE, align=PP_ALIGN.CENTER)

    # ── ポジショニングサマリー（テキストスライド） ──
    map_slide = prs.slides.add_slide(blank_layout)
    _add_rect(map_slide, 0, 0, SLIDE_W, Inches(0.7), C_ACCENT)
    _add_textbox(map_slide, Inches(0.2), Inches(0.1), Inches(13), Inches(0.5),
                 "業界ポジショニング概要（X=営業利益率 / Y=売上成長率）",
                 font_size=14, bold=True, color=C_WHITE)
    _add_rect(map_slide, 0, Inches(0.7), SLIDE_W, SLIDE_H - Inches(0.7), C_PAPER)

    summary_rows = []
    for r in results:
        c = r["company"]
        m = r["metrics"]
        rv = m.get("revenue_yoy")
        om = m.get("op_margin_cur")
        mark = "[基準]" if c.is_benchmark else ("[D]" if c.is_dummy else "")
        summary_rows.append(
            f"{c.name}{mark}  売上YoY: {_pct_str(rv)}  営業利益率: {_pct_str(om)}"
        )

    _add_textbox(map_slide, Inches(0.5), Inches(0.9), Inches(12), Inches(6),
                 "\n".join(summary_rows), font_size=11, color=C_INK, wrap=True)

    # ── 各社スライド ──
    for result in results:
        _add_company_slide(prs, result, dev_scores)

    prs.save(out_path)
    print(f"  PPTX 保存: {out_path}")


def to_pdf(html: str, out_path: str) -> None:
    """
    HTML 文字列を PDF に変換して out_path に保存する。
    weasyprint → 失敗時 reportlab でフォールバック。
    """
    # weasyprint を試みる
    try:
        from weasyprint import HTML
        HTML(string=html).write_pdf(out_path)
        print(f"  PDF 保存（weasyprint）: {out_path}")
        return
    except ImportError:
        pass
    except Exception as e:
        print(f"  [WARN] weasyprint 失敗: {e}。reportlab にフォールバック...")

    # reportlab フォールバック
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.lib import colors
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
        from reportlab.lib.styles import getSampleStyleSheet
        import re

        doc = SimpleDocTemplate(out_path, pagesize=A4)
        styles = getSampleStyleSheet()
        story = []

        # HTML をプレーンテキストに簡易変換
        text = re.sub(r"<[^>]+>", "", html)
        text = text.replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")
        text = re.sub(r"\n{3,}", "\n\n", text)

        for line in text.split("\n"):
            line = line.strip()
            if not line:
                story.append(Spacer(1, 6))
            else:
                story.append(Paragraph(line, styles["Normal"]))

        doc.build(story)
        print(f"  PDF 保存（reportlab）: {out_path}")
        return
    except ImportError:
        pass

    raise RuntimeError(
        "weasyprint も reportlab も利用できません。"
        "pip install weasyprint または pip install reportlab を実行してください。"
    )
