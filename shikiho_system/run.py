"""
1社を EDINET＋スクレイピングで取得 → seed.py に追記または単体出力

使用法:
    python run.py 7606 2025-06-01 2025-09-30 [--pdf-url URL] [--out-dir DIR]

出力:
    out/<ticker>_card.html  （単体カード）
    data/seed.py に追記（--append オプション時）
"""
from __future__ import annotations
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(__file__))

from ingestion.edinet_adapter import build_company
from render import render_card, BASE_CSS
from engine import analyze, calc_deviation_scores
from schema import validate


def main() -> None:
    parser = argparse.ArgumentParser(description="業界四季報システム — 1社取得")
    parser.add_argument("ticker", help="証券コード（例: 7606）")
    parser.add_argument("date_from", help="提出日範囲 開始 YYYY-MM-DD")
    parser.add_argument("date_to", help="提出日範囲 終了 YYYY-MM-DD")
    parser.add_argument("--pdf-url", dest="pdf_urls", action="append",
                        default=[], metavar="URL",
                        help="IR PDF URL（複数指定可）")
    parser.add_argument("--out-dir", default="out", help="出力ディレクトリ")
    parser.add_argument("--name", default="", help="会社名（未指定時は EDINET から取得）")
    parser.add_argument("--market", default="")
    parser.add_argument("--fiscal-label", default="")
    args = parser.parse_args()

    meta = {
        "name": args.name,
        "market": args.market,
        "fiscal_label": args.fiscal_label or f"{args.date_to[:4]}期",
    }

    print(f"\n証券コード {args.ticker} のデータを取得します...")

    company = build_company(
        sec_code=args.ticker,
        date_from=args.date_from,
        date_to=args.date_to,
        ir_pdf_urls=args.pdf_urls or None,
        meta=meta,
    )

    # バリデーション
    warnings = validate(company)
    for w in warnings:
        print(f"  [WARN] {w}")

    # 分析
    result = analyze(company)
    dev_scores = None  # 単体取得時は偏差スコア算出不可（n=1）

    # カード出力
    os.makedirs(args.out_dir, exist_ok=True)
    card_html = (
        f"<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>"
        f"<title>{company.name} — 業界四季報カード</title>{BASE_CSS}</head><body>"
        + render_card(result, dev_scores)
        + "</body></html>"
    )

    out_path = os.path.join(args.out_dir, f"{args.ticker}_card.html")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(card_html)
    print(f"\n  → {out_path} に出力しました")

    # 指標サマリーを表示
    m = result["metrics"]
    print("\n  ── 主要指標 ──")
    for k, v in m.items():
        if v is not None:
            print(f"    {k}: {v:.4f}")
        else:
            print(f"    {k}: 算出不可")

    flags = result["flags"]
    if flags:
        print("\n  ── アノマリー ──")
        for f in flags:
            print(f"    [{f['code']}] {f['label']}")


if __name__ == "__main__":
    main()
