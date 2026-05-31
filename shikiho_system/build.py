"""
全社を分析して out/ に HTML を生成するエントリポイント。

使用法:
    python build.py [--out-dir OUT_DIR]
"""
from __future__ import annotations
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(__file__))

from data.seed import UNIVERSE
from render import render_all
from schema import validate


def main(out_dir: str = "out") -> None:
    os.makedirs(out_dir, exist_ok=True)

    # バリデーション（警告のみ、致命エラーにしない）
    for c in UNIVERSE:
        warnings = validate(c)
        for w in warnings:
            print(f"  [WARN] {w}")

    print(f"\n{len(UNIVERSE)} 社を分析中...")
    html_map = render_all(UNIVERSE, out_dir=out_dir)

    files = {
        "cards.html": html_map["cards"],
        "map.html": html_map["map"],
        "index.html": html_map["index"],
    }

    for fname, content in files.items():
        path = os.path.join(out_dir, fname)
        with open(path, "w", encoding="utf-8") as f:
            f.write(content)
        print(f"  → {path} ({len(content):,} bytes)")

    # PPTX / PDF（export.py が実装済みの場合）
    try:
        from export import to_pptx, to_pdf
        from engine import analyze_universe

        results, _ = analyze_universe(UNIVERSE)

        pptx_path = os.path.join(out_dir, "shikiho.pptx")
        to_pptx(results, pptx_path)
        print(f"  → {pptx_path}")

        pdf_path = os.path.join(out_dir, "cards.pdf")
        to_pdf(html_map["cards"], pdf_path)
        print(f"  → {pdf_path}")
    except ImportError:
        print("  [SKIP] export.py 未実装のため PPTX/PDF をスキップ")
    except Exception as e:
        print(f"  [WARN] PPTX/PDF 生成エラー: {e}")

    print("\n完了。")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="業界四季報システム — ビルド")
    parser.add_argument("--out-dir", default="out", help="出力ディレクトリ")
    args = parser.parse_args()
    main(args.out_dir)
