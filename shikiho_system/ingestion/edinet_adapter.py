"""
L1+L2 統合入口

build_company(): EDINET（L1）で財務取得 → IR PDF（L2）で補完 → Company を返す。
from_dict():     EDINET 接続前の手入力フォールバック。
"""
from __future__ import annotations
from typing import Optional

from schema import Company, Period
from ingestion.edinet_client import find_document, download_csv_zip, extract_csv_text, parse_financials_csv
from ingestion.ir_scraper import (
    fetch_pdf_text,
    extract_store_count,
    extract_net_store_change,
    extract_ec_breakdown,
)


def build_company(
    sec_code: str,
    date_from: str,
    date_to: str,
    ir_pdf_urls: Optional[list[str]] = None,
    meta: Optional[dict] = None,
) -> Company:
    """
    EDINET L1 でコア財務を取得し、L2 PDF で補完して Company を返す。

    Parameters
    ----------
    sec_code : str
        4桁証券コード（例: "7606"）
    date_from, date_to : str
        書類提出日範囲 "YYYY-MM-DD"
    ir_pdf_urls : list[str] | None
        説明資料 PDF の URL リスト（L2 補完用。省略可）
    meta : dict | None
        名前・市場・タグ等のメタ情報（省略時はデフォルト値）

    Returns
    -------
    Company
    """
    if meta is None:
        meta = {}

    # ── L1: EDINET ──────────────────────────────────────────────────
    print(f"  [L1] EDINET 書類を検索中 sec={sec_code} {date_from}〜{date_to}")
    doc = find_document(sec_code, date_from, date_to)

    if doc is None:
        print(f"  [L1] 該当書類が見つかりませんでした。手入力データにフォールバックします。")
        cur, prev = Period(), Period()
    else:
        doc_id = doc["docID"]
        print(f"  [L1] 書類取得: {doc_id} ({doc.get('filerName', '')})")
        zip_bytes = download_csv_zip(doc_id)
        csv_text = extract_csv_text(zip_bytes)
        cur, prev = parse_financials_csv(csv_text)
        print(f"  [L1] 財務パース完了: revenue={cur.revenue}, op={cur.operating_profit}")

    # ── L2: IR PDF 補完 ─────────────────────────────────────────────
    net_store_change: Optional[int] = None
    ec_sales_override: Optional[float] = None

    if ir_pdf_urls:
        for pdf_url in ir_pdf_urls:
            print(f"  [L2] PDF 取得: {pdf_url}")
            try:
                text = fetch_pdf_text(pdf_url)

                # EC売上（EDINET に無い場合のみ上書き）
                if cur.ec_sales is None:
                    ec_bd = extract_ec_breakdown(text)
                    if ec_bd:
                        total = sum(ec_bd.values())
                        cur.ec_sales = round(total, 2)
                        print(f"  [L2] EC売上 補完: {cur.ec_sales}億円（内訳={ec_bd}）")

                # 店舗数
                if net_store_change is None:
                    net_store_change = extract_net_store_change(text)
                    if net_store_change is not None:
                        print(f"  [L2] 純増店舗数 補完: {net_store_change}")

            except Exception as e:
                print(f"  [L2] PDF 取得失敗 ({pdf_url}): {e}")

    # ── Company 組み立て ─────────────────────────────────────────────
    company = Company(
        name=meta.get("name", doc.get("filerName", sec_code) if doc else sec_code),
        ticker=sec_code,
        market=meta.get("market", ""),
        fiscal_label=meta.get("fiscal_label", f"{date_from[:4]}期"),
        tags=meta.get("tags", []),
        is_benchmark=meta.get("is_benchmark", False),
        is_dummy=False,
        cur=cur,
        prev=prev,
        net_store_change=net_store_change,
        divested_unit=meta.get("divested_unit"),
        target=meta.get("target", ""),
        price_band=meta.get("price_band", ""),
        notes=meta.get("notes", []),
    )

    return company


def from_dict(d: dict) -> Company:
    """
    手入力辞書から Company を構築する（EDINET 接続前のフォールバック）。

    期待するキー:
        name, ticker, market, fiscal_label, tags,
        is_benchmark, is_dummy,
        cur: {revenue, operating_profit, ...},
        prev: {revenue, ...},
        trend_overrides, net_store_change, divested_unit,
        target, price_band, notes
    """
    def _period(pd: dict | None) -> Period:
        if not pd:
            return Period()
        return Period(
            revenue=pd.get("revenue"),
            operating_profit=pd.get("operating_profit"),
            ec_sales=pd.get("ec_sales"),
            gross_profit=pd.get("gross_profit"),
            cost_of_sales=pd.get("cost_of_sales"),
            inventory=pd.get("inventory"),
            equity_ratio=pd.get("equity_ratio"),
            cash=pd.get("cash"),
            investing_cf=pd.get("investing_cf"),
        )

    return Company(
        name=d.get("name", ""),
        ticker=d.get("ticker", ""),
        market=d.get("market", ""),
        fiscal_label=d.get("fiscal_label", ""),
        tags=d.get("tags", []),
        is_benchmark=d.get("is_benchmark", False),
        is_dummy=d.get("is_dummy", False),
        cur=_period(d.get("cur")),
        prev=_period(d.get("prev")),
        trend_overrides=d.get("trend_overrides", {}),
        net_store_change=d.get("net_store_change"),
        net_store_change_prev=d.get("net_store_change_prev"),
        divested_unit=d.get("divested_unit"),
        target=d.get("target", ""),
        price_band=d.get("price_band", ""),
        notes=d.get("notes", []),
    )
