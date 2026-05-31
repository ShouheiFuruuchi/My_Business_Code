"""
L2 — IR スクレイパー（XBRL 非掲載項目の補完）

取得対象: EC売上内訳・店舗数・定性など EDINET 非収載の補完情報。
利用規約・robots.txt・レート制限を尊重すること。

注意: 正規表現は「出発点」。会社ごとにチューニングが必要。
"""
from __future__ import annotations
import os
import re
import time
from typing import Optional
from urllib.parse import urlparse

import requests

_SESSION = requests.Session()
_SESSION.headers.update({
    "User-Agent": (
        "shikiho-system/1.0 "
        "(private research; contact: your-email@example.com)"
    )
})

_CACHE_DIR = os.path.join(os.path.dirname(__file__), "..", ".cache")


def _cache_path(url: str) -> str:
    safe = re.sub(r"[^a-zA-Z0-9_\-.]", "_", url)[-120:]
    os.makedirs(_CACHE_DIR, exist_ok=True)
    return os.path.join(_CACHE_DIR, safe)


def _check_robots(url: str) -> bool:
    """
    対象サイトの robots.txt を簡易確認。
    /ir や /pdf を disallow している場合 False を返す（保守的）。
    実装は簡略化。本番では robotparser を使うこと。
    """
    parsed = urlparse(url)
    robots_url = f"{parsed.scheme}://{parsed.netloc}/robots.txt"
    try:
        r = _SESSION.get(robots_url, timeout=5)
        if r.status_code == 200:
            disallows = re.findall(r"Disallow:\s*(.+)", r.text)
            path = parsed.path
            for d in disallows:
                d = d.strip()
                if d and path.startswith(d):
                    return False
    except Exception:
        pass
    return True


def fetch_pdf_text(url: str, use_cache: bool = True, sleep_sec: float = 1.0) -> str:
    """
    PDF URL からテキストを抽出して返す。
    ローカルキャッシュを利用（.cache/ ディレクトリ）。
    """
    cache = _cache_path(url)

    if use_cache and os.path.exists(cache):
        with open(cache, encoding="utf-8") as f:
            return f.read()

    if not _check_robots(url):
        raise PermissionError(f"robots.txt により {url} へのアクセスが禁止されています")

    time.sleep(sleep_sec)
    resp = _SESSION.get(url, timeout=60)
    resp.raise_for_status()

    import pdfplumber
    import io as _io
    raw = resp.content if isinstance(resp.content, bytes) else _io.BytesIO(resp.content)
    with pdfplumber.open(raw) as pdf:
        texts = [page.extract_text() or "" for page in pdf.pages]
    text = "\n".join(texts)

    if use_cache:
        with open(cache, "w", encoding="utf-8") as f:
            f.write(text)

    return text


def extract_store_count(text: str) -> Optional[int]:
    """
    テキストから総店舗数を抽出する。

    対応パターン（出発点。要チューニング）:
        「店舗数 1,234 店」
        「店舗数：1234店」
        「1,234店舗」
    """
    patterns = [
        r"店舗数[\s:：]*([0-9,，]+)\s*店",
        r"([0-9,，]+)\s*店舗",
        r"総店舗数[\s:：]*([0-9,，]+)",
    ]
    for pat in patterns:
        m = re.search(pat, text)
        if m:
            return int(m.group(1).replace(",", "").replace("，", ""))
    return None


def extract_net_store_change(text: str) -> Optional[int]:
    """
    テキストから出店純増数を抽出する。

    対応パターン:
        「純増 17 店」
        「出店30/退店13」→ 30-13=17
        「出店 30店 退店 13店」
        「+17店」
    """
    # 純増を直接記載しているパターン
    m = re.search(r"純増[\s:：]*([＋+\-－]?\d+)\s*店", text)
    if m:
        return int(m.group(1).replace("＋", "+").replace("－", "-").replace("+", ""))

    # 出店/退店 から差分を計算
    m = re.search(r"出店[\s:：]*(\d+)[店/／・,、]\s*退店[\s:：]*(\d+)", text)
    if m:
        return int(m.group(1)) - int(m.group(2))

    # 「出店30退店13」スラッシュなし
    m = re.search(r"出店(\d+)\s*退店(\d+)", text)
    if m:
        return int(m.group(1)) - int(m.group(2))

    return None


def extract_ec_breakdown(text: str) -> Optional[dict]:
    """
    テキストから EC 内訳（自社EC・モール）を抽出する。

    対応パターン:
        「自社EC 170億 モール 203億」
        「自社EC：170億円 モール：203億円」
        「EC（自社）170億円 EC（モール）203億円」

    Returns
    -------
    dict or None
        {"self": 170.0, "mall": 203.0}（単位: 億円）
    """
    # 自社EC と モール の両方
    patterns = [
        (
            r"自社EC[\s:：]*(\d[\d,，.]*)\s*億",
            r"モール[\s:：]*(\d[\d,，.]*)\s*億",
        ),
        (
            r"EC[\s（(]自社[\s）)]+(\d[\d,，.]*)\s*億",
            r"EC[\s（(]モール[\s）)]+(\d[\d,，.]*)\s*億",
        ),
    ]

    for self_pat, mall_pat in patterns:
        ms = re.search(self_pat, text)
        mm = re.search(mall_pat, text)
        if ms and mm:
            self_v = float(ms.group(1).replace(",", "").replace("，", ""))
            mall_v = float(mm.group(1).replace(",", "").replace("，", ""))
            return {"self": self_v, "mall": mall_v}

    return None
