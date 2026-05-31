"""
手入力ユニバース（EDINETで取得する前の初期データ）

FUN（自社）: is_benchmark=True。財務は「要実データ」プレースホルダー。
UA:          実データ（2025/3期）。
ダミー3社:   is_dummy=True。カードに [DUMMY] を表示。
"""
from schema import Company, Period

UNIVERSE: list[Company] = [
    # ── FUN（自社）基準 ────────────────────────────────────────────
    Company(
        name="FUN（自社）",
        ticker="FUN",
        market="非上場",
        fiscal_label="2025/3期",
        tags=["セレクトショップ", "SPA"],
        is_benchmark=True,
        is_dummy=False,
        cur=Period(
            # ★ 要実データ: fun_finance.db に差し替えること
            revenue=None,
            operating_profit=None,
            ec_sales=None,
        ),
        prev=Period(),
        notes=["自社財務データ未連携。fun_finance.db から読み込み後に再実行すること"],
    ),

    # ── ユナイテッドアローズ（UA）実データ ─────────────────────────
    Company(
        name="ユナイテッドアローズ",
        ticker="7606",
        market="東証プライム",
        fiscal_label="2025/3期",
        tags=["セレクトショップ", "マルチブランド", "メンズ強"],
        is_benchmark=False,
        is_dummy=False,
        cur=Period(
            revenue=1646.03,
            operating_profit=91.26,
            ec_sales=405.64,
        ),
        prev=Period(
            revenue=1509.10,
            operating_profit=79.84,
            ec_sales=373.07,
        ),
        divested_unit="coen",
        target="30〜40代 感度高め",
        price_band="中〜中高",
        notes=[
            "coen 売却後の剥落収益・費用構造の変化を次期で要確認",
            "EC比率が微減傾向（24.72%→24.64%）。モール依存度の変化を精査",
        ],
    ),

    # ── ダミーA社（デモ用） ─────────────────────────────────────────
    Company(
        name="ダミーA社（成熟型）",
        ticker="D001",
        market="東証スタンダード",
        fiscal_label="2025/3期",
        tags=["カジュアル", "郊外型"],
        is_benchmark=False,
        is_dummy=True,
        cur=Period(
            revenue=505.0,
            operating_profit=15.15,
            ec_sales=50.0,
            equity_ratio=0.45,
        ),
        prev=Period(
            revenue=500.0,
            operating_profit=15.0,
            ec_sales=48.0,
        ),
        target="20代 コスパ重視",
        price_band="低〜中",
        notes=["[DUMMY] デモ用架空データ"],
    ),

    # ── ダミーB社（高収益型） ───────────────────────────────────────
    Company(
        name="ダミーB社（高収益型）",
        ticker="D002",
        market="東証プライム",
        fiscal_label="2025/3期",
        tags=["ラグジュアリー", "ドメスティック"],
        is_benchmark=False,
        is_dummy=True,
        cur=Period(
            revenue=824.0,
            operating_profit=65.92,
            ec_sales=120.0,
            equity_ratio=0.62,
        ),
        prev=Period(
            revenue=800.0,
            operating_profit=64.0,
            ec_sales=115.0,
        ),
        target="35〜50代 高所得層",
        price_band="高",
        notes=["[DUMMY] デモ用架空データ"],
    ),

    # ── ダミーC社（高成長型） ───────────────────────────────────────
    Company(
        name="ダミーC社（高成長型）",
        ticker="D003",
        market="東証グロース",
        fiscal_label="2025/3期",
        tags=["D2C", "EC主体"],
        is_benchmark=False,
        is_dummy=True,
        cur=Period(
            revenue=1248.0,
            operating_profit=149.76,
            ec_sales=200.0,
            equity_ratio=0.38,
        ),
        prev=Period(
            revenue=1200.0,
            operating_profit=144.0,
            ec_sales=195.0,
        ),
        target="20〜30代 デジタルネイティブ",
        price_band="中",
        notes=["[DUMMY] デモ用架空データ"],
    ),
]
