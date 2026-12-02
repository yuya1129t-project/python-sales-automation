"""ダミーの売上データを作る（実在のデータではありません）。

3 店舗 × 6 か月（2026-06〜2026-11）の日次・商品別売上を乱数で作り、
店舗ごとにわざと違う形式（CSV Shift_JIS／Excel 日報／英語列の CSV）で書き出す。
実務でよくある「汚れ」（空行・重複行・合計行・カンマ付き数字・全角・
マスタにない商品コード）も少し混ぜて、本体の加工処理を確かめられるようにしている。

使い方:
    python scripts/generate_sample_data.py
"""
import json
import sys
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from sales_report.config import INPUT_DIR, MOCK_DIR, PRODUCT_MASTER_FILE  # noqa: E402

SEED = 20261202
START = date(2026, 6, 1)
END = date(2026, 11, 30)

PRODUCTS = [
    # 商品コード, 商品名, カテゴリ, 単価(税込), 1日あたりの基本販売数
    ("P001", "ブレンド豆200g", "コーヒー豆", 1280, 6.0),
    ("P002", "深煎り豆200g", "コーヒー豆", 1480, 3.5),
    ("P003", "ドリップバッグ10袋", "ドリップバッグ", 980, 5.0),
    ("P004", "カフェオレベース500ml", "ドリンク", 860, 2.5),
    ("P005", "アイスコーヒー1L", "ドリンク", 640, 4.0),
    ("P006", "焼き菓子セット", "菓子", 1200, 3.0),
    ("P007", "マグカップ", "雑貨", 1650, 0.8),
    ("P008", "ギフトボックス", "ギフト", 3300, 0.7),
]

STORE_FACTOR = {"aoba": 1.25, "wakaba": 0.85, "midori": 1.0}


def month_factor(code: str, month: int) -> float:
    """季節の傾き（夏はアイス、秋冬はホットとギフトが伸びる）。"""
    if code == "P005":
        return {6: 1.4, 7: 1.9, 8: 2.0, 9: 1.3, 10: 0.6, 11: 0.4}[month]
    if code == "P004":
        return {6: 1.2, 7: 1.4, 8: 1.4, 9: 1.1, 10: 0.9, 11: 0.8}[month]
    if code in ("P001", "P002", "P003"):
        return {6: 0.9, 7: 0.8, 8: 0.8, 9: 1.0, 10: 1.15, 11: 1.25}[month]
    if code == "P008":
        return {6: 0.8, 7: 1.3, 8: 1.0, 9: 0.8, 10: 0.9, 11: 1.9}[month]
    return 1.0


def load_holidays() -> set:
    with open(MOCK_DIR / "holidays_2026.json", encoding="utf-8") as f:
        return set(json.load(f).keys())


def build_daily(rng: np.random.Generator, store: str, holidays: set) -> pd.DataFrame:
    rows = []
    d = START
    while d <= END:
        busy = 1.45 if (d.weekday() >= 5 or d.isoformat() in holidays) else 1.0
        for code, _name, _cat, price, base in PRODUCTS:
            lam = base * STORE_FACTOR[store] * busy * month_factor(code, d.month)
            qty = int(rng.poisson(lam))
            if qty > 0:
                rows.append((d, code, qty, qty * price))
        d += timedelta(days=1)
    return pd.DataFrame(rows, columns=["日付", "商品コード", "数量", "金額"])


def write_master(out: Path) -> None:
    df = pd.DataFrame(
        [(c, n, cat, p) for c, n, cat, p, _ in PRODUCTS],
        columns=["商品コード", "商品名", "カテゴリ", "単価(税込)"],
    )
    df.to_excel(out / PRODUCT_MASTER_FILE, index=False, sheet_name="商品マスタ")


def write_aoba(df: pd.DataFrame, out: Path) -> None:
    """青葉店: 月ごとの CSV（Shift_JIS）。空行と重複行が混ざる。"""
    folder = out / "aoba"
    folder.mkdir(parents=True, exist_ok=True)
    for ym, g in df.groupby(df["日付"].map(lambda x: x.strftime("%Y-%m"))):
        g = g.copy()
        g["日付"] = g["日付"].map(lambda x: x.strftime("%Y-%m-%d"))
        if ym == "2026-08":
            g = pd.concat([g.iloc[:3], g.iloc[2:3], g.iloc[3:]])  # レジの二重送信
        text = g.to_csv(index=False, lineterminator="\r\n")
        if ym == "2026-09":
            text += "\r\n"  # 末尾の空行
        (folder / f"aoba_{ym}.csv").write_bytes(text.encode("cp932"))


def write_wakaba(df: pd.DataFrame, out: Path) -> None:
    """若葉店: Excel の日報。月ごとにシート、1 行目は表題、最終行は合計。"""
    folder = out / "wakaba"
    folder.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    head_fill = PatternFill("solid", fgColor="DDEBF7")
    for ym, g in df.groupby(df["日付"].map(lambda x: (x.year, x.month))):
        ws = wb.create_sheet(f"{ym[0]}年{ym[1]}月")
        ws.append([f"若葉店 売上日報・{ym[0]}年{ym[1]}月（デモ用ダミーデータ）"])
        ws["A1"].font = Font(bold=True)
        ws.append(["売上日", "品番", "個数", "売上金額(税込)"])
        for c in ws[2]:
            c.font = Font(bold=True)
            c.fill = head_fill
        for i, r in enumerate(g.itertuples(index=False)):
            amount = r.金額
            qty = r.数量
            if i % 7 == 0:
                amount = f"{amount:,}"            # 文字列のカンマ付き金額
            if i % 11 == 0:
                qty = str(qty).translate(str.maketrans("0123456789", "０１２３４５６７８９"))  # 全角
            ws.append([r.日付.strftime("%Y-%m-%d"), r.商品コード, qty, amount])
        ws.append(["合計", None, int(g["数量"].sum()), int(g["金額"].sum())])
        ws.column_dimensions["A"].width = 14
        ws.column_dimensions["D"].width = 16
    wb.save(folder / "wakaba_2026H2_daily.xlsx")


def write_midori(df: pd.DataFrame, out: Path) -> None:
    """緑町店: 英語列名・日付は YYYY/MM/DD・商品コードの表記ゆれあり。"""
    folder = out / "midori"
    folder.mkdir(parents=True, exist_ok=True)
    for ym, g in df.groupby(df["日付"].map(lambda x: x.strftime("%Y%m"))):
        g = g.copy()
        g["日付"] = g["日付"].map(lambda x: x.strftime("%Y/%m/%d"))
        g["商品コード"] = [
            (f" {c.lower()}" if i % 9 == 0 else c) for i, c in enumerate(g["商品コード"])
        ]
        g.columns = ["date", "item_code", "qty", "amount"]
        if ym == "202610":
            # マスタにない商品コード（廃番の入力ミス）
            g = pd.concat([g, pd.DataFrame([["2026/10/15", "P999", 1, 500]], columns=g.columns)])
        g.to_csv(folder / f"midori_sales_{ym}.csv", index=False, encoding="utf-8-sig")


def main() -> None:
    rng = np.random.default_rng(SEED)
    holidays = load_holidays()
    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    write_master(INPUT_DIR)
    write_aoba(build_daily(rng, "aoba", holidays), INPUT_DIR)
    write_wakaba(build_daily(rng, "wakaba", holidays), INPUT_DIR)
    write_midori(build_daily(rng, "midori", holidays), INPUT_DIR)
    files = sorted(p.relative_to(INPUT_DIR) for p in INPUT_DIR.rglob("*") if p.is_file())
    print(f"ダミーデータを作成しました: {INPUT_DIR}")
    for p in files:
        print(f"  - {p}")


if __name__ == "__main__":
    main()
