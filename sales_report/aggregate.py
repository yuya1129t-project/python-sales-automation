"""売上データの自動集計（店舗別・月別・商品別、平日／土日祝）。"""
from dataclasses import dataclass
from datetime import date
from typing import Dict

import pandas as pd

from .holidays import day_type


@dataclass
class Summary:
    total_sales: int
    total_qty: int
    months: list
    last_month: str
    last_month_sales: int
    prev_month_sales: int
    by_store: pd.DataFrame
    by_month: pd.DataFrame          # 月 × 店舗（金額）
    by_product: pd.DataFrame
    by_day_type: pd.DataFrame

    @property
    def mom_ratio(self) -> float:
        """最新月の前月比（%）。"""
        if not self.prev_month_sales:
            return float("nan")
        return (self.last_month_sales / self.prev_month_sales - 1) * 100


def add_calendar_columns(df: pd.DataFrame, holidays: Dict[date, str]) -> pd.DataFrame:
    df = df.copy()
    df["月"] = df["日付"].dt.strftime("%Y-%m")
    df["日区分"] = df["日付"].dt.date.map(lambda d: day_type(d, holidays))
    df["祝日名"] = df["日付"].dt.date.map(lambda d: holidays.get(d, ""))
    return df


def by_store(df: pd.DataFrame) -> pd.DataFrame:
    g = df.groupby("店舗", sort=False).agg(売上金額=("金額", "sum"), 販売数=("数量", "sum"),
                                         営業日数=("日付", "nunique"))
    g["1日平均"] = (g["売上金額"] / g["営業日数"]).round().astype(int)
    g["構成比(%)"] = (g["売上金額"] / g["売上金額"].sum() * 100).round(1)
    return g.sort_values("売上金額", ascending=False).reset_index()


def by_month(df: pd.DataFrame) -> pd.DataFrame:
    p = df.pivot_table(index="月", columns="店舗", values="金額", aggfunc="sum", fill_value=0)
    p = p[list(dict.fromkeys(df["店舗"]))]  # 店舗の並びは設定どおり
    p["合計"] = p.sum(axis=1)
    p["前月比(%)"] = (p["合計"].pct_change() * 100).round(1)
    return p.reset_index()


def by_product(df: pd.DataFrame) -> pd.DataFrame:
    g = df.groupby(["商品コード", "商品名", "カテゴリ"]).agg(
        売上金額=("金額", "sum"), 販売数=("数量", "sum")).reset_index()
    g["構成比(%)"] = (g["売上金額"] / g["売上金額"].sum() * 100).round(1)
    g = g.sort_values("売上金額", ascending=False).reset_index(drop=True)
    g.insert(0, "順位", range(1, len(g) + 1))
    return g


def by_day_type(df: pd.DataFrame) -> pd.DataFrame:
    daily = df.groupby(["店舗", "日付", "日区分"])["金額"].sum().reset_index()
    g = daily.groupby(["店舗", "日区分"])["金額"].mean().round().astype(int).unstack("日区分")
    g = g.reindex(index=list(dict.fromkeys(df["店舗"])), columns=["平日", "土日祝"])
    g["土日祝/平日"] = (g["土日祝"] / g["平日"]).round(2)
    return g.reset_index().rename(columns={"平日": "平日の1日平均", "土日祝": "土日祝の1日平均"})


def summarize(df: pd.DataFrame) -> Summary:
    m = by_month(df)
    months = m["月"].tolist()
    return Summary(
        total_sales=int(df["金額"].sum()),
        total_qty=int(df["数量"].sum()),
        months=months,
        last_month=months[-1],
        last_month_sales=int(m["合計"].iloc[-1]),
        prev_month_sales=int(m["合計"].iloc[-2]) if len(m) > 1 else 0,
        by_store=by_store(df),
        by_month=m,
        by_product=by_product(df),
        by_day_type=by_day_type(df),
    )
