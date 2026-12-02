"""処理全体の流れ: 読み込み → 加工・統合 → 祝日取得 → 集計 → レポート出力。"""
import logging
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import pandas as pd

from . import aggregate, holidays, loaders, report
from .config import INPUT_DIR, OUTPUT_DIR, STORES

log = logging.getLogger("sales_report")


@dataclass
class Result:
    excel_path: Path
    html_path: Path
    summary: aggregate.Summary
    detail: pd.DataFrame


def run(input_dir: Path = INPUT_DIR, output_dir: Path = OUTPUT_DIR, *, offline: bool = False,
        **holiday_kwargs) -> Result:
    t0 = time.perf_counter()
    log.info("=== 売上集計レポート 自動生成 開始 ===")

    # 1. 読み込みと加工（店舗ごとに形式が違う）
    master = loaders.load_product_master(input_dir)
    log.info("商品マスタ: %d商品", len(master))
    frames = [loaders.load_store(src, input_dir) for src in STORES]

    # 2. 統合とマスタ突き合わせ
    sales = pd.concat(frames, ignore_index=True)
    sales = loaders.merge_with_master(sales, master)
    log.info("統合: %d店舗・%d行（%s〜%s）", sales["店舗"].nunique(), len(sales),
             sales["日付"].min().strftime("%Y-%m-%d"), sales["日付"].max().strftime("%Y-%m-%d"))

    # 3. 外部APIから祝日を取得して日区分を付ける
    years = sales["日付"].dt.year.unique().tolist()
    hol = holidays.fetch_holidays(years, offline=offline, **holiday_kwargs)
    sales = aggregate.add_calendar_columns(sales, hol)
    in_period = sales.loc[sales["祝日名"] != "", "日付"].dt.date.nunique()
    log.info("祝日: 期間内%d日を土日祝として判定", in_period)

    # 4. 集計
    s = aggregate.summarize(sales)
    log.info("集計: 総売上%s円／最新月（%s）%s円（前月比%+.1f%%）",
             f"{s.total_sales:,}", s.last_month, f"{s.last_month_sales:,}", s.mom_ratio)

    # 5. レポート出力
    tag = f"{s.months[0].replace('-', '')}-{s.months[-1].replace('-', '')}"
    out = output_dir / s.last_month
    excel_path = out / f"sales_report_{tag}.xlsx"
    html_path = out / "report.html"
    report.write_excel(s, sales, excel_path)
    log.info("Excel出力: %s", _rel(excel_path))
    charts = report.make_charts(s, out)
    report.write_html(s, charts, html_path, datetime.now().strftime("%Y-%m-%d %H:%M"))
    log.info("HTML出力: %s（グラフ%d枚）", _rel(html_path), len(charts))

    log.info("=== 完了（%.1f秒） ===", time.perf_counter() - t0)
    return Result(excel_path, html_path, s, sales)


def _rel(p: Path) -> str:
    try:
        return str(p.relative_to(Path.cwd()))
    except ValueError:
        return str(p)
