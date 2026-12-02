"""レポートの自動生成（Excel の集計ブック＋グラフ入り HTML）。"""
import html
import logging
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402
from matplotlib import font_manager  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.chart import BarChart, Reference  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

from .aggregate import Summary  # noqa: E402
from .config import COMPANY_NAME  # noqa: E402

log = logging.getLogger(__name__)

# 色（店舗 1〜3 は固定の順番で割り当てる）
SERIES = ["#2a78d6", "#eb6834", "#1baf7a"]
INK = "#0b0b0b"
INK_2 = "#52514e"
GRID = "#e4e3df"
SURFACE = "#fcfcfb"

# ---------------------------------------------------------------- matplotlib

_JP_FONT_FILES = [
    "/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc",
    "/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc",
]


def _setup_font() -> None:
    for f in _JP_FONT_FILES:
        if Path(f).exists():
            font_manager.fontManager.addfont(f)
    installed = {f.name for f in font_manager.fontManager.ttflist}
    wanted = ["Hiragino Sans", "Noto Sans CJK JP", "IPAexGothic"]
    plt.rcParams["font.family"] = [f for f in wanted if f in installed] + ["DejaVu Sans"]
    plt.rcParams.update({
        "axes.edgecolor": GRID, "axes.labelcolor": INK_2, "xtick.color": INK_2,
        "ytick.color": INK_2, "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8,
        "axes.axisbelow": True, "axes.spines.top": False, "axes.spines.right": False,
        "figure.facecolor": SURFACE, "axes.facecolor": SURFACE, "font.size": 11,
    })


def _man(v, _pos=None) -> str:
    return f"{v / 10000:,.0f}万"


def _save(fig, path: Path) -> None:
    fig.tight_layout()
    fig.savefig(path, dpi=160, facecolor=SURFACE)
    plt.close(fig)


def _monthly_chart(s: Summary, stores: list, path: Path, figsize, fs: int) -> None:
    m = s.by_month
    labels = [f"{int(x[5:])}月" for x in m["月"]]
    pos = list(range(len(labels)))
    bottom = [0.0] * len(labels)
    with plt.rc_context({"font.size": fs}):
        fig, ax = plt.subplots(figsize=figsize)
        for i, st in enumerate(stores):
            vals = [float(v) for v in m[st]]
            ax.bar(pos, vals, bottom=bottom, color=SERIES[i], label=st, width=0.62,
                   edgecolor=SURFACE, linewidth=2)
            bottom = [b + v for b, v in zip(bottom, vals)]
        ax.set_xticks(pos, labels)
        for x, total in zip(pos, m["合計"]):
            ax.annotate(_man(total), (x, float(total)), xytext=(0, 4), textcoords="offset points",
                        ha="center", fontsize=fs - 1, color=INK)
        ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(_man))
        ax.grid(axis="x", visible=False)
        ax.set_ylim(0, m["合計"].max() * 1.12)
        ax.legend(ncol=len(stores), frameon=False, loc="upper left", bbox_to_anchor=(0, 1.14),
                  handlelength=1.2, columnspacing=1.0)
        _save(fig, path)


def make_charts(s: Summary, out_dir: Path) -> dict:
    _setup_font()
    out_dir.mkdir(parents=True, exist_ok=True)
    paths = {}
    stores = [c for c in s.by_month.columns if c not in ("月", "合計", "前月比(%)")]

    # 1) 月別売上（店舗別の積み上げ）。スマホ用は縦長・大きい文字で別に作る
    _monthly_chart(s, stores, out_dir / "monthly.png", figsize=(8, 4.2), fs=11)
    _monthly_chart(s, stores, out_dir / "monthly_sp.png", figsize=(5, 4.6), fs=13)
    paths["monthly"] = "monthly.png"
    paths["monthly_sp"] = "monthly_sp.png"

    # 2) 商品別売上（横棒）
    p = s.by_product.iloc[::-1]
    fig, ax = plt.subplots(figsize=(6, 4.4))
    ypos = list(range(len(p)))
    ax.barh(ypos, [float(v) for v in p["売上金額"]], color=SERIES[0], height=0.6)
    ax.set_yticks(ypos, p["商品名"].tolist())
    for y, v in zip(ypos, p["売上金額"]):
        ax.annotate(_man(v), (float(v), y), xytext=(4, 0), textcoords="offset points",
                    va="center", fontsize=10, color=INK)
    ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(_man))
    ax.grid(axis="y", visible=False)
    ax.set_xlim(0, p["売上金額"].max() * 1.18)
    _save(fig, out_dir / "products.png")
    paths["products"] = "products.png"

    # 3) 平日と土日祝の 1 日平均（店舗別）
    d = s.by_day_type
    fig, ax = plt.subplots(figsize=(6, 3.6))
    x = range(len(d))
    w = 0.36
    ax.bar([i - w / 2 for i in x], d["平日の1日平均"], width=w - 0.02, color=SERIES[0], label="平日")
    ax.bar([i + w / 2 for i in x], d["土日祝の1日平均"], width=w - 0.02, color=SERIES[1],
           label="土日祝")
    ax.set_xticks(list(x), d["店舗"])
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:,.0f}円"))
    ax.grid(axis="x", visible=False)
    ax.legend(ncol=2, frameon=False, loc="upper left", bbox_to_anchor=(0, 1.15))
    _save(fig, out_dir / "daytype.png")
    paths["daytype"] = "daytype.png"
    return paths


# ---------------------------------------------------------------- Excel

_HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")
_HEAD_FONT = Font(bold=True, color="FFFFFF")
_THIN = Side(style="thin", color="D0D0D0")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_YEN = '#,##0"円"'


def _write_table(ws, df: pd.DataFrame, start_row: int, yen_cols=(), pct_cols=()) -> int:
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(row=start_row, column=j, value=col)
        c.fill, c.font, c.border = _HEAD_FILL, _HEAD_FONT, _BORDER
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(df.itertuples(index=False), start=start_row + 1):
        for j, (col, v) in enumerate(zip(df.columns, row), start=1):
            if isinstance(v, float) and pd.isna(v):
                v = None
            elif hasattr(v, "item"):
                v = v.item()
            c = ws.cell(row=i, column=j, value=v)
            c.border = _BORDER
            if col in yen_cols:
                c.number_format = _YEN
            elif col in pct_cols:
                c.number_format = '0.0"%"'
            elif isinstance(v, int):
                c.number_format = "#,##0"
    return start_row + len(df)


def _display_width(c) -> float:
    """セルの表示幅のおおよそ（全角は2、数値は桁区切りと「円」を含めて数える）。"""
    v = c.value
    if isinstance(v, (int, float)):
        text = f"{v:,.1f}" if isinstance(v, float) else f"{v:,}"
        return len(text) + (2 if "円" in c.number_format else 1)
    text = str(v)
    return sum(2 if ord(ch) > 0x2E7F else 1.1 for ch in text)


def _autowidth(ws, min_w=8, max_w=40, skip_rows=(1, 2)) -> None:
    """列幅を中身に合わせる（表題の行は幅の計算に入れない）。"""
    for col_cells in ws.columns:
        letter = get_column_letter(col_cells[0].column)
        width = max((_display_width(c) for c in col_cells
                     if c.value is not None and c.row not in skip_rows), default=min_w)
        ws.column_dimensions[letter].width = max(min_w, min(max_w, width + 2))


def _color_series(chart, colors) -> None:
    for ser, color in zip(chart.series, colors):
        ser.graphicalProperties.solidFill = color.lstrip("#")
        ser.graphicalProperties.line.solidFill = color.lstrip("#")


def write_excel(s: Summary, detail: pd.DataFrame, path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "サマリー"
    ws["A1"] = f"{COMPANY_NAME} 売上集計レポート"
    ws["A1"].font = Font(bold=True, size=16)
    ws["A2"] = f"対象期間：{s.months[0]}〜{s.months[-1]}（ダミーデータによるデモ）"
    ws["A2"].font = Font(color="666666")
    kpis = [
        ("総売上", s.total_sales, _YEN),
        (f"最新月（{s.last_month}）の売上", s.last_month_sales, _YEN),
        ("前月比", round(s.mom_ratio, 1), '+0.0"%";-0.0"%"'),
        ("販売数", s.total_qty, '#,##0"点"'),
    ]
    for i, (label, value, fmt) in enumerate(kpis, start=4):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True)
        c = ws.cell(row=i, column=2, value=value)
        c.number_format = fmt
        c.font = Font(size=12)
    ws.cell(row=9, column=1, value="店舗別").font = Font(bold=True, size=12)
    end = _write_table(ws, s.by_store, 10, yen_cols=("売上金額", "1日平均"), pct_cols=("構成比(%)",))
    _autowidth(ws)
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 16

    # 月別（表＋積み上げ縦棒グラフ）
    wm = wb.create_sheet("月別")
    wm["A1"] = "月別売上（店舗別）"
    wm["A1"].font = Font(bold=True, size=14)
    stores = [c for c in s.by_month.columns if c not in ("月", "合計", "前月比(%)")]
    end = _write_table(wm, s.by_month, 3, yen_cols=tuple(stores) + ("合計",),
                       pct_cols=("前月比(%)",))
    chart = BarChart()
    chart.type, chart.grouping, chart.overlap = "col", "stacked", 100
    chart.title = "月別売上（店舗別の積み上げ）"
    chart.y_axis.numFmt = "#,##0"
    chart.y_axis.majorGridlines = None
    data = Reference(wm, min_col=2, max_col=1 + len(stores), min_row=3, max_row=end)
    cats = Reference(wm, min_col=1, min_row=4, max_row=end)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    _color_series(chart, SERIES)
    chart.height, chart.width = 8, 16
    wm.add_chart(chart, f"A{end + 3}")
    _autowidth(wm)

    # 商品別（表＋横棒グラフ）
    wp = wb.create_sheet("商品別")
    wp["A1"] = "商品別売上ランキング"
    wp["A1"].font = Font(bold=True, size=14)
    end = _write_table(wp, s.by_product, 3, yen_cols=("売上金額",), pct_cols=("構成比(%)",))
    bc = BarChart()
    bc.type = "bar"
    bc.title = "商品別売上"
    bc.legend = None
    bc.y_axis.numFmt = "#,##0"
    bc.x_axis.scaling.orientation = "maxMin"
    bc.add_data(Reference(wp, min_col=5, min_row=3, max_row=end), titles_from_data=True)
    bc.set_categories(Reference(wp, min_col=3, min_row=4, max_row=end))
    _color_series(bc, SERIES[:1])
    bc.height, bc.width = 8, 16
    wp.add_chart(bc, f"A{end + 3}")
    _autowidth(wp)

    # 平日・土日祝
    wd = wb.create_sheet("平日・土日祝")
    wd["A1"] = "平日と土日祝の1日平均売上（祝日は祝日APIから取得）"
    wd["A1"].font = Font(bold=True, size=14)
    _write_table(wd, s.by_day_type, 3, yen_cols=("平日の1日平均", "土日祝の1日平均"))
    _autowidth(wd)

    # 明細（統合後の全データ）
    wdt = wb.create_sheet("明細")
    cols = ["店舗", "日付", "月", "日区分", "祝日名", "商品コード", "商品名", "カテゴリ",
            "数量", "金額", "元ファイル"]
    det = detail[cols].copy()
    det["日付"] = det["日付"].dt.date
    _write_table(wdt, det, 1, yen_cols=("金額",))
    for row in wdt.iter_rows(min_row=2, min_col=2, max_col=2):
        for c in row:
            c.number_format = "yyyy-mm-dd"
    wdt.auto_filter.ref = wdt.dimensions
    wdt.freeze_panes = "A2"
    _autowidth(wdt, skip_rows=())
    wdt.column_dimensions["B"].width = 12

    for sheet in wb.worksheets:  # 印刷は横向き・横1ページに収める
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


# ---------------------------------------------------------------- HTML


def _fmt(v, col: str) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "—"
    if col in ("売上金額", "1日平均", "合計", "平日の1日平均", "土日祝の1日平均") or col.endswith("店"):
        return f"{int(v):,}円"
    if col.endswith("(%)"):
        return f"{v:+.1f}%" if col == "前月比(%)" else f"{v:.1f}%"
    if col == "土日祝/平日":
        return f"{v:.2f}倍"
    if isinstance(v, (int,)) or (hasattr(v, "dtype") and "int" in str(v.dtype)):
        return f"{int(v):,}"
    return html.escape(str(v))


def _table(df: pd.DataFrame) -> str:
    num = {c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])}
    head = "".join(f'<th class="{"n" if c in num else ""}">{html.escape(c)}</th>' for c in df.columns)
    rows = []
    for r in df.itertuples(index=False):
        tds = "".join(f'<td class="{"n" if c in num else ""}">{_fmt(v, c)}</td>'
                      for c, v in zip(df.columns, r))
        rows.append(f"<tr>{tds}</tr>")
    hint = '<p class="hint">表は横にスクロールできます</p>' if len(df.columns) > 4 else ""
    return (f'<div class="tw"><table><thead><tr>{head}</tr></thead><tbody>{"".join(rows)}</tbody>'
            f'</table></div>{hint}')


def write_html(s: Summary, chart_paths: dict, path: Path, generated_at: str) -> None:
    mom = s.mom_ratio
    top_store = s.by_store.iloc[0]
    top_product = s.by_product.iloc[0]
    kpi = [
        ("総売上（6か月）", f"{s.total_sales:,}<small>円</small>", f"{s.months[0]}〜{s.months[-1]}"),
        (f"{int(s.last_month[5:])}月の売上", f"{s.last_month_sales:,}<small>円</small>",
         f"前月比{mom:+.1f}%"),
        ("販売数", f"{s.total_qty:,}<small>点</small>", "3店舗の合計"),
        ("売上1位の店舗", html.escape(top_store["店舗"]), f"構成比{top_store['構成比(%)']:.1f}%"),
    ]
    kpi_html = "".join(
        f'<div class="kpi"><div class="kl">{a}</div><div class="kv">{b}</div><div class="ks">{c}</div></div>'
        for a, b, c in kpi)
    css = """
*{box-sizing:border-box}body{margin:0;background:#f3f2ef;color:#0b0b0b;font-family:"Hiragino Sans","Noto Sans JP",sans-serif;line-height:1.6}
header{background:#1f3a5f;color:#fff;padding:28px 24px}header .in,main{max-width:1120px;margin:0 auto}
h1{font-size:24px;margin:0 0 4px}header p{margin:0;opacity:.85;font-size:14px}
main{padding:24px}.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-bottom:24px}
.kpi{background:#fcfcfb;border-radius:10px;padding:16px 18px;border:1px solid #e4e3df}
.kl{font-size:13px;color:#52514e}.kv{font-size:clamp(20px,2.4vw,26px);white-space:nowrap;font-weight:700;font-variant-numeric:tabular-nums;line-height:1.3;margin:4px 0}
.kv small{font-size:14px;font-weight:400;margin-left:2px}.ks{font-size:13px;color:#52514e}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:16px}
section{background:#fcfcfb;border-radius:10px;padding:18px 20px;border:1px solid #e4e3df;margin-bottom:16px;min-width:0}
h2{font-size:17px;margin:0 0 4px}.lead{font-size:13px;color:#52514e;margin:0 0 10px}
img{width:100%;height:auto;display:block}
.tw{overflow-x:auto;margin-top:10px}table{border-collapse:collapse;width:100%;font-size:13px;font-variant-numeric:tabular-nums}
th,td{padding:6px 8px;border-bottom:1px solid #e4e3df;text-align:left;white-space:nowrap}th{color:#52514e;font-weight:600;background:#f3f2ef}
.n{text-align:right}footer{max-width:1120px;margin:0 auto;padding:0 24px 32px;font-size:12px;color:#52514e}
.hint{display:none;font-size:11px;color:#52514e;margin:4px 0 0}
@media (max-width:760px){.kpis{grid-template-columns:1fr 1fr;gap:10px}.kv{font-size:19px;white-space:nowrap}.kv small{font-size:12px}
.grid{grid-template-columns:1fr}header{padding:20px 16px}h1{font-size:19px}main{padding:14px}section{padding:14px}
table{font-size:12px}th,td{padding:5px 6px}.hint{display:block}}
"""
    body = f"""<!doctype html><html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{COMPANY_NAME} 売上集計レポート {s.last_month}</title><style>{css}</style></head><body>
<header><div class="in"><h1>{COMPANY_NAME} 売上集計レポート</h1>
<p>対象期間：{s.months[0]}〜{s.months[-1]}／自動生成：{html.escape(generated_at)}／ダミーデータによるデモ</p></div></header>
<main>
<div class="kpis">{kpi_html}</div>
<section><h2>月別売上（店舗別）</h2><p class="lead">3店舗の月次CSV・Excel日報を統合して集計。棒の上は3店舗の合計。</p>
<picture><source media="(max-width:760px)" srcset="{chart_paths['monthly_sp']}">
<img src="{chart_paths['monthly']}" alt="月別売上の積み上げ棒グラフ"></picture>{_table(s.by_month)}</section>
<div class="grid">
<section><h2>商品別売上</h2><p class="lead">1位は「{html.escape(top_product['商品名'])}」（構成比{top_product['構成比(%)']:.1f}%）。</p>
<img src="{chart_paths['products']}" alt="商品別売上の横棒グラフ">{_table(s.by_product[["順位", "商品名", "売上金額", "販売数", "構成比(%)"]])}</section>
<section><h2>店舗別</h2><p class="lead">営業日1日あたりの平均も算出。</p>{_table(s.by_store)}
<h2 style="margin-top:22px">平日と土日祝の1日平均</h2><p class="lead">祝日は祝日APIから取得して判定。</p>
<img src="{chart_paths['daytype']}" alt="平日と土日祝の1日平均売上の棒グラフ">{_table(s.by_day_type)}</section>
</div>
</main>
<footer>このレポートはPython（pandas・openpyxl・matplotlib）で自動生成しています。データはすべて架空のダミーです。</footer>
</body></html>"""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(body, encoding="utf-8")
