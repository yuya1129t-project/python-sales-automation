"""サブパス（例: /demo/python-sales-automation/）に静的に置くページを site/ に作る。

中身: デモの説明ページ（index.html）、生成されたHTMLレポート（report/）、
ダミーの入力ファイルと出力Excelのダウンロード（downloads/）、画像（images/）。
相対パスだけで作るので、どのフォルダに置いても開ける。

先に scripts/make_shots.py を実行しておくこと（output/ と shots/ を使う）。

    python scripts/build_site.py
"""
import html
import shutil
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from sales_report.config import COMPANY_NAME, INPUT_DIR, OUTPUT_DIR  # noqa: E402

SITE = ROOT / "site"
SHOTS = ROOT / "shots"
NOTICE = "デモ（ダミーデータで再現・実際の納品物ではありません）"
IMG_NOTICE = "画面イメージ（デモで再現・実際の納品物ではありません）"
IMAGES = ["01_input_csv.png", "02_input_excel.png", "03_terminal_run.png",
          "04_excel_monthly.png", "05_excel_products.png", "08_schedule.png", "card.png"]

CSS = """
*{box-sizing:border-box}html{-webkit-text-size-adjust:100%}
body{margin:0;background:#f3f2ef;color:#0b0b0b;font-family:"Hiragino Sans","Noto Sans JP",sans-serif;line-height:1.75}
a{color:#1f5fa8}
.notice{background:#b3261e;color:#fff;text-align:center;font-size:14px;font-weight:700;padding:8px 12px}
header{background:#1f3a5f;color:#fff;padding:44px 20px 40px}
.in{max-width:1080px;margin:0 auto}
header .kicker{font-size:13px;opacity:.8;margin:0 0 6px;letter-spacing:.04em}
h1{font-size:30px;line-height:1.4;margin:0 0 12px}
header p.lead{margin:0 0 22px;opacity:.92;max-width:760px}
.btns{display:flex;flex-wrap:wrap;gap:12px}
.btn{display:inline-block;padding:11px 20px;border-radius:8px;font-weight:700;text-decoration:none;font-size:15px}
.btn.primary{background:#fff;color:#1f3a5f}.btn.ghost{border:1px solid rgba(255,255,255,.6);color:#fff}
main{padding:12px 20px 40px}
section{background:#fcfcfb;border:1px solid #e4e3df;border-radius:12px;padding:28px 28px 24px;margin:22px 0}
h2{font-size:21px;margin:0 0 6px}h3{font-size:16px;margin:22px 0 6px}
p.sub{color:#52514e;margin:0 0 16px;font-size:14px}
.feat{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin:0;padding:0;list-style:none}
.feat li{background:#f3f2ef;border-radius:10px;padding:14px 16px;font-size:14px}
.feat b{display:block;font-size:15px;margin-bottom:2px}
.flow{display:grid;grid-template-columns:repeat(5,1fr);gap:10px;margin:8px 0 6px;padding:0;list-style:none;counter-reset:s}
.flow li{position:relative;background:#eef3f9;border:1px solid #d3deea;border-radius:10px;padding:14px 12px;font-size:13px}
.flow li b{display:block;font-size:14.5px;margin-bottom:4px;color:#1f3a5f}
.flow li b::before{counter-increment:s;content:counter(s) ". "}
.flow li:not(:last-child)::after{content:"→";position:absolute;right:-10px;top:50%;transform:translate(50%,-50%);color:#7a8aa0;font-weight:700}
.side{font-size:13px;color:#52514e;margin:10px 0 0}
figure{margin:14px 0 0}figure img{width:100%;height:auto;display:block;border-radius:8px;border:1px solid #e4e3df;background:#fff}
figcaption{font-size:13px;color:#52514e;margin-top:6px}
.imgnote{display:block;font-size:12px;color:#8a3b34;margin-top:2px}
.two{display:grid;grid-template-columns:1fr 1fr;gap:18px}
.dl{display:flex;flex-wrap:wrap;gap:10px;margin:14px 0 0}
.dl a{display:inline-flex;align-items:center;gap:8px;background:#1f3a5f;color:#fff;text-decoration:none;border-radius:8px;padding:10px 16px;font-size:14px;font-weight:700}
.dl a small{font-weight:400;opacity:.8}
.report-frame{width:100%;height:720px;border:1px solid #e4e3df;border-radius:8px;background:#fff;display:block;margin-top:14px}
footer{max-width:1080px;margin:0 auto;padding:0 20px 40px;font-size:12.5px;color:#52514e}
@media (max-width:820px){h1{font-size:23px}header{padding:30px 16px}main{padding:6px 12px 28px}
section{padding:20px 16px;margin:16px 0}.feat,.two{grid-template-columns:1fr}
.flow{grid-template-columns:1fr;gap:26px}.flow li:not(:last-child)::after{content:"↓";right:50%;top:100%;transform:translate(50%,1px);font-size:16px}
.report-frame{height:560px}}
"""


def _kb(p: Path) -> str:
    return f"{max(1, round(p.stat().st_size / 1024))}KB"


def build() -> None:
    reports = sorted(OUTPUT_DIR.glob("*/report.html"))
    if not reports:
        sys.exit("output/ がありません。先に scripts/make_shots.py（または run_report.py）を実行してください。")
    out = reports[-1].parent
    if SITE.exists():
        shutil.rmtree(SITE)
    (SITE / "report").mkdir(parents=True)
    (SITE / "downloads").mkdir()
    (SITE / "images").mkdir()

    # 1. 生成されたHTMLレポート（上部にデモの表示と戻るリンクを足す）
    for png in out.glob("*.png"):
        shutil.copy2(png, SITE / "report" / png.name)
    rep = reports[-1].read_text(encoding="utf-8")
    bar = ('<div style="background:#b3261e;color:#fff;text-align:center;font-size:13px;font-weight:700;'
           f'padding:7px 10px">{NOTICE}　<a href="../" target="_top" style="color:#fff">← デモの説明に戻る</a></div>')
    rep = rep.replace("<body>", "<body>" + bar, 1)
    (SITE / "report" / "index.html").write_text(rep, encoding="utf-8")

    # 2. ダウンロード（ダミーの入力ファイル一式と出力Excel）
    zip_path = SITE / "downloads" / "sample_input_dummy.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(INPUT_DIR.rglob("*")):
            if f.is_file():
                info = zipfile.ZipInfo(f"sample_input_dummy/{f.relative_to(INPUT_DIR).as_posix()}",
                                       date_time=(2026, 12, 1, 0, 0, 0))
                info.compress_type = zipfile.ZIP_DEFLATED
                z.writestr(info, f.read_bytes())
    xlsx_src = next(out.glob("sales_report_*.xlsx"))
    xlsx = SITE / "downloads" / xlsx_src.name.replace(".xlsx", "_dummy.xlsx")
    shutil.copy2(xlsx_src, xlsx)

    # 3. 画像
    for name in IMAGES:
        shutil.copy2(SHOTS / name, SITE / "images" / name)

    (SITE / "index.html").write_text(index_html(zip_path, xlsx), encoding="utf-8")
    for p in sorted(SITE.rglob("*")):
        if p.is_file():
            print(f"{p.relative_to(ROOT)}  {_kb(p)}")


def fig(name: str, alt: str, cap: str) -> str:
    return (f'<figure><img src="images/{name}" alt="{html.escape(alt)}" loading="lazy">'
            f'<figcaption>{cap}<span class="imgnote">{IMG_NOTICE}</span></figcaption></figure>')


def index_html(zip_path: Path, xlsx: Path) -> str:
    title = "売上データの集計・レポート自動化（Python）デモ"
    desc = ("3店舗の形式がばらばらな売上CSV・Excelを読み込んで統合し、祝日APIの情報も使って集計、"
            "Excelとグラフ入りレポートを自動で作り、毎月決まった時刻に定期実行するツールのデモです。")
    return f"""<!doctype html>
<html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{title}｜{NOTICE}</title>
<meta name="description" content="{html.escape(desc)}">
<meta property="og:title" content="{title}">
<meta property="og:description" content="{html.escape(desc)}">
<meta property="og:image" content="https://zone-web.jp/demo/python-sales-automation/images/card.png">
<style>{CSS}</style></head><body>
<div class="notice">{NOTICE}</div>
<header><div class="in">
<p class="kicker">Python／業務自動化／データ集計</p>
<h1>{title}</h1>
<p class="lead">{html.escape(desc)}受託で担当した機能を、架空の会社「{COMPANY_NAME}」のダミーデータで再現しています。</p>
<div class="btns"><a class="btn primary" href="report/">生成されたレポートを開く</a>
<a class="btn ghost" href="#downloads">入力・出力ファイルをダウンロード</a></div>
</div></header>
<main><div class="in">

<section>
<h2>できること</h2>
<p class="sub">手作業でまとめていた月次の売上集計を、コマンド1つ（または定期実行）で終わらせます。</p>
<ul class="feat">
<li><b>Excel・CSVの読み込みと加工</b>Shift_JIS／UTF-8、列名・日付形式の違い、カンマ付きや全角の数字、表記ゆれ、合計行・空行・重複行を処理</li>
<li><b>複数ファイルの統合</b>3店舗×6か月（CSV 12ファイル＋Excel 6シート）を1つの表にまとめ、商品マスタと突き合わせ</li>
<li><b>外部APIからの取得</b>祝日APIから祝日を取得して「平日／土日祝」を判定。通信できない時は同梱のデータに自動で切り替え</li>
<li><b>売上の自動集計</b>店舗別・月別（前月比）・商品別（順位・構成比）、平日と土日祝の1日平均</li>
<li><b>レポートの自動生成</b>グラフ付きのExcel（5シート）と、PC・スマホで見られるHTMLレポート</li>
<li><b>定期実行</b>cron・launchdで毎月1日7:00に実行。ログを残し、失敗したら終了コードで知らせる</li>
</ul>
</section>

<section>
<h2>処理の流れ</h2>
<ol class="flow">
<li><b>読み込み・加工</b>店舗ごとに形式の違うCSV・Excelを共通の形にそろえる</li>
<li><b>統合・突き合わせ</b>3店舗分を1つにまとめ、商品マスタにないコードは警告して除外</li>
<li><b>祝日の取得</b>祝日APIから取得（キャッシュ・失敗時は同梱データ）</li>
<li><b>集計</b>店舗別・月別・商品別・平日／土日祝</li>
<li><b>レポート出力</b>Excel（グラフ付き）とHTMLレポート、実行ログ</li>
</ol>
<p class="side">定期実行：cron／launchd → 入口スクリプト（run_report.sh）→ 上の1〜5を実行 → ログに記録</p>
</section>

<section>
<h2>入力ファイル（ダミー）</h2>
<p class="sub">3店舗がそれぞれ違う形式で売上を記録している、という想定です。</p>
{fig("01_input_csv.png", "青葉店のCSVと緑町店のCSV", "青葉店はPOSの月次CSV（Shift_JIS・二重送信の重複行あり）、緑町店は英語の列名で商品コードの表記がゆれるCSV")}
{fig("02_input_excel.png", "若葉店のExcel日報", "若葉店は月ごとにシートを分けたExcel日報（表題行・合計行・カンマ付きや全角の数字が混在）")}
</section>

<section>
<h2>実行の様子</h2>
{fig("03_terminal_run.png", "ターミナルでの実行ログ", "ダミーデータの作成とレポート生成。読み込んだ行数・除外した行数・マスタにない商品コードの警告をログに残す")}
</section>

<section>
<h2>生成されたレポート</h2>
<p class="sub">下は実際に生成されたHTMLレポートです。<a href="report/">別ページで開く</a>と全体を見られます。</p>
<iframe class="report-frame" src="report/" title="生成されたHTMLレポート" loading="lazy"></iframe>
<p class="imgnote">{IMG_NOTICE}。会社名・店舗名・商品名・数値はすべて架空です。</p>
<h3>Excelレポート（表とグラフも自動で作成）</h3>
<div class="two">
{fig("04_excel_monthly.png", "出力Excelの月別シート", "「月別」シート：店舗別の月次売上と前月比、積み上げグラフ")}
{fig("05_excel_products.png", "出力Excelの商品別シート", "「商品別」シート：売上ランキングと横棒グラフ")}
</div>
</section>

<section id="downloads">
<h2>ファイルのダウンロード（ダミー）</h2>
<p class="sub">どちらも架空のデータです。入力ファイル一式をこのツールに通すと、右の出力Excelができます。</p>
<div class="dl">
<a href="downloads/{zip_path.name}" download>入力ファイル一式（CSV・Excel）<small>ZIP・{_kb(zip_path)}</small></a>
<a href="downloads/{xlsx.name}" download>出力Excel（5シート）<small>XLSX・{_kb(xlsx)}</small></a>
</div>
</section>

<section>
<h2>定期実行</h2>
{fig("08_schedule.png", "cronとlaunchdの設定例と実行ログ", "毎月1日7:00に実行するcron・launchdの設定例と、入口スクリプトから動かした時のログ")}
</section>

</div></main>
<footer>{NOTICE}。会社名・店舗名・商品名・数値はすべて架空です。
使用技術：Python（pandas・openpyxl・matplotlib・requests）、pytest、cron／launchd。</footer>
</body></html>
"""


if __name__ == "__main__":
    build()
