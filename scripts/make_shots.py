"""説明用の画像（shots/*.png）を作る。

必要なもの: Google Chrome（headless でスクリーンショット）、LibreOffice（Excel を描画）、
requirements-shots.txt（pypdfium2）。すべての画像の右下に「デモ画面（再現）」を入れる。

    python scripts/make_shots.py
"""
import html
import os
import shutil
import subprocess
import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
SHOTS = ROOT / "shots"
WORK = SHOTS / "_work"
PY = sys.executable
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
SOFFICE = shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice"
FONT_BOLD = "/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc"
LABEL = "デモ画面（再現）"

BASE_CSS = """
*{box-sizing:border-box}body{margin:0;padding:32px;background:#e9ecef;font-family:"Hiragino Sans",sans-serif;color:#1d1d1f}
.win{background:#fff;border-radius:10px;box-shadow:0 8px 30px rgba(0,0,0,.12);overflow:hidden;border:1px solid #d5d8dc}
.bar{display:flex;align-items:center;gap:8px;padding:10px 14px;background:#f3f4f6;border-bottom:1px solid #dde0e4;font-size:13px;color:#555}
.dot{width:12px;height:12px;border-radius:50%;display:inline-block}.dot.r{background:#ff5f57}.dot.y{background:#febc2e}.dot.g{background:#28c840}
.ttl{margin-left:8px}.cap{font-size:14px;color:#444;margin:0 0 10px 2px;font-weight:600}
"""


def win(title: str, inner: str, dark: bool = False) -> str:
    style = ' style="background:#2b2d31;color:#bbb;border-color:#1e1f22"' if dark else ""
    return (f'<div class="win"><div class="bar"{style}><span class="dot r"></span><span class="dot y">'
            f'</span><span class="dot g"></span><span class="ttl">{html.escape(title)}</span></div>{inner}</div>')


def page(body: str, extra_css: str = "", width: int = 1280) -> str:
    return (f'<!doctype html><html lang="ja"><head><meta charset="utf-8"><style>{BASE_CSS}'
            f'body{{width:{width}px}}{extra_css}</style></head><body>{body}</body></html>')


# ---------------------------------------------------------------- 撮影と仕上げ


def chrome_shot(html_path: Path, out: Path, width: int, scale: float = 1.0, height: int = 6000,
                bg=None, with_stamp: bool = True, trim: bool = True) -> None:
    """Chrome headless で撮り、下の余白を切り落とす。"""
    raw = WORK / f"raw_{out.stem}.png"
    subprocess.run([
        CHROME, "--headless=new", "--disable-gpu", "--hide-scrollbars", "--no-first-run",
        f"--user-data-dir={WORK / 'chrome-profile'}", f"--window-size={width},{height}",
        f"--force-device-scale-factor={scale}", f"--screenshot={raw}", html_path.as_uri(),
    ], check=True, capture_output=True)
    img = Image.open(raw).convert("RGB")
    bgc = bg or img.getpixel((img.width - 1, img.height - 1))
    if not trim:
        (stamp(img) if with_stamp else img).save(out, optimize=True)
        raw.unlink()
        return
    bottom = img.height
    px = img.load()
    step = max(1, img.width // 200)
    while bottom > 1 and all(px[x, bottom - 1] == bgc for x in range(0, img.width, step)):
        bottom -= 1
    pad = int(32 * scale)
    img = img.crop((0, 0, img.width, min(img.height, bottom + pad)))
    (stamp(img) if with_stamp else img).save(out, optimize=True)
    raw.unlink()


def stamp(img: Image.Image) -> Image.Image:
    """右下に小さく「デモ画面（再現）」を入れる。"""
    img = img.convert("RGBA")
    size = max(13, int(img.width * 0.0115))
    font = ImageFont.truetype(FONT_BOLD, size)
    layer = Image.new("RGBA", img.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    l, t, r, b = d.textbbox((0, 0), LABEL, font=font)
    pw, ph = int(size * 0.7), int(size * 0.4)
    w, h = r - l + pw * 2, b - t + ph * 2
    x, y = img.width - w - int(size * 0.9), img.height - h - int(size * 0.9)
    d.rounded_rectangle((x, y, x + w, y + h), radius=h // 2, fill=(20, 20, 20, 170))
    d.text((x + pw - l, y + ph - t), LABEL, font=font, fill=(255, 255, 255, 240))
    return Image.alpha_composite(img, layer).convert("RGB")


def write(name: str, text: str) -> Path:
    p = WORK / f"{name}.html"
    p.write_text(text, encoding="utf-8")
    return p


# ---------------------------------------------------------------- 1. 入力ファイル

GRID_CSS = """
table.sheet{border-collapse:collapse;font-size:14px;font-variant-numeric:tabular-nums}
.sheet td,.sheet th{border:1px solid #dadce0;padding:5px 10px;white-space:nowrap;height:28px}
.sheet th{background:#f1f3f4;color:#666;font-weight:400;font-size:12px;text-align:center;min-width:36px}
.sheet td.n{text-align:right}.sheet td.hd{background:#ddebf7;font-weight:700}.sheet td.b{font-weight:700}
.tabs{display:flex;gap:2px;padding:0 10px;background:#f1f3f4;border-top:1px solid #dadce0;font-size:12px}
.tabs span{padding:7px 14px;color:#555}.tabs span.on{background:#fff;color:#137333;font-weight:700;border-bottom:2px solid #137333}
pre.raw{margin:0;padding:14px 18px;font:14px/1.7 Menlo,"Hiragino Sans",monospace;background:#fff;white-space:pre}
.two{display:grid;grid-template-columns:1fr 1fr;gap:24px;align-items:start}
"""


def grid(rows, header_rows=(), bold_rows=(), num_cols=(), title_rows=()) -> str:
    ncol = max(len(r) for r in rows)
    letters = "ABCDEFGHIJ"[:ncol]
    out = ['<table class="sheet"><tr><th></th>' + "".join(f"<th>{c}</th>" for c in letters) + "</tr>"]
    for i, r in enumerate(rows, start=1):
        if i in title_rows:  # 表題は右のセルへはみ出して表示（Excel と同じ見え方）
            out.append(f'<tr><th>{i}</th><td class="b" style="position:relative">'
                       f'<span style="position:absolute;left:10px;top:5px;white-space:nowrap">'
                       f'{html.escape(str(r[0]))}</span></td>' + "<td></td>" * (ncol - 1) + "</tr>")
            continue
        cells = []
        for j in range(ncol):
            v = r[j] if j < len(r) else ""
            v = "" if v is None else v
            cls = "hd" if i in header_rows else ("b" if i in bold_rows else "")
            if j in num_cols and i not in header_rows:
                cls += " n"
            cells.append(f'<td class="{cls.strip()}">{html.escape(str(v))}</td>')
        out.append(f"<tr><th>{i}</th>{''.join(cells)}</tr>")
    out.append("</table>")
    return "".join(out)


def shot_inputs() -> None:
    inp = ROOT / "data" / "input"
    # 青葉店 CSV（Shift_JIS）をグリッドで、緑町店 CSV をテキストで並べる
    aoba = (inp / "aoba" / "aoba_2026-08.csv").read_bytes().decode("cp932").splitlines()[:15]
    aoba_rows = [line.split(",") for line in aoba]
    midori = (inp / "midori" / "midori_sales_202610.csv").read_text(encoding="utf-8-sig").splitlines()
    midori_txt = "\n".join(midori[:14] + ["…", midori[-1]])
    body = ('<div class="two"><div><p class="cap">青葉店：POSの月次CSV（Shift_JIS）</p>'
            + win("aoba_2026-08.csv", f'<div style="padding:12px">{grid(aoba_rows, header_rows=(1,), num_cols=(2, 3))}</div>')
            + '</div><div><p class="cap">緑町店：別システムのCSV（英語の列名・日付は「/」区切り）</p>'
            + win("midori_sales_202610.csv", f'<pre class="raw">{html.escape(midori_txt)}</pre>')
            + "</div></div>")
    chrome_shot(write("input_csv", page(body, GRID_CSS)), SHOTS / "01_input_csv.png", 1280)

    # 若葉店 Excel 日報
    wb = load_workbook(inp / "wakaba" / "wakaba_2026H2_daily.xlsx")
    ws = wb["2026年8月"]
    values = [list(r) for r in ws.iter_rows(values_only=True)]
    rows = values[:16] + [["…", "", "", ""]] + values[-1:]
    sheet_tabs = "".join(f'<span class="{"on" if n == ws.title else ""}">{n}</span>' for n in wb.sheetnames)
    inner = (f'<div style="padding:12px">{grid(rows, header_rows=(2,), bold_rows=(len(rows),), num_cols=(2, 3), title_rows=(1,))}'
             f'</div><div class="tabs">{sheet_tabs}</div>')
    body = ('<p class="cap">若葉店：店長がつけているExcel日報（月ごとにシート・表題行と合計行あり・カンマ付きや全角の数字が混在）</p>'
            + win("wakaba_2026H2_daily.xlsx", inner))
    chrome_shot(write("input_excel", page(body, GRID_CSS, width=980)), SHOTS / "02_input_excel.png", 980)


# ---------------------------------------------------------------- 2. ターミナル

TERM_CSS = """
.term{background:#1e1f22;color:#d4d4d4;padding:18px 22px;font:14px/1.75 Menlo,"Hiragino Sans",monospace;white-space:pre-wrap;overflow-wrap:anywhere}
.p{color:#7ee787}.c{color:#fff}.w{color:#f2cc60}.i{color:#9cdcfe}.ok{color:#7ee787}
"""


def colorize(line: str) -> str:
    e = html.escape(line)
    if "[WARNING]" in line:
        return f'<span class="w">{e}</span>'
    if "完了" in line or "ダミーデータを作成" in line:
        return f'<span class="ok">{e}</span>'
    return e


def run_capture(args) -> list:
    env = dict(os.environ, PYTHONWARNINGS="ignore")
    r = subprocess.run(args, cwd=ROOT, capture_output=True, text=True, env=env, check=True)
    return (r.stdout + r.stderr).replace(str(ROOT) + "/", "").replace(str(ROOT), ".").splitlines()


def shot_terminal() -> None:
    shutil.rmtree(ROOT / ".cache", ignore_errors=True)  # 祝日APIから取る様子を写す
    gen = run_capture([PY, "scripts/generate_sample_data.py"])
    rep = run_capture([PY, "run_report.py"])
    prompt = '<span class="p">demo@mac python-sales-automation %</span> '
    lines = [prompt + '<span class="c">python scripts/generate_sample_data.py</span>']
    lines += [colorize(x) for x in gen]
    lines += ["", prompt + '<span class="c">python run_report.py</span>']
    lines += [colorize(x) for x in rep]
    lines += ["", prompt]
    body = win("ターミナル — python-sales-automation", f'<div class="term">{chr(10).join(lines)}</div>', dark=True)
    chrome_shot(write("terminal", page(body, TERM_CSS, width=1280)), SHOTS / "03_terminal_run.png", 1280)


# ---------------------------------------------------------------- 3. 出力 Excel（LibreOffice で実物を描画）


def shot_excel_output() -> None:
    import pypdfium2 as pdfium

    xlsx = next((ROOT / "output").glob("*/sales_report_*.xlsx"))
    pdf_dir = WORK / "pdf"
    pdf_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run([SOFFICE, "--headless", f"-env:UserInstallation={(WORK / 'lo-profile').as_uri()}",
                    "--convert-to", "pdf", "--outdir", str(pdf_dir), str(xlsx)],
                   check=True, capture_output=True)
    pdf = pdfium.PdfDocument(str(pdf_dir / (xlsx.stem + ".pdf")))
    wanted = {"サマリー": "デモ珈琲", "月別": "月別売上（店舗別）", "商品別": "商品別売上ランキング"}
    found = {}
    for i in range(min(len(pdf), 12)):
        text = pdf[i].get_textpage().get_text_range()
        for key, head in wanted.items():
            if key not in found and text.lstrip().startswith(head):
                found[key] = i
    sheets = load_workbook(xlsx).sheetnames
    for key, fname in (("月別", "04_excel_monthly.png"), ("商品別", "05_excel_products.png")):
        img = pdf[found[key]].render(scale=2.2).to_pil().convert("RGB")
        img = img.crop(content_box(img, margin=24))
        png = WORK / f"sheet_{key}.png"
        img.save(png)
        tabs = "".join(f'<span class="{"on" if n == key else ""}">{n}</span>' for n in sheets)
        inner = (f'<div style="padding:18px 22px;background:#fff"><img src="{png.name}" style="width:100%;display:block"></div>'
                 f'<div class="tabs">{tabs}</div>')
        body = (f'<p class="cap">自動生成されたExcel：「{key}」シート（表とグラフも自動で作成）</p>'
                + win(xlsx.name, inner))
        chrome_shot(write(f"excel_{key}", page(body, GRID_CSS, width=1100)), SHOTS / fname, 1100)


def content_box(img: Image.Image, margin: int = 20):
    gray = img.convert("L").point(lambda v: 0 if v > 245 else 255)
    l, t, r, b = gray.getbbox()
    return (max(0, l - margin), max(0, t - margin), min(img.width, r + margin), min(img.height, b + margin))


# ---------------------------------------------------------------- 4. HTML レポート（PC・スマホ）


def shot_report() -> None:
    report = next((ROOT / "output").glob("*/report.html"))
    chrome_shot(report, SHOTS / "06_report_pc.png", 1440, scale=1, height=4000, bg=(243, 242, 239))
    # カード用の代表画像（PC表示の上部・1600×1000）
    chrome_shot(report, SHOTS / "card.png", 1440, scale=1600 / 1440, height=900, trim=False)
    # headless Chrome は窓幅 500px 未満にできないため、幅 390px の iframe に入れて撮り、左端を切り出す
    wrap = report.parent / "_sp_wrap.html"
    wrap.write_text('<!doctype html><html><body style="margin:0;background:#f3f2ef">'
                    f'<iframe src="{report.name}" style="width:390px;height:5200px;border:0;display:block">'
                    "</iframe></body></html>", encoding="utf-8")
    tmp = WORK / "sp_full.png"
    chrome_shot(wrap, tmp, 600, scale=2, height=5200, bg=(243, 242, 239), with_stamp=False)
    img = Image.open(tmp)
    stamp(img.crop((0, 0, 390 * 2, img.height))).save(SHOTS / "07_report_sp.png", optimize=True)
    wrap.unlink()
    tmp.unlink()


# ---------------------------------------------------------------- 5. 定期実行


CODE_CSS = """
pre.code{margin:0;padding:14px 18px;font:13.5px/1.65 Menlo,"Hiragino Sans",monospace;background:#fff;white-space:pre-wrap;overflow-wrap:anywhere}
pre.code .cm{color:#8a8f98}.term{background:#1e1f22;color:#d4d4d4;padding:14px 18px;font:13.5px/1.7 Menlo,"Hiragino Sans",monospace;white-space:pre-wrap}
.term .w{color:#f2cc60}.term .ok{color:#7ee787}.two{display:grid;grid-template-columns:minmax(0,.8fr) minmax(0,1.2fr);gap:24px;align-items:start;margin-top:24px}
"""


def code_block(text: str) -> str:
    out, in_comment = [], False
    for line in text.splitlines():
        e = html.escape(line)
        if "<!--" in line:
            in_comment = True
        if in_comment or line.lstrip().startswith("#"):
            e = f'<span class="cm">{e}</span>'
        if "-->" in line:
            in_comment = False
        out.append(e)
    return f'<pre class="code">{chr(10).join(out)}</pre>'


def shot_schedule() -> None:
    cron = (ROOT / "schedule" / "crontab.example").read_text(encoding="utf-8")
    plist = (ROOT / "schedule" / "com.example.sales-report.plist").read_text(encoding="utf-8")
    # 定期実行と同じ入口（run_report.sh）で 1 回動かし、追記されたログを写す
    log = ROOT / "logs" / "cron.log"
    log.parent.mkdir(exist_ok=True)
    with open(log, "a", encoding="utf-8") as f:
        subprocess.run([str(ROOT / "schedule" / "run_report.sh")], cwd=ROOT, stdout=f, stderr=f,
                       env=dict(os.environ, PYTHONWARNINGS="ignore"), check=True)
    lines = log.read_text(encoding="utf-8").splitlines()
    start = max(i for i, x in enumerate(lines) if "開始" in x)
    tail_html = "\n".join(colorize(x) for x in lines[start:])
    body = ('<div><p class="cap">cronの設定例（毎月1日7:00に実行）</p>' + win("crontab.example", code_block(cron)) + "</div>"
            '<div class="two"><div><p class="cap">macOS launchdの設定例</p>'
            + win("com.example.sales-report.plist", code_block(plist)) + "</div>"
            '<div><p class="cap">定期実行の入口（schedule/run_report.sh）から動かした時のログ</p>'
            + win("logs/cron.log", f'<div class="term">{tail_html}</div>', dark=True) + "</div></div>")
    chrome_shot(write("schedule", page(body, CODE_CSS, width=1600)), SHOTS / "08_schedule.png", 1600)


def main() -> None:
    WORK.mkdir(parents=True, exist_ok=True)
    SHOTS.mkdir(exist_ok=True)
    shot_terminal()          # データ生成とレポート作成もここで行う
    shot_inputs()
    shot_excel_output()
    shot_report()
    shot_schedule()
    for p in sorted(SHOTS.glob("*.png")):
        w, h = Image.open(p).size
        print(f"{p.relative_to(ROOT)}  {w}x{h}  {p.stat().st_size // 1024}KB")


if __name__ == "__main__":
    main()
