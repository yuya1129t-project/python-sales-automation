# 売上データの集計・レポート自動化（Python）

3店舗で形式のばらばらな売上CSV・Excelを読み込んで統合し、祝日APIの情報も使って集計、Excelとグラフ入りHTMLレポートを自動で作るツールのデモです。

## デモ

https://zone-web.jp/demo/python-sales-automation/

出力結果の説明ページです（Pythonはサーバーでは動かしていません）。ダミーの入力ファイル一式と出力Excelもダウンロードできます。

![HTMLレポート（PC）](shots/06_report_pc.png)

![出力Excel（月別）](shots/04_excel_monthly.png)

## このリポジトリについて

受託開発で担当した機能を、ダミーデータで再現したデモです。実際の納品物のコード・画面・社名は含みません。掲載の会社名・人名・商品・数値はすべて架空です。

## 想定した状況（架空）

「デモ珈琲（架空）」の3店舗が、それぞれ違う形式で売上を記録している。

| 店舗（架空） | 形式 | よくある「汚れ」 |
|---|---|---|
| 青葉店 | POSの月次CSV（Shift_JIS） | 二重送信の重複行・末尾の空行 |
| 若葉店 | 店長のExcel日報（月ごとにシート） | 表題行・合計行・カンマ付きの金額・全角数字 |
| 緑町店 | 別システムのCSV（英語の列名・日付は「/」区切り） | 商品コードの小文字・空白、マスタにない商品コード |

毎月これを手作業で1つのExcelにまとめていた作業を、コマンド1つ（または定期実行）で済むようにする。

## 機能一覧

1. **Excel・CSVの読み込みと加工** — 文字コード（Shift_JIS／UTF-8）、列名、日付形式の違いを吸収。カンマ付き・全角の数字、商品コードの表記ゆれ、表題行・合計行・空行・重複行を処理
2. **複数ファイルのデータ統合** — 3店舗×6か月（CSV 12ファイル＋Excel 6シート）を1つの表にまとめ、商品マスタ（Excel）と突き合わせ。マスタにない商品コードは警告を出して除外
3. **外部APIからのデータ取得** — 祝日API（[holidays-jp](https://holidays-jp.github.io/)）から祝日を取得し、「平日／土日祝」の区分を付ける。取得結果はキャッシュし、**通信できない時は同梱のモック（`data/mock/holidays_2026.json`）に自動で切り替える**。`--offline`で最初からモックを使用（テストもモック・偽の通信で実行し、ネットワークに出ない）
4. **売上データの自動集計** — 店舗別・月別（前月比つき）・商品別（順位・構成比）、平日と土日祝の1日平均
5. **レポートの自動生成** — Excel（サマリー／月別／商品別／平日・土日祝／明細の5シート。月別・商品別はExcelのグラフつき、明細はフィルタと見出し固定つき）と、グラフ入りのHTMLレポート（PC・スマホ対応）
6. **定期実行による自動化** — cron・launchdの設定例、定期実行の入口スクリプト、ログファイル（画面とファイルの両方に出力、失敗時は終了コード1）

## 処理の流れ

```
 data/input/
 ├─ aoba/*.csv ──────┐  (Shift_JIS)
 ├─ wakaba/*.xlsx ───┤  (月ごとのシート)        ┌──────────────┐
 ├─ midori/*.csv ────┤  (英語列・/区切り日付)    │ 祝日API       │
 └─ product_master ──┤                          │ (失敗時はモック)│
                     ▼                          └──────┬───────┘
          ① 読み込み・加工（loaders.py）                 │
             列名・型・表記ゆれをそろえる                  │
             合計行・空行・重複行を除外                    │
                     ▼                                 │
          ② 統合・マスタ突き合わせ                        │
                     ▼                                 ▼
          ③ 日区分の付与（holidays.py） ◀── 祝日（キャッシュ）
                     ▼
          ④ 集計（aggregate.py）
             店舗別・月別・商品別・平日／土日祝
                     ▼
          ⑤ レポート出力（report.py）
             output/2026-11/sales_report_202606-202611.xlsx
             output/2026-11/report.html ＋ グラフPNG 3枚
                     ▼
          logs/run_YYYYMMDD.log（cron実行時はlogs/cron.logにも）

 定期実行: cron / launchd ─▶ schedule/run_report.sh ─▶ run_report.py
```

## 実行方法

Python 3.9以上（確認は3.9.6）。

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python scripts/generate_sample_data.py   # ダミーデータをdata/input/に作る
.venv/bin/python run_report.py                     # 祝日APIに接続して実行
.venv/bin/python run_report.py --offline           # 祝日はモックを使う
.venv/bin/python -m pytest -v                      # テスト（17件・ネットワーク不要）
```

出力は`output/<最新月>/`、ログは`logs/`に出ます（どちらもgit管理外）。

### 定期実行

- cron: `schedule/crontab.example`（毎月1日7:00）
- macOS launchd: `schedule/com.example.sales-report.plist`
- どちらも`schedule/run_report.sh`を呼びます。パス（`/opt/sales-report`）は環境に合わせて変更してください
- このデモではcron・launchdへの登録はしていません。`shots/08_schedule.png`のログは`schedule/run_report.sh`を手動で実行したものです

## ファイル構成

```
run_report.py               入口（手動・定期実行の両方）
sales_report/
  config.py                 店舗ごとの入力形式・出力先
  loaders.py                Excel・CSVの読み込みと加工、統合、マスタ突き合わせ
  holidays.py               祝日APIの取得・キャッシュ・モックへの切り替え
  aggregate.py              集計
  report.py                 Excel・HTMLレポートとグラフの生成
  pipeline.py               処理全体の流れ
scripts/
  generate_sample_data.py   ダミーデータの生成（乱数の種は固定）
  make_shots.py             説明用画像の作成
schedule/                   cron・launchdの設定例と入口スクリプト
data/mock/holidays_2026.json  祝日APIのモック（2026年分の応答を保存したもの）
tests/                      pytest
shots/                      画像（すべて右下に「デモ画面（再現）」）
site/                       公開用の静的ページ
```

## 画像（shots/）

| ファイル | 内容 |
|---|---|
| `01_input_csv.png` | 入力：青葉店のCSV（表形式）と緑町店のCSV（テキスト）。形式の違いと表記ゆれ |
| `02_input_excel.png` | 入力：若葉店のExcel日報（表題行・合計行・月ごとのシート） |
| `03_terminal_run.png` | ターミナルでの実行ログ（ダミーデータ生成→レポート生成、警告つき） |
| `04_excel_monthly.png` | 出力Excelの「月別」シート（表＋積み上げ縦棒グラフ） |
| `05_excel_products.png` | 出力Excelの「商品別」シート（ランキング＋横棒グラフ） |
| `06_report_pc.png` | HTMLレポート（PC・幅1440px） |
| `07_report_sp.png` | HTMLレポート（スマホ・幅390px、2倍解像度） |
| `08_schedule.png` | 定期実行：cron・launchdの設定例と実行ログ |
| `card.png` | カード用の代表画像（HTMLレポートのPC表示の上部・1600×1000） |

画像の作り直し: `.venv/bin/pip install -r requirements-shots.txt`のあと`.venv/bin/python scripts/make_shots.py`。
Google Chrome（headless）とLibreOfficeが必要です。

- 入力ファイルの画像（01・02）は、ファイルの中身を読み込んで表計算ソフト風に描画したものです（Excelアプリの画面そのものではありません）
- 出力Excelの画像（04・05）は、生成した.xlsxをLibreOfficeで描画したもので、表・グラフはファイルの中身どおりです（枠とシートタブは画像用に付けた装飾）
- ターミナルの画像（03）は、実際に実行した出力をそのまま使っています（プロンプト表示だけ装飾）

## 公開用ページ（site/）

サブパス（例: `/demo/python-sales-automation/`）に静的に置くためのページです。相対パスだけで作っているので、フォルダごと置けば動きます。

- `index.html`：デモの説明（できること・処理の流れ・入力ファイル・実行の様子・定期実行の画像）。上部に「デモ（ダミーデータで再現・実際の納品物ではありません）」
- `report/`：生成されたHTMLレポート（そのまま開ける形・上部にデモの表示と戻るリンクを追加）
- `downloads/`：ダミーの入力ファイル一式（ZIP）と出力Excel
- `images/`：`shots/`の画像のコピー（`card.png`はog:imageにも使用）

作り直し: `.venv/bin/python scripts/make_shots.py`のあと`.venv/bin/python scripts/build_site.py`。
