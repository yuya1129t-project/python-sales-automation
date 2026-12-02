"""デモの設定値（店舗・ファイル形式・出力先）。

※ すべて架空のデータです。実在の店舗・商品とは関係ありません。
"""
from dataclasses import dataclass
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
INPUT_DIR = BASE_DIR / "data" / "input"
MOCK_DIR = BASE_DIR / "data" / "mock"
OUTPUT_DIR = BASE_DIR / "output"
LOG_DIR = BASE_DIR / "logs"
CACHE_DIR = BASE_DIR / ".cache"

COMPANY_NAME = "デモ珈琲（架空）"

# 祝日API（内閣府の祝日を JSON で配信している公開API）
HOLIDAY_API_URL = "https://holidays-jp.github.io/api/v1/{year}/date.json"


@dataclass(frozen=True)
class StoreSource:
    """店舗ごとに形式が違う入力ファイルの定義。"""

    name: str          # 店舗名（架空）
    folder: str        # data/input/ 以下のフォルダ名
    kind: str          # "csv" または "excel"
    encoding: str = "utf-8-sig"
    header_row: int = 0          # Excel の見出し行（0 始まり）
    columns: tuple = ()          # (日付, 商品コード, 数量, 金額) の元の列名


STORES = (
    # 青葉店: POS から月次 CSV（Shift_JIS）を書き出して送ってくる
    StoreSource(
        name="青葉店", folder="aoba", kind="csv", encoding="cp932",
        columns=("日付", "商品コード", "数量", "金額"),
    ),
    # 若葉店: 店長が Excel の日報（月ごとにシート）で管理している
    StoreSource(
        name="若葉店", folder="wakaba", kind="excel", header_row=1,
        columns=("売上日", "品番", "個数", "売上金額(税込)"),
    ),
    # 緑町店: 別システムの CSV（UTF-8・英語の列名・日付は YYYY/MM/DD）
    StoreSource(
        name="緑町店", folder="midori", kind="csv", encoding="utf-8-sig",
        columns=("date", "item_code", "qty", "amount"),
    ),
)

PRODUCT_MASTER_FILE = "product_master.xlsx"

# 共通の列名
STD_COLUMNS = ("日付", "商品コード", "数量", "金額")
