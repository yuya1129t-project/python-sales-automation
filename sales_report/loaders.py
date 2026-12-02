"""Excel・CSV の読み込みと加工（形式の違う店舗データを共通の形にそろえる）。"""
import logging
import unicodedata
from pathlib import Path
from typing import List

import pandas as pd

from .config import PRODUCT_MASTER_FILE, STD_COLUMNS, StoreSource

log = logging.getLogger(__name__)


def _to_number(value) -> float:
    """'1,280'・'３'・' 980 ' のような値を数値にする。読めなければ NaN。"""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return float("nan")
    if isinstance(value, (int, float)):
        return float(value)
    s = unicodedata.normalize("NFKC", str(value)).replace(",", "").replace("円", "").strip()
    try:
        return float(s)
    except ValueError:
        return float("nan")


def normalize_code(value) -> str:
    """商品コードの表記ゆれ（前後の空白・小文字・全角）をそろえる。"""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return unicodedata.normalize("NFKC", str(value)).strip().upper()


def load_product_master(input_dir: Path) -> pd.DataFrame:
    df = pd.read_excel(input_dir / PRODUCT_MASTER_FILE, dtype={"商品コード": str})
    df["商品コード"] = df["商品コード"].map(normalize_code)
    return df


def _read_store_files(src: StoreSource, input_dir: Path) -> List[pd.DataFrame]:
    folder = input_dir / src.folder
    frames = []
    if src.kind == "csv":
        for path in sorted(folder.glob("*.csv")):
            df = pd.read_csv(path, encoding=src.encoding, dtype=str, skip_blank_lines=True)
            df["元ファイル"] = path.name
            frames.append(df)
    elif src.kind == "excel":
        for path in sorted(folder.glob("*.xlsx")):
            sheets = pd.read_excel(path, sheet_name=None, header=src.header_row, dtype=object)
            for sheet_name, df in sheets.items():
                df["元ファイル"] = f"{path.name}［{sheet_name}］"
                frames.append(df)
    else:
        raise ValueError(f"未対応の形式です: {src.kind}")
    return frames


def clean_store_frame(raw: pd.DataFrame, src: StoreSource) -> pd.DataFrame:
    """1 店舗分の生データを共通の列（日付・商品コード・数量・金額）に整える。"""
    rename = dict(zip(src.columns, STD_COLUMNS))
    missing = [c for c in src.columns if c not in raw.columns]
    if missing:
        raise ValueError(f"{src.name}: 必要な列がありません {missing}")
    df = raw.rename(columns=rename)[list(STD_COLUMNS) + ["元ファイル"]].copy()

    df["日付"] = pd.to_datetime(df["日付"].astype(str).str.strip(), errors="coerce",
                              format="mixed")
    df["商品コード"] = df["商品コード"].map(normalize_code)
    df["数量"] = df["数量"].map(_to_number)
    df["金額"] = df["金額"].map(_to_number)

    # 日付が読めない行（「合計」行・空行など）を落とす
    df = df.dropna(subset=["日付", "数量", "金額"])
    df = df[df["商品コード"] != ""]
    df["数量"] = df["数量"].astype(int)
    df["金額"] = df["金額"].astype(int)
    df.insert(0, "店舗", src.name)
    return df


def load_store(src: StoreSource, input_dir: Path) -> pd.DataFrame:
    frames = _read_store_files(src, input_dir)
    if not frames:
        raise FileNotFoundError(f"{src.name}: 入力ファイルが見つかりません ({input_dir / src.folder})")
    raw_rows = sum(len(f) for f in frames)
    df = pd.concat([clean_store_frame(f, src) for f in frames], ignore_index=True)
    before = len(df)
    df = df.drop_duplicates(subset=["店舗", "日付", "商品コード", "数量", "金額"])
    dup = before - len(df)
    log.info("%s: %dファイル／%d行を読み込み → 有効%d行（除外%d行・重複%d行）",
             src.name, len(frames), raw_rows, len(df), raw_rows - before, dup)
    return df


def merge_with_master(sales: pd.DataFrame, master: pd.DataFrame) -> pd.DataFrame:
    """商品マスタと突き合わせる。マスタにない商品コードは警告して除外する。"""
    merged = sales.merge(master[["商品コード", "商品名", "カテゴリ"]], on="商品コード", how="left")
    unknown = merged[merged["商品名"].isna()]
    if len(unknown):
        for r in unknown.itertuples(index=False):
            log.warning("マスタにない商品コード「%s」を除外しました（%s・%s・%s）",
                        r.商品コード, r.店舗, r.日付.strftime("%Y-%m-%d"), r.元ファイル)
    return merged.dropna(subset=["商品名"]).reset_index(drop=True)

