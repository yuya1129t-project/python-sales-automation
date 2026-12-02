"""売上集計デモのテスト（ネットワークに出ない。祝日はモックか偽のセッションを使う）。"""
import json
import sys
from datetime import date
from pathlib import Path

import pandas as pd
import pytest
import requests
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))

from sales_report import aggregate, holidays, loaders, pipeline  # noqa: E402
from sales_report.config import STORES  # noqa: E402

import generate_sample_data as gen  # noqa: E402


# ---------------------------------------------------------------- 加工


@pytest.mark.parametrize("raw,expected", [
    ("1,280", 1280.0), ("３", 3.0), (" 980 ", 980.0), (640, 640.0), ("1,200円", 1200.0),
])
def test_to_number_handles_dirty_values(raw, expected):
    assert loaders._to_number(raw) == expected


def test_to_number_returns_nan_for_text():
    assert pd.isna(loaders._to_number("合計"))


@pytest.mark.parametrize("raw,expected", [(" p003", "P003"), ("Ｐ００１", "P001"), ("P002", "P002")])
def test_normalize_code(raw, expected):
    assert loaders.normalize_code(raw) == expected


def test_clean_store_frame_drops_total_row_and_parses():
    wakaba = next(s for s in STORES if s.folder == "wakaba")
    raw = pd.DataFrame({
        "売上日": ["2026-06-01", "2026-06-01", "合計"],
        "品番": ["P001", "p002 ", None],
        "個数": ["３", 2, 5],
        "売上金額(税込)": ["3,840", 2960, 6800],
        "元ファイル": ["x.xlsx"] * 3,
    })
    df = loaders.clean_store_frame(raw, wakaba)
    assert len(df) == 2
    assert df["商品コード"].tolist() == ["P001", "P002"]
    assert df["数量"].tolist() == [3, 2]
    assert df["金額"].tolist() == [3840, 2960]
    assert (df["店舗"] == "若葉店").all()


def test_clean_store_frame_missing_column_raises():
    aoba = next(s for s in STORES if s.folder == "aoba")
    with pytest.raises(ValueError, match="必要な列"):
        loaders.clean_store_frame(pd.DataFrame({"日付": [], "元ファイル": []}), aoba)


# ---------------------------------------------------------------- 祝日API


class _FakeResponse:
    def __init__(self, payload, status=200):
        self._payload, self.status_code = payload, status

    def raise_for_status(self):
        if self.status_code >= 400:
            raise requests.HTTPError(f"{self.status_code}")

    def json(self):
        return self._payload


class _FakeSession:
    def __init__(self, response=None, exc=None):
        self.response, self.exc, self.calls = response, exc, 0

    def get(self, url, timeout):
        self.calls += 1
        if self.exc:
            raise self.exc
        return self.response


def test_fetch_year_uses_api_then_cache(tmp_path):
    s = _FakeSession(_FakeResponse({"2026-11-03": "文化の日"}))
    a = holidays.fetch_year(2026, session=s, cache_dir=tmp_path)
    b = holidays.fetch_year(2026, session=s, cache_dir=tmp_path)
    assert a == b == {"2026-11-03": "文化の日"}
    assert s.calls == 1  # 2 回目はキャッシュ
    assert json.loads((tmp_path / "holidays_2026.json").read_text(encoding="utf-8"))


def test_fetch_year_falls_back_to_mock_on_error(tmp_path):
    s = _FakeSession(exc=requests.ConnectionError("offline"))
    data = holidays.fetch_year(2026, session=s, cache_dir=tmp_path)
    assert data["2026-11-23"] == "勤労感謝の日"   # 同梱のモック
    assert not (tmp_path / "holidays_2026.json").exists()


def test_day_type():
    hol = {date(2026, 11, 3): "文化の日"}
    assert holidays.day_type(date(2026, 11, 3), hol) == "土日祝"   # 火曜の祝日
    assert holidays.day_type(date(2026, 11, 7), hol) == "土日祝"   # 土曜
    assert holidays.day_type(date(2026, 11, 4), hol) == "平日"


# ---------------------------------------------------------------- 集計


def _sample():
    df = pd.DataFrame({
        "店舗": ["A店", "A店", "B店", "B店"],
        "日付": pd.to_datetime(["2026-10-30", "2026-11-03", "2026-10-30", "2026-11-04"]),
        "商品コード": ["P1", "P2", "P1", "P1"],
        "商品名": ["豆", "菓子", "豆", "豆"],
        "カテゴリ": ["x", "y", "x", "x"],
        "数量": [1, 2, 3, 4],
        "金額": [100, 200, 300, 400],
    })
    return aggregate.add_calendar_columns(df, {date(2026, 11, 3): "文化の日"})


def test_summarize_totals_and_breakdowns():
    s = aggregate.summarize(_sample())
    assert s.total_sales == 1000 and s.total_qty == 10
    assert s.months == ["2026-10", "2026-11"]
    assert s.by_month.set_index("月").loc["2026-11", "合計"] == 600
    assert s.by_month.set_index("月").loc["2026-11", "前月比(%)"] == 50.0
    assert s.by_store.iloc[0]["店舗"] == "B店"        # 売上順
    assert s.by_product.iloc[0]["商品名"] == "豆"
    assert s.by_product["構成比(%)"].sum() == pytest.approx(100.0)
    assert round(s.mom_ratio, 1) == 50.0


def test_by_day_type_uses_holidays():
    d = aggregate.by_day_type(_sample()).set_index("店舗")
    assert d.loc["A店", "土日祝の1日平均"] == 200    # 11/3 は祝日
    assert d.loc["A店", "平日の1日平均"] == 100


# ---------------------------------------------------------------- 全体（ダミーデータ → レポート）


def test_end_to_end(tmp_path, monkeypatch):
    in_dir, out_dir = tmp_path / "input", tmp_path / "output"
    monkeypatch.setattr(gen, "INPUT_DIR", in_dir)
    gen.main()

    res = pipeline.run(in_dir, out_dir, offline=True)

    # 重複 1 行・合計行・P999 が除外され、3 店舗・6 か月がそろう
    assert sorted(res.detail["店舗"].unique()) == sorted(s.name for s in STORES)
    assert res.summary.months == [f"2026-{m:02d}" for m in range(6, 12)]
    assert "P999" not in set(res.detail["商品コード"])
    assert not res.detail.duplicated(["店舗", "日付", "商品コード"]).any()
    assert res.summary.total_sales == int(res.detail["金額"].sum())

    wb = load_workbook(res.excel_path)
    assert wb.sheetnames == ["サマリー", "月別", "商品別", "平日・土日祝", "明細"]
    assert len(wb["月別"]._charts) == 1 and len(wb["商品別"]._charts) == 1
    assert wb["明細"].max_row == len(res.detail) + 1

    html_text = res.html_path.read_text(encoding="utf-8")
    assert "売上集計レポート" in html_text
    for name in ("monthly.png", "monthly_sp.png", "products.png", "daytype.png"):
        assert (res.html_path.parent / name).stat().st_size > 0
        assert name in html_text
