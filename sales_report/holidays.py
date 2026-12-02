"""外部API（祝日API）からのデータ取得。

https://holidays-jp.github.io/ の公開APIから年ごとの祝日を取り、
売上を「平日」「土日祝」に分けて比べるのに使う。

- 取得できたら .cache/ に保存し、次回はキャッシュを使う（API に負荷をかけない）
- 通信できない・API が落ちている時は data/mock/ の同梱データ（モック）に切り替える
- --offline を付けると最初からモックを使う（テストもこちら）
"""
import json
import logging
from datetime import date
from pathlib import Path
from typing import Dict, Iterable, Optional

import requests

from .config import CACHE_DIR, HOLIDAY_API_URL, MOCK_DIR

log = logging.getLogger(__name__)


def _load_json(path: Path) -> Dict[str, str]:
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def fetch_year(year: int, *, offline: bool = False, session: Optional[requests.Session] = None,
               cache_dir: Path = CACHE_DIR, mock_dir: Path = MOCK_DIR,
               timeout: float = 10.0) -> Dict[str, str]:
    """1 年分の祝日を {"2026-01-01": "元日", ...} の形で返す。"""
    mock_path = mock_dir / f"holidays_{year}.json"
    if offline:
        log.info("祝日データ: オフライン指定のためモックを使用 (%s)", mock_path.name)
        return _load_json(mock_path)

    cache_path = cache_dir / f"holidays_{year}.json"
    if cache_path.exists():
        log.info("祝日データ: キャッシュを使用 (%s)", cache_path.name)
        return _load_json(cache_path)

    url = HOLIDAY_API_URL.format(year=year)
    http = session or requests
    try:
        res = http.get(url, timeout=timeout)
        res.raise_for_status()
        data = res.json()
        if not isinstance(data, dict):
            raise ValueError("想定外の応答形式です")
        cache_dir.mkdir(parents=True, exist_ok=True)
        cache_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        log.info("祝日データ: APIから取得%d件 (%s)", len(data), url)
        return data
    except (requests.RequestException, ValueError) as e:
        log.warning("祝日APIに接続できないためモックに切り替えます: %s", e)
        return _load_json(mock_path)


def fetch_holidays(years: Iterable[int], **kwargs) -> Dict[date, str]:
    result: Dict[date, str] = {}
    for y in sorted(set(years)):
        for k, v in fetch_year(y, **kwargs).items():
            result[date.fromisoformat(k)] = v
    return result


def day_type(d: date, holidays: Dict[date, str]) -> str:
    """平日 / 土日祝 を返す。"""
    return "土日祝" if (d.weekday() >= 5 or d in holidays) else "平日"
