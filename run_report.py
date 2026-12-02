"""売上集計レポートを自動生成する（手動実行・定期実行の両方の入口）。

    python run_report.py              # 祝日APIに接続して実行
    python run_report.py --offline    # 祝日はモック（data/mock/）を使う
"""
import argparse
import logging
import sys
from datetime import datetime
from pathlib import Path

from sales_report import pipeline
from sales_report.config import INPUT_DIR, LOG_DIR, OUTPUT_DIR


def setup_logging(log_dir: Path) -> Path:
    log_dir.mkdir(parents=True, exist_ok=True)
    log_path = log_dir / f"run_{datetime.now():%Y%m%d}.log"
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", "%Y-%m-%d %H:%M:%S")
    root = logging.getLogger()
    root.setLevel(logging.INFO)
    for h in (logging.StreamHandler(sys.stdout), logging.FileHandler(log_path, encoding="utf-8")):
        h.setFormatter(fmt)
        root.addHandler(h)
    logging.getLogger("matplotlib").setLevel(logging.WARNING)
    return log_path


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="売上集計レポートの自動生成（デモ）")
    ap.add_argument("--input", type=Path, default=INPUT_DIR, help="入力フォルダ")
    ap.add_argument("--output", type=Path, default=OUTPUT_DIR, help="出力フォルダ")
    ap.add_argument("--offline", action="store_true", help="祝日APIを使わずモックを使う")
    args = ap.parse_args(argv)

    setup_logging(LOG_DIR)
    try:
        pipeline.run(args.input, args.output, offline=args.offline)
    except Exception:  # 定期実行では失敗をログに残して終了コードで知らせる
        logging.getLogger("sales_report").exception("処理に失敗しました")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
