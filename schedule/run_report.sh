#!/bin/bash
# 定期実行の入口（cron・launchd から呼ぶ）。
# 仮想環境の Python で run_report.py を動かし、失敗したら終了コード 1 を返す。
set -u
APP_DIR="$(cd "$(dirname "$0")/.." && pwd)"
cd "$APP_DIR" || exit 1
"$APP_DIR/.venv/bin/python" run_report.py "$@"
status=$?
if [ $status -ne 0 ]; then
  echo "$(date '+%Y-%m-%d %H:%M:%S') [ERROR] 売上レポートの自動生成に失敗しました (exit=$status)" >&2
fi
exit $status
