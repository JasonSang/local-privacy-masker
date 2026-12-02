#!/usr/bin/env bash
# Local privacy masker launcher (macOS / Linux)
cd "$(dirname "$0")" || exit 1

PY=""
if command -v python3 >/dev/null 2>&1; then
  PY="python3"
elif command -v python >/dev/null 2>&1; then
  PY="python"
else
  echo "未找到 Python，请先安装 Python 3.9+"
  exit 1
fi

"$PY" run.py
