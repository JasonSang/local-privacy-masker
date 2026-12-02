#!/usr/bin/env bash
# 本地数据脱敏工具 - 一键启动（macOS / Linux）
cd "$(dirname "$0")/scripts" || exit 1

if command -v python3 >/dev/null 2>&1; then
  exec python3 run.py
elif command -v python >/dev/null 2>&1; then
  exec python run.py
else
  echo "未找到 Python，请先安装 Python 3.9+"
  exit 1
fi
