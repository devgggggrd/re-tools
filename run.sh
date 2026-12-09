#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

if [ ! -d ".venv" ]; then
  echo "ไม่พบ .venv กำลังสร้างสภาพแวดล้อม Python..."
  PYTHON_BIN=$(command -v python3.12 || command -v /opt/homebrew/bin/python3.12 || command -v python3)
  "$PYTHON_BIN" -m venv .venv
  .venv/bin/pip install --upgrade pip
  .venv/bin/pip install -r requirements.txt
fi

HOST="${HOST:-0.0.0.0}"
PORT="${PORT:-8090}"

echo "=========================================="
echo " RE Tools — ศูนย์รวมเครื่องมือสำนักงาน"
echo " Local : http://127.0.0.1:${PORT}"
echo "=========================================="

exec .venv/bin/uvicorn app.main:app --host "$HOST" --port "$PORT"
