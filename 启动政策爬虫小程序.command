#!/usr/bin/env bash
set -euo pipefail

ROOT="$(cd "$(dirname "$0")" && pwd)"
cd "$ROOT"

export PYTHONUTF8=1
export PYTHONNOUSERSITE=1
export PLAYWRIGHT_BROWSERS_PATH="$ROOT/runtime/ms-playwright"
export PATH="$ROOT/runtime/python/bin:$PATH"

PYTHON_BIN="$ROOT/runtime/python/bin/python3"
if [ ! -x "$PYTHON_BIN" ]; then
  PYTHON_BIN="$ROOT/runtime/python/bin/python3.12"
fi

RUNNING_URL=""
for port in $(seq 8765 8795); do
  if curl -fsS --max-time 2 "http://127.0.0.1:${port}/api/status" 2>/dev/null | grep -q "api_version"; then
    RUNNING_URL="http://127.0.0.1:${port}/"
    break
  fi
done

if [ -n "$RUNNING_URL" ]; then
  echo "Policy crawler PWA is already running at $RUNNING_URL"
  open "$RUNNING_URL"
  exit 0
fi

"$PYTHON_BIN" "$ROOT/tools/local_pwa_server.py" --workspace "$ROOT"
