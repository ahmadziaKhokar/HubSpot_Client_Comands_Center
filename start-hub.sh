#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

if [ ! -d "node_modules" ]; then
  echo "Installing dependencies..."
  npm install
fi

PORT="${PORT:-3000}"
URL="http://localhost:${PORT}"
NODE_ARGS=()
if [ -f ".env" ]; then
  NODE_ARGS+=(--env-file=.env)
fi
NODE_ARGS+=(server.js)

echo "Starting HubSpot Client Commands Center (auto-stops when you close the browser tab)..."
AUTO_SHUTDOWN=1 PORT="$PORT" node "${NODE_ARGS[@]}" &
SERVER_PID=$!

cleanup() {
  if kill -0 "$SERVER_PID" 2>/dev/null; then
    kill "$SERVER_PID" 2>/dev/null || true
  fi
}
trap cleanup EXIT INT TERM

for _ in $(seq 1 40); do
  if curl -fsS "http://127.0.0.1:${PORT}/api/system/health" >/dev/null 2>&1; then
    break
  fi
  sleep 0.25
done

if command -v xdg-open >/dev/null 2>&1; then
  xdg-open "$URL" >/dev/null 2>&1 || true
elif command -v open >/dev/null 2>&1; then
  open "$URL" >/dev/null 2>&1 || true
fi

wait "$SERVER_PID"
