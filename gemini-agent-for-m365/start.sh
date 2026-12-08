#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
BACKEND_PORT="${GEMINI_AGENT_BACKEND_PORT:-8787}"

# Demo mode serves the scripted One Midtown Plaza engine and fixture connectors.
# On by default for the browser simulator; off by default for live Office (--https),
# where every answer must come from a real model. An explicit env value always wins.
if [[ "${1:-}" == "--https" ]]; then
  export GEMINI_AGENT_DEMO_MODE="${GEMINI_AGENT_DEMO_MODE:-0}"
else
  export GEMINI_AGENT_DEMO_MODE="${GEMINI_AGENT_DEMO_MODE:-1}"
fi

cleanup() {
  echo ""
  echo "Stopping GeminiAgent for Microsoft 365 services..."
  kill "${BACKEND_PID:-0}" "${FRONTEND_PID:-0}" 2>/dev/null || true
}
trap cleanup EXIT INT TERM

echo "============================================================"
echo "  GeminiAgent for Microsoft 365"
echo "  Excel · PowerPoint · Word · Outlook"
echo "============================================================"
if [[ "$GEMINI_AGENT_DEMO_MODE" == "1" ]]; then
  echo "! DEMO MODE: scripted answers and fixture connectors are enabled (not a real model)."
fi

# Start Python FastAPI backend
(
  cd "$ROOT_DIR/backend"
  uv run uvicorn app.main:app --host 127.0.0.1 --port "$BACKEND_PORT" --log-level warning
) &
BACKEND_PID=$!

# Wait for backend health (bypass any workstation HTTP_PROXY for loopback)
for _ in $(seq 1 30); do
  if curl -sf --noproxy '*' "http://127.0.0.1:${BACKEND_PORT}/api/health" >/dev/null 2>&1; then
    break
  fi
  sleep 0.3
done

if [[ "${1:-}" == "--https" ]]; then
  echo "✓ Backend API:       http://127.0.0.1:${BACKEND_PORT}"
  echo "✓ Office Taskpane:   https://localhost:3000/taskpane.html"
  echo "✓ 4-App Simulator:   https://localhost:3000/"
  (cd "$ROOT_DIR/frontend" && npm run dev:https) &
  FRONTEND_PID=$!
else
  echo "✓ Backend API:       http://127.0.0.1:${BACKEND_PORT}"
  echo "✓ 4-App Simulator:   http://127.0.0.1:5173/"
  echo "✓ Taskpane Preview:  http://127.0.0.1:5173/taskpane.html?host=excel"
  (cd "$ROOT_DIR/frontend" && npm run dev) &
  FRONTEND_PID=$!
fi

wait
