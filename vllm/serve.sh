#!/usr/bin/env bash
# Usage: ./serve.sh <profile> [up|down|logs|test]     e.g. ./serve.sh gb10
# Each profile is its own compose project (own container name and port), so several can run side by side.
set -euo pipefail
cd "$(dirname "$0")"
PROFILE="${1:-gb10}"; CMD="${2:-up}"
ENVFILE="profiles/${PROFILE}.env"
[ -f "$ENVFILE" ] || { echo "No such profile: $ENVFILE"; ls profiles; exit 1; }
set -a; [ -f .env ] && . ./.env; . "./$ENVFILE"; set +a    # profile wins over .env (.env: HF_TOKEN, RESTART_POLICY, HF_CACHE)
DC=(docker compose -p "vllm-${PROFILE}" --env-file "$ENVFILE")
URL="http://localhost:${PORT:-8000}"
case "$CMD" in
  up)
    "${DC[@]}" up -d
    echo "Waiting for ${CONTAINER_NAME} (first start loads the model, ~1-3 min)..."
    until curl -sf "$URL/health" >/dev/null; do sleep 5; done
    echo "Ready: $URL/v1  (model: ${SERVED_NAME})" ;;
  down) "${DC[@]}" down ;;
  logs) "${DC[@]}" logs -f --tail 100 ;;
  test)
    curl -s "$URL/v1/chat/completions" -H 'Content-Type: application/json' -d "{
      \"model\": \"$SERVED_NAME\", \"temperature\": 0, \"max_tokens\": 60,
      \"messages\": [{\"role\": \"user\", \"content\": \"Reply with exactly: ok\"}]}" | python3 -m json.tool ;;
  *) echo "Unknown command: $CMD (up|down|logs|test)"; exit 1 ;;
esac
