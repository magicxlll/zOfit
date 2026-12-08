#!/usr/bin/env bash
set -euo pipefail

# Safely harvest zOfit QS Pro lessons & reference cases into $HOME/.zapp-brain
# without touching Git hooks or existing .NET / VBA build pipelines.
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ROOT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"

if [ "${ZAPP_BRAIN_SKIP_SYNC:-0}" = "1" ]; then
  exit 0
fi

HOST_ROOT_DIR="$ROOT_DIR"
if command -v cygpath >/dev/null 2>&1; then
  HOST_ROOT_DIR="$(cygpath -m "$ROOT_DIR")"
fi

BRAIN_SCRIPT="$HOME/.zapp-brain/bin/zapp-brain"
if command -v cygpath >/dev/null 2>&1; then
  BRAIN_SCRIPT_HOST="$(cygpath -m "$BRAIN_SCRIPT")"
else
  BRAIN_SCRIPT_HOST="$BRAIN_SCRIPT"
fi

BRAIN_CMD=()
if command -v zapp-brain >/dev/null 2>&1; then
  RESOLVED_BIN="$(command -v zapp-brain)"
  case "$RESOLVED_BIN" in
    *.cmd|*.bat) ;;
    *) BRAIN_CMD=("$RESOLVED_BIN") ;;
  esac
fi

if [ "${#BRAIN_CMD[@]}" -eq 0 ] && [ -f "$BRAIN_SCRIPT" ]; then
  if command -v python3 >/dev/null 2>&1; then
    BRAIN_CMD=("python3" "$BRAIN_SCRIPT_HOST")
  elif command -v python >/dev/null 2>&1; then
    BRAIN_CMD=("python" "$BRAIN_SCRIPT_HOST")
  fi
fi

if [ "${#BRAIN_CMD[@]}" -eq 0 ]; then
  echo "[zapp-brain] CLI not found; skipping zOfit brain harvest."
  exit 0
fi

LESSONS_REL="docs/LESSONS_LEARNED.md"
if [ ! -f "$ROOT_DIR/$LESSONS_REL" ] && [ ! -f "$ROOT_DIR/docs/ARCHITECTURE_DECISIONS.md" ]; then
  echo "[zapp-brain] Neither $LESSONS_REL nor docs/ARCHITECTURE_DECISIONS.md found; nothing to harvest."
  exit 0
fi

ARGS=(
  "harvest"
  "--app" "zofit"
  "--from-dir" "$HOST_ROOT_DIR"
  "--lessons-file" "$LESSONS_REL"
  "--preserve-profile"
  "--push"
)

if [ "${ZAPP_BRAIN_NO_PUSH:-0}" = "1" ]; then
  ARGS+=("--no-push" "--no-pull")
fi

exec "${BRAIN_CMD[@]}" "${ARGS[@]}"
