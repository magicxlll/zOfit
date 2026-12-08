#!/usr/bin/env bash
set -euo pipefail

# zApp Portable Knowledge Graph Auto-Updater (Windows Git Bash + macOS/Linux)
export PYTHONHASHSEED=0

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ROOT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
cd "$ROOT_DIR"

MODE="incremental"
CHANGED_FILES=()

while [ $# -gt 0 ]; do
  case "$1" in
    --incremental) MODE="incremental"; shift ;;
    --full) MODE="full"; shift ;;
    --changed)
      MODE="changed"
      shift
      while [ $# -gt 0 ] && [[ "$1" != --* ]]; do
        CHANGED_FILES+=("$1")
        shift
      done
      ;;
    -h|--help)
      echo "Usage: $0 [--incremental | --full | --changed <file1> ...]"
      exit 0
      ;;
    *) shift ;;
  esac
done

_GFY_PROBE="import importlib.util, sys; sys.exit(0 if importlib.util.find_spec('graphify') else 1)"
GRAPHIFY_PYTHON=""

_to_bash_path() {
  local raw="$1"
  if command -v cygpath >/dev/null 2>&1; then
    cygpath -u "$raw" 2>/dev/null || printf '%s' "$raw"
  else
    printf '%s' "$raw"
  fi
}

if [ -f "graphify-out/.graphify_python" ]; then
  _RAW_CAND="$(cat "graphify-out/.graphify_python" 2>/dev/null | tr -d '\r\n')"
  _CAND="$(_to_bash_path "$_RAW_CAND")"
  if [ -n "$_CAND" ] && [ -x "$_CAND" ] && "$_CAND" -c "$_GFY_PROBE" 2>/dev/null; then
    GRAPHIFY_PYTHON="$_CAND"
  fi
fi

if [ -z "$GRAPHIFY_PYTHON" ]; then
  for _PY in python3 python; do
    if command -v "$_PY" >/dev/null 2>&1 && "$_PY" -c "$_GFY_PROBE" 2>/dev/null; then
      GRAPHIFY_PYTHON="$(command -v "$_PY")"
      break
    fi
  done
fi

if [ -z "$GRAPHIFY_PYTHON" ] && command -v graphify >/dev/null 2>&1; then
  _GFY_BIN="$(command -v graphify)"
  _SHEBANG="$(head -n 1 "$_GFY_BIN" | tr -d '#!\r\n')"
  _CAND_SB="$(_to_bash_path "$_SHEBANG")"
  if [ -n "$_CAND_SB" ] && [ -x "$_CAND_SB" ] && "$_CAND_SB" -c "$_GFY_PROBE" 2>/dev/null; then
    GRAPHIFY_PYTHON="$_CAND_SB"
  fi
fi

if [ -z "$GRAPHIFY_PYTHON" ]; then
  echo "[graphify-update] graphify is not installed; skipping automatic graph refresh."
  exit 0
fi

mkdir -p "$ROOT_DIR/graphify-out"
"$GRAPHIFY_PYTHON" -c "import sys; open('graphify-out/.graphify_python', 'w', encoding='utf-8').write(sys.executable)"
export GRAPHIFY_MAX_WORKERS="${GRAPHIFY_MAX_WORKERS:-1}"

if [ "$MODE" = "changed" ] && [ ${#CHANGED_FILES[@]} -gt 0 ]; then
  "$GRAPHIFY_PYTHON" -c "
import sys
from pathlib import Path
from graphify.watch import _rebuild_code
paths = [Path(p) for p in sys.argv[1:]]
ok = _rebuild_code(Path('.'), changed_paths=paths, incremental=False, block_on_lock=True)
sys.exit(0 if ok else 1)
" "${CHANGED_FILES[@]}"
elif [ "$MODE" = "full" ]; then
  "$GRAPHIFY_PYTHON" -c "
import sys
from pathlib import Path
from graphify.watch import _rebuild_code
ok = _rebuild_code(Path('.'), changed_paths=None, incremental=False, force=True, block_on_lock=True)
sys.exit(0 if ok else 1)
"
else
  "$GRAPHIFY_PYTHON" -c "
import sys
from pathlib import Path
from graphify.watch import _rebuild_code
ok = _rebuild_code(Path('.'), changed_paths=None, incremental=True, block_on_lock=True)
sys.exit(0 if ok else 1)
"
fi
