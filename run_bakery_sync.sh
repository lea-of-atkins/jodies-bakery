#!/usr/bin/env bash
set -euo pipefail

BASE_DIR="/home/leaandjodie/workspace/jodies-bakery"
DATA_DIR="$BASE_DIR/data"
VENV_PY="$BASE_DIR/venv/bin/python"
XLSX_REMOTE="gdrive:Jodie's Bakery/Jodies_Artisan_Bakery_Costing_Model.xlsx"
XLSX_LOCAL="$DATA_DIR/Jodies_Artisan_Bakery_Costing_Model.xlsx"
MENU_CSV_LOCAL="$BASE_DIR/menu_cache.csv"
HASH_FILE="$DATA_DIR/.sync_inputs.sha256"
LOG_FILE="$BASE_DIR/sync.log"

FORCE=0
EXTRA_ARGS=()
for arg in "$@"; do
  if [[ "$arg" == "--force" ]]; then
    FORCE=1
  else
    EXTRA_ARGS+=("$arg")
  fi
done

mkdir -p "$DATA_DIR"

# Keep sync.log under ~256 KB by retaining the latest 1,000 lines
if [[ -f "$LOG_FILE" ]]; then
  log_size=$(stat -c%s "$LOG_FILE" 2>/dev/null || echo 0)
  if (( log_size > 262144 )); then
    tail -n 1000 "$LOG_FILE" > "${LOG_FILE}.tmp" && mv "${LOG_FILE}.tmp" "$LOG_FILE"
  fi
fi

exec >>"$LOG_FILE" 2>&1

ts() { date -u +"%Y-%m-%dT%H:%M:%S+00:00"; }

echo "[$(ts)] Starting bakery sync from '$XLSX_REMOTE'"

if command -v rclone >/dev/null 2>&1; then
  rclone copyto "$XLSX_REMOTE" "$XLSX_LOCAL" --transfers 1 --checkers 1
  if [[ -f "$XLSX_LOCAL" ]]; then
    size_bytes=$(stat -c%s "$XLSX_LOCAL")
    echo "[$(ts)] Downloaded $XLSX_LOCAL (${size_bytes} bytes)"
  fi
else
  echo "[$(ts)] Warning: rclone not found; using existing $XLSX_LOCAL"
fi

compute_fingerprint() {
  {
    sha256sum "$XLSX_LOCAL" 2>/dev/null || true
    for f in \
      "$BASE_DIR/template.html" \
      "$BASE_DIR/sync_menu.py" \
      "$BASE_DIR/build_nutrition.py" \
      "$BASE_DIR/config.ini" \
      "$MENU_CSV_LOCAL"; do
      if [[ -f "$f" ]]; then
        sha256sum "$f"
      fi
    done
  } | sha256sum | awk '{print $1}'
}

current_hash="$(compute_fingerprint)"
prev_hash=""
if [[ -f "$HASH_FILE" ]]; then
  prev_hash="$(awk '{print $1}' "$HASH_FILE" || true)"
fi

if [[ "$FORCE" -eq 0 && -n "$current_hash" && "$current_hash" == "$prev_hash" && -f "$BASE_DIR/index.html" && -f "$BASE_DIR/order_slips_a4.pdf" ]]; then
  echo "[$(ts)] No changes detected in Excel workbook or build inputs (sha256=${current_hash:0:12}...). Skipping rebuild."
  exit 0
fi

if [[ "$FORCE" -eq 1 ]]; then
  echo "[$(ts)] --force specified; rebuilding nutrition, site, and packing sheet."
else
  echo "[$(ts)] Input change detected (sha256=${current_hash:0:12}...); running build pipeline."
fi

PY_BIN="$VENV_PY"
if [[ ! -x "$PY_BIN" ]]; then
  PY_BIN="python3"
fi

if [[ -f "$BASE_DIR/build_nutrition.py" ]]; then
  "$PY_BIN" "$BASE_DIR/build_nutrition.py" \
    --xlsx "$XLSX_LOCAL" \
    --menu-csv "$MENU_CSV_LOCAL"
fi

"$PY_BIN" "$BASE_DIR/sync_menu.py" --force "${EXTRA_ARGS[@]+"${EXTRA_ARGS[@]}"}"

printf '%s\n' "$current_hash" >"$HASH_FILE"
echo "[$(ts)] Sync completed successfully."
