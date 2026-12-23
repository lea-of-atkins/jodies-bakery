#!/usr/bin/env bash
set -euo pipefail

BASE_DIR="/home/leaandjodie/workspace/jodies-bakery"
DATA_DIR="$BASE_DIR/data"
RAW_PHOTOS_DIR="$BASE_DIR/images/raw"
VENV_PY="$BASE_DIR/venv/bin/python"
CONFIG_FILE="$BASE_DIR/config.ini"

XLSX_REMOTE="gdrive:Jodie's Bakery/Jodies_Artisan_Bakery_Costing_Model.xlsx"
PHOTOS_REMOTE="gdrive:Jodie's Bakery/Photos"

XLSX_LOCAL="$DATA_DIR/Jodies_Artisan_Bakery_Costing_Model.xlsx"
MENU_CSV_LOCAL="$DATA_DIR/menu_cache.csv"
MENU_CSV_LEGACY="$BASE_DIR/menu_cache.csv"
ENRICHED_CSV_LOCAL="$DATA_DIR/menu_enriched.csv"
ALLERGENS_CSV_LOCAL="$DATA_DIR/allergens_summary.csv"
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

mkdir -p "$DATA_DIR" "$RAW_PHOTOS_DIR"

# Keep sync.log under ~256 KB by retaining the latest 1,000 lines
if [[ -f "$LOG_FILE" ]]; then
  log_size=$(stat -c%s "$LOG_FILE" 2>/dev/null || echo 0)
  if (( log_size > 262144 )); then
    tail -n 1000 "$LOG_FILE" > "${LOG_FILE}.tmp" && mv "${LOG_FILE}.tmp" "$LOG_FILE"
  fi
fi

exec >>"$LOG_FILE" 2>&1

ts() { date -u +"%Y-%m-%dT%H:%M:%S+00:00"; }

read_sheet_csv_url() {
  if [[ ! -f "$CONFIG_FILE" ]]; then
    return 0
  fi
  awk -F= '
    /^\[sources\]/ { in_sec=1; next }
    /^\[/ { in_sec=0; next }
    in_sec && $1 ~ /^[[:space:]]*sheet_csv_url[[:space:]]*$/ {
      sub(/^[[:space:]]*sheet_csv_url[[:space:]]*=[[:space:]]*/, "")
      gsub(/^[[:space:]]+|[[:space:]]+$/, "")
      print
      exit
    }
  ' "$CONFIG_FILE"
}

echo "[$(ts)] Starting bakery sync"

if command -v rclone >/dev/null 2>&1; then
  rclone copyto "$XLSX_REMOTE" "$XLSX_LOCAL" --transfers 1 --checkers 1 || \
    echo "[$(ts)] Warning: rclone workbook pull failed; using existing $XLSX_LOCAL"

  rclone copy "$PHOTOS_REMOTE" "$RAW_PHOTOS_DIR" --transfers 1 --checkers 1 || \
    echo "[$(ts)] Warning: rclone Photos pull failed; using existing $RAW_PHOTOS_DIR"
else
  echo "[$(ts)] Warning: rclone not found; using local workbook and photos"
fi

SHEET_CSV_URL="$(read_sheet_csv_url)"
if [[ -n "$SHEET_CSV_URL" ]] && command -v curl >/dev/null 2>&1; then
  tmp_csv="${MENU_CSV_LOCAL}.tmp.$$"
  if curl -fsSL --max-time 25 "$SHEET_CSV_URL" -o "$tmp_csv" && [[ -s "$tmp_csv" ]]; then
    mv "$tmp_csv" "$MENU_CSV_LOCAL"
    cp -f "$MENU_CSV_LOCAL" "$MENU_CSV_LEGACY"
    echo "[$(ts)] Refreshed $MENU_CSV_LOCAL from sheet_csv_url"
  else
    rm -f "$tmp_csv"
    echo "[$(ts)] Warning: failed to refresh menu CSV from sheet_csv_url; using cached copy"
  fi
fi

compute_fingerprint() {
  {
    for f in \
      "$XLSX_LOCAL" \
      "$MENU_CSV_LOCAL" \
      "$BASE_DIR/template.html" \
      "$BASE_DIR/sync_menu.py" \
      "$BASE_DIR/build_nutrition.py" \
      "$CONFIG_FILE"; do
      if [[ -f "$f" ]]; then
        sha256sum "$f"
      fi
    done
    if [[ -d "$RAW_PHOTOS_DIR" ]]; then
      find "$RAW_PHOTOS_DIR" -type f ! -name '*.part' ! -name '*.tmp' | sort | xargs -r sha256sum
    fi
  } | sha256sum | awk '{print $1}'
}

current_hash="$(compute_fingerprint)"
prev_hash=""
if [[ -f "$HASH_FILE" ]]; then
  prev_hash="$(awk '{print $1}' "$HASH_FILE" || true)"
fi

if [[ "$FORCE" -eq 0 && -n "$current_hash" && "$current_hash" == "$prev_hash" && -f "$BASE_DIR/index.html" && -f "$BASE_DIR/order_slips_a4.pdf" && -f "$ENRICHED_CSV_LOCAL" ]]; then
  echo "[$(ts)] No changes detected in inputs (sha256=${current_hash:0:12}...). Skipping rebuild."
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

if [[ -f "$BASE_DIR/build_nutrition.py" && -f "$XLSX_LOCAL" && -f "$MENU_CSV_LOCAL" ]]; then
  "$PY_BIN" "$BASE_DIR/build_nutrition.py" \
    --xlsx "$XLSX_LOCAL" \
    --menu-csv "$MENU_CSV_LOCAL" \
    --out-menu "$ENRICHED_CSV_LOCAL" \
    --out-allergens "$ALLERGENS_CSV_LOCAL" \
    --apply
fi

"$PY_BIN" "$BASE_DIR/sync_menu.py" --force "${EXTRA_ARGS[@]+"${EXTRA_ARGS[@]}"}"

printf '%s\n' "$current_hash" >"$HASH_FILE"
echo "[$(ts)] Sync completed successfully."
