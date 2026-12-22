#!/usr/bin/env bash
set -euo pipefail

DIR="/home/leaandjodie/workspace/jodies-bakery"
DATA_DIR="$DIR/data"
PYTHON="$DIR/venv/bin/python"
XLSX="$DATA_DIR/Jodies_Artisan_Bakery_Costing_Model.xlsx"
MENU_CSV="$DATA_DIR/menu_cache.csv"
CONFIG_INI="$DIR/config.ini"
RCLONE_REMOTE="gdrive:Jodie's Bakery/Jodies_Artisan_Bakery_Costing_Model.xlsx"
STATE_FILE="$DATA_DIR/.sync_inputs.sha256"
FORCE="${1:-}"

mkdir -p "$DATA_DIR"
umask 022

log() {
  echo "[$(date -Iseconds)] $*"
}

cleanup() {
  rm -f "$DATA_DIR/.Jodies_Artisan_Bakery_Costing_Model.xlsx.tmp" "$DATA_DIR/.menu_cache.csv.tmp"
}
trap cleanup EXIT

# 1. Atomically pull the latest costing workbook from Google Drive (hard 60s timeout)
log "Starting bakery sync from '$RCLONE_REMOTE'"
XLSX_TMP="$DATA_DIR/.Jodies_Artisan_Bakery_Costing_Model.xlsx.tmp"
if timeout 60 rclone copyto "$RCLONE_REMOTE" "$XLSX_TMP"; then
  mv -f "$XLSX_TMP" "$XLSX"
  log "Downloaded $XLSX ($(wc -c < "$XLSX") bytes)"
else
  rm -f "$XLSX_TMP"
  if [ -f "$XLSX" ]; then
    log "WARNING: rclone download failed or timed out after 60s; keeping existing workbook."
  else
    log "ERROR: $XLSX does not exist and rclone download failed."
    exit 1
  fi
fi

# 2. Atomically refresh menu_cache.csv from config.ini (hard 30s timeout)
if [ -f "$CONFIG_INI" ]; then
  MENU_CSV_URL="$(awk -F'=' '/^[[:space:]]*sheet_csv_url[[:space:]]*=/{sub(/^[^=]*=/,""); gsub(/^[[:space:]]+|[[:space:]]+$/,""); print; exit}' "$CONFIG_INI" || true)"
  if [ -n "$MENU_CSV_URL" ]; then
    MENU_TMP="$DATA_DIR/.menu_cache.csv.tmp"
    if curl -fsSL --proto '=https' --max-time 30 "$MENU_CSV_URL" -o "$MENU_TMP"; then
      mv -f "$MENU_TMP" "$MENU_CSV"
    else
      rm -f "$MENU_TMP"
      log "WARNING: Failed to refresh menu_cache.csv (or timed out after 30s); keeping existing copy."
    fi
  fi
fi

if [ ! -f "$MENU_CSV" ]; then
  log "ERROR: $MENU_CSV does not exist and could not be downloaded."
  exit 1
fi

# 3. Compute SHA-256 fingerprint of both input files
NEW_HASH="$(sha256sum "$XLSX" "$MENU_CSV" | sha256sum | awk '{print $1}')"
OLD_HASH=""
if [ -f "$STATE_FILE" ]; then
  OLD_HASH="$(cat "$STATE_FILE")"
fi

if [ "$FORCE" != "--force" ] && [ "$NEW_HASH" = "$OLD_HASH" ]; then
  log "No changes detected in Excel workbook or menu CSV (sha256=${NEW_HASH:0:12}...). Skipping rebuild."
  exit 0
fi

# 4. Run nutrition enrichment & site sync
log "Changes detected (sha256=${NEW_HASH:0:12}...). Running build_nutrition.py..."
"$PYTHON" "$DIR/build_nutrition.py" \
  --xlsx "$XLSX" \
  --menu-csv "$MENU_CSV" \
  --out-menu "$DATA_DIR/menu_enriched.csv" \
  --out-allergens "$DATA_DIR/allergens_summary.csv" \
  --apply

log "Running sync_menu.py..."
"$PYTHON" "$DIR/sync_menu.py"

# 5. Record fingerprint only after both steps succeed
HASH_TMP="$STATE_FILE.tmp"
printf '%s\n' "$NEW_HASH" > "$HASH_TMP"
mv -f "$HASH_TMP" "$STATE_FILE"
log "Sync complete. Saved input fingerprint ${NEW_HASH:0:12}..."
