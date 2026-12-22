import configparser
import csv
import hashlib
import html
import io
import json
import re
import subprocess
import sys
import time
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

import qrcode
from PIL import Image, ImageOps
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.utils import simpleSplit
from reportlab.pdfgen import canvas

BASE_DIR = Path("/home/leaandjodie/workspace/jodies-bakery")
DATA_DIR = BASE_DIR / "data"
CONFIG_PATH = BASE_DIR / "config.ini"
TEMPLATE_PATH = BASE_DIR / "template.html"
INDEX_PATH = BASE_DIR / "index.html"
PDF_PATH = BASE_DIR / "order_slips_a4.pdf"
QR_PATH = BASE_DIR / "jodies-bakery-qrcode.png"
QR_META_PATH = BASE_DIR / ".qr_url"
GITIGNORE_PATH = BASE_DIR / ".gitignore"
ENRICHED_CSV_PATH = DATA_DIR / "menu_enriched.csv"
ALLERGENS_CSV_PATH = DATA_DIR / "allergens_summary.csv"
CACHE_CSV_PATH = DATA_DIR / "menu_cache.csv"
LEGACY_CACHE_CSV_PATH = BASE_DIR / "menu_cache.csv"
SYNC_STATE_PATH = BASE_DIR / ".sync_state.json"
DRIVE_COOLDOWN_PATH = BASE_DIR / ".drive_cooldown.json"

RAW_DIR = BASE_DIR / "images" / "raw"
WEB_DIR = BASE_DIR / "images" / "web"
THUMB_DIR = BASE_DIR / "images" / "thumbs"
PLACEHOLDER = "<!-- MENU_CARDS -->"
BANNER_PLACEHOLDER = "<!-- ANNOUNCEMENT_BANNER -->"

SINGLE_ITEM_WEIGHT_FALLBACKS = {
    "flapjacks": "75g",
    "fruit flapjacks": "75g",
}

GITIGNORE_ENTRIES = [
    "venv/",
    "images/raw/",
    "images/thumbs/",
    "order_slips_a4.pdf",
    "sync.log",
    "__pycache__/",
    ".qr_url",
    "menu_cache.csv",
    "data/menu_enriched.csv",
    "data/allergens_summary.csv",
    "data/menu_cache.csv",
    "data/.sync_inputs.sha256",
    ".sync_state.json",
    ".drive_cooldown.json",
]

_MULTI_SPACE_RE = re.compile(r"\s+")
_PARTIAL_RE = re.compile(r"\s*\(partial[^)]*\)", flags=re.IGNORECASE)
_MACRO_P_RE = re.compile(r"\b(\d+(?:\.\d+)?\s*g)\s+P\b")
_MACRO_C_RE = re.compile(r"\b(\d+(?:\.\d+)?\s*g)\s+C\b")
_MACRO_F_RE = re.compile(r"\b(\d+(?:\.\d+)?\s*g)\s+F\b")
_CARBS_RE = re.compile(r"\bCarbs\b", flags=re.IGNORECASE)
_NESTED_BRACKETS_RE = re.compile(r"\s*[\(\[][^)\]]*[\)\]]")


def load_config() -> dict:
    cfg = configparser.ConfigParser()
    if not CONFIG_PATH.exists():
        raise FileNotFoundError(f"Missing {CONFIG_PATH}. Create config.ini first.")
    cfg.read(CONFIG_PATH, encoding="utf-8")
    return {
        "site_url": cfg.get("site", "site_url").strip(),
        "display_url": cfg.get("site", "display_url").strip(),
        "whatsapp_number": cfg.get("site", "whatsapp_number").strip(),
        "display_phone": cfg.get("site", "display_phone").strip(),
        "contact_email": cfg.get("site", "contact_email", fallback="").strip(),
        "sheet_csv_url": cfg.get("sources", "sheet_csv_url").strip(),
        "drive_photos_folder_url": cfg.get("sources", "drive_photos_folder_url").strip(),
        "drive_sync_enabled": cfg.getboolean("sources", "drive_sync_enabled", fallback=True),
        "drive_timeout_seconds": cfg.getint("sources", "drive_timeout_seconds", fallback=45),
        "drive_retries": cfg.getint("sources", "drive_retries", fallback=1),
        "pause_message": cfg.get(
            "schedule",
            "pause_message",
            fallback="We are currently away in the campervan and not taking orders right now. Feel free to browse the menu!",
        ).strip(),
    }


def format_macros(raw_macros: str, include_partial_note: bool = False) -> str:
    """Ensure Protein, Carbohydrates, Fat, Fibre, and Salt read clearly without abbreviations."""
    text = _MULTI_SPACE_RE.sub(" ", (raw_macros or "").strip())
    if not text:
        return ""
    if not include_partial_note:
        text = _PARTIAL_RE.sub("", text)
    text = _MACRO_P_RE.sub(r"\1 Protein", text)
    text = _MACRO_C_RE.sub(r"\1 Carbohydrates", text)
    text = _MACRO_F_RE.sub(r"\1 Fat", text)
    text = _CARBS_RE.sub("Carbohydrates", text)
    return text.strip()


def clean_recipe_ingredients(raw_ingredients: str) -> str:
    """Strip nested sub-ingredient lists so only top-level recipe ingredients display."""
    text = _NESTED_BRACKETS_RE.sub("", (raw_ingredients or ""))
    parts = [_MULTI_SPACE_RE.sub(" ", p).strip(" ,;") for p in re.split(r"[,;]", text)]
    seen: set[str] = set()
    cleaned: list[str] = []
    for part in parts:
        if not part:
            continue
        key = part.lower()
        if key not in seen:
            seen.add(key)
            cleaned.append(part)
    return ", ".join(cleaned)


def _format_weight_g(raw_weight: str) -> str:
    cleaned = (raw_weight or "").strip()
    if not cleaned:
        return ""
    try:
        val = float(cleaned)
        if val <= 0:
            return ""
        return f"{int(round(val))}g" if abs(val - round(val)) < 1e-6 else f"{val:g}g"
    except ValueError:
        return cleaned if cleaned.lower().endswith("g") else f"{cleaned}g"


def format_macro_basis(unit_note: str, item_name: str = "", unit_weight_g: str = "") -> str:
    """Return an unambiguous per-single-item macro basis with approx. serving weight."""
    raw = _MULTI_SPACE_RE.sub(" ", (unit_note or "").strip())
    lower = raw.lower()
    name_lower = (item_name or "").strip().lower()

    weight = _format_weight_g(unit_weight_g)
    if not weight:
        for key, fallback in SINGLE_ITEM_WEIGHT_FALLBACKS.items():
            if key in name_lower:
                weight = fallback
                break

    loaf_match = re.search(r"single loaf\s*\(([^)]+)\)", lower)
    if loaf_match:
        loaf_wt = weight or loaf_match.group(1).replace(" ", "")
        return f"Per ~{loaf_wt} loaf"

    if "granola" in name_lower or "pouch" in lower:
        weight_match = re.search(r"(\d+\s*g)", lower)
        pouch_wt = weight or (weight_match.group(1).replace(" ", "") if weight_match else "")
        return f"Per ~{pouch_wt} pouch" if pouch_wt else "Per single pouch"

    batch_match = re.search(r"batch of\s+(\d+)", lower)
    if batch_match:
        pack_n = batch_match.group(1)
        noun = "flapjack" if "flapjack" in name_lower else "item"
        if weight:
            return f"Per ~{weight} {noun} (pack of {pack_n})"
        return f"Per single {noun} (pack of {pack_n})"

    if weight:
        return f"Per ~{weight} serving"
    return "Per single item"


def format_price_unit(price: str, unit_note: str) -> str:
    p = _MULTI_SPACE_RE.sub(" ", (price or "").strip())
    u = _MULTI_SPACE_RE.sub(" ", (unit_note or "").strip())
    if not u:
        return p
    if u.startswith("/"):
        return f"{p} {u}"
    return f"{p} • {u}"


def _format_allergens_line(row: dict) -> str:
    labels = _MULTI_SPACE_RE.sub(" ", (row.get("Allergen_Labels") or "").strip())
    codes = _MULTI_SPACE_RE.sub(" ", (row.get("Allergen_Codes") or "").strip())
    chosen = labels or codes
    if chosen:
        return f"Allergens: {chosen}"
    return "Allergens: Shared kitchen — check with baker"


def ensure_gitignore() -> None:
    existing = GITIGNORE_PATH.read_text(encoding="utf-8") if GITIGNORE_PATH.exists() else ""
    lines = set(existing.splitlines())
    missing = [entry for entry in GITIGNORE_ENTRIES if entry not in lines]
    if missing:
        updated = existing
        if updated and not updated.endswith("\n"):
            updated += "\n"
        updated += "\n".join(missing) + "\n"
        GITIGNORE_PATH.write_text(updated, encoding="utf-8")


def ensure_template_updates() -> None:
    """Update brand name to Jodie's Artisan Bakery and prevent mobile text/top clipping."""
    if not TEMPLATE_PATH.exists():
        return
    content = TEMPLATE_PATH.read_text(encoding="utf-8")
    updated = content.replace("Jodie's Artisan Hearth", "Jodie's Artisan Bakery")

    updated = re.sub(
        r'(<(?:html|body|main)[^>]*class="[^"]*)\boverflow-hidden\b',
        r"\1 overflow-x-clip",
        updated,
    )

    guard_marker = "/* bakery-mobile-top-fix */"
    fix_style = f"""
    <style>
      {guard_marker}
      html {{
        scroll-padding-top: 5.5rem;
      }}
      body {{
        overflow-x: clip;
      }}
      header, nav {{
        max-width: 100vw;
      }}
      header.fixed, nav.fixed {{
        top: 0;
        left: 0;
        right: 0;
      }}
      body.has-fixed-nav {{
        padding-top: 4.5rem;
      }}
    </style>"""

    style_block_pattern = re.compile(
        r"\s*<style>\s*/\* bakery-mobile-top-fix \*/.*?</style>",
        re.DOTALL,
    )
    if style_block_pattern.search(updated):
        updated = style_block_pattern.sub(fix_style, updated, count=1)
    elif "</head>" in updated:
        updated = updated.replace("</head>", f"{fix_style}\n</head>", 1)

    if updated != content:
        TEMPLATE_PATH.write_text(updated, encoding="utf-8")


def ensure_cname_file(cfg: dict) -> None:
    """Create or update CNAME for custom domains, or remove it if using default github.io."""
    cname_path = BASE_DIR / "CNAME"
    display_url = (cfg.get("display_url") or "").strip()
    host = display_url.split("/")[0].strip().lower()
    if not host or host.endswith(".github.io"):
        if cname_path.exists():
            cname_path.unlink()
        return
    if not cname_path.exists() or cname_path.read_text(encoding="utf-8").strip().lower() != host:
        cname_path.write_text(host + "\n", encoding="utf-8")
        print(f"Updated CNAME for custom domain: {host}")


def ensure_qr_code(site_url: str) -> Path:
    """Regenerate QR code whenever site_url in config.ini changes."""
    last_url = QR_META_PATH.read_text(encoding="utf-8").strip() if QR_META_PATH.exists() else ""
    if not QR_PATH.exists() or last_url != site_url:
        qr = qrcode.QRCode(
            version=2,
            error_correction=qrcode.constants.ERROR_CORRECT_H,
            box_size=10,
            border=2,
        )
        qr.add_data(site_url)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white").convert("L")
        img.save(QR_PATH)
        QR_META_PATH.write_text(site_url, encoding="utf-8")
        print(f"QR code regenerated for: {site_url}")
    return QR_PATH


def _cleanup_partial_raw_files() -> None:
    if not RAW_DIR.exists():
        return
    for pattern in ("*.part", "*.tmp"):
        for leftover in RAW_DIR.rglob(pattern):
            try:
                leftover.unlink()
            except Exception:
                pass


def sync_drive_photos(
    folder_url: str,
    timeout_seconds: int = 45,
    retries: int = 1,
    enabled: bool = True,
) -> None:
    """Attempt Google Drive folder sync in a killable child process with a hard timeout."""
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    if not enabled or not folder_url or "PASTE_" in folder_url:
        return

    cmd = [
        sys.executable,
        "-c",
        (
            "import sys, gdown; "
            "gdown.download_folder(url=sys.argv[1], output=sys.argv[2], quiet=True, use_cookies=False)"
        ),
        folder_url,
        str(RAW_DIR),
    ]

    for attempt in range(1, retries + 2):
        try:
            proc = subprocess.run(
                cmd,
                timeout=timeout_seconds,
                capture_output=True,
                text=True,
            )
            _cleanup_partial_raw_files()
            if proc.returncode == 0:
                return
            stderr = (proc.stderr or "").strip()
            if "No module named 'gdown'" in stderr:
                print("Warning: gdown unavailable; using local images/raw.")
                return
            if "unexpected keyword argument" in stderr:
                print("  [DRIVE] Signature mismatch; aborting Drive retries.")
                return
            if "Failed to download the following files:" in stderr:
                lines = [ln.strip() for ln in stderr.splitlines() if ln.strip().startswith("- ")]
                print(f"  [DRIVE] {len(lines)} file(s) could not be fetched from Drive; keeping local images/raw copies.")
            else:
                print(f"  [DRIVE] Attempt {attempt} failed (exit {proc.returncode}); using local images/raw.")
        except subprocess.TimeoutExpired:
            _cleanup_partial_raw_files()
            print(f"  [DRIVE] Attempt {attempt} timed out after {timeout_seconds}s (killed); using local images/raw.")

        if attempt <= retries:
            time.sleep(2)


def normalize_images() -> dict:
    for folder in (RAW_DIR, WEB_DIR, THUMB_DIR):
        folder.mkdir(parents=True, exist_ok=True)

    valid_exts = {".jpg", ".jpeg", ".png", ".webp", ".heic"}
    raw_files = sorted(
        f for f in RAW_DIR.rglob("*")
        if f.is_file() and f.suffix.lower() in valid_exts
    )

    processed: list[str] = []
    skipped: list[str] = []
    failed: list[tuple[str, str]] = []

    for raw_file in raw_files:
        stem = raw_file.stem
        web_out = WEB_DIR / f"{stem}.jpg"
        thumb_out = THUMB_DIR / f"{stem}.jpg"

        if (
            web_out.exists()
            and thumb_out.exists()
            and web_out.stat().st_mtime >= raw_file.stat().st_mtime
        ):
            skipped.append(raw_file.name)
            continue

        try:
            with Image.open(raw_file) as img:
                img = ImageOps.exif_transpose(img).convert("RGB")
                web_img = ImageOps.fit(img, (800, 600), method=Image.Resampling.LANCZOS)
                web_img.save(web_out, "JPEG", quality=88, optimize=True)

                thumb_img = ImageOps.fit(img, (120, 120), method=Image.Resampling.LANCZOS)
                thumb_img.save(thumb_out, "JPEG", quality=85, optimize=True)
            processed.append(raw_file.name)
        except Exception as exc:
            failed.append((raw_file.name, str(exc)))
            print(f"  [PHOTO FAIL] {raw_file.name}: {exc}")

    print(
        f"[PHOTOS] Normalised: {len(processed)} processed, "
        f"{len(skipped)} up-to-date/skipped, {len(failed)} failed."
    )
    if processed:
        print("  [PHOTO PROCESSED] " + ", ".join(processed))
    if failed:
        print("  [PHOTO FAILED] " + ", ".join(f"{name} ({err})" for name, err in failed))

    return {"processed": processed, "skipped": skipped, "failed": failed}


def is_banner_row(row: dict) -> bool:
    name = (row.get("Name") or "").strip().upper()
    row_type = (row.get("Type") or row.get("Category") or "").strip().upper()
    return name == "BANNER" or name.startswith("BANNER:") or row_type == "BANNER"


def is_away_row(row: dict) -> bool:
    name = (row.get("Name") or "").strip().upper()
    row_type = (row.get("Type") or row.get("Category") or "").strip().upper()
    return name == "AWAY" or name.startswith("AWAY:") or row_type == "AWAY"


def resolve_banner_and_ordering_state(rows: list[dict], cfg: dict):
    """Pure spreadsheet toggle: no dates required."""
    active_banner = None
    active_away = None

    for row in rows:
        if str(row.get("Available", "")).strip().upper() != "TRUE":
            continue
        if is_away_row(row) and active_away is None:
            active_away = row
        elif is_banner_row(row) and active_banner is None:
            active_banner = row

    ordering_paused = active_away is not None
    pause_message = (
        (active_away.get("Description") or "").strip()
        if active_away
        else cfg.get(
            "pause_message",
            "We are currently away in the campervan and not taking orders right now. Feel free to browse the menu!",
        )
    )

    chosen_banner = active_away if active_away else active_banner
    return chosen_banner, ordering_paused, pause_message


def render_banner_html(banner_row: dict | None, asset_ver: str = "") -> str:
    if not banner_row:
        return ""
    is_away = is_away_row(banner_row)
    raw_title = (banner_row.get("Name") or "").strip()
    if ":" in raw_title and raw_title.split(":", 1)[0].strip().upper() in ("BANNER", "AWAY"):
        raw_title = raw_title.split(":", 1)[1].strip()
    elif raw_title.upper() in ("BANNER", "AWAY"):
        raw_title = "We're Away in the Campervan" if is_away else "Fresh From the Oven"

    title = html.escape(raw_title)
    body = html.escape((banner_row.get("Description") or "").strip())
    badge = html.escape((banner_row.get("Badge") or ("Ordering Paused" if is_away else "Weekly Drop")).strip())
    photo_stem = Path((banner_row.get("Photo") or "").strip()).stem
    has_photo = bool(photo_stem and (WEB_DIR / f"{photo_stem}.jpg").exists())
    ver_q = f"?v={html.escape(asset_ver)}" if asset_ver else ""

    if is_away:
        if has_photo:
            photo_html = (
                f'<div class="w-full sm:w-72 h-44 sm:h-48 rounded-2xl overflow-hidden '
                'bg-earthCharcoal/5 border border-amber-300/80 shrink-0">'
                f'<img src="images/web/{photo_stem}.jpg{ver_q}" alt="{title}" '
                'class="w-full h-full object-cover">'
                "</div>"
            )
        else:
            photo_html = (
                '<div class="w-full sm:w-56 h-36 rounded-2xl bg-amber-100 border border-amber-300/80 '
                'flex items-center justify-center text-amber-800 shrink-0">'
                '<i class="fa-solid fa-van-shuttle text-5xl"></i>'
                "</div>"
            )

        body_html = (
            f'<p class="text-sm sm:text-base text-amber-950/85 leading-relaxed mt-2">{body}</p>'
            if body
            else ""
        )

        return f"""    <!-- Dynamic Spreadsheet Banner (AWAY Feature Card) -->
    <div id="announcement-banner" class="max-w-6xl mx-auto px-4 sm:px-6 lg:px-8 pt-6">
        <div class="rounded-3xl bg-gradient-to-r from-amber-50 via-[#FDF3DC] to-amber-50 border-2 border-amber-300/90 shadow-md p-5 sm:p-6 flex flex-col md:flex-row items-center gap-6">
            {photo_html}
            <div class="flex-1 text-center md:text-left min-w-0">
                <div class="flex flex-wrap items-center justify-center md:justify-start gap-2.5 mb-2">
                    <span class="inline-flex items-center gap-1.5 text-xs font-bold uppercase tracking-wider px-3 py-1 rounded-full bg-earthCharcoal text-amber-100">
                        <i class="fa-solid fa-van-shuttle text-[11px] text-softGold"></i>
                        {badge}
                    </span>
                    <span class="text-xs font-semibold uppercase tracking-wider text-amber-900/75">
                        Browsing Only • Dudley Micro-Bakery
                    </span>
                </div>
                <h2 class="font-serif text-2xl sm:text-3xl font-bold text-earthCharcoal leading-tight">
                    {title}
                </h2>
                {body_html}
            </div>
        </div>
    </div>"""

    if has_photo:
        photo_html = (
            f'<img src="images/web/{photo_stem}.jpg{ver_q}" alt="{title}" '
            'class="w-20 h-20 sm:w-24 sm:h-24 rounded-2xl object-cover border border-white/20 shrink-0">'
        )
    else:
        photo_html = (
            '<div class="w-14 h-14 rounded-2xl bg-terracotta text-white flex items-center justify-center shrink-0">'
            '<i class="fa-solid fa-wheat-awn text-2xl"></i>'
            "</div>"
        )

    body_html = (
        f'<p class="text-sm sm:text-base text-stoneBg/85 leading-snug mt-1">{body}</p>'
        if body
        else ""
    )

    return f"""    <!-- Dynamic Spreadsheet Banner (Marketing / Info) -->
    <div id="announcement-banner" class="max-w-6xl mx-auto px-4 sm:px-6 lg:px-8 pt-5">
        <div class="rounded-2xl bg-earthCharcoal text-stoneBg border border-softGold/40 shadow-md px-5 py-4 flex flex-col sm:flex-row items-center gap-4 sm:gap-5 text-center sm:text-left">
            {photo_html}
            <div class="flex-1 min-w-0">
                <div class="flex flex-wrap items-center justify-center sm:justify-start gap-2">
                    <span class="text-[11px] font-bold uppercase tracking-wider px-2.5 py-0.5 rounded-full bg-terracotta text-white">
                        {badge}
                    </span>
                    <strong class="font-serif text-lg sm:text-xl font-bold text-stoneBg">{title}</strong>
                </div>
                {body_html}
            </div>
        </div>
    </div>"""


def _escape_js_single(val: str) -> str:
    return val.replace("\\", "\\\\").replace("'", "\\'")


def render_card(row: dict, asset_ver: str = "", ordering_paused: bool = False) -> str:
    name = html.escape((row.get("Name") or "").strip())
    price = html.escape((row.get("Price") or "").strip())
    raw_unit_note = (row.get("Unit_Note") or "").strip()
    badge = html.escape((row.get("Badge") or "").strip())
    description = html.escape((row.get("Description") or "").strip())
    ingredients = html.escape(clean_recipe_ingredients(row.get("Ingredients") or ""))
    sub_ingredients = html.escape(
        _MULTI_SPACE_RE.sub(" ", (row.get("Sub_Ingredients") or "").strip())
    )
    macros = html.escape(format_macros(row.get("Macros", ""), include_partial_note=False))
    macro_basis = html.escape(
        format_macro_basis(raw_unit_note, name, row.get("Unit_Weight_g", ""))
    )
    allergens_text = html.escape(_format_allergens_line(row))
    icon = html.escape((row.get("Icon") or "fa-bread-slice").strip() or "fa-bread-slice")
    photo_stem = Path((row.get("Photo") or "").strip()).stem
    tags = [html.escape(t.strip()) for t in (row.get("Tags") or "").split(",") if t.strip()]

    price_display = html.escape(format_price_unit(price, raw_unit_note))
    badge_lower = badge.lower()
    is_sold_out = badge_lower == "sold out"
    is_low_stock = badge_lower == "low stock"

    if is_sold_out:
        badge_html = f'<span class="absolute top-3 right-3 bg-earthCharcoal text-stoneBg text-xs px-3 py-1 rounded-full font-medium">{badge}</span>'
    elif is_low_stock:
        badge_html = f'<span class="absolute top-3 right-3 bg-softGold text-earthCharcoal text-xs px-3 py-1 rounded-full font-semibold">{badge}</span>'
    elif badge:
        badge_html = f'<span class="absolute top-3 right-3 bg-terracotta text-white text-xs px-3 py-1 rounded-full font-medium">{badge}</span>'
    else:
        badge_html = ""

    if photo_stem and (WEB_DIR / f"{photo_stem}.jpg").exists():
        ver_q = f"?v={html.escape(asset_ver)}" if asset_ver else ""
        media_html = f'<img src="images/web/{photo_stem}.jpg{ver_q}" alt="{name}" class="w-full h-full object-cover">'
    else:
        media_html = f'<i class="fa-solid {icon} text-5xl text-terracotta/60"></i>'

    macros_html = (
        f'<p class="text-xs text-sageGreen font-medium mb-2">'
        f'<i class="fa-solid fa-fire-flame-curved mr-1"></i>'
        f'<span class="font-semibold">{macro_basis}:</span> {macros}</p>'
        if macros
        else ""
    )

    ingredients_html = (
        f'<p class="text-xs text-earthCharcoal/65 leading-relaxed mb-2">'
        f'<span class="font-semibold text-earthCharcoal/80">Ingredients:</span> {ingredients}</p>'
        if ingredients
        else ""
    )

    allergens_html = (
        f'<p class="text-xs text-earthCharcoal/70 leading-relaxed mb-2">'
        f'<span class="font-semibold text-terracotta/90">{allergens_text}</span></p>'
        if allergens_text
        else ""
    )

    sub_ingredients_html = (
        f'<details class="group mb-4 rounded-xl border border-warmWheat/70 bg-stoneBg/70 px-3 py-2 text-xs text-earthCharcoal/75">'
        f'<summary class="cursor-pointer list-none flex items-center justify-between font-semibold text-earthCharcoal/85 hover:text-terracotta transition-colors">'
        f'<span>Full ingredient breakdown</span>'
        f'<i class="fa-solid fa-chevron-down text-[10px] transition-transform duration-200 group-open:rotate-180"></i>'
        f'</summary>'
        f'<p class="mt-2 pt-2 border-t border-warmWheat/50 leading-relaxed text-earthCharcoal/70">{sub_ingredients}</p>'
        f'</details>'
        if sub_ingredients
        else ""
    )

    tags_html = "\n                            ".join(
        f'<span class="bg-stoneBg text-earthCharcoal/80 text-xs px-2.5 py-1 rounded-md border border-warmWheat">{tag}</span>'
        for tag in tags
    )

    js_name = _escape_js_single(name)
    js_price = _escape_js_single(price)

    if is_sold_out:
        button_html = (
            '<button disabled aria-disabled="true" '
            'class="w-full bg-warmWheat/60 text-earthCharcoal/50 text-sm font-medium py-3 rounded-xl cursor-not-allowed flex items-center justify-center space-x-2">'
            '<i class="fa-solid fa-circle-xmark text-xs"></i>'
            '<span>Sold Out</span>'
            '</button>'
        )
    elif ordering_paused:
        button_html = (
            '<button disabled aria-disabled="true" '
            'class="w-full bg-amber-100/80 text-amber-900/80 border border-amber-200 text-sm font-medium py-3 rounded-xl cursor-not-allowed flex items-center justify-center space-x-2">'
            '<i class="fa-solid fa-van-shuttle text-xs"></i>'
            '<span>Ordering Paused</span>'
            '</button>'
        )
    else:
        button_html = (
            f'<button onclick="addToBasket(\'{js_name}\', \'{js_price}\')" '
            'class="w-full bg-earthCharcoal hover:bg-terracotta text-stoneBg text-sm font-medium py-3 rounded-xl transition-colors flex items-center justify-center space-x-2">'
            '<i class="fa-solid fa-basket-shopping text-xs"></i>'
            '<span>Add to Order</span>'
            '</button>'
        )

    return f"""                <!-- {name} -->
                <div class="bg-cardBg/60 rounded-3xl p-6 border border-warmWheat shadow-sm flex flex-col justify-between {'opacity-75' if is_sold_out else 'hover:shadow-md'} transition-all">
                    <div>
                        <div class="relative h-48 rounded-2xl bg-warmWheat/40 overflow-hidden mb-6 flex items-center justify-center border border-warmWheat/60">
                            {media_html}
                            {badge_html}
                        </div>
                        <div class="flex justify-between items-start gap-3 mb-2">
                            <h3 class="font-serif text-xl font-bold text-earthCharcoal min-w-0">{name}</h3>
                            <span class="font-bold text-terracotta text-base shrink-0 text-right">{price_display}</span>
                        </div>
                        <p class="text-earthCharcoal/75 text-sm leading-relaxed mb-3">
                            {description}
                        </p>
                        {macros_html}
                        {ingredients_html}
                        {allergens_html}
                        {sub_ingredients_html}
                    </div>
                    <div>
                        <div class="flex flex-wrap gap-1.5 mb-6">
                            {tags_html}
                        </div>
                        {button_html}
                    </div>
                </div>"""


def _pdf_safe_text(text: str) -> str:
    """Keep text crisp for Helvetica/ReportLab and avoid awkward glyph substitutions."""
    return (text or "").replace("≈", "~").replace("–", "-").replace("—", "-")


def _measure_column_height(
    col_rows: list[dict],
    col_w: float,
    sub_size: float,
    sub_lead: float,
    item_gap: float,
    c: canvas.Canvas,
) -> float:
    title_size = 8.4
    ing_size = 6.9
    macro_size = 6.6
    allergen_size = 6.6

    qty_label = "Qty: ___"
    c.setFont("Helvetica", 7.4)
    qty_w = c.stringWidth(qty_label, "Helvetica", 7.4) + 2.5 * mm

    total_h = 0.0
    for row in col_rows:
        name = _pdf_safe_text(_MULTI_SPACE_RE.sub(" ", (row.get("Name") or "").strip()))
        raw_unit_note = _pdf_safe_text((row.get("Unit_Note") or "").strip())
        price_str = _pdf_safe_text(format_price_unit(row.get("Price", ""), raw_unit_note))
        ingredients = _pdf_safe_text(
            clean_recipe_ingredients(row.get("Ingredients") or "")
            or (row.get("Tags") or "").strip()
        )
        sub_ingredients = _pdf_safe_text(
            _MULTI_SPACE_RE.sub(" ", (row.get("Sub_Ingredients") or "").strip())
        )
        macros_body = _pdf_safe_text(format_macros(row.get("Macros", ""), include_partial_note=False))
        basis_label = _pdf_safe_text(
            format_macro_basis(raw_unit_note, name, row.get("Unit_Weight_g", ""))
        )
        macros = f"{basis_label}: {macros_body}" if macros_body else ""
        allergens = _pdf_safe_text(_format_allergens_line(row))

        photo_stem = Path((row.get("Photo") or "").strip()).stem
        thumb_path = THUMB_DIR / f"{photo_stem}.jpg"
        box_size = 3.2 * mm
        text_x_offset = box_size + 1.8 * mm + (6.8 * mm if (photo_stem and thumb_path.exists()) else 0.0)

        title_max_w = max(20 * mm, col_w - text_x_offset - qty_w)
        max_text_w = max(20 * mm, col_w - text_x_offset - 1.0 * mm)

        title_text = f"{name} ({price_str})" if price_str else name
        title_lines = simpleSplit(title_text, "Helvetica-Bold", title_size, title_max_w) or [title_text]
        ing_lines = simpleSplit(f"Ingredients: {ingredients}", "Helvetica", ing_size, max_text_w) if ingredients else []
        sub_lines = simpleSplit(f"Breakdown: {sub_ingredients}", "Helvetica", sub_size, max_text_w) if sub_ingredients else []
        macro_lines = simpleSplit(macros, "Helvetica-Oblique", macro_size, max_text_w) if macros else []
        allergen_lines = simpleSplit(allergens, "Helvetica-Bold", allergen_size, max_text_w) if allergens else []

        block_h = (
            3.2 * mm
            + max(0, len(title_lines) - 1) * 2.9 * mm
            + len(ing_lines) * 2.55 * mm
            + len(sub_lines) * sub_lead
            + len(macro_lines) * 2.45 * mm
            + len(allergen_lines) * 2.45 * mm
            + item_gap
        )
        total_h += block_h
    return total_h


def draw_packing_sheet(
    c: canvas.Canvas,
    page_w: float,
    page_h: float,
    rows: list[dict],
    cfg: dict,
) -> None:
    """Draw a single A4 packing & order checklist containing ALL products cleanly."""
    pad = 6.0 * mm
    qr_file = ensure_qr_code(cfg["site_url"])

    # Header bar
    bar_h = 9.5 * mm
    c.setFillColor(colors.HexColor("#222222"))
    c.rect(pad, page_h - pad - bar_h, page_w - 2 * pad, bar_h, stroke=0, fill=1)

    emblem_r = 3.2 * mm
    emblem_cx = pad + 5.0 * mm
    emblem_cy = page_h - pad - (bar_h / 2)
    c.setFillColor(colors.HexColor("#555555"))
    c.circle(emblem_cx, emblem_cy, emblem_r, stroke=0, fill=1)
    c.setFont("Helvetica-Bold", 9.0)
    c.setFillColor(colors.white)
    c.drawCentredString(emblem_cx, emblem_cy - 1.1 * mm, "J")

    c.setFont("Helvetica-Bold", 11.5)
    c.setFillColor(colors.white)
    c.drawString(emblem_cx + emblem_r + 2.5 * mm, page_h - pad - 6.3 * mm, "Jodie's Artisan Bakery")

    c.setFont("Helvetica", 7.6)
    c.drawRightString(
        page_w - pad - 3.0 * mm,
        page_h - pad - 6.3 * mm,
        f"PACKING & ORDER SHEET ({len(rows)} ITEMS)  |  DUDLEY",
    )

    intro_y = page_h - pad - bar_h - 4.0 * mm
    c.setFont("Helvetica-Oblique", 7.4)
    c.setFillColor(colors.HexColor("#222222"))
    c.drawString(
        pad,
        intro_y,
        "Small-batch whole-food bakes crafted Mon-Wed for Tue-Thu pickup. Store cool & airtight; freeze-friendly.",
    )

    divider_y = intro_y - 2.4 * mm
    c.setStrokeColor(colors.HexColor("#888888"))
    c.setLineWidth(0.7)
    c.line(pad, divider_y, page_w - pad, divider_y)

    # Footer / QR reserve
    qr_size = 19.0 * mm
    footer_reserved_h = qr_size + 3.5 * mm
    list_top_y = divider_y - 4.6 * mm
    avail_h = list_top_y - (pad + footer_reserved_h)

    col_gap = 6.5 * mm
    usable_w = page_w - 2 * pad
    col_w = (usable_w - col_gap) / 2.0
    col_xs = [pad, pad + col_w + col_gap]

    mid_idx = (len(rows) + 1) // 2
    columns = [rows[:mid_idx], rows[mid_idx:]]

    # Step down Breakdown: font/leading first so ALL products fit on one A4 sheet
    profiles = [
        (6.2, 2.25 * mm, 2.2 * mm),
        (5.7, 2.05 * mm, 1.9 * mm),
        (5.2, 1.85 * mm, 1.6 * mm),
        (4.8, 1.70 * mm, 1.3 * mm),
    ]
    chosen_sub_size, chosen_sub_lead, chosen_item_gap = profiles[-1]
    for sub_size, sub_lead, item_gap in profiles:
        max_col_h = max(
            _measure_column_height(col_rows, col_w, sub_size, sub_lead, item_gap, c)
            for col_rows in columns
        )
        if max_col_h <= avail_h:
            chosen_sub_size, chosen_sub_lead, chosen_item_gap = sub_size, sub_lead, item_gap
            break

    title_size = 8.4
    ing_size = 6.9
    macro_size = 6.6
    allergen_size = 6.6
    qty_label = "Qty: ___"
    c.setFont("Helvetica", 7.4)
    qty_w = c.stringWidth(qty_label, "Helvetica", 7.4) + 2.5 * mm

    for col_idx, col_rows in enumerate(columns):
        col_x = col_xs[col_idx]
        curr_y = list_top_y

        for row in col_rows:
            name = _pdf_safe_text(_MULTI_SPACE_RE.sub(" ", (row.get("Name") or "").strip()))
            raw_unit_note = _pdf_safe_text((row.get("Unit_Note") or "").strip())
            price_str = _pdf_safe_text(format_price_unit(row.get("Price", ""), raw_unit_note))
            ingredients = _pdf_safe_text(
                clean_recipe_ingredients(row.get("Ingredients") or "")
                or (row.get("Tags") or "").strip()
            )
            sub_ingredients = _pdf_safe_text(
                _MULTI_SPACE_RE.sub(" ", (row.get("Sub_Ingredients") or "").strip())
            )
            macros_body = _pdf_safe_text(format_macros(row.get("Macros", ""), include_partial_note=False))
            basis_label = _pdf_safe_text(
                format_macro_basis(raw_unit_note, name, row.get("Unit_Weight_g", ""))
            )
            macros = f"{basis_label}: {macros_body}" if macros_body else ""
            allergens = _pdf_safe_text(_format_allergens_line(row))

            photo_stem = Path((row.get("Photo") or "").strip()).stem
            thumb_path = THUMB_DIR / f"{photo_stem}.jpg"
            box_size = 3.2 * mm
            text_x_offset = box_size + 1.8 * mm + (6.8 * mm if (photo_stem and thumb_path.exists()) else 0.0)
            draw_x = col_x + text_x_offset

            title_max_w = max(20 * mm, col_w - text_x_offset - qty_w)
            max_text_w = max(20 * mm, col_w - text_x_offset - 1.0 * mm)

            title_text = f"{name} ({price_str})" if price_str else name
            title_lines = simpleSplit(title_text, "Helvetica-Bold", title_size, title_max_w) or [title_text]
            ing_lines = simpleSplit(f"Ingredients: {ingredients}", "Helvetica", ing_size, max_text_w) if ingredients else []
            sub_lines = simpleSplit(f"Breakdown: {sub_ingredients}", "Helvetica", chosen_sub_size, max_text_w) if sub_ingredients else []
            macro_lines = simpleSplit(macros, "Helvetica-Oblique", macro_size, max_text_w) if macros else []
            allergen_lines = simpleSplit(allergens, "Helvetica-Bold", allergen_size, max_text_w) if allergens else []

            # Checkbox
            c.setStrokeColor(colors.black)
            c.setLineWidth(0.9)
            c.rect(col_x, curr_y - 0.5 * mm, box_size, box_size, stroke=1, fill=0)

            if photo_stem and thumb_path.exists():
                gs_thumb = THUMB_DIR / f"{photo_stem}_gs.jpg"
                if not gs_thumb.exists() or gs_thumb.stat().st_mtime < thumb_path.stat().st_mtime:
                    with Image.open(thumb_path) as im:
                        im.convert("L").save(gs_thumb, "JPEG", quality=85)
                c.drawImage(
                    str(gs_thumb),
                    col_x + box_size + 1.4 * mm,
                    curr_y - 2.3 * mm,
                    width=5.2 * mm,
                    height=5.2 * mm,
                )

            # Title + Qty
            c.setFont("Helvetica-Bold", title_size)
            c.setFillColor(colors.black)
            c.drawString(draw_x, curr_y, title_lines[0])

            c.setFont("Helvetica", 7.4)
            c.drawRightString(col_x + col_w, curr_y, qty_label)

            line_y = curr_y - 2.9 * mm
            for extra_title in title_lines[1:]:
                c.setFont("Helvetica-Bold", title_size - 0.4)
                c.drawString(draw_x, line_y, extra_title)
                line_y -= 2.8 * mm

            # Top-level ingredients
            c.setFont("Helvetica", ing_size)
            c.setFillColor(colors.HexColor("#222222"))
            for line in ing_lines:
                c.drawString(draw_x, line_y, line)
                line_y -= 2.55 * mm

            # Compact deduplicated sub-ingredient breakdown
            c.setFont("Helvetica", chosen_sub_size)
            c.setFillColor(colors.HexColor("#555555"))
            for line in sub_lines:
                c.drawString(draw_x, line_y, line)
                line_y -= chosen_sub_lead

            # Macros (incl. Fibre & Salt)
            c.setFont("Helvetica-Oblique", macro_size)
            c.setFillColor(colors.HexColor("#2C2A29"))
            for mline in macro_lines:
                c.drawString(draw_x, line_y, mline)
                line_y -= 2.45 * mm

            # Allergens
            c.setFont("Helvetica-Bold", allergen_size)
            c.setFillColor(colors.HexColor("#111111"))
            for aline in allergen_lines:
                c.drawString(draw_x, line_y, aline)
                line_y -= 2.45 * mm

            curr_y = line_y - chosen_item_gap

    # Footer QR & notes
    qr_x = page_w - pad - qr_size
    qr_y = pad
    c.drawImage(str(qr_file), qr_x, qr_y, width=qr_size, height=qr_size)

    text_right_edge = qr_x - 4.0 * mm
    c.setFont("Helvetica-Bold", 8.0)
    c.setFillColor(colors.black)
    c.drawRightString(text_right_edge, qr_y + 12.0 * mm, "Scan for weekly menu & WhatsApp orders:")
    c.setFont("Helvetica", 7.4)
    c.setFillColor(colors.HexColor("#333333"))
    c.drawRightString(text_right_edge, qr_y + 7.2 * mm, _pdf_safe_text(cfg["display_url"]))
    c.setFont("Helvetica-Oblique", 7.1)
    c.drawRightString(text_right_edge, qr_y + 2.4 * mm, "Shared home kitchen. Thank you for supporting local baking!")


def generate_order_slips_pdf(rows: list[dict], cfg: dict) -> None:
    """Generate a single A4 packing & order sheet containing ALL available products."""
    page_w, page_h = A4
    c = canvas.Canvas(str(PDF_PATH), pagesize=A4)
    draw_packing_sheet(c, page_w, page_h, rows, cfg)
    c.save()


def push_if_changed() -> None:
    """Stage all non-ignored changes and commit/push automatically if anything changed."""
    subprocess.run(["git", "add", "-A"], cwd=BASE_DIR, check=True)
    staged = subprocess.run(["git", "diff", "--cached", "--quiet"], cwd=BASE_DIR)
    if staged.returncode == 0:
        print("No repository changes detected. PDF slips refreshed.")
        return

    subprocess.run(
        ["git", "commit", "-m", "Auto-sync bakery menu, slips, and repo updates"],
        cwd=BASE_DIR,
        check=True,
    )
    subprocess.run(["git", "push", "origin", "main"], cwd=BASE_DIR, check=True)
    print("Changes committed and pushed to GitHub automatically.")


def _sha256_file(path: Path) -> str:
    if not path.exists() or not path.is_file():
        return ""
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _photos_fingerprint() -> str:
    if not RAW_DIR.exists():
        return ""
    valid_exts = {".jpg", ".jpeg", ".png", ".webp", ".heic"}
    entries = []
    for f in sorted(RAW_DIR.rglob("*")):
        if f.is_file() and f.suffix.lower() in valid_exts:
            stat = f.stat()
            entries.append(f"{f.relative_to(RAW_DIR)}:{stat.st_size}:{int(stat.st_mtime)}")
    return hashlib.sha256("\n".join(entries).encode("utf-8")).hexdigest()


def _load_sync_state() -> dict:
    if not SYNC_STATE_PATH.exists():
        return {}
    try:
        return json.loads(SYNC_STATE_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _save_sync_state(state: dict) -> None:
    SYNC_STATE_PATH.write_text(json.dumps(state, indent=2, sort_keys=True) + "\n", encoding="utf-8")


def _load_allergens_map() -> dict[str, dict[str, str]]:
    if not ALLERGENS_CSV_PATH.exists():
        return {}
    mapping: dict[str, dict[str, str]] = {}
    with ALLERGENS_CSV_PATH.open("r", encoding="utf-8", newline="") as f:
        for row in csv.DictReader(f):
            name = (row.get("Name") or "").strip().lower()
            if name:
                mapping[name] = {
                    "codes": (row.get("Allergen_Codes") or "").strip(),
                    "labels": (row.get("Allergen_Labels") or "").strip(),
                    "unit_weight_g": (row.get("Unit_Weight_g") or "").strip(),
                }
    return mapping


def _load_menu_source(cfg: dict, offline_preview: bool = False) -> tuple[str, Path]:
    """Consume enriched menu CSV from build_nutrition.py first, with safe fallbacks."""
    if ENRICHED_CSV_PATH.exists() and ENRICHED_CSV_PATH.stat().st_size > 0:
        return ENRICHED_CSV_PATH.read_text(encoding="utf-8"), ENRICHED_CSV_PATH

    for local_cache in (CACHE_CSV_PATH, LEGACY_CACHE_CSV_PATH):
        if local_cache.exists() and local_cache.stat().st_size > 0:
            print(f"  [SHEET] Enriched CSV missing; falling back to {local_cache.relative_to(BASE_DIR)}.")
            return local_cache.read_text(encoding="utf-8"), local_cache

    if offline_preview:
        raise FileNotFoundError(f"Offline preview: no {ENRICHED_CSV_PATH} or cached CSV available.")

    req = urllib.request.Request(cfg["sheet_csv_url"], headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=15) as resp:
        if resp.status != 200:
            raise RuntimeError(f"HTTP {resp.status} fetching sheet")
        raw_csv = resp.read().decode("utf-8")
        CACHE_CSV_PATH.parent.mkdir(parents=True, exist_ok=True)
        CACHE_CSV_PATH.write_text(raw_csv, encoding="utf-8")
        return raw_csv, CACHE_CSV_PATH


def run_quality_checks(
    output_html: str,
    available_rows: list[dict],
    active_banner: dict | None,
    ordering_paused: bool,
) -> None:
    """Quality control guards before writing/pushing index.html."""
    if not output_html or len(output_html) < 2000:
        raise RuntimeError("QC failed: rendered index.html is unexpectedly empty or truncated.")
    if PLACEHOLDER in output_html or BANNER_PLACEHOLDER in output_html:
        raise RuntimeError("QC failed: unreplaced HTML placeholder remained in index.html.")
    leftover_tokens = sorted(set(re.findall(r"\{\{[A-Z0-9_]+\}\}", output_html)))
    if leftover_tokens:
        raise RuntimeError(f"QC failed: unreplaced config tokens in index.html: {leftover_tokens}")
    if not available_rows:
        raise RuntimeError("QC failed: zero available menu items after filtering BANNER/AWAY rows.")
    if active_banner is not None and 'id="announcement-banner"' not in output_html:
        raise RuntimeError("QC failed: active banner row did not render #announcement-banner.")
    if ordering_paused and "Ordering Paused" not in output_html:
        raise RuntimeError("QC failed: AWAY ordering pause did not disable card buttons.")


def main() -> None:
    force_sync = "--force" in sys.argv
    offline_preview = "--preview" in sys.argv

    cfg = load_config()
    ensure_gitignore()
    ensure_template_updates()
    ensure_cname_file(cfg)
    ensure_qr_code(cfg["site_url"])

    print("[STEP 1/4] Checking Google Drive photos...")
    if offline_preview:
        print("  [DRIVE] Preview mode: skipping remote Drive download, using local images/raw.")
    else:
        sync_drive_photos(
            cfg["drive_photos_folder_url"],
            timeout_seconds=cfg["drive_timeout_seconds"],
            retries=cfg["drive_retries"],
            enabled=cfg["drive_sync_enabled"],
        )

    print("[STEP 2/4] Loading enriched menu data...")
    raw_csv, menu_source = _load_menu_source(cfg, offline_preview=offline_preview)
    reader = csv.DictReader(io.StringIO(raw_csv))
    rows = [row for row in reader if (row.get("Name") or "").strip()]
    if not rows:
        raise ValueError("No menu rows found in CSV; aborting to protect index.html")
    allergens_map = _load_allergens_map()
    for row in rows:
        key = (row.get("Name") or "").strip().lower()
        if key in allergens_map:
            if not (row.get("Allergen_Codes") or "").strip():
                row["Allergen_Codes"] = allergens_map[key]["codes"]
            if not (row.get("Allergen_Labels") or "").strip():
                row["Allergen_Labels"] = allergens_map[key]["labels"]
            if allergens_map[key].get("unit_weight_g") and not (row.get("Unit_Weight_g") or "").strip():
                row["Unit_Weight_g"] = allergens_map[key]["unit_weight_g"]
    print(f"  [SHEET] Loaded {len(rows)} row(s) from {menu_source.relative_to(BASE_DIR)}.")

    current_fp = {
        "template_sha256": _sha256_file(TEMPLATE_PATH),
        "config_sha256": _sha256_file(CONFIG_PATH),
        "script_sha256": _sha256_file(Path(__file__)),
        "menu_source": str(menu_source.relative_to(BASE_DIR)),
        "menu_csv_sha256": hashlib.sha256(raw_csv.encode("utf-8")).hexdigest(),
        "allergens_sha256": _sha256_file(ALLERGENS_CSV_PATH),
        "photos_fp": _photos_fingerprint(),
        "index_exists": INDEX_PATH.exists(),
        "pdf_exists": PDF_PATH.exists(),
    }

    prev_fp = _load_sync_state()

    print("[STEP 3/4] Detecting changes...")
    changes: list[str] = []
    if not prev_fp:
        changes.append("initial-state")
    else:
        if prev_fp.get("template_sha256") != current_fp["template_sha256"]:
            changes.append("template.html changed")
        else:
            print("  [TEMPLATE] No change in template.html (ignoring).")

        if (
            prev_fp.get("menu_csv_sha256") != current_fp["menu_csv_sha256"]
            or prev_fp.get("menu_source") != current_fp["menu_source"]
        ):
            changes.append("enriched menu CSV changed")
        else:
            print("  [SHEET] No change in enriched menu CSV.")

        if prev_fp.get("allergens_sha256") != current_fp["allergens_sha256"]:
            changes.append("allergens summary changed")

        if prev_fp.get("photos_fp") != current_fp["photos_fp"]:
            changes.append("raw photos changed")
        else:
            print("  [PHOTOS] No change in images/raw manifest.")

        if prev_fp.get("config_sha256") != current_fp["config_sha256"]:
            changes.append("config.ini changed")
        if prev_fp.get("script_sha256") != current_fp["script_sha256"]:
            changes.append("sync_menu.py changed")
        if not current_fp["index_exists"] or not current_fp["pdf_exists"]:
            changes.append("missing output artifact")

    unchanged = (not force_sync and not offline_preview and prev_fp and not changes)
    if unchanged:
        print("[RESULT] Nothing changed — sleeping/skipping build & push.")
        return

    if force_sync:
        print("  [OVERRIDE] --force set; rebuilding regardless of manifest.")
    elif changes:
        print("  [CHANGES] " + ", ".join(changes))

    print("[STEP 4/4] Normalising photos, rendering site & PDF slips...")
    normalize_images()

    active_banner, ordering_paused, pause_message = resolve_banner_and_ordering_state(rows, cfg)
    available_rows = [
        r for r in rows
        if not is_banner_row(r)
        and not is_away_row(r)
        and str(r.get("Available", "")).strip().upper() == "TRUE"
    ]

    asset_ver = datetime.now(timezone.utc).strftime("%Y%m%d%H%M")

    banner_html = render_banner_html(active_banner, asset_ver)
    cards_html = "\n\n".join(
        render_card(r, asset_ver, ordering_paused=ordering_paused) for r in available_rows
    )
    template = TEMPLATE_PATH.read_text(encoding="utf-8")

    if PLACEHOLDER not in template:
        raise ValueError(f"Placeholder {PLACEHOLDER} not found in template.html")

    safe_pause_msg = pause_message.replace("\\", "\\\\").replace('"', '\\"')
    output_html = (
        template.replace(PLACEHOLDER, cards_html, 1)
        .replace(BANNER_PLACEHOLDER, banner_html, 1)
        .replace("{{WHATSAPP_NUMBER}}", cfg["whatsapp_number"])
        .replace("{{DISPLAY_PHONE}}", cfg["display_phone"])
        .replace("{{DISPLAY_URL}}", cfg["display_url"])
        .replace("{{SITE_URL}}", cfg["site_url"])
        .replace("{{CONTACT_EMAIL}}", cfg["contact_email"])
        .replace("{{ASSET_VER}}", asset_ver)
        .replace("{{ORDERING_PAUSED}}", "true" if ordering_paused else "false")
        .replace("{{ORDERING_PAUSE_MESSAGE}}", safe_pause_msg)
    )

    run_quality_checks(output_html, available_rows, active_banner, ordering_paused)
    INDEX_PATH.write_text(output_html, encoding="utf-8")
    generate_order_slips_pdf(available_rows, cfg)

    if offline_preview:
        print("[RESULT] Preview mode: index.html and order_slips_a4.pdf updated locally.")
    else:
        push_if_changed()
        current_fp["index_exists"] = INDEX_PATH.exists()
        current_fp["pdf_exists"] = PDF_PATH.exists()
        _save_sync_state(current_fp)


if __name__ == "__main__":
    main()
