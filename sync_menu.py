import configparser
import csv
import hashlib
import html
import json
import io
import re
import subprocess
import sys
import time
import urllib.request
from concurrent.futures import ThreadPoolExecutor, TimeoutError as FuturesTimeoutError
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
CONFIG_PATH = BASE_DIR / "config.ini"
TEMPLATE_PATH = BASE_DIR / "template.html"
INDEX_PATH = BASE_DIR / "index.html"
PDF_PATH = BASE_DIR / "order_slips_a4.pdf"
QR_PATH = BASE_DIR / "jodies-bakery-qrcode.png"
QR_META_PATH = BASE_DIR / ".qr_url"
GITIGNORE_PATH = BASE_DIR / ".gitignore"
CACHE_CSV_PATH = BASE_DIR / "menu_cache.csv"
SYNC_STATE_PATH = BASE_DIR / ".sync_state.json"

RAW_DIR = BASE_DIR / "images" / "raw"
WEB_DIR = BASE_DIR / "images" / "web"
THUMB_DIR = BASE_DIR / "images" / "thumbs"
PLACEHOLDER = "<!-- MENU_CARDS -->"
BANNER_PLACEHOLDER = "<!-- ANNOUNCEMENT_BANNER -->"

GITIGNORE_ENTRIES = [
    "venv/",
    "images/raw/",
    "images/thumbs/",
    "order_slips_a4.pdf",
    "sync.log",
    "__pycache__/",
    ".qr_url",
]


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
        "drive_timeout_seconds": cfg.getint("sources", "drive_timeout_seconds", fallback=60),
        "drive_retries": cfg.getint("sources", "drive_retries", fallback=3),
        "ordering_enabled": cfg.getboolean("schedule", "ordering_enabled", fallback=True),
        "pause_start": cfg.get("schedule", "pause_start", fallback="").strip(),
        "pause_end": cfg.get("schedule", "pause_end", fallback="").strip(),
        "pause_message": cfg.get("schedule", "pause_message", fallback="We are currently away and not taking orders right now. Feel free to browse the menu!").strip(),
    }


def format_macros(raw_macros: str) -> str:
    """Ensure Protein, Carbohydrates, and Fat are spelled out in full without abbreviations."""
    text = re.sub(r"\s+", " ", (raw_macros or "").strip())
    if not text:
        return ""
    text = re.sub(r"\b(\d+(?:\.\d+)?\s*g)\s+P\b", r"\1 Protein", text)
    text = re.sub(r"\b(\d+(?:\.\d+)?\s*g)\s+C\b", r"\1 Carbohydrates", text)
    text = re.sub(r"\b(\d+(?:\.\d+)?\s*g)\s+F\b", r"\1 Fat", text)
    text = re.sub(r"\bCarbs\b", "Carbohydrates", text, flags=re.IGNORECASE)
    return text


def format_price_unit(price: str, unit_note: str) -> str:
    p = re.sub(r"\s+", " ", (price or "").strip())
    u = re.sub(r"\s+", " ", (unit_note or "").strip())
    if not u:
        return p
    if u.startswith("/"):
        return f"{p} {u}"
    return f"{p} • {u}"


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


DRIVE_COOLDOWN_PATH = BASE_DIR / ".drive_cooldown.json"


def _read_drive_cooldown_until() -> float:
    if not DRIVE_COOLDOWN_PATH.exists():
        return 0.0
    try:
        data = json.loads(DRIVE_COOLDOWN_PATH.read_text(encoding="utf-8"))
        return float(data.get("cooldown_until", 0.0))
    except Exception:
        return 0.0


def _set_drive_cooldown(seconds: int, reason: str) -> None:
    payload = {
        "cooldown_until": time.time() + seconds,
        "reason": reason[:200],
        "updated_utc": datetime.now(timezone.utc).isoformat(),
    }
    DRIVE_COOLDOWN_PATH.write_text(json.dumps(payload, indent=2) + "\n", encoding="utf-8")


def _clear_drive_cooldown() -> None:
    if DRIVE_COOLDOWN_PATH.exists():
        try:
            DRIVE_COOLDOWN_PATH.unlink()
        except Exception:
            pass


def sync_drive_photos(
    folder_url: str,
    timeout_seconds: int = 60,
    retries: int = 3,
    enabled: bool = True,
) -> None:
    """Always attempt Google Drive folder sync with progressive timeouts and backoff."""
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    if not enabled or not folder_url or "PASTE_" in folder_url:
        return

    try:
        import gdown
    except Exception as exc:
        print(f"Warning: gdown unavailable ({exc}); using local images/raw.")
        return

    backoff_delays = [3, 8, 15, 25]
    max_timeout = max(timeout_seconds * 2, timeout_seconds + 60)

    for attempt in range(1, retries + 2):
        # First attempt gets the base timeout; later attempts step up to handle slow Drive responses
        attempt_timeout = min(int(timeout_seconds * (1 + 0.5 * (attempt - 1))), max_timeout)
        try:
            with ThreadPoolExecutor(max_workers=1) as pool:
                fut = pool.submit(
                    gdown.download_folder,
                    url=folder_url,
                    output=str(RAW_DIR),
                    quiet=True,
                    use_cookies=False,
                )
                fut.result(timeout=attempt_timeout)
            return
        except FuturesTimeoutError:
            print(f"Warning: Drive photo sync attempt {attempt} timed out after {attempt_timeout}s.")
        except TypeError as exc:
            print(f"  [DRIVE] Signature mismatch ({exc}); aborting Drive retries.")
            break
        except Exception as exc:
            msg = str(exc)
            print(f"  [DRIVE] Attempt {attempt} failed.")
            if "Failed to download the following files:" in msg:
                lines = [ln.strip() for ln in msg.splitlines() if ln.strip().startswith("- ")]
                print(f"  [DRIVE] {len(lines)} file(s) could not be fetched from Drive; keeping local images/raw copies.")
            else:
                print(f"  [DRIVE] Detail: {msg}")

        if attempt <= retries:
            delay = backoff_delays[min(attempt - 1, len(backoff_delays) - 1)]
            print(f"Retrying Drive photo sync in {delay}s...")
            time.sleep(delay)

    print("Warning: Drive photo sync exhausted retries; continuing with existing images/raw.")


def normalize_images() -> dict:
    for folder in (RAW_DIR, WEB_DIR, THUMB_DIR):
        folder.mkdir(parents=True, exist_ok=True)

    valid_exts = {".jpg", ".jpeg", ".png", ".webp", ".heic"}
    raw_files = sorted(
        f for f in RAW_DIR.rglob("*")
        if f.is_file() and f.suffix.lower() in valid_exts
    )

    processed = []
    skipped = []
    failed = []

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


def fetch_menu_rows(url: str, offline_preview: bool = False) -> list[dict]:
    raw_csv = ""
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            if resp.status != 200:
                raise RuntimeError(f"HTTP {resp.status} fetching sheet")
            raw_csv = resp.read().decode("utf-8")
            CACHE_CSV_PATH.write_text(raw_csv, encoding="utf-8")
    except Exception as exc:
        if offline_preview and CACHE_CSV_PATH.exists():
            print(f"Offline preview: using cached {CACHE_CSV_PATH.name} ({exc})")
            raw_csv = CACHE_CSV_PATH.read_text(encoding="utf-8")
        else:
            raise

    reader = csv.DictReader(io.StringIO(raw_csv))
    rows = [row for row in reader if row.get("Name", "").strip()]
    if not rows:
        raise ValueError("No menu rows found in CSV; aborting to protect index.html")
    return rows




def _parse_iso_date(date_str: str):
    """Parse YYYY-MM-DD safely; return None if blank or invalid."""
    from datetime import date
    s = (date_str or "").strip()
    if not s:
        return None
    try:
        return date.fromisoformat(s)
    except ValueError:
        return None


def _is_within_window(today, start_str: str, end_str: str) -> bool:
    start_d = _parse_iso_date(start_str)
    end_d = _parse_iso_date(end_str)
    if start_d and today < start_d:
        return False
    if end_d and today > end_d:
        return False
    return True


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
        if row.get("Available", "").strip().upper() != "TRUE":
            continue
        if is_away_row(row) and active_away is None:
            active_away = row
        elif is_banner_row(row) and active_banner is None:
            active_banner = row

    ordering_paused = active_away is not None
    pause_message = (
        (active_away.get("Description") or "").strip()
        if active_away
        else "We are currently away in the campervan and not taking orders right now. Feel free to browse the menu!"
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
        raw_title = "We're Away in the Campervan" if is_away else "Bakery Update"

    title = html.escape(raw_title)
    body = html.escape((banner_row.get("Description") or "").strip())
    badge = html.escape((banner_row.get("Badge") or ("Away" if is_away else "")).strip())
    photo_stem = Path((banner_row.get("Photo") or "").strip()).stem

    if is_away:
        wrap_cls = "bg-amber-50 border-b border-amber-200 text-amber-950"
        icon_cls = "fa-van-shuttle text-amber-700"
        pill_cls = "bg-amber-200/80 text-amber-950"
    else:
        wrap_cls = "bg-warmWheat/50 border-b border-warmWheat text-earthCharcoal"
        icon_cls = "fa-bullhorn text-terracotta"
        pill_cls = "bg-terracotta text-white"

    photo_html = ""
    if photo_stem and (WEB_DIR / f"{photo_stem}.jpg").exists():
        ver_q = f"?v={html.escape(asset_ver)}" if asset_ver else ""
        photo_html = (
            f'<img src="images/web/{photo_stem}.jpg{ver_q}" alt="{title}" '
            'class="w-24 h-16 sm:w-32 sm:h-20 rounded-xl object-contain bg-white/90 p-1 border border-amber-200 shadow-sm shrink-0">'
        )

    badge_html = f'<span class="inline-block text-[10px] font-bold uppercase tracking-wider px-2.5 py-0.5 rounded-full {pill_cls} shrink-0">{badge}</span>' if badge else ""
    body_html = f'<p class="text-xs sm:text-sm opacity-90 leading-snug">{body}</p>' if body else ""

    return f"""    <!-- Dynamic Spreadsheet Banner -->
    <div id="announcement-banner" class="{wrap_cls} px-4 py-3">
        <div class="max-w-6xl mx-auto flex flex-col sm:flex-row items-center justify-center gap-4 text-center sm:text-left">
            {photo_html or f'<i class="fa-solid {icon_cls} text-base shrink-0"></i>'}
            <div class="flex flex-col sm:flex-row sm:items-center gap-1 sm:gap-2.5">
                <div class="flex items-center justify-center sm:justify-start gap-2">
                    {badge_html}
                    <strong class="text-xs sm:text-sm font-semibold">{title}</strong>
                </div>
                {body_html}
            </div>
        </div>
    </div>"""


def render_card(row: dict, asset_ver: str = "", ordering_paused: bool = False) -> str:
    name = html.escape(row.get("Name", "").strip())
    price = html.escape(row.get("Price", "").strip())
    unit_note = html.escape(row.get("Unit_Note", "").strip())
    badge = html.escape(row.get("Badge", "").strip())
    description = html.escape(row.get("Description", "").strip())
    macros = html.escape(format_macros(row.get("Macros", "")))
    icon = html.escape(row.get("Icon", "fa-bread-slice").strip() or "fa-bread-slice")
    photo_stem = Path(row.get("Photo", "").strip()).stem
    tags = [html.escape(t.strip()) for t in row.get("Tags", "").split(",") if t.strip()]

    price_display = html.escape(format_price_unit(price, unit_note))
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
        f'<p class="text-xs text-sageGreen font-medium mb-4"><i class="fa-solid fa-fire-flame-curved mr-1"></i>{macros}</p>'
        if macros
        else ""
    )

    tags_html = "\n                            ".join(
        f'<span class="bg-stoneBg text-earthCharcoal/80 text-xs px-2.5 py-1 rounded-md border border-warmWheat">{tag}</span>'
        for tag in tags
    )

    js_name = name.replace("'", "\\'")
    js_price = price.replace("'", "\\'")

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
                        <div class="flex justify-between items-start mb-2">
                            <h3 class="font-serif text-xl font-bold text-earthCharcoal">{name}</h3>
                            <span class="font-bold text-terracotta text-base">{price_display}</span>
                        </div>
                        <p class="text-earthCharcoal/75 text-sm leading-relaxed mb-3">
                            {description}
                        </p>
                        {macros_html}
                    </div>
                    <div>
                        <div class="flex flex-wrap gap-1.5 mb-6">
                            {tags_html}
                        </div>
                        {button_html}
                    </div>
                </div>"""


def draw_slip(
    c: canvas.Canvas,
    x: float,
    y: float,
    w: float,
    h: float,
    rows: list[dict],
    cfg: dict,
) -> None:
    """Draw a clean, consistent 3-up A4 (210x99mm) With Compliments + 2-column Order slip."""
    pad = 4.5 * mm
    qr_file = ensure_qr_code(cfg["site_url"])

    bar_h = 8.0 * mm
    c.setFillColor(colors.HexColor("#222222"))
    c.rect(x + pad, y + h - pad - bar_h, w - 2 * pad, bar_h, stroke=0, fill=1)

    emblem_r = 2.8 * mm
    emblem_cx = x + pad + 4.4 * mm
    emblem_cy = y + h - pad - (bar_h / 2)
    c.setFillColor(colors.HexColor("#555555"))
    c.circle(emblem_cx, emblem_cy, emblem_r, stroke=0, fill=1)
    c.setFont("Helvetica-Bold", 8.2)
    c.setFillColor(colors.white)
    c.drawCentredString(emblem_cx, emblem_cy - 1.0 * mm, "J")

    c.setFont("Helvetica-Bold", 10.5)
    c.setFillColor(colors.white)
    c.drawString(emblem_cx + emblem_r + 2 * mm, y + h - pad - 5.3 * mm, "Jodie's Artisan Bakery")

    c.setFont("Helvetica", 7.2)
    c.drawRightString(x + w - pad - 2.5 * mm, y + h - pad - 5.3 * mm, "WITH COMPLIMENTS • DUDLEY")

    intro_y = y + h - pad - bar_h - 3.4 * mm
    c.setFont("Helvetica-Oblique", 7.2)
    c.setFillColor(colors.HexColor("#222222"))
    c.drawString(
        x + pad,
        intro_y,
        "Small-batch, whole-food bakes crafted Mon–Wed for Tue–Thu local collection. Wild sourdough, real ingredients, zero industrial additives.",
    )

    divider_y = intro_y - 2.2 * mm
    c.setStrokeColor(colors.HexColor("#888888"))
    c.setLineWidth(0.6)
    c.line(x + pad, divider_y, x + w - pad, divider_y)

    qr_size = 21 * mm
    col_gap = 6 * mm
    usable_w = w - 2 * pad
    col_w = (usable_w - col_gap) / 2
    col_xs = [x + pad, x + pad + col_w + col_gap]

    list_top_y = divider_y - 4.5 * mm
    bottom_limit = y + pad + 1.5 * mm
    mid_idx = (len(rows) + 1) // 2
    columns = [rows[:mid_idx], rows[mid_idx:]]

    for col_idx, col_rows in enumerate(columns):
        col_x = col_xs[col_idx]
        curr_y = list_top_y
        col_bottom = (y + pad + qr_size + 1.5 * mm) if col_idx == 1 else bottom_limit

        for row in col_rows:
            if curr_y < col_bottom + 4 * mm:
                break

            name = re.sub(r"\s+", " ", row.get("Name", "").strip())
            price_str = format_price_unit(row.get("Price", ""), row.get("Unit_Note", ""))
            ingredients = re.sub(
                r"\s+",
                " ",
                (row.get("Ingredients", "").strip() or row.get("Tags", "").strip()),
            )
            macros = format_macros(row.get("Macros", ""))
            photo_stem = Path(row.get("Photo", "").strip()).stem
            thumb_path = THUMB_DIR / f"{photo_stem}.jpg"

            box_size = 3.0 * mm
            c.setStrokeColor(colors.black)
            c.setLineWidth(0.8)
            c.rect(col_x, curr_y - (box_size * 0.15), box_size, box_size, stroke=1, fill=0)

            text_x = col_x + box_size + 1.6 * mm
            if photo_stem and thumb_path.exists():
                gs_thumb = THUMB_DIR / f"{photo_stem}_gs.jpg"
                if not gs_thumb.exists() or gs_thumb.stat().st_mtime < thumb_path.stat().st_mtime:
                    with Image.open(thumb_path) as im:
                        im.convert("L").save(gs_thumb, "JPEG", quality=85)
                c.drawImage(str(gs_thumb), text_x, curr_y - 2.3 * mm, width=5.5 * mm, height=5.5 * mm)
                text_x += 6.8 * mm

            qty_label = "Qty: ___"
            c.setFont("Helvetica", 7.4)
            qty_w = c.stringWidth(qty_label, "Helvetica", 7.4) + 2.0 * mm
            title_max_w = (col_x + col_w) - text_x - qty_w

            c.setFont("Helvetica-Bold", 8.4)
            c.setFillColor(colors.black)
            title_text = f"{name} ({price_str})"
            title_lines = simpleSplit(title_text, "Helvetica-Bold", 8.4, title_max_w)
            c.drawString(text_x, curr_y, title_lines[0] if title_lines else title_text)

            c.setFont("Helvetica", 7.4)
            c.drawRightString(col_x + col_w, curr_y, qty_label)

            line_y = curr_y - 2.8 * mm
            if len(title_lines) > 1:
                c.setFont("Helvetica-Bold", 8.0)
                c.drawString(text_x, line_y, title_lines[1])
                line_y -= 2.5 * mm

            max_text_w = (col_x + col_w) - text_x - 1.0 * mm
            c.setFont("Helvetica", 6.5)
            c.setFillColor(colors.HexColor("#444444"))
            ing_lines = simpleSplit(ingredients, "Helvetica", 6.5, max_text_w)
            for line in ing_lines:
                c.drawString(text_x, line_y, line)
                line_y -= 2.4 * mm

            if macros:
                c.setFont("Helvetica-BoldOblique", 6.3)
                c.setFillColor(colors.HexColor("#222222"))
                macro_lines = simpleSplit(macros, "Helvetica-BoldOblique", 6.3, max_text_w)
                for mline in macro_lines:
                    c.drawString(text_x, line_y, mline)
                    line_y -= 2.4 * mm

            curr_y = line_y - 2.0 * mm

    qr_x = x + w - pad - qr_size
    qr_y = y + pad
    c.drawImage(str(qr_file), qr_x, qr_y, width=qr_size, height=qr_size)

    text_right_edge = qr_x - 3 * mm
    c.setFont("Helvetica-Bold", 7.5)
    c.setFillColor(colors.black)
    c.drawRightString(text_right_edge, qr_y + 11.5 * mm, "Scan for weekly menu & WhatsApp orders:")
    c.setFont("Helvetica", 6.8)
    c.setFillColor(colors.HexColor("#333333"))
    c.drawRightString(text_right_edge, qr_y + 6.8 * mm, cfg["display_url"])
    c.setFont("Helvetica-Oblique", 6.8)
    c.drawRightString(text_right_edge, qr_y + 2.2 * mm, "Thank you for supporting local baking!")


def generate_order_slips_pdf(rows: list[dict], cfg: dict) -> None:
    """Generate a single A4 sheet containing 3 horizontal DL slips with dashed cut lines."""
    page_w, page_h = A4
    slip_h = page_h / 3

    c = canvas.Canvas(str(PDF_PATH), pagesize=A4)
    c.setStrokeColor(colors.HexColor("#CCCCCC"))
    c.setDash(3, 3)
    c.line(0, slip_h, page_w, slip_h)
    c.line(0, slip_h * 2, page_w, slip_h * 2)
    c.setDash()

    for idx in range(3):
        draw_slip(c, 0, idx * slip_h, page_w, slip_h, rows, cfg)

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


def _fetch_raw_csv(url: str, offline_preview: bool = False) -> str:
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            if resp.status != 200:
                raise RuntimeError(f"HTTP {resp.status} fetching sheet")
            raw_csv = resp.read().decode("utf-8")
            CACHE_CSV_PATH.write_text(raw_csv, encoding="utf-8")
            return raw_csv
    except Exception as exc:
        if offline_preview and CACHE_CSV_PATH.exists():
            print(f"Offline preview: using cached {CACHE_CSV_PATH.name} ({exc})")
            return CACHE_CSV_PATH.read_text(encoding="utf-8")
        raise



def run_quality_checks(output_html: str, available_rows: list[dict], active_banner: dict | None, ordering_paused: bool) -> None:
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

    print("[STEP 2/4] Fetching spreadsheet updates...")
    raw_csv = _fetch_raw_csv(cfg["sheet_csv_url"], offline_preview=offline_preview)
    reader = csv.DictReader(io.StringIO(raw_csv))
    rows = [row for row in reader if row.get("Name", "").strip()]
    if not rows:
        raise ValueError("No menu rows found in CSV; aborting to protect index.html")
    print(f"  [SHEET] Loaded {len(rows)} row(s) from CSV.")

    current_fp = {
        "template_sha256": _sha256_file(TEMPLATE_PATH),
        "config_sha256": _sha256_file(CONFIG_PATH),
        "script_sha256": _sha256_file(Path(__file__)),
        "sheet_csv_sha256": hashlib.sha256(raw_csv.encode("utf-8")).hexdigest(),
        "photos_fp": _photos_fingerprint(),
        "index_exists": INDEX_PATH.exists(),
        "pdf_exists": PDF_PATH.exists(),
    }

    prev_fp = _load_sync_state()

    print("[STEP 3/4] Detecting changes...")
    changes = []
    if not prev_fp:
        changes.append("initial-state")
    else:
        if prev_fp.get("template_sha256") != current_fp["template_sha256"]:
            changes.append("template.html changed")
        else:
            print("  [TEMPLATE] No change in template.html (ignoring).")

        if prev_fp.get("sheet_csv_sha256") != current_fp["sheet_csv_sha256"]:
            changes.append("spreadsheet CSV changed")
        else:
            print("  [SHEET] No change in spreadsheet CSV.")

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
        and r.get("Available", "").strip().upper() == "TRUE"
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
        print("[RESULT] Preview mode: index.html and order_slips_a4.pdf updated locally (not pushed to GitHub).")
    else:
        push_if_changed()
        current_fp["index_exists"] = INDEX_PATH.exists()
        current_fp["pdf_exists"] = PDF_PATH.exists()
        _save_sync_state(current_fp)


if __name__ == "__main__":
    main()
