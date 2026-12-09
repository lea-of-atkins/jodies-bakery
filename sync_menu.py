import csv
import html
import io
import re
import subprocess
import urllib.request
from pathlib import Path

import qrcode
from PIL import Image, ImageOps
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.utils import simpleSplit
from reportlab.pdfgen import canvas

# Published Google Sheet CSV URL (File -> Share -> Publish to web -> Menu -> CSV)
SHEET_CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vTWSkuOn8vnauMN7bNMJD63rPk2gkAD6rU9yI6vwxoqzrFigH1GZ0AiM9J217Y6Fo6bcMFU56DDAl3H/pub?output=csv"

# Optional: Shared Google Drive "Photos" subfolder URL to auto-download photos into images/raw
DRIVE_PHOTOS_FOLDER_URL = ""

SITE_URL = "https://lea-of-atkins.github.io/jodies-bakery/"

BASE_DIR = Path("/home/leaandjodie/workspace/jodies-bakery")
TEMPLATE_PATH = BASE_DIR / "template.html"
INDEX_PATH = BASE_DIR / "index.html"
PDF_PATH = BASE_DIR / "order_slips_a4.pdf"
QR_PATH = BASE_DIR / "jodies-bakery-qrcode.png"
GITIGNORE_PATH = BASE_DIR / ".gitignore"

RAW_DIR = BASE_DIR / "images" / "raw"
WEB_DIR = BASE_DIR / "images" / "web"
THUMB_DIR = BASE_DIR / "images" / "thumbs"
PLACEHOLDER = "<!-- MENU_CARDS -->"

GITIGNORE_ENTRIES = [
    "venv/",
    "images/raw/",
    "images/thumbs/",
    "order_slips_a4.pdf",
    "sync.log",
    "__pycache__/",
]


def ensure_gitignore() -> None:
    """Keep local build/print/raw artifacts out of Git automatically."""
    existing = GITIGNORE_PATH.read_text(encoding="utf-8") if GITIGNORE_PATH.exists() else ""
    lines = set(existing.splitlines())
    missing = [entry for entry in GITIGNORE_ENTRIES if entry not in lines]
    if missing:
        updated = existing
        if updated and not updated.endswith("\n"):
            updated += "\n"
        updated += "\n".join(missing) + "\n"
        GITIGNORE_PATH.write_text(updated, encoding="utf-8")


def ensure_mobile_header_fix() -> None:
    """Prevent top-of-page clipping on mobile viewports in template.html."""
    if not TEMPLATE_PATH.exists():
        return
    content = TEMPLATE_PATH.read_text(encoding="utf-8")
    updated = content

    # Replace overflow-hidden on body/html/main with overflow-x-clip so sticky/top elements aren't clipped
    updated = re.sub(
        r'(<(?:html|body|main)[^>]*class="[^"]*)\boverflow-hidden\b',
        r"\1 overflow-x-clip",
        updated,
    )

    # Inject a safe responsive top-clearance rule if not already present
    guard_marker = "/* bakery-mobile-top-fix */"
    if guard_marker not in updated:
        fix_style = f"""
    <style>
      {guard_marker}
      html {{
        scroll-padding-top: 5.5rem;
      }}
      body {{
        overflow-x: clip;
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
        if "</head>" in updated:
            updated = updated.replace("</head>", f"{fix_style}\n</head>", 1)

    if updated != content:
        TEMPLATE_PATH.write_text(updated, encoding="utf-8")


def ensure_qr_code() -> Path:
    """Ensure a high-contrast black-and-white QR code exists for the A4 slips."""
    if not QR_PATH.exists():
        qr = qrcode.QRCode(
            version=2,
            error_correction=qrcode.constants.ERROR_CORRECT_H,
            box_size=10,
            border=2,
        )
        qr.add_data(SITE_URL)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white").convert("L")
        img.save(QR_PATH)
    return QR_PATH


def sync_drive_photos() -> None:
    """Download photos from shared Google Drive Photos folder into images/raw if configured."""
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    if not DRIVE_PHOTOS_FOLDER_URL or "PASTE_" in DRIVE_PHOTOS_FOLDER_URL:
        return

    try:
        import gdown

        gdown.download_folder(
            url=DRIVE_PHOTOS_FOLDER_URL,
            output=str(RAW_DIR),
            quiet=True,
            use_cookies=False,
        )
    except Exception as exc:
        print(f"Warning: Drive photo sync skipped/failed ({exc}); using existing local images/raw.")


def normalize_images() -> None:
    """Normalize raw photos into 800x600 web JPEGs and 120x120 slip thumbnails."""
    for folder in (RAW_DIR, WEB_DIR, THUMB_DIR):
        folder.mkdir(parents=True, exist_ok=True)

    valid_exts = {".jpg", ".jpeg", ".png", ".webp", ".heic"}
    for raw_file in RAW_DIR.rglob("*"):
        if not raw_file.is_file() or raw_file.suffix.lower() not in valid_exts:
            continue

        stem = raw_file.stem
        web_out = WEB_DIR / f"{stem}.jpg"
        thumb_out = THUMB_DIR / f"{stem}.jpg"

        if (
            web_out.exists()
            and thumb_out.exists()
            and web_out.stat().st_mtime >= raw_file.stat().st_mtime
        ):
            continue

        try:
            with Image.open(raw_file) as img:
                img = ImageOps.exif_transpose(img).convert("RGB")
                web_img = ImageOps.fit(img, (800, 600), method=Image.Resampling.LANCZOS)
                web_img.save(web_out, "JPEG", quality=88, optimize=True)

                thumb_img = ImageOps.fit(img, (120, 120), method=Image.Resampling.LANCZOS)
                thumb_img.save(thumb_out, "JPEG", quality=85, optimize=True)
        except Exception as exc:
            print(f"Warning: Could not process image {raw_file.name}: {exc}")


def fetch_menu_rows(url: str) -> list[dict]:
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=15) as resp:
        if resp.status != 200:
            raise RuntimeError(f"HTTP {resp.status} fetching sheet")
        raw_csv = resp.read().decode("utf-8")

    reader = csv.DictReader(io.StringIO(raw_csv))
    rows = [row for row in reader if row.get("Name", "").strip()]
    if not rows:
        raise ValueError("No menu rows found in CSV; aborting to protect index.html")
    return rows


def render_card(row: dict) -> str:
    name = html.escape(row.get("Name", "").strip())
    price = html.escape(row.get("Price", "").strip())
    unit_note = html.escape(row.get("Unit_Note", "").strip())
    badge = html.escape(row.get("Badge", "").strip())
    description = html.escape(row.get("Description", "").strip())
    macros = html.escape(row.get("Macros", "").strip())
    icon = html.escape(row.get("Icon", "fa-bread-slice").strip() or "fa-bread-slice")
    photo_stem = Path(row.get("Photo", "").strip()).stem
    tags = [html.escape(t.strip()) for t in row.get("Tags", "").split(",") if t.strip()]

    unit_html = (
        f' <span class="text-xs text-earthCharcoal/60 font-normal">{unit_note}</span>'
        if unit_note
        else ""
    )
    badge_html = (
        f'<span class="absolute top-3 right-3 bg-terracotta text-white text-xs px-3 py-1 rounded-full font-medium">{badge}</span>'
        if badge
        else ""
    )

    if photo_stem and (WEB_DIR / f"{photo_stem}.jpg").exists():
        media_html = f'<img src="images/web/{photo_stem}.jpg" alt="{name}" class="w-full h-full object-cover">'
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

    return f"""                <!-- {name} -->
                <div class="bg-cardBg/60 rounded-3xl p-6 border border-warmWheat shadow-sm flex flex-col justify-between hover:shadow-md transition-all">
                    <div>
                        <div class="relative h-48 rounded-2xl bg-warmWheat/40 overflow-hidden mb-6 flex items-center justify-center border border-warmWheat/60">
                            {media_html}
                            {badge_html}
                        </div>
                        <div class="flex justify-between items-start mb-2">
                            <h3 class="font-serif text-xl font-bold text-earthCharcoal">{name}</h3>
                            <span class="font-bold text-terracotta text-lg">{price}{unit_html}</span>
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
                        <button onclick="prepareOrder('{js_name}', '{js_price}')" class="w-full bg-earthCharcoal hover:bg-terracotta text-stoneBg text-sm font-medium py-3 rounded-xl transition-colors flex items-center justify-center space-x-2">
                            <i class="fa-brands fa-whatsapp"></i>
                            <span>Reserve This Bake</span>
                        </button>
                    </div>
                </div>"""


def draw_slip(
    c: canvas.Canvas,
    x: float,
    y: float,
    w: float,
    h: float,
    rows: list[dict],
) -> None:
    """Draw a greyscale With Compliments + Order slip fitting cleanly inside a single A4 quadrant."""
    pad = 4.5 * mm
    qr_file = ensure_qr_code()

    # Header bar
    bar_h = 8.0 * mm
    c.setFillColor(colors.HexColor("#222222"))
    c.rect(x + pad, y + h - pad - bar_h, w - 2 * pad, bar_h, stroke=0, fill=1)

    # Circular "J" Brand Emblem
    emblem_r = 2.8 * mm
    emblem_cx = x + pad + 4.2 * mm
    emblem_cy = y + h - pad - (bar_h / 2)
    c.setFillColor(colors.HexColor("#555555"))
    c.circle(emblem_cx, emblem_cy, emblem_r, stroke=0, fill=1)
    c.setFont("Helvetica-Bold", 8.0)
    c.setFillColor(colors.white)
    c.drawCentredString(emblem_cx, emblem_cy - 1.0 * mm, "J")

    # Brand Name & Subtitle
    c.setFont("Helvetica-Bold", 9.0)
    c.setFillColor(colors.white)
    c.drawString(emblem_cx + emblem_r + 2 * mm, y + h - pad - 5.2 * mm, "Jodie's Artisan Hearth")

    c.setFont("Helvetica", 6.2)
    c.drawRightString(x + w - pad - 2.5 * mm, y + h - pad - 5.2 * mm, "WITH COMPLIMENTS • DUDLEY")

    # Brief With Compliments business introduction
    intro_y = y + h - pad - bar_h - 3.0 * mm
    c.setFont("Helvetica-Oblique", 6.2)
    c.setFillColor(colors.HexColor("#222222"))
    c.drawString(
        x + pad,
        intro_y,
        "Small-batch, whole-food bakes crafted Mon–Thu before Thu PM campervan trips.",
    )
    c.drawString(
        x + pad,
        intro_y - 2.8 * mm,
        "Wild sourdough, real ingredients, zero industrial additives. Tick items & qty:",
    )

    divider_y = intro_y - 4.4 * mm
    c.setStrokeColor(colors.HexColor("#888888"))
    c.setLineWidth(0.6)
    c.line(x + pad, divider_y, x + w - pad, divider_y)

    # Bottom footer & QR zone
    qr_size = 14.5 * mm
    footer_top_y = y + pad + qr_size + 1.8 * mm
    list_top_y = divider_y - 3.5 * mm
    avail_h = max(list_top_y - footer_top_y, 12 * mm)

    item_count = max(len(rows), 1)
    slot_h = avail_h / item_count
    compact = slot_h < 11.5 * mm
    title_size = 7.2 if compact else 7.8
    body_size = 5.4 if compact else 5.9
    macro_size = 5.2 if compact else 5.6
    line_step = 2.2 * mm if compact else 2.5 * mm
    thumb_size = 4.8 * mm if compact else 5.8 * mm

    curr_y = list_top_y - (line_step * 1.1)

    for row in rows:
        if curr_y < footer_top_y + line_step:
            break

        name = row.get("Name", "").strip()
        price = row.get("Price", "").strip()
        unit_note = row.get("Unit_Note", "").strip()
        ingredients = row.get("Ingredients", "").strip() or row.get("Tags", "").strip()
        macros = row.get("Macros", "").strip()
        photo_stem = Path(row.get("Photo", "").strip()).stem
        thumb_path = THUMB_DIR / f"{photo_stem}.jpg"

        # Tick box
        box_size = 2.8 * mm
        c.setStrokeColor(colors.black)
        c.setLineWidth(0.8)
        c.rect(x + pad, curr_y - (box_size * 0.2), box_size, box_size, stroke=1, fill=0)

        text_x = x + pad + box_size + 1.6 * mm
        if photo_stem and thumb_path.exists():
            gs_thumb = THUMB_DIR / f"{photo_stem}_gs.jpg"
            if not gs_thumb.exists() or gs_thumb.stat().st_mtime < thumb_path.stat().st_mtime:
                with Image.open(thumb_path) as im:
                    im.convert("L").save(gs_thumb, "JPEG", quality=85)
            c.drawImage(
                str(gs_thumb),
                text_x,
                curr_y - (thumb_size * 0.4),
                width=thumb_size,
                height=thumb_size,
            )
            text_x += thumb_size + 1.4 * mm

        price_str = f"{price}{unit_note}".strip()
        c.setFont("Helvetica-Bold", title_size)
        c.setFillColor(colors.black)
        c.drawString(text_x, curr_y, f"{name} ({price_str})")

        c.setFont("Helvetica", 6.8 if compact else 7.2)
        c.drawRightString(x + w - pad, curr_y, "Qty: ___")

        max_text_w = (x + w - pad) - text_x - 1.5 * mm
        c.setFont("Helvetica", body_size)
        c.setFillColor(colors.HexColor("#444444"))
        ing_lines = simpleSplit(ingredients, "Helvetica", body_size, max_text_w)
        line_y = curr_y - line_step
        max_ing_lines = 1 if compact else 2
        for line in ing_lines[:max_ing_lines]:
            c.drawString(text_x, line_y, line)
            line_y -= line_step

        if macros:
            c.setFont("Helvetica-BoldOblique", macro_size)
            c.setFillColor(colors.HexColor("#222222"))
            macro_lines = simpleSplit(macros, "Helvetica-BoldOblique", macro_size, max_text_w)
            for mline in macro_lines[:1]:
                c.drawString(text_x, line_y, mline)
                line_y -= line_step

        curr_y = line_y - (1.0 * mm if compact else 1.6 * mm)

    # Bottom footer + QR code
    c.drawImage(str(qr_file), x + w - pad - qr_size, y + pad, width=qr_size, height=qr_size)

    c.setFont("Helvetica-Bold", 6.8)
    c.setFillColor(colors.black)
    c.drawString(x + pad, y + pad + 9.2 * mm, "Scan for weekly menu & WhatsApp orders:")
    c.setFont("Helvetica", 6.0)
    c.setFillColor(colors.HexColor("#333333"))
    c.drawString(x + pad, y + pad + 5.2 * mm, "lea-of-atkins.github.io/jodies-bakery")
    c.setFont("Helvetica-Oblique", 6.0)
    c.drawString(x + pad, y + pad + 1.4 * mm, "Thank you for supporting local baking!")


def generate_order_slips_pdf(rows: list[dict]) -> None:
    """Generate a single A4 sheet containing 4 slips with dashed cut lines."""
    page_w, page_h = A4
    half_w, half_h = page_w / 2, page_h / 2

    quadrants = [
        (0, half_h),
        (half_w, half_h),
        (0, 0),
        (half_w, 0),
    ]

    c = canvas.Canvas(str(PDF_PATH), pagesize=A4)

    c.setStrokeColor(colors.HexColor("#CCCCCC"))
    c.setDash(3, 3)
    c.line(half_w, 0, half_w, page_h)
    c.line(0, half_h, page_w, half_h)
    c.setDash()

    for qx, qy in quadrants:
        draw_slip(c, qx, qy, half_w, half_h, rows)

    c.save()


def push_if_changed() -> None:
    """Stage all non-ignored changes and commit/push automatically if anything changed."""
    subprocess.run(["git", "add", "-A"], cwd=BASE_DIR, check=True)
    staged = subprocess.run(
        ["git", "diff", "--cached", "--quiet"],
        cwd=BASE_DIR,
    )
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


def main() -> None:
    if not SHEET_CSV_URL or "PASTE_" in SHEET_CSV_URL:
        raise ValueError("Please set SHEET_CSV_URL in sync_menu.py before running.")

    ensure_gitignore()
    ensure_mobile_header_fix()
    sync_drive_photos()
    normalize_images()
    rows = fetch_menu_rows(SHEET_CSV_URL)
    available_rows = [
        r for r in rows if r.get("Available", "").strip().upper() == "TRUE"
    ]

    cards_html = "\n\n".join(render_card(r) for r in available_rows)
    template = TEMPLATE_PATH.read_text(encoding="utf-8")

    if PLACEHOLDER not in template:
        raise ValueError(f"Placeholder {PLACEHOLDER} not found in template.html")

    INDEX_PATH.write_text(template.replace(PLACEHOLDER, cards_html, 1), encoding="utf-8")
    generate_order_slips_pdf(available_rows)
    push_if_changed()


if __name__ == "__main__":
    main()
