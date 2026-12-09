#!/usr/bin/env bash
set -euo pipefail

PROJECT_DIR="/home/leaandjodie/workspace/jodies-bakery"
cd "$PROJECT_DIR"

# 1. Create local directory structure
mkdir -p images/raw images/web images/thumbs

# 2. Ensure venv exists and install dependencies
if [ ! -d "venv" ]; then
    python3 -m venv venv
fi
./venv/bin/pip install --upgrade pip
./venv/bin/pip install pillow reportlab gdown

# 3. Create template.html from current index.html if not already created
if [ ! -f "template.html" ]; then
    if [ ! -f "index.html" ]; then
        echo "Error: index.html not found in $PROJECT_DIR"
        exit 1
    fi
    cp index.html template.html

    ./venv/bin/python - <<'PY'
from pathlib import Path

p = Path("template.html")
content = p.read_text(encoding="utf-8")

start_marker = "                <!-- Item 1 -->"
end_marker = "                <!-- Custom Request Card -->"

s_idx = content.find(start_marker)
e_idx = content.find(end_marker)

if s_idx != -1 and e_idx != -1 and e_idx > s_idx:
    replacement = "                <!-- MENU_CARDS -->\n\n"
    new_content = content[:s_idx] + replacement + content[e_idx:]
    p.write_text(new_content, encoding="utf-8")
    print("Replaced hardcoded menu items in template.html with <!-- MENU_CARDS -->")
else:
    print("Warning: Could not auto-replace item blocks; please place <!-- MENU_CARDS --> inside #menu grid.")
PY
fi

# 4. Write sync_menu.py
cat <<'PY' > sync_menu.py
import csv
import html
import io
import subprocess
import urllib.request
from pathlib import Path

from PIL import Image, ImageOps
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas

# Replace with your published Google Sheet CSV URL (File -> Share -> Publish to web -> Menu -> CSV)
SHEET_CSV_URL = "PASTE_YOUR_PUBLISHED_CSV_URL_HERE"

# Optional: Replace with your shared Google Drive "Photos" subfolder URL to auto-download photos into images/raw
DRIVE_PHOTOS_FOLDER_URL = ""

BASE_DIR = Path("/home/leaandjodie/workspace/jodies-bakery")
TEMPLATE_PATH = BASE_DIR / "template.html"
INDEX_PATH = BASE_DIR / "index.html"
PDF_PATH = BASE_DIR / "order_slips_a4.pdf"

RAW_DIR = BASE_DIR / "images" / "raw"
WEB_DIR = BASE_DIR / "images" / "web"
THUMB_DIR = BASE_DIR / "images" / "thumbs"
PLACEHOLDER = "<!-- MENU_CARDS -->"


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
                        <p class="text-earthCharcoal/75 text-sm leading-relaxed mb-4">
                            {description}
                        </p>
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


def draw_slip(c: canvas.Canvas, x: float, y: float, w: float, h: float, rows: list[dict]) -> None:
    """Draw a single order slip inside the given (x, y, w, h) quadrant."""
    pad = 6 * mm

    c.setFont("Helvetica-Bold", 11)
    c.setFillColor(colors.HexColor("#2C2A29"))
    c.drawString(x + pad, y + h - pad - 4 * mm, "Jodie's Artisan Hearth")

    c.setFont("Helvetica", 7.5)
    c.setFillColor(colors.HexColor("#C86D51"))
    c.drawRightString(x + w - pad, y + h - pad - 4 * mm, "Mon-Thu Bakes • Dudley")

    c.setFont("Helvetica", 8)
    c.setFillColor(colors.HexColor("#2C2A29"))
    line_y = y + h - pad - 11 * mm
    c.drawString(x + pad, line_y, "Name: _______________________   Date: ________")

    c.setStrokeColor(colors.HexColor("#E8DCC4"))
    c.setLineWidth(0.8)
    c.line(x + pad, line_y - 3 * mm, x + w - pad, line_y - 3 * mm)

    curr_y = line_y - 9 * mm
    for row in rows:
        if curr_y < y + pad + 10 * mm:
            break

        name = row.get("Name", "").strip()
        price = row.get("Price", "").strip()
        ingredients = row.get("Ingredients", "").strip() or row.get("Tags", "").strip()
        photo_stem = Path(row.get("Photo", "").strip()).stem
        thumb_path = THUMB_DIR / f"{photo_stem}.jpg"

        # Tick box
        c.setStrokeColor(colors.HexColor("#2C2A29"))
        c.setLineWidth(0.8)
        c.rect(x + pad, curr_y - 1 * mm, 3.5 * mm, 3.5 * mm, stroke=1, fill=0)

        # Thumbnail if available
        text_x = x + pad + 5.5 * mm
        if photo_stem and thumb_path.exists():
            c.drawImage(str(thumb_path), text_x, curr_y - 3.5 * mm, width=7 * mm, height=7 * mm)
            text_x += 8.5 * mm

        # Name & Price
        c.setFont("Helvetica-Bold", 8.5)
        c.setFillColor(colors.HexColor("#2C2A29"))
        c.drawString(text_x, curr_y, f"{name} ({price})")

        # Quantity blank
        c.setFont("Helvetica", 8)
        c.drawRightString(x + w - pad, curr_y, "Qty: ___")

        # Ingredients
        c.setFont("Helvetica", 6.5)
        c.setFillColor(colors.HexColor("#666666"))
        ing_text = (ingredients[:68] + "...") if len(ingredients) > 71 else ingredients
        c.drawString(text_x, curr_y - 3.5 * mm, ing_text)

        curr_y -= 11 * mm

    c.setFont("Helvetica-Oblique", 7)
    c.setFillColor(colors.HexColor("#7A8B79"))
    c.drawCentredString(x + w / 2, y + pad, "Thank you for supporting small-batch whole-food baking!")


def generate_order_slips_pdf(rows: list[dict]) -> None:
    """Generate a 4-up A4 PDF with dashed cut lines."""
    page_w, page_h = A4
    half_w, half_h = page_w / 2, page_h / 2

    c = canvas.Canvas(str(PDF_PATH), pagesize=A4)

    c.setStrokeColor(colors.HexColor("#CCCCCC"))
    c.setDash(3, 3)
    c.line(half_w, 0, half_w, page_h)
    c.line(0, half_h, page_w, half_h)
    c.setDash()

    quadrants = [
        (0, half_h),
        (half_w, half_h),
        (0, 0),
        (half_w, 0),
    ]
    for qx, qy in quadrants:
        draw_slip(c, qx, qy, half_w, half_h, rows)

    c.save()


def main() -> None:
    if not SHEET_CSV_URL or "PASTE_" in SHEET_CSV_URL:
        raise ValueError("Please set SHEET_CSV_URL in sync_menu.py before running.")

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

    status = subprocess.run(
        ["git", "status", "--porcelain", "index.html", "images/web"],
        cwd=BASE_DIR,
        capture_output=True,
        text=True,
    )
    if not status.stdout.strip():
        print("No website changes detected. PDF slips refreshed.")
        return

    subprocess.run(["git", "add", "index.html", "images/web"], cwd=BASE_DIR, check=True)
    subprocess.run(
        ["git", "commit", "-m", "Auto-update menu and images from Google Sheet"],
        cwd=BASE_DIR,
        check=True,
    )
    subprocess.run(["git", "push", "origin", "main"], cwd=BASE_DIR, check=True)
    print("Menu updated, PDF slips generated, and changes pushed to GitHub.")


if __name__ == "__main__":
    main()
PY

chmod +x setup_bakery.sh
echo "Setup complete. Edit SHEET_CSV_URL (and optionally DRIVE_PHOTOS_FOLDER_URL) in sync_menu.py, then run ./venv/bin/python sync_menu.py"
