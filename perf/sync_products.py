#!/usr/bin/env python3
"""
═══════════════════════════════════════════════════════════
  PERFECTO PERFUME — sync_products.py
  
  Reads products.xlsx and updates index.html automatically.
  
  HOW TO USE:
    1. Edit products.xlsx (add/edit/remove products)
    2. Save the Excel file
    3. Run:  python sync_products.py
    4. Open index.html — website is updated!
  
  REQUIREMENTS:
    pip install openpyxl pillow requests
═══════════════════════════════════════════════════════════
"""

import re
import sys
import json
import base64
import os
from io import BytesIO

try:
    from openpyxl import load_workbook
except ImportError:
    print("❌  Missing openpyxl. Run:  pip install openpyxl")
    sys.exit(1)

# ── File paths (adjust if your files are in different folders)
EXCEL_FILE  = "products.xlsx"
HTML_FILE   = "index.html"
IMAGES_DIR  = "images"          # folder containing product images

# ── Column indices in Excel (1-based, matching our sheet)
COL = {
    "id":          1,
    "name":        2,
    "gender":      3,
    "tag":         4,
    "notes":       5,
    "desc":        6,
    "price30":     7,
    "price50":     8,
    "oldPrice30":  9,
    "oldPrice50":  10,
    "badge":       11,
    "active":      12,
    "image_file":  13,
    "image_url":   14,
}

DATA_START_ROW = 5   # first product data row in the Excel sheet


def load_image_as_base64(image_file, image_url, name):
    """Load image from local file or URL, return base64 data URI."""

    # ── Try local file first
    if image_file:
        paths_to_try = [
            os.path.join(IMAGES_DIR, image_file),
            image_file,
            os.path.join(os.path.dirname(HTML_FILE), IMAGES_DIR, image_file),
        ]
        for path in paths_to_try:
            if os.path.exists(path):
                with open(path, "rb") as f:
                    data = f.read()
                ext  = image_file.rsplit(".", 1)[-1].lower()
                mime = {"jpg": "image/jpeg", "jpeg": "image/jpeg",
                        "png": "image/png",  "webp": "image/webp"}.get(ext, "image/jpeg")
                b64  = base64.b64encode(data).decode()
                print(f"  ✓ Image loaded from file: {path}")
                return f"data:{mime};base64,{b64}"

    # ── Try URL
    if image_url and image_url.startswith("http"):
        try:
            import urllib.request
            req = urllib.request.Request(image_url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=10) as resp:
                data = resp.read()
            # Detect mime type from URL
            ext  = image_url.split("?")[0].rsplit(".", 1)[-1].lower()
            mime = {"jpg": "image/jpeg", "jpeg": "image/jpeg",
                    "png": "image/png",  "webp": "image/webp"}.get(ext, "image/jpeg")
            # Compress if PIL available
            try:
                from PIL import Image
                img = Image.open(BytesIO(data)).convert("RGB")
                w, h = img.size
                if h > 700:
                    img = img.resize((int(w * 700 / h), 700))
                buf = BytesIO()
                img.save(buf, format="JPEG", quality=78, optimize=True)
                data = buf.getvalue()
                mime = "image/jpeg"
            except ImportError:
                pass
            b64 = base64.b64encode(data).decode()
            print(f"  ✓ Image downloaded from URL: {image_url[:60]}...")
            return f"data:{mime};base64,{b64}"
        except Exception as e:
            print(f"  ⚠️  Could not download image for '{name}': {e}")

    # ── Fallback: grey placeholder
    print(f"  ⚠️  No image found for '{name}' — using placeholder")
    return _placeholder_image(name)


def _placeholder_image(name):
    """Generate a simple SVG placeholder as base64."""
    initial = name[0].upper() if name else "P"
    svg = f'''<svg xmlns="http://www.w3.org/2000/svg" width="400" height="533" viewBox="0 0 400 533">
  <rect width="400" height="533" fill="#1a1a1a"/>
  <text x="200" y="240" font-family="Georgia,serif" font-size="80" fill="#f2ede4" text-anchor="middle" opacity="0.3">{initial}</text>
  <text x="200" y="300" font-family="Arial,sans-serif" font-size="14" fill="#f2ede4" text-anchor="middle" opacity="0.4">PERFECTO</text>
  <text x="200" y="322" font-family="Georgia,serif" font-size="12" fill="#f2ede4" text-anchor="middle" opacity="0.3" font-style="italic">{name[:20]}</text>
</svg>'''
    b64 = base64.b64encode(svg.encode()).decode()
    return f"data:image/svg+xml;base64,{b64}"


def read_products_from_excel():
    """Read all active products from the Excel file."""
    if not os.path.exists(EXCEL_FILE):
        print(f"❌  Cannot find '{EXCEL_FILE}'. Make sure it's in the same folder.")
        sys.exit(1)

    wb = load_workbook(EXCEL_FILE, data_only=True)

    if "Products" not in wb.sheetnames:
        print("❌  No 'Products' sheet found in the Excel file.")
        sys.exit(1)

    ws = wb["Products"]
    products = []

    print(f"\n📋  Reading products from {EXCEL_FILE}...")

    for row_num in range(DATA_START_ROW, ws.max_row + 1):
        def cell(col_name):
            val = ws.cell(row=row_num, column=COL[col_name]).value
            return str(val).strip() if val is not None else ""

        # Skip empty rows
        if not cell("name"):
            continue

        # Skip inactive products
        if cell("active").upper() != "YES":
            print(f"  ⏭️  Skipping (inactive): {cell('name')}")
            continue

        # Validate required fields
        if not cell("price30") or not cell("price50"):
            print(f"  ⚠️  Skipping '{cell('name')}': missing price")
            continue

        pid       = int(cell("id")) if cell("id").isdigit() else row_num - DATA_START_ROW + 1
        name      = cell("name")
        gender    = cell("gender").lower() or "unisex"
        tag       = cell("tag") or ("For Him" if gender == "men" else "For Her" if gender == "women" else "Unisex")
        notes     = cell("notes")
        desc      = cell("desc")
        price30   = float(cell("price30"))
        price50   = float(cell("price50"))
        old30_raw = cell("oldPrice30")
        old50_raw = cell("oldPrice50")
        old30     = float(old30_raw) if old30_raw else None
        old50     = float(old50_raw) if old50_raw else None
        badge     = cell("badge") or None
        img_file  = cell("image_file")
        img_url   = cell("image_url")

        print(f"\n  📦  {name} (ID: {pid})")
        img_b64 = load_image_as_base64(img_file, img_url, name)

        products.append({
            "id":         pid,
            "name":       name,
            "gender":     gender,
            "tag":        tag,
            "notes":      notes,
            "desc":       desc,
            "price30":    int(price30),
            "price50":    int(price50),
            "oldPrice30": int(old30) if old30 else None,
            "oldPrice50": int(old50) if old50 else None,
            "badge":      badge,
            "img":        img_b64,
        })

    wb.close()
    print(f"\n✅  Loaded {len(products)} active products from Excel\n")
    return products


def build_products_js(products):
    """Convert product list to JavaScript array string."""
    items = []
    for p in products:
        b    = f"'{p['badge']}'" if p["badge"] else "null"
        op30 = str(p["oldPrice30"]) if p["oldPrice30"] else "null"
        op50 = str(p["oldPrice50"]) if p["oldPrice50"] else "null"
        name = p["name"].replace("'", "\\'")
        desc = p["desc"].replace("'", "\\'")
        notes= p["notes"].replace("'", "\\'")
        img  = p["img"]
        items.append(
            f"{{id:{p['id']},name:'{name}',gender:'{p['gender']}',"
            f"tag:'{p['tag']}',notes:'{notes}',desc:'{desc}',"
            f"price30:{p['price30']},price50:{p['price50']},"
            f"oldPrice30:{op30},oldPrice50:{op50},"
            f"badge:{b},img:'{img}'}}"
        )
    return "[\n" + ",\n".join(items) + "\n]"


def update_html(products_js):
    """Replace the PRODUCTS array inside index.html."""
    if not os.path.exists(HTML_FILE):
        print(f"❌  Cannot find '{HTML_FILE}'.")
        sys.exit(1)

    with open(HTML_FILE, "r", encoding="utf-8") as f:
        html = f.read()

    # Find and replace the PRODUCTS array
    pattern = r"const PRODUCTS\s*=\s*\[.*?\];"
    replacement = f"const PRODUCTS = {products_js};"

    if not re.search(pattern, html, flags=re.DOTALL):
        print("❌  Could not find 'const PRODUCTS = [...]' in index.html")
        sys.exit(1)

    new_html = re.sub(pattern, replacement, html, flags=re.DOTALL)

    with open(HTML_FILE, "w", encoding="utf-8") as f:
        f.write(new_html)

    size_kb = len(new_html) // 1024
    print(f"✅  index.html updated ({size_kb} KB)")


def update_datajs(products_js):
    """Also update data.js if it exists alongside index.html."""
    data_js_path = os.path.join(os.path.dirname(HTML_FILE), "data.js")
    if not os.path.exists(data_js_path):
        return

    with open(data_js_path, "r", encoding="utf-8") as f:
        content = f.read()

    pattern = r"const PRODUCTS\s*=\s*\[.*?\];"
    if re.search(pattern, content, flags=re.DOTALL):
        new_content = re.sub(pattern, f"const PRODUCTS = {products_js};",
                             content, flags=re.DOTALL)
        with open(data_js_path, "w", encoding="utf-8") as f:
            f.write(new_content)
        print(f"✅  data.js also updated")


def print_summary(products):
    print("\n" + "═" * 52)
    print("  SYNC COMPLETE")
    print("═" * 52)
    print(f"  Total products on website : {len(products)}")
    print(f"  Hot Deals                 : {sum(1 for p in products if p['badge']=='Hot Deal')}")
    print(f"  New arrivals              : {sum(1 for p in products if p['badge']=='New')}")
    print(f"  For Him                   : {sum(1 for p in products if p['gender']=='men')}")
    print(f"  For Her                   : {sum(1 for p in products if p['gender']=='women')}")
    print(f"  Unisex                    : {sum(1 for p in products if p['gender']=='unisex')}")
    print("═" * 52)
    print("\n  → Open index.html in your browser to see the changes\n")


def main():
    print("\n🔄  PERFECTO PERFUME — Product Sync")
    print("━" * 40)

    products    = read_products_from_excel()
    products_js = build_products_js(products)

    print("✏️   Updating website files...")
    update_html(products_js)
    update_datajs(products_js)
    print_summary(products)


if __name__ == "__main__":
    main()
