import os, pathlib
from playwright.sync_api import sync_playwright
from PIL import Image

BASE = r"C:\Users\Salman\.gemini\antigravity\scratch\waqaf-lens-iyiec2027"
ASSETS = os.path.join(BASE, "assets")
WEB_HTML = pathlib.Path(os.path.join(BASE, "web", "index.html")).resolve().as_uri()
SVG_PATH = os.path.join(ASSETS, "logo_unpad.svg")

with open(SVG_PATH, "r", encoding="utf-8", errors="ignore") as f:
    svg_txt = f.read()

print("SVG length:", len(svg_txt), "starts:", svg_txt[:80])

# Wrap SVG in transparent HTML for crisp rasterization
svg_html = os.path.join(ASSETS, "_tmp_unpad.html")
with open(svg_html, "w", encoding="utf-8") as f:
    f.write(f"""<!DOCTYPE html><html><head><style>
    html,body{{margin:0;padding:0;background:transparent;width:800px;height:800px;display:flex;align-items:center;justify-content:center;}}
    svg{{max-width:740px;max-height:740px;width:auto;height:auto;}}
    </style></head><body>{svg_txt}</body></html>""")

with sync_playwright() as p:
    browser = p.chromium.launch()
    # 1. Render UNPAD SVG -> transparent HD PNG
    page = browser.new_page(viewport={"width": 800, "height": 800}, device_scale_factor=2)
    page.goto(pathlib.Path(svg_html).resolve().as_uri())
    page.wait_for_timeout(300)
    raw_unpad = os.path.join(ASSETS, "logo_unpad_hd.png")
    page.screenshot(path=raw_unpad, omit_background=True)
    # Trim transparent whitespace
    im = Image.open(raw_unpad).convert("RGBA")
    bbox = im.getbbox()
    if bbox:
        im = im.crop(bbox)
    im.save(raw_unpad)
    print("UNPAD HD PNG:", im.size, os.path.getsize(raw_unpad), "bytes")

    # 2. Screenshot WAQAF-LENS Landing Page (tight viewport 920x610 for crisp A4 readability!)
    wp = browser.new_page(viewport={"width": 920, "height": 640}, device_scale_factor=2)
    wp.goto(WEB_HTML)
    wp.wait_for_timeout(500)
    wp.screenshot(path=os.path.join(ASSETS, "web_ss1_landing.png"))
    print("SS1 Landing saved.")

    # 3. Screenshot WAQAF-LENS Scoring tab with active score card
    wp.click('button[data-view="scoring"]')
    wp.wait_for_timeout(400)
    wp.screenshot(path=os.path.join(ASSETS, "web_ss2_scoring.png"))
    print("SS2 Scoring saved.")

    # 4. Screenshot WAQAF-LENS Audit Wakif tab (append-only SHA-256)
    wp.click('button[data-view="audit"]')
    wp.wait_for_timeout(400)
    wp.click('text=Uji Integritas Rantai Hash')
    wp.wait_for_timeout(350)
    wp.screenshot(path=os.path.join(ASSETS, "web_ss3_audit.png"))
    print("SS3 Audit saved.")

    browser.close()

os.remove(svg_html)
print("PresUniv PNG size:", Image.open(os.path.join(ASSETS, "logo_presuniv.png")).size)
