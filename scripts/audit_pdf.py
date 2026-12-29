import os, pymupdf, re

PDF_PATH = r"C:\Users\Salman\.gemini\antigravity\scratch\waqaf-lens-iyiec2027\output\IYIEC_Ekonomi_WAQAF-LENS_MuhamadSalman_PresidentUniversity.pdf"
PREVIEW_DIR = r"C:\Users\Salman\.gemini\antigravity\scratch\waqaf-lens-iyiec2027\output\pdf_preview"
os.makedirs(PREVIEW_DIR, exist_ok=True)

doc = pymupdf.open(PDF_PATH)
print(f"TOTAL PDF PAGES: {len(doc)} | FILE SIZE: {os.path.getsize(PDF_PATH)/1024:.1f} KB")

forbidden_blind = ["Muhamad Salman", "Ashri Rabia", "Maulana Hasan", "001202600008", "120410260041", "120410260078", "President University", "Padjadjaran"]
total_stars = 0
total_emdash = 0
blind_hits = []
body_pages = 0

for i, page in enumerate(doc):
    txt = page.get_text("text")
    stars = txt.count("*")
    emd = txt.count("—")
    total_stars += stars
    total_emdash += emd
    first_line = txt.strip().splitlines()[0][:65] if txt.strip() else "(EMPTY)"
    print(f"  Page {i+1:02d}: {len(txt):5d} chars | *={stars} | em={emd} | {first_line}")
    if i >= 1:  # Check blind review on ALL non-cover pages!
        for term in forbidden_blind:
            if term.lower() in txt.lower():
                blind_hits.append((i + 1, term))
    pix = page.get_pixmap(dpi=130)
    pix.save(os.path.join(PREVIEW_DIR, f"page_{i+1:02d}.png"))

print("\n=== FORENSIC AUDIT ===")
print("Raw asterisks (*) leaked:", total_stars)
print("Em-dashes (—) leaked:", total_emdash)
print("Blind-review leaks (pages 2+):", blind_hits if blind_hits else "ZERO (100% CLEAN!)")
print("Saved PNG previews in:", PREVIEW_DIR)
