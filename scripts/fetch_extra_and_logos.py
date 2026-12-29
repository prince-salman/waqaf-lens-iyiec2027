import requests, os, json

BASE = r"C:\Users\Salman\.gemini\antigravity\scratch\waqaf-lens-iyiec2027"
H = {"User-Agent": "WAQAF-LENS-Academic/1.0 (https://github.com/muhamadsalman; muhamadsalman1927@gmail.com)"}

# Verify extra DOIs
extra = [
    "10.33756/jlr.v5i1.15225",
    "10.21154/joipad.v5i2.11968",
    "10.31004/joecy.v5i3.4674",
    "10.21154/elbarka.v9i1.13285",
    "10.47467/alkharaj.v8i6.11931",
    "10.31004/joecy.v6i2.10576",
    "10.66955/aiebfr.v3i2.120",
]
out = []
for d in extra:
    try:
        r = requests.get(f"https://api.crossref.org/works/{d}", headers=H, timeout=12)
        if r.status_code == 200:
            m = r.json()["message"]
            yr = (m.get("published-print") or m.get("published-online") or m.get("issued") or {}).get("date-parts", [[None]])[0][0]
            auths = [{"family": a.get("family", ""), "given": a.get("given", "")} for a in m.get("author", [])]
            rec = {
                "doi": d, "status": 200, "year": yr,
                "journal": (m.get("container-title") or [""])[0],
                "volume": m.get("volume", ""), "issue": m.get("issue", ""), "page": m.get("page", ""),
                "title": (m.get("title") or [""])[0], "authors": auths,
                "license": [l.get("URL", "") for l in m.get("license", [])]
            }
            out.append(rec)
            print("200", d, "|", yr, "|", rec["journal"][:35], "|", rec["title"][:55])
        else:
            out.append({"doi": d, "status": r.status_code})
            print(r.status_code, d)
    except Exception as e:
        out.append({"doi": d, "status": "ERR", "err": str(e)})
        print("ERR", d, e)

with open(os.path.join(BASE, "references", "crossref_extra.json"), "w", encoding="utf-8") as f:
    json.dump(out, f, indent=2, ensure_ascii=False)

# Download University Logos cleanly
def fetch_wiki_logo(api_url, title, out_path, width=600):
    params = {
        "action": "query", "titles": title, "prop": "imageinfo",
        "iiprop": "url|size|mime", "iiurlwidth": width, "format": "json"
    }
    r = requests.get(api_url, params=params, headers=H, timeout=15)
    pages = r.json().get("query", {}).get("pages", {})
    for pid, p in pages.items():
        if "imageinfo" in p:
            ii = p["imageinfo"][0]
            url = ii.get("thumburl") if "svg" in ii.get("mime", "") else ii.get("url")
            img = requests.get(url, headers=H, timeout=20)
            if img.status_code == 200 and len(img.content) > 2000:
                with open(out_path, "wb") as f:
                    f.write(img.content)
                print("LOGO OK:", out_path, len(img.content), "bytes from", url)
                return True
    return False

if not fetch_wiki_logo("https://en.wikipedia.org/w/api.php", "File:President_University_Logo.png", os.path.join(BASE, "assets", "logo_presuniv.png")):
    if not fetch_wiki_logo("https://id.wikipedia.org/w/api.php", "Berkas:President_University.png", os.path.join(BASE, "assets", "logo_presuniv.png")):
        fetch_wiki_logo("https://commons.wikimedia.org/w/api.php", "File:President_University_Logo.png", os.path.join(BASE, "assets", "logo_presuniv.png"))

if not fetch_wiki_logo("https://commons.wikimedia.org/w/api.php", "File:Lambang_Universitas_Padjadjaran.svg", os.path.join(BASE, "assets", "logo_unpad.png"), width=600):
    fetch_wiki_logo("https://id.wikipedia.org/w/api.php", "Berkas:Lambang_Universitas_Padjadjaran.svg", os.path.join(BASE, "assets", "logo_unpad.png"), width=600)
