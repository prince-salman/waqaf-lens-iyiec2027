import json
import os
import requests

BASE = r"C:\Users\Salman\.gemini\antigravity\scratch\waqaf-lens-iyiec2027"
HEADERS = {"User-Agent": "WAQAF-LENS-IYIEC2027/1.0 (mailto:muhamadsalman1927@gmail.com)"}

# 1. Verify Maulana's DOIs live via Crossref
maulana_dois = [
    "10.30863/al-tsarwah.v8i2.10596",
    "10.33756/jlr.v5i1.15225",
    "10.30976/susead.1351607",
    "10.57144/hi.v47i1.720",
    "10.21154/joipad.v5i2.11968",
    "10.47191/ijsshr/v9-i6-103",
    "10.58968/ijw.v4i1.562",
    "10.61994/equivalent.v3i2.1104",
    "10.66053/ri.v4i2.374",
    "10.25041/fiatjustisia.v19no1.3925",
    "10.14421/jbmib.2026.0502-02",
    "10.30736/jes.v9i2.895",
]

# Also search Crossref for additional verified Open Access papers (Cash Waqf Indonesia, Halal PP 42/2024, MSME credit scoring / QRIS)
results = []
for d in maulana_dois:
    try:
        r = requests.get(f"https://api.crossref.org/works/{d}", headers=HEADERS, timeout=20)
        if r.status_code == 200:
            m = r.json()["message"]
            authors = []
            for a in m.get("author", []):
                fam = a.get("family", "")
                giv = a.get("given", "")
                authors.append({"family": fam, "given": giv})
            date_obj = m.get("published-print") or m.get("published-online") or m.get("issued") or {}
            yr = date_obj.get("date-parts", [[None]])[0][0]
            results.append({
                "doi": d,
                "status": 200,
                "title": (m.get("title") or [""])[0],
                "journal": (m.get("container-title") or [""])[0],
                "volume": m.get("volume", ""),
                "issue": m.get("issue", ""),
                "page": m.get("page", ""),
                "year": yr,
                "authors": authors,
                "url": m.get("URL", f"https://doi.org/{d}"),
                "license": [l.get("URL", "") for l in m.get("license", [])],
                "source": "maulana_pdf"
            })
        else:
            results.append({"doi": d, "status": r.status_code, "source": "maulana_pdf"})
    except Exception as e:
        results.append({"doi": d, "status": "ERR", "error": str(e), "source": "maulana_pdf"})

with open(os.path.join(BASE, "references", "crossref_maulana.json"), "w", encoding="utf-8") as f:
    json.dump(results, f, indent=2, ensure_ascii=False)

for x in results:
    print(x["status"], x["doi"], "| yr:", x.get("year"), "| vol:", x.get("volume"), "iss:", x.get("issue"), "p:", x.get("page"), "|", str(x.get("title", ""))[:60])

# 2. Download real University Logos
def download_file(url, out_path):
    r = requests.get(url, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) WAQAF-LENS/1.0"}, timeout=25, allow_redirects=True)
    r.raise_for_status()
    with open(out_path, "wb") as f:
        f.write(r.content)
    return len(r.content), r.headers.get("content-type", "")

# Fetch Wikimedia API for exact direct image URLs (high-res PNG)
for label, api_title, out_name in [
    ("PresUniv", "File:President_University_Logo.png", "logo_presuniv.png"),
    ("UNPAD", "File:Lambang_Universitas_Padjadjaran.svg", "logo_unpad.png"),
]:
    for api_base in ["https://en.wikipedia.org/w/api.php", "https://commons.wikimedia.org/w/api.php", "https://id.wikipedia.org/w/api.php"]:
        try:
            params = {
                "action": "query",
                "titles": api_title,
                "prop": "imageinfo",
                "iiprop": "url|size|mime",
                "iiurlwidth": 600,
                "format": "json"
            }
            r = requests.get(api_base, params=params, headers=HEADERS, timeout=20)
            pages = r.json().get("query", {}).get("pages", {})
            found = False
            for pid, pinfo in pages.items():
                if "imageinfo" in pinfo:
                    ii = pinfo["imageinfo"][0]
                    dl_url = ii.get("thumburl") if out_name.endswith(".png") and ii.get("mime", "").endswith("svg+xml") else ii.get("url")
                    sz, ct = download_file(dl_url, os.path.join(BASE, "assets", out_name))
                    print(f"LOGO {label}: OK from {api_base} -> {sz} bytes ({ct}) [{dl_url}]")
                    found = True
                    break
            if found:
                break
        except Exception as e:
            print(f"LOGO {label} via {api_base}: ERR {e}")

# 3. Download real UCI Statlog German Credit dataset
try:
    uci_url = "https://archive.ics.uci.edu/ml/machine-learning-databases/statlog/german/german.data"
    sz, ct = download_file(uci_url, os.path.join(BASE, "data", "statlog_german_credit.data"))
    print(f"UCI German Credit: OK {sz} bytes")
except Exception as e:
    print("UCI ERR:", e)
    # fallback mirror
    try:
        sz, ct = download_file("https://raw.githubusercontent.com/jbrownlee/Datasets/master/german.csv", os.path.join(BASE, "data", "statlog_german_credit.csv"))
        print(f"UCI mirror: OK {sz} bytes")
    except Exception as e2:
        print("UCI mirror ERR:", e2)

# 4. Query Open Data Jawa Barat API for real Bandung culinary MSMEs
try:
    od_url = "https://opendata.jabarprov.go.id/api-backend/bigdata/diskuk/od_17368_jml_usaha_mikro_kecil_menengah_umkm__kategori_usaha_v2"
    r = requests.get(od_url, params={"limit": 100}, headers=HEADERS, timeout=20)
    print("OpenData Jabar v2 status:", r.status_code, len(r.text))
except Exception as e:
    print("OpenData Jabar ERR:", e)
