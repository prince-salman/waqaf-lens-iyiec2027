import os, pathlib
from playwright.sync_api import sync_playwright

BASE = r"C:\Users\Salman\.gemini\antigravity\scratch\waqaf-lens-iyiec2027"
ASSETS = os.path.join(BASE, "assets")
fig1_html = os.path.join(ASSETS, "_fig1_arch.html")
with open(fig1_html, "w", encoding="utf-8") as f:
    f.write("""<!DOCTYPE html>
<html lang="id"><head><meta charset="UTF-8"><style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { width: 1200px; background: #FFFFFF; font-family: Arial, Helvetica, sans-serif; color: #111111; padding: 26px 32px 24px; }
  .title { font-size: 26px; font-weight: 700; text-align: center; margin-bottom: 18px; letter-spacing: 0.2px; }
  .row { display: flex; align-items: stretch; justify-content: space-between; gap: 14px; }
  .box { border: 2.2px solid #111111; background: #FFFFFF; border-radius: 0px; flex: 1; display: flex; flex-direction: column; }
  .bhead { background: #EFEFEF; border-bottom: 2px solid #111111; padding: 8px 12px; font-size: 22px; font-weight: 700; text-align: center; }
  .bbody { padding: 12px 14px; font-size: 21px; line-height: 1.35; text-align: center; flex: 1; display: flex; flex-direction: column; justify-content: center; }
  .arrow-h { width: 42px; display: flex; align-items: center; justify-content: center; font-size: 36px; font-weight: 700; flex-shrink: 0; }
  .arrow-v-row { display: flex; justify-content: space-around; align-items: center; height: 42px; font-size: 32px; font-weight: 700; }
  .dashed-box { border: 2.2px dashed #333333; padding: 12px 16px; }
  .group-lbl { font-size: 19.5px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px; margin-bottom: 10px; color: #222222; }
  .note { margin-top: 14px; font-size: 19px; color: #333333; text-align: center; border-top: 1.5px solid #999999; padding-top: 9px; }
</style></head><body>
  <div class="title">ARSITEKTUR AKAD SYARIAH DAN ALUR AUDIT WAQAF-LENS</div>
  <div class="row">
    <div class="box"><div class="bhead">1. Wakif (Hulu)</div><div class="bbody">Wakaf uang abadi<br>atau temporer<br>(pokok utuh 100%)</div></div>
    <div class="arrow-h">&rarr;</div>
    <div class="box"><div class="bhead">2. LKS-PWU / BPRS</div><div class="bbody">Penempatan CWLD<br><i>Mudharabah</i><br>(dijamin regulasi)</div></div>
    <div class="arrow-h">&rarr;</div>
    <div class="box"><div class="bhead">3. Imbal Hasil Bersih</div><div class="bbody">Hak Nazhir &le; 10%<br>(UU 41/2004 Ps. 12)<br>Sisa &rarr; UMKM</div></div>
  </div>
  <div class="arrow-v-row"><span>&uarr;</span><span></span><span>&darr;</span></div>
  <div class="dashed-box">
    <div class="group-lbl">Mesin Operasional WAQAF-LENS (Status Awal: System-Validated)</div>
    <div class="row">
      <div class="box"><div class="bhead">4. Gerbang Syariah</div><div class="bbody">Usaha halal (BPJPH)<br>Nihil tunggakan aktif<br>Kas lengkap &ge; 75%</div></div>
      <div class="arrow-h">&rarr;</div>
      <div class="box"><div class="bhead">5. Skoring Terjelaskan</div><div class="bbody">Arus kas &amp; QRIS<br>Bobot transparan<br>Non-agunan (0&ndash;100)</div></div>
      <div class="arrow-h">&rarr;</div>
      <div class="box"><div class="bhead">6. Dua Jalur Akad</div><div class="bbody">Skor &lt; 60: <i>Qardhul Hasan</i><br>Skor &ge; 60: Graduasi<br><i>Murabahah / Bagi Hasil</i></div></div>
    </div>
  </div>
  <div class="arrow-v-row"><span>&uarr;</span><span></span><span>&darr;</span></div>
  <div class="row">
    <div class="box"><div class="bhead">8. Laporan Wakif</div><div class="bbody">Dampak terukur publik<br>Data pribadi disamarkan<br>(patuh UU PDP 27/2022)</div></div>
    <div class="arrow-h">&larr;</div>
    <div class="box"><div class="bhead">7. Buku Besar Audit</div><div class="bbody"><i>Append-only</i> SHA-256<br>Log AMEND / VOID<br><i>Root anchor</i> eksternal</div></div>
    <div class="arrow-h">&larr;</div>
    <div class="box"><div class="bhead">Pengesahan DPS</div><div class="bbody">Audit kepatuhan syariah<br>Status resmi menjadi<br><i>Shariah-Board-Audited</i></div></div>
  </div>
  <div class="note">Catatan: SHA-256 merupakan <i>hash</i> integritas data, bukan tanda tangan digital asimetris (Ed25519).</div>
</body></html>""")

web_uri = pathlib.Path(os.path.join(BASE, "web", "index.html")).resolve().as_uri()
with sync_playwright() as p:
    browser = p.chromium.launch()
    pg = browser.new_page(viewport={"width": 1200, "height": 900}, device_scale_factor=2)
    pg.goto(pathlib.Path(fig1_html).resolve().as_uri())
    pg.wait_for_timeout(250)
    pg.screenshot(path=os.path.join(ASSETS, "fig1_architecture.png"), full_page=True)

    wp = browser.new_page(viewport={"width": 1100, "height": 690}, device_scale_factor=2)
    wp.goto(web_uri)
    wp.wait_for_timeout(400)
    wp.screenshot(path=os.path.join(ASSETS, "web_ss1_landing.png"))
    wp.click('button[data-view="scoring"]')
    wp.wait_for_timeout(400)
    wp.screenshot(path=os.path.join(ASSETS, "web_ss2_scoring.png"))
    browser.close()
os.remove(fig1_html)
print("RE-RENDER OK!")
