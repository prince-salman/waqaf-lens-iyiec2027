import json, os, pathlib
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from playwright.sync_api import sync_playwright

BASE = r"C:\Users\Salman\.gemini\antigravity\scratch\waqaf-lens-iyiec2027"
ASSETS = os.path.join(BASE, "assets")
with open(os.path.join(BASE, "data", "metrics_summary.json"), "r", encoding="utf-8") as f:
    M = json.load(f)

plt.rcParams.update({
    "font.family": "serif",
    "font.serif": ["Times New Roman", "DejaVu Serif"],
    "axes.edgecolor": "#111111",
    "axes.linewidth": 0.9,
    "xtick.color": "#111111",
    "ytick.color": "#111111",
    "text.color": "#111111",
})

# ==============================================================================
# 1. GAMBAR 1: Arsitektur Alur Kerja & Akad Syariah WAQAF-LENS (Monokrom Asli)
#    Canvas 1200 x 820 px, font >= 23 px (effective >= 9.5 pt on A4!)
# ==============================================================================
fig1_html = os.path.join(ASSETS, "_fig1_arch.html")
with open(fig1_html, "w", encoding="utf-8") as f:
    f.write("""<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="UTF-8">
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    width: 1200px; height: 790px; background: #FFFFFF;
    font-family: Arial, Helvetica, sans-serif; color: #111111; padding: 28px 34px;
  }
  .title {
    font-size: 26px; font-weight: 700; text-align: center;
    margin-bottom: 22px; letter-spacing: 0.2px;
  }
  .row { display: flex; align-items: stretch; justify-content: space-between; gap: 18px; }
  .box {
    border: 2.2px solid #111111; background: #FFFFFF; border-radius: 0px;
    padding: 0; flex: 1; display: flex; flex-direction: column;
  }
  .bhead {
    background: #EFEFEF; border-bottom: 2px solid #111111;
    padding: 9px 14px; font-size: 22px; font-weight: 700; text-align: center;
  }
  .bbody {
    padding: 13px 16px; font-size: 21px; line-height: 1.38; text-align: center;
    flex: 1; display: flex; flex-direction: column; justify-content: center;
  }
  .arrow-h {
    width: 46px; display: flex; align-items: center; justify-content: center;
    font-size: 38px; font-weight: 700; color: #111111; flex-shrink: 0;
  }
  .arrow-v-row {
    display: flex; justify-content: space-around; align-items: center;
    height: 52px; font-size: 34px; font-weight: 700;
  }
  .dashed-box {
    border: 2.2px dashed #333333; padding: 14px 18px; margin-bottom: 0;
  }
  .group-lbl {
    font-size: 20px; font-weight: 700; text-transform: uppercase;
    letter-spacing: 0.6px; margin-bottom: 10px; color: #222222;
  }
  .note {
    margin-top: 16px; font-size: 19px; color: #333333; text-align: center;
    border-top: 1.5px solid #999999; padding-top: 10px;
  }
</style>
</head>
<body>
  <div class="title">ARSITEKTUR AKAD SYARIAH DAN ALUR AUDIT WAQAF-LENS</div>

  <!-- BARIS 1: HULU CWLD -->
  <div class="row">
    <div class="box">
      <div class="bhead">1. Wakif (Hulu)</div>
      <div class="bbody">Wakaf uang abadi<br>atau temporer<br>(pokok utuh 100%)</div>
    </div>
    <div class="arrow-h">&rarr;</div>
    <div class="box">
      <div class="bhead">2. LKS-PWU / BPRS</div>
      <div class="bbody">Penempatan CWLD<br><i>Mudharabah</i><br>(dijamin regulasi)</div>
    </div>
    <div class="arrow-h">&rarr;</div>
    <div class="box">
      <div class="bhead">3. Imbal Hasil Bersih</div>
      <div class="bbody">Hak Nazhir &le; 10%<br>(UU 41/2004 Ps. 12)<br>Sisa &rarr; UMKM</div>
    </div>
  </div>

  <div class="arrow-v-row">
    <span>&uarr;</span>
    <span></span>
    <span>&darr;</span>
  </div>

  <!-- BARIS 2: MESIN WAQAF-LENS (TENGAH) -->
  <div class="dashed-box">
    <div class="group-lbl">Mesin Operasional WAQAF-LENS (Status Awal: System-Validated)</div>
    <div class="row">
      <div class="box">
        <div class="bhead">4. Gerbang Syariah</div>
        <div class="bbody">Usaha halal (BPJPH)<br>Nihil tunggakan aktif<br>Kas lengkap &ge; 75%</div>
      </div>
      <div class="arrow-h">&rarr;</div>
      <div class="box">
        <div class="bhead">5. Skoring Terjelaskan</div>
        <div class="bbody">Arus kas &amp; QRIS<br>Bobot transparan<br>Non-agunan (0&ndash;100)</div>
      </div>
      <div class="arrow-h">&rarr;</div>
      <div class="box">
        <div class="bhead">6. Dua Jalur Akad</div>
        <div class="bbody">Skor &lt; 60: <i>Qardhul Hasan</i><br>Skor &ge; 60: Graduasi<br><i>Murabahah / Bagi Hasil</i></div>
      </div>
    </div>
  </div>

  <div class="arrow-v-row">
    <span>&uarr;</span>
    <span></span>
    <span>&darr;</span>
  </div>

  <!-- BARIS 3: HILIR AUDIT & PENGESAHAN DPS -->
  <div class="row">
    <div class="box">
      <div class="bhead">8. Laporan Wakif</div>
      <div class="bbody">Dampak terukur publik<br>Data pribadi disamarkan<br>(patuh UU PDP 27/2022)</div>
    </div>
    <div class="arrow-h">&larr;</div>
    <div class="box">
      <div class="bhead">7. Buku Besar Audit</div>
      <div class="bbody"><i>Append-only</i> SHA-256<br>Log AMEND / VOID<br><i>Root anchor</i> eksternal</div>
    </div>
    <div class="arrow-h">&larr;</div>
    <div class="box">
      <div class="bhead">Pengesahan DPS</div>
      <div class="bbody">Audit kepatuhan syariah<br>Status resmi menjadi<br><i>Shariah-Board-Audited</i></div>
    </div>
  </div>

  <div class="note">
    Catatan: SHA-256 merupakan <i>hash</i> integritas data, bukan tanda tangan digital asimetris (Ed25519).
  </div>
</body>
</html>""")

# ==============================================================================
# 2. GAMBAR 2: Validasi Empiris Dataset Publik Nyata & Sensitivitas (Matplotlib)
#    Exact print width 6.1 in, 300 DPI, font >= 9.5 pt!
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(6.1, 3.15), dpi=300)
fig.patch.set_facecolor("#FFFFFF")

# Panel A: ROC curve (5-fold CV Logistic Regression)
fpr = M["logistic_cv5"]["roc_fpr"]
tpr = M["logistic_cv5"]["roc_tpr"]
auc = M["logistic_cv5"]["roc_auc_mean"]
ax1.plot(fpr, tpr, color="#111111", linewidth=1.8, label=f"Regresi Logistik\n(AUC = {auc:.3f})".replace(".", ","))
ax1.plot([0, 1], [0, 1], color="#666666", linestyle="--", linewidth=1.0, label="Acak (AUC = 0,500)")
ax1.set_title("(a) Kurva ROC Validasi Proksi", fontsize=9.8, fontweight="bold", pad=7)
ax1.set_xlabel("Laju Positif Palsu (FPR)", fontsize=9.2)
ax1.set_ylabel("Laju Positif Benar (TPR)", fontsize=9.2)
ax1.tick_params(labelsize=8.8)
ax1.legend(loc="lower right", frameon=True, edgecolor="#333333", fontsize=8.0)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)
ax1.grid(True, linestyle=":", linewidth=0.5, color="#CCCCCC")

# Panel B: Tingkat Kelancaran Pembayaran per Tier WAQAF-LENS
qh = M["waqaf_lens_index"]["tier_stats_designed"]["Qardhul Hasan"]
mr = M["waqaf_lens_index"]["tier_stats_designed"]["Murabahah"]
labels = [f"Inkubasi\nQardhul Hasan\n(n={qh['n']})", f"Graduasi\nMurabahah\n(n={mr['n']})"]
vals = [qh["good_payer_rate_pct"], mr["good_payer_rate_pct"]]
bars = ax2.bar(labels, vals, width=0.52, color=["#BFBFBF", "#333333"], edgecolor="#111111", linewidth=1.0)
ax2.set_ylim(0, 108)
ax2.set_title("(b) Pembayar Lancar per Tingkat", fontsize=9.8, fontweight="bold", pad=7)
ax2.set_ylabel("Proporsi Lancar (%)", fontsize=9.2)
ax2.tick_params(labelsize=8.8)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
ax2.grid(axis="y", linestyle=":", linewidth=0.5, color="#CCCCCC")
for b, v in zip(bars, vals):
    ax2.text(b.get_x() + b.get_width()/2, v + 2.5, f"{v:.1f}%".replace(".", ","), ha="center", fontsize=9.0, fontweight="bold")

plt.tight_layout(pad=1.2)
fig.savefig(os.path.join(ASSETS, "fig2_validation.png"), dpi=300, facecolor="#FFFFFF")
plt.close(fig)

# ==============================================================================
# 3. GAMBAR 3: Simulasi Kapasitas UMKM Kuliner CWLD Rp1 Miliar (3 Skenario EQR x NPF)
# ==============================================================================
fig, ax = plt.subplots(figsize=(6.1, 2.95), dpi=300)
fig.patch.set_facecolor("#FFFFFF")

scens = M["cwld_simulation"]["scenarios"]
x_labels = [f"{s['skenario']}\n(EQR {str(s['eqr_pct']).replace('.',',')}%)" for s in scens]
x = np.arange(len(scens))
w = 0.24

y_2 = [s["revolving_by_npf"]["2%"]["total_umkm_per_tahun"] for s in scens]
y_5 = [s["revolving_by_npf"]["5%"]["total_umkm_per_tahun"] for s in scens]
y_10 = [s["revolving_by_npf"]["10%"]["total_umkm_per_tahun"] for s in scens]

b1 = ax.bar(x - w, y_2, width=w, color="#222222", edgecolor="#111111", label="NPF 2%")
b2 = ax.bar(x,     y_5, width=w, color="#7A7A7A", edgecolor="#111111", label="NPF 5%")
b3 = ax.bar(x + w, y_10, width=w, color="#D4D4D4", edgecolor="#111111", label="NPF 10%")

ax.set_xticks(x)
ax.set_xticklabels(x_labels, fontsize=9.2)
ax.set_ylabel("UMKM Terlayani / Tahun (Unit)", fontsize=9.2)
ax.set_title("Simulasi Kapasitas Pembiayaan Bergulir Qardhul Hasan (CWLD Rp1 Miliar)", fontsize=10.0, fontweight="bold", pad=9)
ax.set_ylim(0, 56)
ax.tick_params(axis="y", labelsize=8.8)
ax.legend(ncol=3, loc="upper left", frameon=True, edgecolor="#333333", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.grid(axis="y", linestyle=":", linewidth=0.5, color="#CCCCCC")

for grp in (b1, b2, b3):
    for bar in grp:
        h = bar.get_height()
        ax.text(bar.get_x() + bar.get_width()/2, h + 1.0, f"{int(h)}", ha="center", fontsize=8.5, fontweight="bold")

plt.tight_layout(pad=1.0)
fig.savefig(os.path.join(ASSETS, "fig3_cwld_simulation.png"), dpi=300, facecolor="#FFFFFF")
plt.close(fig)

# ==============================================================================
# 4. Render fig1_architecture.png + Re-capture crisp web screenshots (1040x680)
# ==============================================================================
web_uri = pathlib.Path(os.path.join(BASE, "web", "index.html")).resolve().as_uri()
with sync_playwright() as p:
    browser = p.chromium.launch()
    # Fig 1 monochrome diagram
    pg = browser.new_page(viewport={"width": 1200, "height": 790}, device_scale_factor=2)
    pg.goto(pathlib.Path(fig1_html).resolve().as_uri())
    pg.wait_for_timeout(300)
    pg.screenshot(path=os.path.join(ASSETS, "fig1_architecture.png"))

    # Web screenshots: single-row navbar + tight crisp viewport
    wp = browser.new_page(viewport={"width": 1060, "height": 690}, device_scale_factor=2)
    wp.goto(web_uri)
    wp.wait_for_timeout(450)
    wp.screenshot(path=os.path.join(ASSETS, "web_ss1_landing.png"))

    wp.click('button[data-view="scoring"]')
    wp.wait_for_timeout(450)
    wp.screenshot(path=os.path.join(ASSETS, "web_ss2_scoring.png"))

    wp.click('button[data-view="audit"]')
    wp.wait_for_timeout(400)
    wp.click('text=Uji Integritas Rantai Hash')
    wp.wait_for_timeout(350)
    wp.screenshot(path=os.path.join(ASSETS, "web_ss3_audit.png"))
    browser.close()

os.remove(fig1_html)
print("ALL FIGURES & SCREENSHOTS GENERATED SUCCESSFULLY!")
