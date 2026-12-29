# WAQAF-LENS — IYIEC 2027 Submission Package

**Judul (18 Kata):**
WAQAF-LENS: Mesin Penilaian Kelayakan Pembiayaan dan Audit Dampak Wakaf Uang Produktif untuk Mendukung UMKM Kuliner Berkelanjutan di Bandung

**Subtema:** 02. Ekonomi, Bisnis, dan Industri Kreatif (Indonesia Youth Innovation Essay Competition 2027)

**Tim (President University x Universitas Padjadjaran):**
1. Muhamad Salman — Informatics (`001202600008`) — President University (Ketua)
2. Ashri Rabia Putri — Ekonomi Islam (`120410260041`) — Universitas Padjadjaran
3. Muhamad Maulana Hasan — Ekonomi Islam (`120410260078`) — Universitas Padjadjaran

## Struktur Berkas Utama
- `output/IYIEC_Ekonomi_WAQAF-LENS_MuhamadSalman_PresidentUniversity.pdf` — Naskah final siap unggah (patuh *Blind Review* Bab 5.3, nama/NIM/kampus/logo hanya di Cover).
- `output/IYIEC_Ekonomi_WAQAF-LENS_MuhamadSalman_PresidentUniversity.docx` — Dokumen Word asli yang dapat disunting.
- `references/waqaf_lens_mendeley.bib` & `references/waqaf_lens_mendeley.ris` — File bibliografi siap impor 1-klik ke Mendeley / Zotero.
- `references/crossref_maulana.json` & `references/crossref_extra.json` — Bukti verifikasi live Crossref API.
- `data/german_credit.csv` — Dataset proksi publik terbuka UCI Statlog German Credit (1.000 baris, 0% data sintetis).
- `data/metrics_summary.json` — *Single Source of Truth* seluruh metrik eksperimen dan simulasi CWLD.
- `scripts/run_waqaf_lens.py` — Skrip Python reproducible (Logistic Regression 5-fold CV, sensitivitas 3 skema bobot, *hash chain* SHA-256, simulasi CWLD Rp1 miliar).
- `scripts/generate_figures.py` — Generator diagram monokrom dan grafik ilmiah 300 DPI.
- `web/index.html` — Prototipe web multi-halaman *real-time* (siap deploy langsung ke Vercel / Netlify tanpa build step).

## Tautan Publik
- **Repositori GitHub:** https://github.com/prince-salman/waqaf-lens-iyiec2027
- **Aplikasi Web Live (Vercel):** https://waqaf-lens-iyiec2027.vercel.app

## Cara Deploy Cepat ke Vercel
Repositori ini sudah terhubung langsung ke proyek Vercel `waqaf-lens-iyiec2027` (`outputDirectory: "web"`). Setiap `git push` ke branch `main` otomatis memicu deployment produksi baru.

## Cara Impor Daftar Pustaka ke Mendeley
1. Buka Mendeley Reference Manager → **+ Add new** → **Import library**.
2. Pilih `references/waqaf_lens_mendeley.bib` (atau `.ris`). Seluruh 22 rujukan langsung masuk lengkap dengan metadata dan DOI.
