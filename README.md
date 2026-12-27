# IPB Auto PPTA (2026 Edition)

> **100% Client-Side Web Studio untuk Auto-Checker, Auto-Formatter, Template Generator (Word `.docx` & Overleaf LaTeX `.zip`), Studio Abstrak Bilingual & Tabel Suplemen 5, serta Panduan Interaktif Suplemen 1–9 PPTA IPB University 2026.**

Seluruh pemrosesan file Microsoft Word (`.docx` / OOXML) berjalan **100% lokal di browser** — naskah tugas akhir tidak pernah dikirim ke server eksternal.

---

## Fitur Utama

### 1. Auto-Checker (18 Parameter Resmi PPTA IPB 2026)
Audit otomatis file `.docx` terhadap **Suplemen 1–9 PPTA IPB University 2026** (ID & EN):
- Ukuran kertas **A4** (`21,0 × 29,7 cm`) & **Mirror Margins** bolak-balik (`Dalam 4 cm`, `Luar/Atas/Bawah 3 cm`)
- Tipografi **Times New Roman 12 pt** (blok kode **Courier New 11 pt** dijaga aman), spasi tunggal `1,0`, indent paragraf `1 cm`
- Hirarki bab tanpa awalan `BAB`/`CHAPTER` (`H1` 14 pt Bold Kapital, `H2` 12 pt Bold, `H3` 12 pt non-bold)
- Kelengkapan struktur wajib sesuai jenis templat + **Deklarasi AI 2026** + **© Hak Cipta IPB**
- Batas **Judul ≤ 15 kata inti**, **Sorotan ≤ 100 karakter/poin**, **Abstrak ≤ 200 kata** (bahasa asing *italic*), dan volume kata strata S1/D4 vs S2/S3
- **Suplemen 4**: Validasi penulisan angka & satuan SI (`20oC → 20 °C`, `100N → 100 N`, `bab ke 4 → bab ke-4`, `2000an → 2000-an`, pemisah desimal `;`, angka 4 digit)
- **Suplemen 5–6**: Validasi caption tabel/gambar + **deteksi resolusi gambar tertanam ≥ 300 DPI** (`word/media/*`)
- **Suplemen 7–9**: Sinkronisasi sitasi nama-tahun **CSE 9th** ↔ Daftar Pustaka
- **Bahasa Ilmiah & EYD V**: Deteksi kata tidak baku (`analisa`, `resiko`, `aktifitas`, `praktek`, dll.), `dimana`/`yang mana`, `dll./dsb.`, sudut pandang orang pertama (`saya/kami/kita`), serta kata kerja non-terukur di Tujuan
- **1-Klik Auto-Fix** untuk memperbaiki pelanggaran format, sitasi CSE, satuan SI, dan kata baku EYD V secara otomatis

### 2. Auto-Formatter Naskah (`.docx`, `.md`, `.txt`)
- **Sinkronisasi otomatis** dari tab Auto-Checker tanpa perlu unggah ulang file `.docx`
- Mode **Upload File** (mempertahankan gambar, tabel, rumus matematika & blok kode Courier New) dan mode **Paste Teks / Markdown**
- Kontrol selektif tiap perbaikan otomatis + perbandingan skor kepatuhan **Sebelum → Sesudah**

### 3. Template Builder (16 Templat Resmi + Pra-Sidang)
Mendukung seluruh kategori PPTA 2026 (Bahasa Indonesia & English) dengan **Pratinjau A4 langsung**, **Auto-Save**, dan **Backup / Restore `.json`**:
- **Skripsi, Tesis & Disertasi**: Skripsi Sain-Tek-Kes, Skripsi Soshum, Tesis Model I & II, Disertasi Model I & II
- **Prototipe**: Perangkat Lunak (*Software*), Prototipe Fisik, Desain
- **Proyek**: Rencana Bisnis, Rekomendasi Kebijakan, Karya Multimedia, Kajian Kasus
- **Tugas Akhir Berkelompok**
- **Pra-Sidang**: Kolokium / Proposal Penelitian (Sempro) & Makalah Seminar Hasil (Semhas)
- **Ekspor Word `.docx`** (lengkap dengan Logo Statuta IPB 2,5 cm, **Live TOC Word**, Lembar Pengesahan sesuai template resmi, dan halaman `RINGKASAN`/`SUMMARY`)
- **Ekspor LaTeX `.zip`** siap unggah ke **Overleaf** (kompatibel LuaLaTeX / Tectonic)
- **Auto-Fill Pustaka via DOI / Judul (Crossref API → CSE 9th)** + **Import / Export BibTeX (`.bib`)**

### 4. Studio Abstrak Bilingual & Tabel Terbuka (Suplemen 5)
- **Generator Abstrak 5 Komponen** (Latar Belakang, Tujuan, Metode, Hasil, Implikasi) ≤ 200 kata + Keyword otomatis urut abjad + **Auto-Translate ID ↔ EN**
- **Generator Tabel Terbuka (Three-Line Table)**: Paste langsung dari **Microsoft Excel / Google Sheets / SPSS**, atur perataan kolom & catatan kaki superskrip, **Salin Langsung ke Microsoft Word / Google Docs** (rapi tanpa merusak indent), atau unduh `.docx`

### 5. Panduan Interaktif Suplemen 1–9, TKT, 300 DPI & Tutorial Video/Audio
- Daftar warna sampul resmi fakultas/sekolah IPB 2026 (termasuk FTT, FISEMA, FKGiz, SSMI, SB, SV)
- **Kalkulator TKT / TRL (Level 1–9)** untuk jalur prototipe & riset terapan
- **Live Tester & Auto-Fix Suplemen 4** (satuan SI)
- **Cek Resolusi Gambar ≥ 300 DPI** (upload PNG/JPG + pratinjau judul Abstrak Grafis ≤ 6 kata inti)
- **File CSL Resmi IPB (`ipb.csl` & `ipb-en.csl`)** untuk Zotero, Mendeley & Pandoc + Kamus Singkatan Penerbit Suplemen 9
- **Tutorial Video Full HD 1080p + Audio Narasi Interaktif (6 Bab)** dengan Mini Floating Player lintas tab

---

## Tech Stack

- **Frontend**: React 19, TypeScript, Vite 6, Tailwind CSS v4, Lucide Icons
- **Document Engine (100% Client-Side)**: `docx`, `jszip`, `file-saver`, native browser `DOMParser` / `XMLSerializer`
- **External Free CORS APIs (Opsional)**: Crossref API (auto-fill DOI/judul) & Google GTX / MyMemory (auto-translate ID↔EN)

---

## Menjalankan Secara Lokal

```bash
# 1. Clone repository
git clone https://github.com/<username>/ipb-auto-ppta.git
cd ipb-auto-ppta

# 2. Install dependencies
npm install

# 3. Jalankan development server
npm run dev
```

Buka `http://localhost:5173/` di browser.

```bash
# Build produksi
npm run build
```

---

## Referensi & Kredit

- **Pedoman Penyajian Tugas Akhir (PPTA) IPB University Edisi 2026** (Suplemen 1–9 Bahasa Indonesia & English)
- Adaptasi ekosistem LaTeX & CSL IPB dari [`raihanpka/ipb-thesis-latex`](https://github.com/raihanpka/ipb-thesis-latex) dan `auriza/csl-ipb`

> **Catatan:** Aplikasi ini adalah alat bantu independen untuk mempercepat pengecekan dan pemformatan tugas akhir mahasiswa IPB University. Selalu lakukan peninjauan akhir bersama dosen pembimbing dan pedoman resmi terbaru program studi masing-masing.
