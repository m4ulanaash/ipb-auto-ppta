<div align="center">

<a href="https://ppta-pilot.pages.dev/">
  <img src=".github/assets/readme-banner.png" alt="PPTA Pilot — Format tugas akhir IPB rapi sesuai PPTA 2026" width="100%" />
</a>

<br />

[![Live App](https://img.shields.io/badge/Live_App-ppta--pilot.pages.dev-0B2545?logo=cloudflarepages&logoColor=white)](https://ppta-pilot.pages.dev/)
[![CI](https://github.com/m4ulanaash/ppta-pilot/actions/workflows/ci.yml/badge.svg)](https://github.com/m4ulanaash/ppta-pilot/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-0B2545.svg)](LICENSE)
![React 19](https://img.shields.io/badge/React-19-149eca?logo=react&logoColor=white)
![TypeScript 5.8](https://img.shields.io/badge/TypeScript-5.8-3178c6?logo=typescript&logoColor=white)
![Vite 6](https://img.shields.io/badge/Vite-6-646cff?logo=vite&logoColor=white)
![Tailwind CSS v4](https://img.shields.io/badge/Tailwind_CSS-v4-06b6d4?logo=tailwindcss&logoColor=white)
![Client-Side](https://img.shields.io/badge/Client--Side-Tanpa_Kirim_ke_Server-0f766e)

**[Buka Web App](https://ppta-pilot.pages.dev/)** · [Fitur Utama](#ruang-kerja-utama) · [Arsitektur](#alur--arsitektur) · [Pengembangan & Deploy](#pengembangan--deploy) · [Pengujian](#pengujian--ci) · [Privasi](#privasi--layanan-opsional) · [Troubleshooting](#troubleshooting) · [Dokumentasi](#dokumentasi-terkait)

</div>

### Tampilan Aplikasi

| Halaman Awal | Audit `.docx` Beranotasi | Diff Side-by-Side |
| :---: | :---: | :---: |
| <img src=".github/assets/preview-welcome.png" alt="Tampilan awal PPTA Pilot" width="100%" /> | <img src=".github/assets/preview-workbench.png" alt="Audit berkas .docx beranotasi di menu Periksa & Rapikan" width="100%" /> | <img src=".github/assets/preview-diff.png" alt="Hasil perapihan otomatis dan perbandingan cetak sebelum vs sesudah" width="100%" /> |

---

| 🔒 Tanpa Kirim ke Server | 📋 18 Parameter Audit | 📄 16 Templat Resmi | 📚 KBBI VI Bawaan |
| :--- | :--- | :--- | :--- |
| Pemrosesan berkas `.docx`, teks, & gambar berjalan *client-side* di peramban (tidak dikirim ke server kami). | Audit layout, margin mirror, font, bab, satuan SI, EYD V, sitasi CSE 9, tabel, & DPI. | Skripsi, Tesis, Disertasi, Prototipe, Proyek, TA Berkelompok, Kolokium, & Seminar (ID/EN). | Kamus bawaan aplikasi (**118.512 lema**) untuk cek ejaan & saran perbaikan tanpa API eksternal. |

> [!NOTE]
> **Status Independen:** PPTA Pilot adalah alat bantu independen berlisensi MIT dan **bukan produk resmi IPB University**. Selalu lakukan pengecekan akhir bersama dosen pembimbing dan pedoman terbaru program studi masing-masing.

---

## Ruang Kerja Utama

| Menu | Fungsi Utama | Keluaran |
| :--- | :--- | :--- |
| **1. Periksa & Rapikan** | Audit & perbaikan otomatis berkas `.docx` maupun teks mentah/Markdown terhadap 18 parameter PPTA 2026 dengan pratinjau anotasi & diff *side-by-side*. | `.docx` rapi, catatan diff `.txt` |
| **2. Buat Baru** | Wizard 3 tahap (*Pilih Templat → Isi Naskah → Pratinjau & Unduh*) berbasis **Modular Block Composer** lengkap dengan cetak biru sampul *live*. | `.docx` PPTA 2026, Overleaf `.zip`, draf `.json`, `.bib` |
| **3. Alat Bantu** | Penyusun Abstrak, Penyusun Tabel 3-garis terbuka, Cek Ejaan KBBI VI & EYD V, Uji Angka & Satuan SI, Pemeriksa 300 DPI, Format Sitasi CSE 9, & Kalkulator TKT. | Tabel siap tempel/injeksi `.docx`, sitasi, skor TKT |
| **4. Panduan & Tutorial** | Referensi tata letak, warna sampul fakultas, kaidah angka/tabel/sitasi, unduhan `ipb.csl` & `ipb-en.csl`, serta video & audio panduan 6 bab. | File `.csl`, panduan cetak, media tutorial |

<details>
<summary><b>Lihat rincian fitur tiap menu</b></summary>

### 1. Periksa & Rapikan
- **Tata Letak & Tipografi:** Kertas A4 (`21,0 × 29,7 cm`), pias bolak-balik (*mirror margins* 4-3-3-3 cm), spasi tunggal `1,0`, *justify*, indentasi `1 cm`, Times New Roman 12 pt (melindungi blok kode Courier New 11 pt), judul bab 14 pt kapital tebal tanpa awalan `BAB`/`CHAPTER`, serta subbab maks. 3 tingkat.
- **Angka, Satuan SI, & EYD V:** Koreksi spasi satuan (`20oC` → `20 °C`, `100N` → `100 N`), tanda hubung (`bab ke 4` → `bab ke-4`, `2000an` → `2000-an`), bilangan 4 digit, pemisah titik koma pada deret desimal, dan kata baku ilmiah.
- **Sitasi CSE Edisi ke-9 & Perlindungan Konten:** Auto-italic *et al.*, validasi silang sitasi vs daftar pustaka, penyingkatan penerbit resmi Suplemen 9, serta **perlindungan sitasi hidup Zotero/Mendeley & persamaan matematika OMML**.
- **Review Diff Interaktif:** Sorotan temuan langsung pada halaman `.docx` hasil render, panel perubahan teks/tata letak/pemeriksaan, perbandingan cetak *side-by-side* **Sebelum vs Sesudah**, dan tombol **Kembali ke Asli**.

### 2. Buat Baru
- **16 Templat Resmi (ID & EN):** Skripsi (Sain-Tek-Kes & Sos-Eko-Hum), Tesis Model I & II, Disertasi Model I & II, Prototipe (Perangkat Lunak, Fisik, Desain), Proyek (Rencana Bisnis, Risalah Kebijakan, Karya Multimedia, Kajian Kasus), Tugas Akhir Berkelompok, Proposal Kolokium, dan Makalah Seminar Hasil.
- **OOXML Tingkat Lanjut:** Logo Statuta IPB 2,5 cm, nomor halaman header 2,0 cm, paritas halaman genap (`Tim Penguji`) ↔ ganjil (`Lembar Pengesahan`), `Heading1`–`Heading3` di `styles.xml` dengan `keepNext`, `cantSplit` & `tblHeader` pada tabel, serta opsi Sorotan, Abstrak Grafis/Ringkasan Visual, dan Departemen.
- **Draf & Ekspor:** Simpan/muat draf `.json`, isi otomatis pustaka via DOI/judul, impor/ekspor BibTeX (`.bib`), ekspor per bab mandiri (`.docx`), dokumen utuh (`.docx`), maupun paket LaTeX Overleaf (`.zip`).

### 3. Alat Bantu
- **Penyusun Abstrak:** Format 5 komponen maks. 200 kata, urut kata kunci otomatis, terjemahan ID/EN, & kirim langsung ke *Buat Baru*.
- **Penyusun Tabel:** Tabel terbuka 3 garis (Suplemen 5), tempel dari Excel/Google Sheets/SPSS, catatan kaki bertingkat (`a..j`), salin langsung ke Word, unduh `.docx`, & sisipkan langsung ke naskah `.docx`.
- **Pemeriksa & Kalkulator:** Cek ejaan KBBI VI bawaan + EYD V, uji angka & satuan SI, cek dimensi/DPI gambar (target 300 DPI pada lebar 14 cm), generator sitasi CSE 9 + kamus singkatan penerbit, dan penilaian TKT (Level 1–9, 6 domain).

### 4. Panduan & Tutorial
- **Panduan Penulisan:** Ringkasan aturan PPTA 2026, daftar warna sampul resmi fakultas/sekolah (dengan pencarian), perbandingan kaidah salah vs benar, serta unduhan `public/csl/ipb.csl` & `public/csl/ipb-en.csl` untuk Zotero/Mendeley.
- **Tutorial Multimedia:** Video panduan 1080p dengan kontrol kecepatan/shortcut keyboard dan audio narasi 6 bab (`preload="none"`) dengan pemutar mini lintas menu.

</details>

---

## Alur & Arsitektur

```mermaid
flowchart LR
  Input["Input Pengguna\n(.docx · Teks/MD · Draf)"] --> Core["Engine Client-Side di Peramban\nChecker · Formatter · Block Composer\nKBBI VI Bawaan · PDF Sanitizer"]
  Core --> Preview["Pratinjau & Review\nAnotasi · Diff Side-by-Side\nPDF 1:1 (WASM Opsional)"]
  Core --> Output["Keluaran\n.docx Rapi · Per Bab · Overleaf .zip\nCatatan Perubahan .txt"]
  Input -. "Opsional (atas aksi pengguna)" .-> Ext["API Publik Opsional\nCrossref (DOI) · Translate ID/EN\nZetaOffice WASM CDN"]
```

<details>
<summary><b>Lihat peta struktur proyek</b></summary>

```text
ppta-pilot/
├── .github/workflows/ci.yml      # CI Node 24: lint, typecheck, test:engine, build, test:e2e
├── e2e.config.ts                 # Konfigurasi E2E browser (vite preview di 127.0.0.1)
├── public/
│   ├── csl/                      # Gaya sitasi resmi ipb.csl & ipb-en.csl
│   ├── data/kbbi-v6-lema.txt     # Kamus KBBI VI bawaan aplikasi (118.512 lema)
│   ├── audio/ & video/           # Media tutorial 6 bab
│   ├── manifest.webmanifest      # Web app manifest + ikon
│   ├── og-image.png              # Social preview banner (1200×630)
│   └── zetajs/                   # Worker LibreOffice WASM (aset statis)
├── scripts/
│   └── test-engine.ts            # 95 assertion engine (tanpa jaringan)
├── tests/                        # 19 test E2E browser deterministik (Playwright via e2e)
└── src/
    ├── components/               # 4 ruang kerja, pratinjau beranotasi, diff, tutorial
    ├── data/                     # Chapter & metadata tutorial
    └── engine/
        ├── checker/              # Pipeline 4 tahap & 8 modul domain (18 parameter)
        ├── formatter/            # Formatter in-place, run helper, & plain-text formatter
        ├── kbbiSpellchecker.ts   # Spellchecker KBBI VI bawaan aplikasi
        ├── latexExporter.ts      # Ekspor paket Overleaf .zip (biblatex + biber)
        ├── pdfDocxSanitizer.ts   # Heuristik terisolasi khusus konversi PDF → Word
        ├── pptaBlocks.ts         # Modular Block Composer
        ├── pptaGenerator.ts      # Generator 16 templat + ekspor 1 bab mandiri
        ├── pptaRules.ts          # Konstanta aturan PPTA 2026 & formatter CSE 9
        └── wasmPdfConverter.ts   # Pratinjau PDF 1:1 via LibreOffice WASM (ZetaJS)
```

</details>

---

## Pengembangan & Deploy

> Pengguna akhir cukup membuka **[ppta-pilot.pages.dev](https://ppta-pilot.pages.dev/)** di peramban modern (tidak perlu menginstal Node.js). Bagian ini ditujukan bagi pengembang, kontributor, atau yang ingin melakukan *self-hosting*.

### Menjalankan untuk Pengembangan

**Prasyarat:** **Node.js `22.22.3+` atau `24.8+`** (disarankan **Node.js 24 LTS** agar cocok dengan CI dan runner E2E `e2e`).

```bash
# 1. Kloning repositori
git clone https://github.com/m4ulanaash/ppta-pilot.git
cd ppta-pilot

# 2. Pasang dependensi
npm install

# 3. Jalankan server pengembangan
npm run dev
```

Buka `http://localhost:5173/` (atau gunakan `npm run dev -- --port 5180` bila port 5173 terpakai).

### Deployment Statis

Aplikasi berupa *static site* hasil `npm run build` (`dist/`) dan saat ini dideploy di **Cloudflare Pages** ([`ppta-pilot.pages.dev`](https://ppta-pilot.pages.dev/)). Konfigurasi header keamanan + **COOP/COEP** (dibutuhkan `SharedArrayBuffer` untuk pratinjau `PDF 1:1` WASM) sudah tersedia untuk:

- **Cloudflare Pages (produksi):** [`public/_headers`](public/_headers)
- **Vercel:** [`vercel.json`](vercel.json)

### Perintah yang Tersedia

| Perintah | Deskripsi |
| :--- | :--- |
| `npm run dev` | Menjalankan server pengembangan Vite (lengkap dengan header COOP/COEP). |
| `npm run lint` | Menjalankan linter **Biome** pada `src/` dan `scripts/`. |
| `npm run typecheck` | Pemeriksaan tipe TypeScript (`tsc --noEmit`). |
| `npm run test:engine` | Menjalankan **95 assertion** pengujian engine tanpa jaringan (anti-destruksi, idempotency, KBBI VI, Zotero/OMML, 16 templat, konsistensi rilis). |
| `npm run build` | Kompilasi TypeScript + build produksi ke `dist/`. |
| `npm run preview` | Menjalankan preview hasil build produksi `dist/`. |
| `npm run test:e2e` | Menjalankan **19 test E2E browser deterministik** di `127.0.0.1` (tanpa API key AI maupun jaringan luar). |

---

## Pengujian & CI

Setiap push dan pull request ke `main` otomatis diverifikasi oleh [`.github/workflows/ci.yml`](.github/workflows/ci.yml) pada **Node.js 24**:

1. `npm run lint` — **0 error, 0 warning** Biome pada `src/` dan `scripts/`.
2. `npm run typecheck` — validasi tipe ketat.
3. `npm run test:engine` — 95 assertion engine (tanpa jaringan, termasuk *round-trip* 16 templat & proteksi Zotero/OMML).
4. `npm run build` — build produksi Vite.
5. `npm run test:e2e` — 19 test browser Chromium deterministik pada `http://127.0.0.1` (routing hash, responsif `320px`/`360px`, workbench diff & restore, KBBI VI, tabel, sitasi, dialog & modal, CSL bawaan, dan streaming audio `206`).

> Untuk memasang browser Chromium saat pertama kali menjalankan `test:e2e`, jalankan `npx @e2e-dev/web install chromium`.

---

## Privasi & Layanan Opsional

| Fitur | Lokasi Pemrosesan | Data yang Keluar |
| :--- | :--- | :--- |
| Audit, Auto-Fix `.docx`, KBBI VI, Gambar DPI, Generator `.docx`/LaTeX | **Client-Side di Browser** | Tidak ada |
| Draf menu *Buat Baru* | **`localStorage` Browser** | Tidak ada (kosongkan bila di komputer bersama) |
| Font Antarmuka (`index.html`) | Google Fonts CDN | Permintaan standar ke `fonts.googleapis.com` / `fonts.gstatic.com` |
| Cari Otomatis DOI / Judul *(opsional)* | Crossref API (publik) | Teks DOI atau judul yang dicari |
| Terjemahan Otomatis ID/EN *(opsional)* | Google Translate / MyMemory | Teks abstrak saat tombol ditekan |
| Pratinjau `PDF 1:1` *(opsional)* | Konversi di Browser (WASM) | Unduhan runtime ±51 MB dari CDN ZetaOffice (di-cache peramban) |

---

## Troubleshooting

<details>
<summary><b>Buka daftar solusi masalah umum</b></summary>

- **Windows PowerShell menolak `npm` (`running scripts is disabled`):** Gunakan `npm.cmd` / `npx.cmd` (mis. `npm.cmd run dev`), atau jalankan lewat Git Bash / Command Prompt.
- **Pratinjau `PDF 1:1` (WASM) tidak tersedia:** Membutuhkan `SharedArrayBuffer` yang aktif hanya dengan header `Cross-Origin-Opener-Policy: same-origin` dan `Cross-Origin-Embedder-Policy: credentialless` (sudah diatur di `vite.config.ts`, `vercel.json`, dan `public/_headers`). Akses melalui `localhost` atau HTTPS.
- **Gagal membuka berkas `.docx`:** Pastikan berkas tidak rusak, bukan `.doc` lama (simpan ulang sebagai `.docx`), tidak terproteksi kata sandi, dan tidak melebihi batas ukuran aman 35 MB.
- **Pencarian DOI atau terjemahan gagal / timeout:** Membutuhkan koneksi internet aktif (batas waktu 12 detik). Fitur audit, perapihan, KBBI VI, dan generator `.docx` tetap berjalan tanpa API eksternal.

</details>

---

## Teknologi & Referensi

- **Stack Utama:** React 19 · TypeScript 5.8 · Vite 6 · Tailwind CSS v4 · Lucide Icons · Public Sans & Newsreader
- **Pemrosesan Dokumen:** `docx` · `jszip` · `docx-preview` · `pdfjs-dist` · `zetajs` · `file-saver` · native `DOMParser` & `XMLSerializer`
- **Kualitas & Testing:** Biome · `tsx` · `e2e` + `@e2e-dev/web` (Chromium)
- **Acuan & Adaptasi:** Pedoman Penyajian Tugas Akhir (PPTA) IPB University Edisi 2026 (Suplemen 1–9 ID/EN), [`bennyistanto/csl-ipb`](https://github.com/bennyistanto/csl-ipb), dan [`raihanpka/ipb-thesis-latex`](https://github.com/raihanpka/ipb-thesis-latex).

---

## Dokumentasi Terkait

- [FITUR_ALUR_DAN_UIUX.md](FITUR_ALUR_DAN_UIUX.md) — rincian fitur, alur pengguna, dan sistem antarmuka.
- [PEDOMAN_RULES_PPTA_IPB_2026.md](PEDOMAN_RULES_PPTA_IPB_2026.md) — spesifikasi aturan hasil bedah buku utama, Suplemen 1–9, dan templat resmi `.dotx`.
- [ROADMAP_AND_STATUS.md](ROADMAP_AND_STATUS.md) — riwayat pengembangan, status kepatuhan, *known bugs*, dan panduan kontributor.
- [LICENSE](LICENSE) — lisensi MIT.
