# IPB Auto PPTA (Edisi 2026)

Aplikasi web berbasis peramban (*100% client-side*) untuk memeriksa kepatuhan, merapikan format secara otomatis, dan menyusun naskah tugas akhir Microsoft Word (`.docx`) maupun paket LaTeX Overleaf (`.zip`) sesuai **Pedoman Penyajian Tugas Akhir (PPTA) IPB University Edisi 2026**.

Seluruh pemrosesan berkas `.docx` berjalan lokal di peramban pengguna sehingga berkas naskah tugas akhir tidak pernah diunggah ke server eksternal.

> **Catatan Privasi Layanan Opsional:** Hanya jika Anda secara sadar menekan fitur eksternal opsional—seperti pencarian metadata DOI/judul (**Crossref API**) atau terjemahan otomatis abstrak ID/EN (**Google Translate / MyMemory**)—potongan teks kueri/abstrak tersebut dikirim langsung dari peramban ke API publik terkait. Draf *Buat Baru* juga disimpan lokal di `localStorage` peramban Anda (kosongkan draf jika menggunakan komputer umum/kampus).

---

## Ringkasan Ruang Kerja

Aplikasi dibagi menjadi empat menu utama yang terpisah secara jelas sesuai alur penyusunan tugas akhir:

### 1. Periksa & Rapikan
Pemeriksaan dan perbaikan otomatis berkas `.docx` (maupun teks mentah / Markdown) terhadap **18 parameter kepatuhan PPTA IPB 2026**:
- **Tata Letak & Kertas:** Ukuran kertas A4 (`21,0 x 29,7 cm`), pias bolak-balik (*mirror margins* 4-3-3-3 cm), spasi tunggal `1,0`, perataan *justify*, dan indentasi paragraf `1 cm`.
- **Tipografi & Hierarki Bab:** Times New Roman 12 pt (dengan perlindungan blok kode Courier New 11 pt), penjudulan bab 14 pt kapital tebal tanpa awalan `BAB`/`CHAPTER`, serta penomoran subbab maksimal 3 tingkat tanpa titik di belakang angka.
- **Angka, Satuan SI, & EYD V:** Koreksi spasi satuan (`20oC` -> `20 °C`, `100N` -> `100 N`), tanda hubung (`bab ke 4` -> `bab ke-4`, `2000an` -> `2000-an`), bilangan 4 digit, pemisah titik koma pada deret desimal, serta kata baku ilmiah.
- **Sitasi CSE Edisi ke-9 & Daftar Pustaka:** Auto-italic *et al.*, validasi sinkronisasi sitasi teks terhadap daftar pustaka, dan penyingkatan nama penerbit resmi Suplemen 9.
- **Tabel & Gambar:** Format tabel terbuka 3 garis horizontal (Suplemen 5) serta pemeriksaan resolusi gambar tertanam minimal 300 DPI.
- **Pratinjau Interaktif & Review Diff:** Sorotan temuan langsung pada halaman `.docx` hasil render, inspektor perubahan di sisi kanan, dan perbandingan cetak *side-by-side* **Sebelum vs Sesudah** dengan sinkronisasi gulir per halaman.

### 2. Buat Baru
Alur penyusunan naskah 3 tahap (*Pilih Templat -> Isi Naskah -> Pratinjau & Unduh*) berbasis arsitektur **Modular Block Composer** (`src/engine/pptaBlocks.ts`):
- **16 Templat Resmi (Bahasa Indonesia & English):** Skripsi (Sain-Tek-Kes & Sos-Eko-Hum), Tesis Model I & II, Disertasi Model I & II, Prototipe (Perangkat Lunak, Fisik, Desain), Proyek (Rencana Bisnis, Risalah Kebijakan, Karya Multimedia, Kajian Kasus), Tugas Akhir Berkelompok, Proposal Kolokium, serta Makalah Seminar Hasil.
- **Pratinjau Cetak Biru Langsung:** Menampilkan miniatur sampul IPB dan susunan bab otomatis sebelum pengisian dimulai.
- **Kepatuhan XML OOXML Tingkat Lanjut:** Logo Statuta IPB 2,5 cm, posisi nomor halaman header 2,0 cm, paritas halaman genap (`Tim Penguji`) berhadapan dengan halaman ganjil (`Lembar Pengesahan`), `Heading1`/`Heading2`/`Heading3` Times New Roman hitam di `styles.xml` lengkap dengan `keepNext`, baris tabel dengan `cantSplit` dan `tblHeader`, serta Daftar Isi tanpa garis titik-titik.
- **Opsi Fleksibel:** Sorotan/Highlights, Abstrak Grafis/Ringkasan Visual, dan Departemen bersifat opsional sesuai ketentuan program studi.
- **Manajemen Draf & Ekspor:** Simpan/muat draf `.json`, isi otomatis pustaka via DOI/judul, impor/ekspor BibTeX (`.bib`), serta ekspor Word (`.docx`) dan paket Overleaf LaTeX (`.zip`).

### 3. Alat Bantu
Kumpulan alat interaktif terpadu dalam satu menu:
- **Penyusun Abstrak:** Penyusun abstrak 5 komponen maksimal 200 kata, pengurutan kata kunci sesuai abjad, terjemahan otomatis ID/EN, dan pengiriman langsung ke menu *Buat Baru*.
- **Penyusun Tabel:** Editor tabel terbuka 3 garis yang mendukung tempel langsung dari Microsoft Excel, Google Sheets, atau SPSS, catatan kaki bertingkat (`a, b, c, ...`), salin langsung ke Word, serta unduh `.docx`.
- **Uji Angka & Satuan:** Uji dan perbaikan instan penulisan angka dan satuan SI per paragraf.
- **Pemeriksa Resolusi Gambar:** Cek dimensi piksel, estimasi DPI cetak pada lebar 14 cm/10 cm, dan penghitung panjang judul visual (maksimal 6 kata inti).
- **Format Sitasi & Penerbit:** Generator sitasi CSE edisi ke-9 dengan pencarian DOI otomatis serta kamus singkatan resmi nama penerbit.
- **Penilaian TKT (Prototipe):** Kalkulator indikator Tingkat Kesiapan Teknologi (Level 1 sampai 9) lintas 6 domain riset terapan.

### 4. Panduan & Tutorial
Dokumentasi ringkas dan media pembelajaran tanpa gangguan formulir:
- **Panduan Penulisan:** Ringkasan tata letak dan tipografi, daftar warna sampul cetak resmi per fakultas/sekolah, tabel perbandingan kaidah angka dan satuan, kaidah tabel/gambar/nama pengarang mancanegara, serta unduhan file gaya sitasi resmi IPB (`ipb.csl` dan `ipb-en.csl`) untuk Zotero dan Mendeley.
- **Tutorial:** Video panduan 1080p dan audio narasi 6 bab dengan pemutar mini lintas menu.

---

## Arsitektur Proyek

| Direktori / Modul | Peran |
|---|---|
| `src/engine/pptaRules.ts` | Konstanta spesifikasi PPTA 2026, daftar fakultas/sekolah, 16 templat, TKT, dan pemformat sitasi CSE. |
| `src/engine/pptaBlocks.ts` | Komponen blok modular per bagian dokumen, resep per jalur tugas akhir, dan komposer section deterministik. |
| `src/engine/pptaGenerator.ts` | Orkestrator pembuatan berkas `.docx`, post-processing XML (`mirrorMargins` & TOC), dan ekspor 1 bab mandiri. |
| `src/engine/pptaChecker.ts` | Auditor 18 parameter kepatuhan OOXML, pengecekan resolusi gambar, dan validasi sitasi silang. |
| `src/engine/pptaFormatter.ts` | Engine perbaikan `.docx` in-place (run coalescing, auto-italic *et al.*, tabel terbuka, SI, EYD V) dan pelaporan diff. |
| `src/engine/pdfDocxSanitizer.ts` | Modul isolasi khusus naskah hasil konversi PDF ke Word agar tidak memengaruhi jalur `.docx` asli. |
| `src/engine/latexExporter.ts` | Generator paket `.zip` LaTeX siap kompilasi di Overleaf (`biblatex` + `biber`). |
| `src/components/` | Antarmuka 4 ruang kerja utama, pratinjau `.docx` beranotasi, perbandingan *side-by-side*, dan pemutar tutorial. |

Untuk dokumentasi lengkap fitur, alur pengguna, dan sistem UI/UX silakan lihat [FITUR_ALUR_DAN_UIUX.md](./FITUR_ALUR_DAN_UIUX.md). Untuk catatan perjalanan pengembangan, rincian audit teknis, keterbatasan yang diketahui, dan panduan kontribusi, silakan lihat [ROADMAP_AND_STATUS.md](./ROADMAP_AND_STATUS.md).

---

## Menjalankan Secara Lokal

Pastikan **Node.js 18+** sudah terpasang.

```bash
# 1. Kloning repositori
git clone https://github.com/m4ulanaash/ipb-auto-ppta.git
cd ipb-auto-ppta

# 2. Pasang dependensi
npm install

# 3. Jalankan server pengembangan
npm run dev
```

Buka `http://localhost:5173/` pada peramban (atau gunakan `npm run dev -- --port 5180` jika port 5173 sedang digunakan).

```bash
# Verifikasi TypeScript, jalankan test suite engine (offline), dan build produksi
npm run typecheck
npm run test:engine
npm run build
```

---

## Troubleshooting Umum

- **Windows PowerShell menolak `npm` (`running scripts is disabled`):** Jalankan dengan `npm.cmd` (misalnya `npm.cmd run dev` atau `npm.cmd run test:engine`), atau gunakan Command Prompt (`cmd`) / Git Bash.
- **Pratinjau PDF 1:1 (WASM) tidak tersedia:** Mesin LibreOffice WASM membutuhkan `SharedArrayBuffer` yang aktif hanya ketika header `Cross-Origin-Opener-Policy: same-origin` dan `Cross-Origin-Embedder-Policy: credentialless` terpasang (sudah dikonfigurasi otomatis di `vite.config.ts` dan `vercel.json`). Pastikan mengakses via `localhost` atau HTTPS.
- **Gagal membuka berkas `.docx`:** Pastikan berkas tidak rusak (*corrupt*), bukan format `.doc` lama (simpan ulang sebagai `.docx` di Word), dan tidak terproteksi kata sandi.
- **Pencarian DOI atau terjemahan gagal / timeout:** Fitur ini memerlukan koneksi internet aktif dan memiliki batas waktu 12 detik per permintaan. Anda tetap dapat menggunakan seluruh fitur audit, perapihan, dan generator `.docx` secara 100% offline.

---

## Teknologi yang Digunakan

- **Antarmuka:** React 19, TypeScript 5.8, Vite 6, Tailwind CSS v4, Lucide Icons, Public Sans & Newsreader
- **Pemrosesan Dokumen Lokal:** `docx`, `jszip`, `docx-preview`, `file-saver`, native browser `DOMParser` & `XMLSerializer`
- **Layanan Opsional (CORS Publik):** Crossref API (pencarian metadata DOI/judul) dan layanan terjemahan otomatis ID/EN

---

## Referensi & Catatan

- **Pedoman Penyajian Tugas Akhir (PPTA) IPB University Edisi 2026** (Suplemen 1 sampai 9 Bahasa Indonesia dan Bahasa Inggris).
- Adaptasi gaya sitasi CSL dan ekosistem LaTeX IPB dari [`bennyistanto/csl-ipb`](https://github.com/bennyistanto/csl-ipb) dan [`raihanpka/ipb-thesis-latex`](https://github.com/raihanpka/ipb-thesis-latex).

> **Catatan:** Aplikasi ini adalah alat bantu independen untuk mempercepat pengecekan dan penyiapan format naskah tugas akhir. Tetap lakukan peninjauan akhir bersama dosen pembimbing dan pedoman terbaru program studi masing-masing.
