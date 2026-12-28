# IPB Auto PPTA 2026: Perjalanan Pengembangan, Status Kepatuhan, Known Bugs, & Panduan Kontributor

> Dokumen ini mencatat **riwayat audit & perbaikan**, **arsitektur engine**, **status kepatuhan terhadap PPTA IPB University 2026**, serta daftar **known bugs / limitasi / backlog terbuka** agar siapa pun yang ingin berkontribusi langsung paham konteks teknisnya tanpa harus menebak.
>
> **Acuan Aturan Lengkap:** Lihat [PEDOMAN_RULES_PPTA_IPB_2026.md](../PEDOMAN_RULES_PPTA_IPB_2026.md) (hasil bedah Suplemen 1–9 ID/EN + 18 templat `.dotx` resmi `[20260812]` + verifikasi silang Bab VII dengan [`bennyistanto/csl-ipb`](https://github.com/bennyistanto/csl-ipb)).

---

## 1. Perjalanan Pengembangan & Changelog

### Fase 1: Audit Menyeluruh terhadap 18 `.dotx` & Suplemen 1–9 Resmi IPB 2026
- Melakukan audit kode dasar (`commit b4d2f32`) terhadap seluruh templat resmi `.dotx` `[20260812]` dan Suplemen 1–9 IPB.
- Mengidentifikasi celah kepatuhan di `pptaRules.ts`, `pptaChecker.ts`, `pptaFormatter.ts`, `pptaGenerator.ts`, `latexExporter.ts`, `public/csl/`, dan `PptaGuideView.tsx`.

### Fase 2: Review Perubahan (Diff) & Preview Print `.docx` Side-by-Side
- Menambahkan modul LCS word-level diff ([src/engine/diffUtils.ts](src/engine/diffUtils.ts)) yang mempertahankan angka + satuan (`20oC`, `25kg`, `3.764`).
- Membangun panel review lengkap ([src/components/DiffReviewPanel.tsx](src/components/DiffReviewPanel.tsx)) dengan 4 tab: **Preview Print (`.docx`) Side-by-Side**, **Perubahan Teks** (Inline & Split), **Layout & Format**, dan **Status 18 Parameter**, plus ekspor log `.txt` & tombol **Kembali ke File Asli**.
- Membangun pratinjau cetak OOXML langsung di browser via `docx-preview` ([src/components/DocxVisualCompareView.tsx](src/components/DocxVisualCompareView.tsx)) dengan isolasi CSS (`docx-before`/`docx-after`), garis bantu margin, zoom Fit 1:1 (`826 px`), **Page-Locked Sync Scroll** (`<section>`-to-`<section>`), **Page Stepper**, dan mode layar penuh.

### Fase 3: Debugging Nyata OOXML & Pemisahan Engine PDF → Word vs `.docx` Asli
Pengujian langsung menggunakan naskah proposal mahasiswa nyata (`Proposal Penelitian` hasil konversi PDF → Word dengan 64 `<w:sectPr>`) mengungkap beberapa bug kritis yang kemudian diperbaiki bertahap (`OUTPUT1` → `OUTPUT2` → `OUTPUT3` → `OUTPUT4`):
- **Cover & Logo:** Memperbaiki teks `BOGOR 2026` yang melipat vertikal (`B/O/G/O/R`) dan logo sampul geser kiri akibat `w:ind` sisa penggaris Word, serta mencegah deteksi blok tanda tangan kanan mengenai halaman sampul.
- **Ledakan Jumlah Halaman (`64 → 78 hal`):** Menambahkan pelacakan konteks `inToc`/`inApproval` dan mencegah `pageBreakBefore` berlebih pada file PDF 1-section-per-halaman serta judul `DAFTAR TABEL/GAMBAR/LAMPIRAN` yang dikelompokkan.
- **Bengkaknya Ukuran File (`228 KB → 2,91 MB`):** Mengaktifkan kompresi `DEFLATE` level 6 pada `JSZip.generateAsync` (ukuran turun kembali ke ~257 KB).
- **Tabel Overflow & `DAFTAR TABEL` Berantakan:** Menormalkan `gridCol`/`tcW`/`tblW` terhadap lebar area cetak A4 (`7937 twips`), mengunci `left >= hanging` agar nomor list tidak keluar margin kiri (`-360 twips`), menyinkronkan *left tab-stop* (`syncLeftHangingTabStop`), dan melakukan *clamping* *right tab-stop* (`8213 → 7937`) agar nomor halaman tidak turun baris.
- **Isolasi Modul PDF:** Memindahkan seluruh heuristik khusus dokumen konversi PDF ke [src/engine/pdfDocxSanitizer.ts](src/engine/pdfDocxSanitizer.ts) agar **tidak pernah memengaruhi** file `.docx` Microsoft Word asli, termasuk perbaikan *orphaned multilevel numbering* (`repairOrphanedMultilevelNumbering`) agar subbab `0.1` → `1.1` / `2.1` tidak salah counter saat `I PENDAHULUAN` tidak memiliki `numId`.

### Fase 4: Sinkronisasi PPTA IPB 2026 (Batch 1 & Batch 2)
- **CSL & Bab VII CSE 9th (2024):**
  - Memperbarui [public/csl/ipb.csl](public/csl/ipb.csl) dan [public/csl/ipb-en.csl](public/csl/ipb-en.csl) dari versi PPKI 4 (2019) ke versi PPTA 2026 (`bennyistanto/csl-ipb`, terverifikasi silang dengan XML `.dotx` resmi IPB).
  - Memperbaiki [src/engine/pptaRules.ts](src/engine/pptaRules.ts) & [src/engine/crossrefClient.ts](src/engine/crossrefClient.ts): batas penulis >5 → `5 penulis pertama, et al.` (Bab VII §7.2.1.1), judul buku *italic* tanpa tempat terbit (`IPB Pr.`), tempat terbit tetap ada untuk Skripsi/Tesis/Disertasi (`Bogor: Institut Pertanian Bogor.`), titik setelah nama jurnal, *en-dash* halaman, `p` (EN), dan melengkapi seluruh ~48 penerbit resmi Suplemen 9 (`Elsevier Science`, `J Wiley`, `Univ Chicago Pr`, dst.).
- **Struktur 18 Templat Resmi (`ABSTRAK` vs `RINGKASAN`):**
  - Memisahkan aturan frontmatter `ABSTRAK` (Skripsi, TA Berkelompok) vs `RINGKASAN` (Tesis M1/M2, Disertasi M1/M2, semua Prototipe & Proyek) di [src/engine/pptaRules.ts](src/engine/pptaRules.ts) dan [src/engine/pptaGenerator.ts](src/engine/pptaGenerator.ts) (tidak lagi ganda + Abstrak Grafis/Ringkasan Visual bilingual).
- **Perbaikan False-Positive `pptaChecker.ts`:**
  - Menghitung `left + gutter` untuk margin (kompatibel dengan `Templat Tugas Akhir Berkelompok`), menerima A4 *landscape*, membaca `sz` & font dari `styles.xml` per `styleId` (`Heading1` 14 pt), mengenali `<w:numPr>` pada bab Romawi otomatis, dan membatasi aturan 4-digit dot (`3.764`) khusus `language === 'id'`.
- **Upgrade Auto-Formatter ([src/engine/pptaFormatter.ts](src/engine/pptaFormatter.ts)):**
  - **Run-Split Safe:** `coalesceIdenticalAdjacentRuns` menggabungkan `<w:r>` bersebelahan dengan format visual identik (dan menghapus `<w:proofErr/>`) sebelum regex berjalan, tanpa merusak *italic* nama ilmiah, superskrip, atau gambar.
  - **Auto-Italic `*et al.*`:** `italicizeEtAlInParagraph` memecah run secara aman dan memiringkan `et al.` di badan teks maupun Daftar Pustaka.
  - **Presisi Spasi Suplemen 1 & 5:** Subbab Level 2 `before=480 / after=240` (2 / 1 spasi), Sub-subbab Level 3 `before=360 / after=240` (1,5 / 1 spasi, non-bold), hapus titik akhir subbab, Caption `480/60` & `60/480` (2 spasi ke teks utama).
  - **Tabel Terbuka 3-Garis (Suplemen 5):** `formatOpenTablesSupplement5` menghapus garis vertikal, menyisakan 3 garis horizontal (`sz="4"`), menyetel `<w:tblHeader/>` & `<w:cantSplit/>`, dan padding 3 pt (`60 twips`) sambil melewatkan tabel tanda tangan/pengesahan tanpa border.
  - **Suplemen 4 & 9 + Kualitas Word:** Tambahan auto-fix nomor enzim (`EC`), `J/mol/K`, `Js-1`, `± 2`, operator statistik (`p<0,05`), penyingkatan penerbit resmi Suplemen 9 di Daftar Pustaka, auto-urut abjad `Kata kunci`/`Keywords`, header mirror genap/gasal di mode Markdown, dan injeksi `<w:updateFields w:val="true"/>` di `word/settings.xml`.
- **LaTeX & Kalkulator TKT:**
  - Menambahkan `\nocite{*}` di [src/engine/latexExporter.ts](src/engine/latexExporter.ts) agar `\printbibliography` di Overleaf tidak kosong.
  - Menghubungkan indikator spesifik 6 domain TKT (Suplemen 3) ke UI [src/components/PptaGuideView.tsx](src/components/PptaGuideView.tsx).

### Fase 5: Penyempurnaan UI/UX, Pratinjau Anotasi Interaktif, & Arsitektur Modular Block Composer
- **Penyederhanaan UI & Pratinjau Interaktif:**
  - Merapikan navigasi dan menghilangkan menu berulang, menambahkan sidebar desktop yang dapat diciutkan, memindahkan panel penjelasan diff ke sisi kanan, serta mengganti tooltip hover ke portal agar tidak terpotong kontainer gulir.
  - Menambahkan pratinjau dokumen beranotasi ([src/components/AnnotatedDocxPreview.tsx](src/components/AnnotatedDocxPreview.tsx)) dan memperbaiki sorotan paragraf dengan *hanging indent* serta navigasi klik-ke-teks.
  - Memperbarui alur **Buat Templat** ([src/components/TemplateBuilderView.tsx](src/components/TemplateBuilderView.tsx)) menjadi 3 tahap penuh (*Pilih Templat -> Isi Naskah -> Pratinjau & Unduh*) dengan draf awal kosong dan pratinjau `.docx` asli langsung di peramban.
- **Arsitektur Modular Block Composer (`pptaBlocks.ts`):**
  - Merefaktor generator dokumen menjadi blok modular independen di [src/engine/pptaBlocks.ts](src/engine/pptaBlocks.ts) yang dirakit secara deterministik oleh `composeBlocksIntoSections` di [src/engine/pptaGenerator.ts](src/engine/pptaGenerator.ts).
  - Menyediakan resep blok terpisah untuk **Skripsi**, **Tesis/Disertasi/Prototipe/Proyek**, **Proposal Kolokium**, dan **Makalah Seminar Hasil**, serta menyiapkan fungsi `generateSingleChapterDocx` untuk fitur ekspor per bab mandiri.
- **Audit & Penyempurnaan XML OOXML Tingkat Lanjut:**
  - Menetapkan `Heading1` (14 pt), `Heading2` (12 pt), dan `Heading3` (12 pt) di `styles.xml` menjadi Times New Roman Bold hitam (`#000000`) dengan `keepNext` dan `keepLines` aktif, serta `widowControl` pada paragraf default.
  - Memasang `keepNext` pada seluruh judul bab, subbab, dan judul tabel, serta `<w:cantSplit/>` pada seluruh baris tabel data agar tidak terpotong antarhalaman.
  - Memastikan jarak header nomor halaman tepat **2,0 cm** (`1134 twips`), paritas halaman genap (`Tim Penguji`) berhadapan dengan halaman ganjil (`Lembar Pengesahan`), kotak `ABSTRAK GRAFIS` tanpa border ganda, dan angka Romawi cache Daftar Isi dihitung secara dinamis.
- **Fleksibilitas Struktur & Penamaan Sampul:**
  - Menjadikan **Sorotan/Highlights**, **Abstrak Grafis/Ringkasan Visual**, dan **Departemen** bersifat opsional sesuai kebutuhan program studi (termasuk penyesuaian bobot pemeriksa di `pptaChecker.ts`).
  - Membersihkan singkatan dalam tanda kurung pada nama Fakultas dan Sekolah (seperti `SSMI`, `SB`, `FTT`, `FISEMA`, `FKGiz`) agar sampul tercetak sesuai kaidah resmi IPB.
- **Pembaruan Menyeluruh Antarmuka & Arsitektur Informasi:**
  - Menyatukan seluruh alat interaktif (*Penyusun Abstrak*, *Penyusun Tabel* dengan catatan kaki bertingkat `a..j`, *Uji Angka & Satuan*, *Pemeriksa Resolusi Gambar*, *Format Sitasi & Penerbit*, dan *Penilaian TKT*) ke dalam menu **Alat Bantu** (`src/components/ToolsHubView.tsx`), serta merapikan **Panduan & Tutorial** menjadi murni dokumentasi 2 kolom dan media panduan.
  - Menerapkan sistem tipografi **Public Sans**, palet kontras terukur berbasis IPB Navy (`#0B2545`), sidebar editorial Deep IPB Navy, tombol taktil `.ts-button`, permukaan kertas `.folio-sheet`, spesimen halaman A4 interaktif (*Sebelum/Sesudah*) pada layar awal **Periksa & Rapikan**, serta cetak biru sampul *live* pada layar pilih templat **Buat Baru**.
  - Menambahkan modal konfirmasi pengosongan draf (pilihan *Kosongkan Bagian Ini Saja* atau *Kosongkan Semua*) serta merapikan pemilihan *Jenis Tugas Akhir* dan *Bahasa* tepat di atas area unggah dokumen.

---

## 2. Peta Arsitektur Engine

| Modul | Tanggung Jawab |
|---|---|
| `src/engine/pptaRules.ts` | Spesifikasi konstanta PPTA 2026 (A4, margin, 15 warna fakultas, 16 templat, Suplemen 3/7/8/9, formatter CSE). |
| `src/engine/xmlUtils.ts` | Utilitas DOM OOXML (`parseXml`, `serializeXml`, `classifyParagraph`, `isListParagraph`, `isInsideTable`). |
| `src/engine/pdfDocxSanitizer.ts` | **Jalur khusus file konversi PDF → Word:** deteksi multi-section PDF, kompensasi indent (`left >= hanging`), sinkronisasi *left tab-stop*, clamp *right tab-stop*, normalisasi tabel. |
| `src/engine/pptaFormatter.ts` | **Engine utama Auto-Formatter** (`.docx` in-place & Markdown → `.docx`), run coalescing, auto-italic `et al.`, tabel terbuka Suplemen 5, Suplemen 4/9, EYD V, & laporan diff. |
| `src/engine/pptaChecker.ts` | Auditor kepatuhan 18 parameter (termasuk pembacaan DPI biner PNG/JPEG & cross-check sitasi ↔ pustaka). |
| `src/engine/pptaBlocks.ts` | Kumpulan blok modular per bagian dokumen, resep per jalur tugas akhir, dan komposer deterministik `composeBlocksIntoSections`. |
| `src/engine/pptaGenerator.ts` | Orkestrator pembuatan dokumen `.docx` untuk 16 templat, post-processing XML (`mirrorMargins` & TOC), serta ekspor 1 bab mandiri (`generateSingleChapterDocx`). |
| `src/engine/latexExporter.ts` | Ekspor paket `.zip` siap kompilasi Overleaf (`biblatex` + `biber`). |
| `src/components/DiffReviewPanel.tsx`, `DocxVisualCompareView.tsx`, & `AnnotatedDocxPreview.tsx` | UI Review perubahan teks/layout/18-parameter, Pratinjau Cetak Side-by-Side `.docx`, dan Pratinjau Anotasi Interaktif. |

---

## 3. Known Bugs, Limitasi, & Backlog Terbuka (Siap untuk Kontributor!)

### Prioritas Tinggi (P0: Belum Diimplementasikan / Belum Dites Penuh)
1. **Belum Diuji pada File `.docx` Microsoft Word Asli (Native):**
   - Seluruh uji lapangan intensif sejauh ini baru menggunakan contoh naskah hasil konversi PDF → Word. Perlu koleksi sampel `.docx` asli buatan mahasiswa (Skripsi, Tesis, Proposal, Laporan dengan TOC Word aktif, equation OMML, footnotes, & tabel kompleks) untuk menguji *edge cases* jalur native.
2. **Penomoran Halaman Mirror In-Place (Romawi → Arab) di `formatDocxToPpta`:**
   - Auto-Formatter saat ini belum membuat/menimpa `word/header*.xml`, `evenAndOddHeaders`, pemisahan section Romawi (`Sorotan`–`Daftar Lampiran`) ke Arab (`I PENDAHULUAN`), maupun `<w:type w:val="oddPage"/>` pada Lembar Pengesahan di file `.docx` eksisting.
3. **Embed Watermark Resmi IPB (Opacity 50%, Sisi Kiri) ke `.docx`:**
   - Kebijakan Digital-First PPTA 2026 mewajibkan watermark resmi IPB (`https://ipb.link/pengesahan-tugasakhir`) di sisi kiri setiap lembar. Saat ini opsi *Digital Watermark* di UI baru bersifat pratinjau visual dan belum ditanam ke `word/header*.xml` pada file output.
4. **Penyesuaian Detail `ta_kelompok` di Generator:**
   - Resep `kolokium_sempro` dan `makalah_semhas` sudah terpisah di `pptaBlocks.ts`. Khusus `ta_kelompok`, array `groupMembers` saat ini baru diterapkan di halaman Sampul (belum mengubah Pernyataan *"kami"*, multi-Kaprodi, dan `RIWAYAT HIDUP (MAHASISWA 1..n)`).

### Prioritas Menengah (P1: Verifikasi Buku Utama & Peningkatan Kualitas)
5. **Tipe Daftar Pustaka Khusus PPTA Bab VII §7.2.5 (Menunggu Web `dtptp.ipb.ac.id` Normal):**
   - Karena portal buku utama `dtptp.ipb.ac.id/ppta-ipb/` sempat down saat penyusunan spesifikasi, aturan detail untuk **Paten**, **Peraturan Perundang-undangan (`Permen`, UU, PP)**, **Koran cetak/online**, **Dataset**, **Software**, **Preprint**, dan **Peta** belum terverifikasi dari buku utama (termasuk keterbatasan yang juga tercatat pada `bennyistanto/csl-ipb`, seperti bug titik pada domain `Tirto.id → Tirtoid` dan format jumlah halaman total buku `525 hlm`).
6. **Inkonsistensi Internal Resmi IPB (Perlu Konfirmasi Kampus / Toggle Opsi):**
   - Batas penulis sebelum *et al.* di Daftar Pustaka: Bab VII §7.2.1.1 & contoh `.dotx` = **5 penulis**, sedangkan Suplemen 8 = **10 penulis** (saat ini mesin mengikuti **5 penulis** sesuai Bab VII & `.dotx`).
   - Jarak header nomor halaman dari atas: teks pedoman = **2 cm**, XML 18 `.dotx` resmi = **1,27 cm (`720 twips`)**.
7. **Peningkatan Detail Auto-Formatter:**
   - Auto-*Title Case* untuk judul Subbab/Sub-subbab (dengan daftar pengecualian singkatan/nama ilmiah agar tidak merusak `DNA`, `IPB`, *Oryza sativa*).
   - Auto-format catatan kaki tabel (paragraf tepat di bawah tabel) menjadi TNR `10 pt` + jarak 3 pt (`before="60"`).
   - Auto-format `ABSTRACT` / `SUMMARY` berbahasa asing menjadi *italic* dan memastikan `sp.`/`spp.` tetap tegak.
   - Pengurutan abjad otomatis paragraf di dalam `DAFTAR PUSTAKA` (hati-hati terhadap paragraf multi-run & catatan kaki).
   - Gaya `biblatex` CSE 9th yang lebih mendekati IPB di `latexExporter.ts` (saat ini masih `style=authoryear` standar + `\nocite{*}`).

### Prioritas Rendah / Hygiene (P2)
8. **Tombol UI Ekspor Per Bab Mandiri:**
   - Fungsi `generateSingleChapterDocx` di `src/engine/pptaGenerator.ts` sudah siap digunakan; tinggal menambahkan tombol unduh per bab di UI Buat Templat.
9. **Automated Test Suite (`scripts/test-engine.ts`):**
   - `package.json` memiliki skrip `"test:engine": "tsx scripts/test-engine.ts"` namun folder `scripts/` belum ada. Sangat disarankan membuat *golden test suite* yang menjalankan `checkDocxCompliance` dan `formatDocxToPpta` pada **18 templat `.dotx` resmi IPB** serta sampel dokumen nyata.
9. **Menghubungkan Dead Code ke UI:**
   - `injectPptaTableIntoExistingDocx` di `src/engine/abstractAndTableGen.ts` dan lampiran `data.tables` di `TemplateBuilderView.tsx` sudah ada di engine tapi belum memiliki tombol UI.
10. **Optimasi Ukuran Repo & Bundle:**
    - `public/video/` (~18,8 MB) dan `public/audio/` (~11,2 MB) masuk langsung ke Git; pertimbangkan Git LFS atau CDN/Release asset.
    - Bundle JS utama ~1 MB (`docx` + `docx-preview` + `jszip`) bisa di-code-split via dynamic `import()` per tab.
    - API terjemahan di `src/engine/translator.ts` memakai endpoint Google GTX tidak resmi (rentan rate-limit/CORS).

---

## 4. Panduan Singkat Kontributor

### Menjalankan Secara Lokal
```bash
cd ipb-auto-ppta
npm install
npm run dev       # Jalankan dev server Vite (pakai --port 5180 jika 5173 terpakai)
npm run build     # Wajib lulus TypeScript check (tsc -b) + Vite production build
```

### Aturan Main Sebelum Membuka Pull Request
1. **Jangan campur heuristik PDF ke engine native:** Semua aturan kompensasi file konversi PDF → Word **wajib** masuk ke `src/engine/pdfDocxSanitizer.ts` dan dikunci di belakang `pdfInfo.isPdfConverted`.
2. **Jangan pernah meratakan (`flatten`) `<w:r>` secara sembarangan:** Modifikasi teks pada `.docx` harus mempertahankan format inline (*italic* nama ilmiah, superskrip, subskrip, persamaan matematika, gambar, dan `Courier New`).
3. **Verifikasi visual wajib:** Selalu cek hasil perubahan pada tab **Preview Print (`.docx`) Side-by-Side** dan buka file hasil unduhan di Microsoft Word sebelum merge.
4. **Rujuk spesifikasi tunggal:** Pastikan setiap aturan baru tercatat dan sesuai dengan [PEDOMAN_RULES_PPTA_IPB_2026.md](../PEDOMAN_RULES_PPTA_IPB_2026.md).
