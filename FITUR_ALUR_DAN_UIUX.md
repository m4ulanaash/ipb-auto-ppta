# Dokumentasi Fitur, Alur Pengguna, dan Sistem UI/UX

Dokumen ini merangkum seluruh fitur aktif, alur penggunaan (*user flow*), serta arsitektur antarmuka dan pengalaman pengguna (UI/UX) pada **IPB Auto PPTA (Edisi 2026)** per versi repositori terkini.

---

## 1. Struktur Navigasi Utama

Aplikasi menggunakan struktur **4 ruang kerja utama** pada bilah samping (*sidebar*) yang terpisah tegas berdasarkan tujuan pengguna:

| Menu Utama | Komponen Inti | Fokus Tugas Pengguna |
|---|---|---|
| **Periksa & Rapikan** | `DocumentWorkbenchView.tsx`, `AnnotatedDocxPreview.tsx`, `DiffReviewPanel.tsx`, `DocxVisualCompareView.tsx` | Mengunggah naskah yang sudah ada, memeriksa kepatuhan 18 parameter PPTA 2026, memperbaiki otomatis, dan meninjau perbedaan cetak sebelum-sesudah. |
| **Buat Baru** | `TemplateBuilderView.tsx`, `GeneratedDocxPreviewModal.tsx`, `pptaBlocks.ts`, `pptaGenerator.ts` | Menyusun naskah tugas akhir dari awal secara bertahap (Word `.docx` atau paket LaTeX Overleaf `.zip`). |
| **Alat Bantu** | `ToolsHubView.tsx`, `AbstractTableStudioView.tsx`, `PptaGuideView.tsx` | Menggunakan 6 alat bantu interaktif secara terpisah (abstrak, tabel, satuan SI, resolusi gambar, sitasi/penerbit, dan penilaian TKT). |
| **Panduan & Tutorial** | `GuideHubView.tsx`, `PptaGuideView.tsx`, `TutorialView.tsx` | Membaca ringkasan pedoman PPTA 2026 dalam tata letak dokumentasi 2 kolom serta menyimak video dan audio panduan 6 bab. |

---

## 2. Daftar Lengkap Fitur dan Alur Pengguna

### 2.1. Periksa & Rapikan (`DocumentWorkbenchView`)

#### Fitur Tersedia
1. **Pemilihan Acuan Sebelum Unggah:** Dropdown **Jenis Tugas Akhir** (16 templat dalam 5 kategori) dan **Bahasa** (`Indonesia` / `English`) tampil langsung di atas area unggah, disertai panel lipat **Spasi & Margin** (`1,0 / 1,5 / 2,0 spasi` dan `Bolak-balik 4-3-3-3 cm / Satu muka / Simetris 3-3-3-3 cm`).
2. **Dua Mode Masukan:**
   - **Berkas Word (`.docx`):** Mendukung klik pilih berkas maupun seret-lepas (*drag-and-drop*), serta tombol uji cepat **Draf Belum Rapi** dan **Draf Standar**.
   - **Tempel Teks (`.txt` / `.md`):** Mengubah teks mentah atau Markdown langsung menjadi berkas `.docx` berformat PPTA, dilengkapi tombol **Isi Contoh**.
3. **Spesimen Halaman A4 Interaktif (Layar Awal):** Pratinjau contoh halaman A4 dengan sakelar **Sebelum / Sesudah** agar pengguna memahami transformasi format sebelum mengunggah naskah.
4. **Pemeriksaan 18 Parameter Otomatis (`pptaChecker.ts`):** Mencakup ukuran kertas A4, margin bolak-balik (*mirror margins*), jenis dan ukuran huruf, spasi dan indentasi paragraf, hierarki judul bab/subbab, struktur wajib templat, deklarasi AI dan Hak Cipta IPB, panjang judul sampul, Sorotan & Abstrak Grafis (opsional sesuai prodi), panjang dan cetak miring abstrak bahasa asing, sitasi CSE edisi ke-9, sinkronisasi daftar pustaka, satuan SI (Suplemen 4), caption tabel/gambar, penomoran halaman, bahasa baku ilmiah EYD V, dan resolusi gambar tertanam minimal 300 DPI.
5. **Pratinjau Dokumen Beranotasi (`AnnotatedDocxPreview.tsx`):**
   - Sisi kiri merender halaman `.docx` asli menggunakan `docx-preview` lengkap dengan sorotan warna langsung pada paragraf bermasalah (merah untuk perlu diperbaiki, kuning untuk peringatan), *tooltip* melayang saat kursor diarahkan, garis bantu margin, kontrol zoom (`Fit`, `75%`, `100%`, `+`/`-`), navigasi halaman, dan mode layar penuh.
   - Sisi kanan menampilkan cincin skor kepatuhan (`ScoreRing`), filter temuan (`Temuan`, `Perlu Diperbaiki`, `Peringatan`, `Lulus`, `Semua`), serta navigasi lompat antar-titik kesalahan (`< X titik >`).
6. **Perbaikan Otomatis In-Place (`pptaFormatter.ts` & `pdfDocxSanitizer.ts`):**
   - Jalur terpisah otomatis untuk dokumen Word asli dan dokumen hasil konversi PDF ke Word.
   - 8 opsi perbaikan selektif yang dapat dinyalakan atau dimatikan lewat laci **Opsi Perbaikan** (sitasi CSE, satuan SI, EYD V, judul bab, judul tabel/gambar, tabel terbuka 3 garis, singkatan penerbit, dan spasi ganda).
7. **Review Perubahan & Banding Cetak Side-by-Side (`DiffReviewPanel.tsx` & `DocxVisualCompareView.tsx`):**
   - Tab **Preview Print Side-by-Side** (kiri berkas asli, kanan hasil perbaikan) dengan sinkronisasi gulir terkunci per halaman, sorotan perubahan teks dan format, serta panel inspektor detail di sisi kanan saat sorotan diklik.
   - Tab **Perubahan Teks**, **Layout & Format**, dan **Status 18 Parameter**, tombol **Unduh Hasil (.docx)**, ekspor log `.txt`, serta tombol **Kembali ke File Asli**.

#### Alur Pengguna (Periksa & Rapikan)
```mermaid
flowchart LR
    A["Pilih Jenis Tugas Akhir & Bahasa"] --> B["Unggah .docx atau Tempel Teks"]
    B --> C["Pratinjau Beranotasi & Daftar 18 Parameter"]
    C --> D["Klik Titik Temuan / Atur Opsi Perbaikan"]
    D --> E["Klik Rapikan Otomatis"]
    E --> F["Review Diff Side-by-Side & Inspektor Kanan"]
    F --> G["Unduh .docx Hasil atau Kembali ke Asli"]
```

---

### 2.2. Buat Baru (`TemplateBuilderView`)

#### Fitur Tersedia
1. **Alur Wizard 3 Tahap Penuh:**
   - **Tahap 1 (Pilih Templat):** Daftar 16 templat dalam 5 kelompok (Skripsi/Tesis/Disertasi, Prototipe, Proyek, Tugas Akhir Berkelompok, Kolokium & Seminar) plus pilihan bahasa `Indonesia` / `English`, didampingi panel kanan *sticky* berisi **miniatur sampul IPB langsung**, ringkasan jenis abstrak/ringkasan, **susunan bab otomatis**, tombol **Lanjut Isi Naskah**, dan tombol **Unduh Templat Kosong (.docx)**.
   - **Tahap 2 (Isi Naskah):** Navigasi 6 bagian di sisi kiri (**Identitas & Sampul**, **Pengesahan & AI**, **Abstrak/Ringkasan & Sorotan**, **Bab & Tabel**, **Daftar Pustaka**, **Riwayat Hidup**) dengan indikator ceklis otomatis berdasarkan konten aktual.
   - **Tahap 3 (Pratinjau & Unduh):** Pratinjau dokumen Word `.docx` asli di dalam halaman (`GeneratedDocxPreviewModal.tsx`) dengan kontrol zoom, navigasi halaman, garis bantu margin, serta tombol unduh **Word (`.docx`)** dan **LaTeX Overleaf (`.zip`)**.
2. **Draf Bersih & Kontrol Keamanan Data:**
   - Draf baru selalu dimulai kosong (termasuk isi subbab, Sorotan, dan Abstrak Grafis yang bersifat opsional).
   - Simpan otomatis lokal di `localStorage`, dilengkapi tombol **Simpan** dan **Muat** berkas `.json`, tombol **Isi Data Contoh**, serta tombol **Kosongkan...** yang membuka **modal konfirmasi** dengan pilihan **Kosongkan Bagian Ini Saja** atau **Kosongkan Semua Bagian**.
3. **Arsitektur Generator Modular (`pptaBlocks.ts` & `pptaGenerator.ts`):**
   - Setiap komponen dokumen dibangun sebagai blok independen (`Cover`, `Declaration`, `Copyright`, `Highlights`, `GraphicalAbstract`, `AbstractPaired`, `Summary`, `Examiners`, `Approval`, `Preface`, `Toc`, `IllustrationLists`, `Chapter`, `References`, `Appendices`, `Biography`) dan digabung secara deterministik oleh `composeBlocksIntoSections`.
   - Resep blok otomatis menyesuaikan jenis naskah (Skripsi, Tesis/Disertasi/Prototipe/Proyek, Proposal Kolokium, dan Makalah Seminar Hasil).
   - Kepatuhan XML OOXML: `Heading1` (14 pt), `Heading2` (12 pt), `Heading3` (12 pt) di `styles.xml` bertipografi Times New Roman Bold hitam dengan `keepNext` dan `keepLines`; `widowControl` aktif; baris tabel data memiliki `cantSplit` dan `tblHeader`; jarak nomor halaman header 2,0 cm; paritas halaman genap (`Tim Penguji`) dan ganjil (`Lembar Pengesahan`); Daftar Isi tanpa titik-titik dengan angka Romawi terhitung dinamis; serta nama Fakultas/Sekolah bersih tanpa singkatan dalam kurung dan kolom Departemen opsional.
   - Tersedia fungsi `generateSingleChapterDocx` di lapisan engine sebagai fondasi fitur ekspor per bab mandiri.
4. **Dukungan Pustaka & Terjemahan:** Pencarian otomatis metadata artikel via DOI atau judul (Crossref API), impor/ekspor BibTeX (`.bib`), dan terjemahan otomatis ID/EN untuk judul, abstrak, kata kunci, dan sorotan.

#### Alur Pengguna (Buat Baru)
```mermaid
flowchart LR
    A["Tahap 1: Pilih Templat & Bahasa (Lihat Cetak Biru Sampul)"] --> B["Tahap 2: Isi 6 Bagian Naskah"]
    B --> C["Simpan/Muat .json atau Kosongkan via Modal Konfirmasi"]
    B --> D["Tahap 3: Pratinjau Word Utuh"]
    D --> E["Unduh Word (.docx) atau LaTeX Overleaf (.zip)"]
```

---

### 2.3. Alat Bantu (`ToolsHubView`)

Seluruh alat interaktif disatukan dalam tata letak 2 kolom (daftar alat di kiri, ruang kerja fokus di kanan) dan terbagi menjadi dua kelompok:

#### Kelompok Penyusun Konten
1. **Penyusun Abstrak (`AbstractTableStudioView`, mode `abstract`):**
   - Form 5 komponen (Latar Belakang, Tujuan, Metode, Hasil, Implikasi) yang mulai kosong dengan tombol **Isi Contoh** dan ikon hapus (`Trash2`).
   - Penghitung batas 200 kata, ekstraksi dan pengurutan kata kunci otomatis sesuai abjad, pratinjau kertas `.folio-sheet`, terjemahan otomatis ID/EN (cetak miring), ringkasan poin sorotan opsional, tombol **Salin Teks**, **Kirim ke Buat Baru**, dan **Unduh Word (.docx)**.
2. **Penyusun Tabel (`AbstractTableStudioView`, mode `table`):**
   - Editor tabel terbuka 3 garis horizontal yang mulai kosong (3 kolom x 2 baris) dengan dropdown **Isi Contoh...** (Statistik, Evaluasi Model, Data Ekonomi), tombol **Tempel dari Excel / CSV**, ikon hapus (`Trash2`), perataan per kolom (kiri/tengah/kanan), tambah/hapus baris dan kolom, **Sumber Tabel**, serta **Catatan Kaki** bertingkat (`a, b, c, ...` via tombol **+ Tambah catatan**).
   - Pratinjau tabel di atas alas kertas `#ebf0f7` dengan tombol **Salin Tabel** (salin kaya HTML+teks siap tempel ke Word/Google Docs) dan **Unduh Word (.docx)**.

#### Kelompok Pemeriksa & Format
3. **Uji Angka & Satuan (`PptaGuideView`, topik `tool-si`):**
   - Area teks mulai kosong dengan tombol **Lihat Kaidah**, **Isi Contoh**, dan ikon hapus. Menampilkan daftar temuan serta hasil perbaikan otomatis yang dapat disalin langsung.
4. **Pemeriksa Resolusi Gambar (`PptaGuideView`, topik `tool-dpi`):**
   - Penghitung panjang judul gambar/visual (maksimal 6 kata inti) dan area unggah berkas PNG/JPG terpusat. Menampilkan status kelayakan 300 DPI, dimensi piksel, ukuran berkas, estimasi DPI pada lebar 14 cm dan 10 cm, serta pratinjau gambar.
5. **Format Sitasi & Penerbit (`PptaGuideView`, topik `tool-citation`):**
   - Terbagi menjadi dua mode terpisah agar tidak menumpuk: **Buat Sitasi** (mulai kosong, pencarian DOI/judul otomatis, tombol **Isi Contoh** dan ikon hapus di bilah atas yang terpisah dari tombol **Salin Daftar Pustaka**) dan **Kamus Penerbit** (pencarian cepat daftar singkatan resmi penerbit).
6. **Penilaian TKT Prototipe (`PptaGuideView`, topik `tool-trl`):**
   - Pilihan 6 domain teknologi, daftar centang indikator TKT Level 1 sampai 9, indikator capaian level saat ini, bilah progres, dan tombol reset.

---

### 2.4. Panduan & Tutorial (`GuideHubView`)

Tata letak dokumentasi 2 kolom yang sepenuhnya bebas dari formulir interaktif, dibagi menjadi dua kelompok:

1. **Panduan Penulisan:**
   - **Tata Letak & Tipografi:** Tabel spesifikasi ringkas (Kertas & Margin, Tipografi & Bab, Ketentuan 2026).
   - **Warna Sampul Fakultas:** Grid warna sampul cetak resmi seluruh Fakultas dan Sekolah IPB (bersih tanpa singkatan dalam kurung) dilengkapi kotak pencarian cepat.
   - **Kaidah Angka & Satuan:** Tabel perbandingan penulisan keliru vs benar disertai tautan lompat langsung ke *Uji Angka & Satuan* di menu **Alat Bantu**.
   - **Tabel, Gambar, & Sitasi:** Ringkasan aturan tabel terbuka, standar gambar 300 DPI, unduhan langsung file gaya sitasi `.csl` resmi IPB (Bahasa Indonesia & Bahasa Inggris) untuk Zotero/Mendeley, serta tabel penulisan nama pengarang mancanegara.
2. **Tutorial (`TutorialView.tsx`):**
   - Mode **Video Panduan** (pemutar 1080p dengan kontrol khusus, percepatan 0,75x sampai 2x, tombol `-10 dtk`/`+10 dtk`, layar penuh, dan daftar bab yang dapat diklik untuk melompat ke menit tertentu) serta mode **Audio Panduan** (6 bab dengan pemutar mini mengambang lintas menu).
   - Dilengkapi tombol **Unduh Video** (`.mp4`) dan **Unduh Audio** (`.mp3`), serta tautan lompat ke fitur terkait pada setiap bab.

---

## 3. Sistem Desain dan Prinsip UI/UX

Antarmuka disusun berdasarkan prinsip **editorial academic workspace** (mengadopsi arahan **Taste Skill 2.6**: pola `folio` + `workspace`) dengan standar visual berikut:

### 3.1. Palet Warna Terukur
Seluruh warna dasar dan kontras diukur menggunakan palet berbasis IPB Navy (`#0B2545`):

| Token / Peran | Nilai Warna | Penggunaan |
|---|---|---|
| `--p-bg` (Dasar Kanvas) | `#f7faff` | Latar belakang utama ruang kerja. |
| `--p-surface` (Permukaan Reses) | `#ebf0f7` | Alas meja pratinjau dokumen, segmen tab non-aktif, dan area fokus kertas. |
| `--p-card` (Panel Konten) | `#ffffff` | Kartu formulir, panel daftar, dan bilah atas. |
| `--p-ink` (Tinta Utama) | `#1b1e23` | Judul, teks isi utama, dan label aktif (kontras 15,97:1). |
| `--p-muted` (Tinta Sekunder) | `#4c5056` | Keterangan pendukung dan navigasi non-aktif (kontras 7,75:1). |
| `--p-accent` (Identitas Utama) | `#0b2545` | Sidebar editorial Deep IPB Navy, tombol aksi utama (`.ts-button`), dan status terpilih. |
| `--p-teal` (Aksen Validasi) | `#0f766e` | Status lulus, hasil perbaikan, terjemahan, dan tombol salin utama. |
| `--p-line` (Garis Pemisah) | `rgba(27, 30, 35, 0.11)` | Garis tipis `1px` antarpanel dan tabel tanpa border abu-abu pekat. |
| Status Peringatan / Kesalahan | Amber & Rose lembut | Khusus sorotan temuan kesalahan, peringatan, dan aksi hapus destruktif. |

### 3.2. Tipografi
- **Antarmuka Utama:** `Public Sans` (bobot 400, 500, 600, 700) dengan *letter-spacing* natural, angka tabular (`tabular-nums`) untuk skor/halaman/penghitung kata, dan judul bergaya *sentence case* tanpa label kapital lebar (*uppercase tracking*).
- **Pratinjau Dokumen Akademik:** `Times New Roman` dengan fallback `Newsreader` (`.font-ppta`) khusus pada spesimen A4, pratinjau abstrak, pratinjau tabel, dan miniatur sampul.

### 3.3. Hirarki Permukaan dan Interaksi
- **Panel diam tetap rata:** Kartu formulir dan navigasi menggunakan garis tipis `1px` tanpa bayangan berlebih agar tampilan tenang.
- **Elevasi khusus untuk dokumen dan overlay:** Bayangan fisik (`.folio-sheet`) hanya diterapkan pada kertas pratinjau dokumen/tabel serta modal/tooltip melayang (`createPortal` ke `document.body`) agar dokumen selalu menjadi titik fokus paling kontras.
- **Tombol taktil (`.ts-button`):** Aksi primer memakai efek bevel halus di tepi atas dan umpan balik tekan saat diklik.
- **Keamanan aksi destruktif:** Seluruh form mulai dalam kondisi kosong (disediakan tombol **Isi Contoh**), tombol hapus (`Trash2`) dipisahkan dari tombol salin/simpan utama, dan pengosongan draf di **Buat Baru** dilindungi modal konfirmasi pilihan parsial vs menyeluruh.
- **Bahasa antarmuka:** Menggunakan bahasa Indonesia formal, ringkas, tanpa em dash, tanpa subteks berulang, dan tanpa istilah teknis internal yang tidak diperlukan pengguna akhir.
- **Responsif lintas perangkat:** Pada layar desktop tersedia sidebar Deep IPB Navy yang dapat diciutkan (`PanelLeftClose` / `PanelLeftOpen`) serta pintasan berkas aktif di bilah atas; pada layar mobile navigasi berubah menjadi bilah atas ringkas dan dropdown pemilih topik/alat.
