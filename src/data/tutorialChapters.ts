export type TutorialTargetTab = 'checker' | 'formatter' | 'template' | 'studio' | 'guide';

export interface TutorialChapter {
  id: string;
  number: string;
  title: string;
  subtitle: string;
  targetTab: TutorialTargetTab;
  targetTabLabel: string;
  audioSrc: string;
  durationSec: number;
  steps: { title: string; detail: string }[];
  proTip: string;
  transcript: string;
}

export const FULL_TUTORIAL_AUDIO_URL = '/audio/Tutorial_Lengkap_IPB_Auto_PPTA_2026.mp3';
export const FULL_TUTORIAL_VIDEO_URL = '/video/Tutorial_Lengkap_IPB_Auto_PPTA_2026.mp4';

export const TUTORIAL_CHAPTERS: TutorialChapter[] = [
  {
    id: '01-pengenalan',
    number: '01',
    title: 'Pengenalan IPB Auto PPTA 2026',
    subtitle: 'Gambaran umum aplikasi, privasi 100% lokal di browser, dan jalur kerja cepat.',
    targetTab: 'checker',
    targetTabLabel: 'Buka Halaman Awal',
    audioSrc: '/audio/01-pengenalan.mp3',
    durationSec: 70,
    steps: [
      {
        title: 'Kenali 3 Grup Menu di Sidebar Kiri',
        detail: 'Dokumen (Auto-Checker & Auto-Formatter), Penyusunan (Template Builder & Abstrak-Tabel), dan Referensi (Panduan Suplemen & Tutorial Audio).',
      },
      {
        title: 'Privasi 100% Lokal di Browser',
        detail: 'Seluruh pemeriksaan dan pemformatan file .docx berlangsung langsung di browser tanpa mengirim naskah tugas akhir ke server eksternal.',
      },
      {
        title: 'Pilih Jalur Sesuai Kondisi Drafmu',
        detail: 'Baru mulai dari nol → buka Template Builder. Draf .docx sudah ada → buka Auto-Checker. Butuh abstrak/tabel cepat → buka Abstrak & Tabel.',
      },
    ],
    proTip: 'Kamu bisa menyalakan audio di sini lalu klik tombol "Praktik Langsung" — Mini Audio Player akan tetap berjalan di pojok kanan bawah saat kamu mencoba fiturnya!',
    transcript:
      'Halo! Selamat datang di panduan audio IPB Auto PPTA edisi 2026. Aplikasi ini dirancang khusus untuk membantu mahasiswa IPB University menyiapkan naskah tugas akhir, mulai dari kolokium, seminar hasil, skripsi, tesis, disertasi, sampai prototipe dan proyek, sesuai Suplemen 1–9 Pedoman Penyajian Tugas Akhir IPB terbaru. Seluruh file Word kamu diproses 100% secara lokal langsung di browser, jadi data penelitian dan naskahmu tetap aman. Di sisi kiri layar terdapat menu utama yang dikelompokkan dalam tiga bagian: Dokumen, Penyusunan, dan Referensi.',
  },
  {
    id: '02-auto-checker',
    number: '02',
    title: 'Auto-Checker (18 Parameter) & 1-Klik Auto-Fix',
    subtitle: 'Audit otomatis margin, tipografi, AI, Abstrak 200 kata, EYD V, satuan SI, dan 300 DPI.',
    targetTab: 'checker',
    targetTabLabel: 'Praktik di Auto-Checker',
    audioSrc: '/audio/02-auto-checker.mp3',
    durationSec: 88,
    steps: [
      {
        title: '1. Atur Acuan Pemeriksaan (Panel Kanan)',
        detail: 'Pilih 1 dari 16 templat (Skripsi, Tesis, Kolokium, Semhas, Prototipe, dll.), bahasa ID/EN, spasi 1.0, dan Mirror Margins 4-3-3-3 cm.',
      },
      {
        title: '2. Unggah File .docx atau Coba Demo',
        detail: 'Seret file .docx drafmu ke area unggah, atau klik "Coba Sampel Bermasalah" untuk melihat simulasi audit 18 parameter.',
      },
      {
        title: '3. Tinjau Laporan & Filter Pelanggaran',
        detail: 'Gunakan filter Gagal / Peringatan / Lulus untuk melihat detail temuan seperti EYD V (analisa → analisis), satuan SI (20oC → 20 °C), sitasi CSE, hingga resolusi gambar <300 DPI.',
      },
      {
        title: '4. Klik "Auto-Fix Pelanggaran" & Download',
        detail: 'Perbaiki mayoritas pelanggaran format, sitasi, satuan SI, dan kata baku EYD V dalam 1 klik, lalu unduh file .docx hasil perbaikan.',
      },
    ],
    proTip: 'Setelah upload di Auto-Checker, file .docx otomatis tersinkron ke tab Auto-Formatter (ditandai titik hijau di sidebar) tanpa perlu upload ulang.',
    transcript:
      'Bab dua: menggunakan Auto-Checker 18 parameter. Atur Acuan Pemeriksaan di panel kanan, lalu seret file draf Word (.docx) ke kotak unggah di sebelah kiri atau klik Coba Sampel Bermasalah. Sistem akan membedah isi file Word berdasarkan 18 parameter resmi PPTA: kertas A4, Times New Roman, deklarasi AI, batas abstrak 200 kata, angka & satuan SI Suplemen 4, sitasi CSE, kata baku EYD V, serta resolusi gambar minimal 300 DPI. Klik Auto-Fix Pelanggaran untuk memperbaiki otomatis dalam satu klik lalu unduh hasilnya.',
  },
  {
    id: '03-auto-formatter',
    number: '03',
    title: 'Auto-Formatter Naskah (.docx & Markdown)',
    subtitle: 'Rapikan draf mentah dengan kontrol penuh tiap opsi perbaikan tanpa merusak gambar & tabel.',
    targetTab: 'formatter',
    targetTabLabel: 'Praktik di Auto-Formatter',
    audioSrc: '/audio/03-auto-formatter.mp3',
    durationSec: 79,
    steps: [
      {
        title: '1. Gunakan File Tersinkron atau Pilih Mode Input',
        detail: 'Jika sebelumnya sudah upload di Checker, file langsung siap diformat. Kamu juga bisa upload .docx/.md/.txt baru atau pilih tab "Paste Teks / Markdown".',
      },
      {
        title: '2. Centang Opsi Perbaikan Selektif',
        detail: 'Aktifkan perbaikan yang diinginkan: Sitasi CSE, Angka & Satuan SI, Auto-Fix Kata Baku EYD V, Normalisasi Judul Bab (hapus awalan BAB), Caption Tabel/Gambar, dan Spasi Ganda.',
      },
      {
        title: '3. Klik "Format Sekarang ke PPTA IPB 2026"',
        detail: 'Bandingkan skor kepatuhan Sebelum → Sesudah beserta ringkasan jumlah perbaikan per kategori, lalu klik Download .docx Hasil Format.',
      },
    ],
    proTip: 'Saat memformat file .docx langsung (OOXML), gambar, tabel, rumus matematika, dan blok kode Courier New tetap dipertahankan aman.',
    transcript:
      'Bab tiga: merapikan naskah dengan Auto-Formatter. File .docx yang kamu cek di Auto-Checker otomatis tersinkron ke sini tanpa perlu upload ulang. Tersedia dua mode masukan: Upload File (.docx/.md/.txt) dan Paste Teks/Markdown. Di panel kanan, centang opsi perbaikan otomatis secara selektif: sitasi CSE, satuan SI, kata baku EYD V, penghapusan kata BAB, perapian caption, dan spasi ganda. Klik Format Sekarang untuk melihat perbandingan skor sebelum dan sesudah lalu unduh hasilnya.',
  },
  {
    id: '04-template-builder',
    number: '04',
    title: 'Template Builder (16 Templat Word & Overleaf)',
    subtitle: 'Susun tugas akhir dari nol dengan Live TOC Word, Crossref DOI, Backup .json, dan ekspor LaTeX.',
    targetTab: 'template',
    targetTabLabel: 'Praktik di Template Builder',
    audioSrc: '/audio/04-template-builder.mp3',
    durationSec: 115,
    steps: [
      {
        title: '1. Sampul & Templat (16 Pilihan)',
        detail: 'Pilih jenis tugas akhir (Skripsi, Tesis, Disertasi, Prototipe, Proyek, Kelompok, Kolokium Sempro, atau Makalah Semhas), bahasa ID/EN, mode Digital atau Sampul Warna Fakultas 2026.',
      },
      {
        title: '2. Pengesahan & Deklarasi AI 2026',
        detail: 'Atur status penggunaan AI (wajib PPTA 2026) dan isi nama pembimbing, penguji, serta Kaprodi/Pejabat sesuai tata letak resmi lembar pengesahan.',
      },
      {
        title: '3. Sorotan, Abstrak & Ringkasan',
        detail: 'Isi Sorotan (≤100 karakter/poin), judul Abstrak Grafis (≤6 kata inti), Abstrak ≤200 kata + tombol Auto-Translate ID↔EN, serta Ringkasan/Summary untuk Tesis/Disertasi/Prototipe/Proyek.',
      },
      {
        title: '4. Bab & 5. Pustaka (Crossref DOI / BibTeX)',
        detail: 'Edit struktur bab/subbab, lalu paste DOI atau judul paper di kotak Crossref API untuk langsung jadi daftar pustaka CSE 9th (atau Import/Export .bib).',
      },
      {
        title: '5. Backup .json, Download .docx atau LaTeX .zip',
        detail: 'Gunakan Backup .json agar data aman saat pindah laptop. Unduh .docx (sudah include Live TOC Word) atau LaTeX .zip siap upload ke Overleaf.',
      },
    ],
    proTip: 'Saat membuka file .docx hasil Template Builder di Microsoft Word, klik "Yes" pada pop-up Update Fields agar Daftar Isi (Live TOC) otomatis mengisi nomor halaman.',
    transcript:
      'Bab empat: menyusun naskah dari nol menggunakan 16 Template Builder. Semua isian tersimpan otomatis dan bisa dicadangkan lewat Backup .json. Langkah 1 Sampul: pilih templat termasuk Kolokium dan Semhas. Langkah 2 Pengesahan: atur deklarasi AI dan nama pembimbing. Langkah 3 Abstrak: isi Sorotan, Abstrak Grafis, Abstrak 200 kata dengan Auto-Translate, serta Ringkasan. Langkah 4 Bab: susun bab dan subbab. Langkah 5 Pustaka: tempel DOI di kotak Crossref atau impor BibTeX. Lihat pratinjau A4 di kanan, lalu unduh Word .docx (Live TOC) atau paket LaTeX .zip untuk Overleaf.',
  },
  {
    id: '05-abstrak-tabel',
    number: '05',
    title: 'Studio Abstrak Bilingual & Tabel Suplemen 5',
    subtitle: 'Rangkai abstrak 5 komponen, terjemahkan otomatis ID↔EN, dan salin tabel terbuka langsung ke Word.',
    targetTab: 'studio',
    targetTabLabel: 'Praktik di Abstrak & Tabel',
    audioSrc: '/audio/05-abstrak-tabel.mp3',
    durationSec: 85,
    steps: [
      {
        title: '1. Generator Abstrak 5 Komponen + Auto-Translate',
        detail: 'Isi Latar Belakang, Tujuan, Metode, Hasil Utama, dan Implikasi. Sistem merangkai paragraf ≤200 kata, menyortir keyword abjad, dan menyediakan tombol Auto-Translate ID↔EN.',
      },
      {
        title: '2. Kirim ke Template atau Download .docx Abstrak',
        detail: 'Hasil abstrak bilingual (ID + EN italic) bisa langsung dikirim ke Template Builder dalam 1 klik atau diunduh sebagai file .docx terpisah.',
      },
      {
        title: '3. Generator Tabel Terbuka (Suplemen 5)',
        detail: 'Pindah ke tab "Tabel Terbuka (Suplemen 5)". Klik "Paste dari Excel / CSV" untuk langsung menempel data dari Excel, Google Sheets, atau SPSS.',
      },
      {
        title: '4. Salin Tabel Langsung ke Microsoft Word',
        detail: 'Atur perataan tiap kolom, isi sumber & catatan kaki superskrip, lalu klik "Salin Tabel Langsung dari Preview" dan tekan Ctrl+V di Word (atau download .docx tabel).',
      },
    ],
    proTip: 'Fitur "Salin Tabel Langsung dari Preview" sudah dioptimasi khusus untuk Word dengan margin & indent reset (0 cm) supaya tidak berantakan saat ditempel di paragraf PPTA.',
    transcript:
      'Bab lima: menggunakan Studio Abstrak dan Generator Tabel Suplemen 5. Di tab pertama, isi lima komponen wajib abstrak PPTA: latar belakang, tujuan, metode, hasil, dan implikasi. Sistem merangkainya otomatis di bawah 200 kata, menyarankan kata kunci urut abjad, dan menyediakan Auto-Translate ID↔EN. Di tab kedua, Tabel Terbuka Suplemen 5, kamu bisa langsung Paste dari Excel, Google Sheets, atau SPSS, mengatur perataan kolom dan catatan kaki superskrip, lalu klik Salin Tabel Langsung dari Preview dan tekan Ctrl+V di Word.',
  },
  {
    id: '06-panduan-suplemen',
    number: '06',
    title: 'Panduan Suplemen 1–9, TKT, 300 DPI & File CSL',
    subtitle: 'Alat bantu harian: cek ketajaman gambar 300 DPI, kalkulator TKT, file CSL Zotero/Mendeley, dan kamus penerbit.',
    targetTab: 'guide',
    targetTabLabel: 'Praktik di Panduan & TKT',
    audioSrc: '/audio/06-panduan-suplemen.mp3',
    durationSec: 92,
    steps: [
      {
        title: '1. Aturan 2026 & Swatch Warna Sampul Fakultas',
        detail: 'Cek ringkasan aturan PPTA 2026 serta daftar warna sampul resmi seluruh fakultas & sekolah IPB (termasuk FTT, FISEMA, FKGiz, SSMI, SB, SV).',
      },
      {
        title: '2. Kalkulator TKT (Suplemen 3) & Tester Satuan SI (Suplemen 4)',
        detail: 'Centang indikator TKT 1–9 untuk tugas akhir prototipe, dan uji/auto-fix penulisan angka serta satuan SI langsung pada teks paragrafmu.',
      },
      {
        title: '3. Cek Resolusi Gambar & Abstrak Grafis ≥300 DPI (Suplemen 5–6)',
        detail: 'Upload file gambar PNG/JPG sebelum masuk Word untuk mengecek estimasi DPI nyata pada lebar cetak 14 cm A4 + pratinjau judul ≤6 kata inti.',
      },
      {
        title: '4. Download File CSL Zotero/Mendeley & Kamus Penerbit (Suplemen 7–9)',
        detail: 'Unduh ipb.csl & ipb-en.csl, gunakan Generator Sitasi CSE + Auto-Fill Crossref DOI, cek aturan nama pengarang mancanegara, dan cari singkatan penerbit Suplemen 9.',
      },
    ],
    proTip: 'Untuk gambar selebar penuh halaman A4 (14 cm), pastikan lebar gambarmu minimal 1654 piksel agar tajam di 300 DPI saat dicetak atau diekspor ke PDF.',
    transcript:
      'Bab enam: fitur lengkap di menu Panduan dan TKT. Cek ringkasan aturan 2026 dan warna sampul fakultas di tab Aturan & Sampul, hitung level TKT 1–9 di Kalkulator TKT, uji penulisan satuan SI di tab Angka & SI, cek ketajaman gambar PNG/JPG minimal 300 DPI di tab Tabel & 300 DPI, serta unduh file CSL resmi IPB untuk Zotero/Mendeley, generator sitasi Crossref DOI, aturan nama pengarang Suplemen 7, dan kamus singkatan penerbit Suplemen 9. Selamat menyusun tugas akhir, semoga lancar sampai sidang!',
  },
];
