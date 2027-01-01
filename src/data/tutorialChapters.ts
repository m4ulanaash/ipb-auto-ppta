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
    title: 'Pengenalan PPTA Pilot 2026',
    subtitle: 'Gambaran umum aplikasi, pemrosesan lokal berkas .docx, dan jalur kerja cepat.',
    targetTab: 'checker',
    targetTabLabel: 'Buka Periksa & Rapikan',
    audioSrc: '/audio/01-pengenalan.mp3',
    durationSec: 70,
    steps: [
      {
        title: 'Kenali 4 Menu Utama di Sidebar Kiri',
        detail: 'Periksa & Rapikan (audit dan perbaikan otomatis .docx/teks), Buat Baru (16 templat Word & LaTeX), Alat Bantu (Abstrak, Tabel, KBBI VI, SI, DPI, Sitasi, TKT), dan Panduan & Tutorial.',
      },
      {
        title: 'Pemrosesan Dokumen Lokal di Peramban',
        detail: 'Seluruh pemeriksaan dan pemformatan file .docx berlangsung langsung di peramban tanpa mengunggah naskah tugas akhir ke server eksternal.',
      },
      {
        title: 'Pilih Jalur Sesuai Kondisi Drafmu',
        detail: 'Baru mulai dari nol → buka Buat Baru. Draf .docx sudah ada → buka Periksa & Rapikan. Butuh abstrak, tabel, atau cek ejaan cepat → buka Alat Bantu.',
      },
    ],
    proTip: 'Kamu bisa menyalakan audio di sini lalu klik tombol aksi menuju menu terkait, dan pemutar mini akan tetap berjalan di pojok bawah.',
    transcript:
      'Halo! Selamat datang di panduan audio PPTA Pilot edisi 2026. Aplikasi ini dirancang khusus untuk membantu mahasiswa IPB University menyiapkan naskah tugas akhir, mulai dari kolokium, seminar hasil, skripsi, tesis, disertasi, sampai prototipe dan proyek, sesuai Suplemen 1–9 Pedoman Penyajian Tugas Akhir IPB terbaru. Seluruh file Word kamu diproses 100% secara lokal langsung di peramban, jadi data penelitian dan naskahmu tetap aman. Di sisi kiri layar terdapat empat menu utama: Periksa & Rapikan, Buat Baru, Alat Bantu, dan Panduan & Tutorial.',
  },
  {
    id: '02-auto-checker',
    number: '02',
    title: 'Periksa & Rapikan: Audit 18 Parameter',
    subtitle: 'Audit otomatis margin, tipografi, deklarasi AI, Abstrak 200 kata, EYD V, satuan SI, dan 300 DPI.',
    targetTab: 'checker',
    targetTabLabel: 'Buka Periksa & Rapikan',
    audioSrc: '/audio/02-auto-checker.mp3',
    durationSec: 88,
    steps: [
      {
        title: '1. Pilih Jenis Tugas Akhir & Bahasa',
        detail: 'Pilih 1 dari 16 templat (Skripsi, Tesis, Kolokium, Semhas, Prototipe, dll.), bahasa ID/EN, lalu buka Spasi & Margin bila ingin menyesuaikan setelan lanjutan.',
      },
      {
        title: '2. Unggah Berkas .docx atau Uji Sampel',
        detail: 'Seret file .docx drafmu ke area unggah, atau klik "Draf Belum Rapi" / "Draf Standar" untuk melihat simulasi audit 18 parameter.',
      },
      {
        title: '3. Tinjau Sorotan Halaman & Filter Temuan',
        detail: 'Gunakan filter Perlu Diperbaiki / Peringatan / Lulus dan klik setiap titik temuan untuk langsung melompat ke paragraf terkait di pratinjau dokumen.',
      },
      {
        title: '4. Klik "Rapikan Otomatis" & Unduh',
        detail: 'Perbaiki mayoritas pelanggaran format, sitasi, satuan SI, dan kata baku EYD V dalam 1 klik, bandingkan Sebelum vs Sesudah, lalu unduh file .docx hasil perbaikan.',
      },
    ],
    proTip: 'Setelah mengunggah berkas di Periksa & Rapikan, hasil perapihan dan tombol "Kembali ke Asli" tetap tersimpan saat kamu berpindah ke menu lain.',
    transcript:
      'Bab dua: menggunakan Periksa & Rapikan dengan audit 18 parameter. Pilih jenis tugas akhir dan bahasa, lalu seret file draf Word (.docx) ke kotak unggah atau klik Draf Belum Rapi. Sistem akan membedah isi file Word berdasarkan 18 parameter resmi PPTA: kertas A4, Times New Roman, deklarasi AI, batas abstrak 200 kata, angka & satuan SI Suplemen 4, sitasi CSE, kata baku EYD V, serta resolusi gambar minimal 300 DPI. Klik Rapikan Otomatis untuk memperbaiki otomatis dalam satu klik lalu unduh hasilnya.',
  },
  {
    id: '03-auto-formatter',
    number: '03',
    title: 'Periksa & Rapikan: Format Teks & Review Diff',
    subtitle: 'Rapikan berkas .docx atau teks/Markdown mentah dengan review perubahan per kata tanpa merusak gambar & tabel.',
    targetTab: 'formatter',
    targetTabLabel: 'Buka Periksa & Rapikan',
    audioSrc: '/audio/03-auto-formatter.mp3',
    durationSec: 79,
    steps: [
      {
        title: '1. Pilih Mode Berkas Word atau Tempel Teks',
        detail: 'Di menu Periksa & Rapikan, kamu dapat mengunggah berkas .docx/.md/.txt atau beralih ke tab "Tempel Teks" untuk memformat draf mentah secara terpisah.',
      },
      {
        title: '2. Atur Opsi Perbaikan Selektif',
        detail: 'Setelah berkas terbuka, buka drawer "Opsi Perbaikan" untuk memilih Sitasi CSE, Angka & Satuan SI, EYD V, Judul Bab, Caption Tabel/Gambar, Tabel Terbuka, Penerbit, dan Spasi Ganda.',
      },
      {
        title: '3. Tinjau Preview Cetak & Unduh Hasil',
        detail: 'Bandingkan skor Sebelum → Sesudah melalui tab Preview Cetak, Perubahan Teks, Tata Letak, dan Hasil Pemeriksaan sebelum mengunduh .docx hasil format.',
      },
    ],
    proTip: 'Saat memformat file .docx langsung (OOXML), gambar, tabel, rumus OMML, sitasi hidup Zotero/Mendeley, dan blok kode Courier New tetap dipertahankan aman.',
    transcript:
      'Bab tiga: merapikan naskah dan meninjau hasil perubahan. Di menu Periksa & Rapikan, tersedia mode Berkas Word dan Tempel Teks yang terpisah rapi. Kamu dapat memilih opsi perbaikan secara selektif: sitasi CSE, satuan SI, kata baku EYD V, penghapusan kata BAB, perapian caption, tabel terbuka, dan spasi ganda. Tinjau perbandingan Sebelum dan Sesudah di panel Hasil Perapihan lalu unduh dokumen akhir.',
  },
  {
    id: '04-template-builder',
    number: '04',
    title: 'Buat Baru (16 Templat Word & Overleaf)',
    subtitle: 'Susun tugas akhir 3 tahap dari nol dengan Live TOC Word, Crossref DOI, draf .json, dan ekspor LaTeX.',
    targetTab: 'template',
    targetTabLabel: 'Buka Buat Baru',
    audioSrc: '/audio/04-template-builder.mp3',
    durationSec: 115,
    steps: [
      {
        title: '1. Pilih Templat (16 Pilihan)',
        detail: 'Pilih jenis tugas akhir (Skripsi, Tesis, Disertasi, Prototipe, Proyek, Kelompok, Kolokium Sempro, atau Makalah Semhas), bahasa ID/EN, mode Digital atau Sampul Warna Fakultas 2026.',
      },
      {
        title: '2. Isi Identitas, Pengesahan & Deklarasi AI',
        detail: 'Lengkapi sampul, status penggunaan AI (wajib PPTA 2026), serta nama pembimbing, penguji, dan Kaprodi/Pejabat.',
      },
      {
        title: '3. Abstrak/Ringkasan, Bab, & Daftar Pustaka',
        detail: 'Lengkapi Sorotan, Abstrak Grafis/Visual, Abstrak ≤200 kata (dengan Auto-Translate ID↔EN), isi bab (bisa ekspor per bab mandiri), serta referensi via Crossref DOI atau BibTeX.',
      },
      {
        title: '4. Pratinjau & Unduh (.docx / LaTeX .zip)',
        detail: 'Cadangkan draf lewat Simpan .json, tinjau pratinjau halaman Word di tahap 3, lalu unduh .docx (Live TOC) atau paket LaTeX .zip siap upload ke Overleaf.',
      },
    ],
    proTip: 'Saat membuka file .docx hasil Buat Baru di Microsoft Word, klik "Yes" pada pop-up Update Fields agar Daftar Isi (Live TOC) otomatis mengisi nomor halaman.',
    transcript:
      'Bab empat: menyusun naskah dari nol menggunakan 16 templat di menu Buat Baru. Semua isian tersimpan otomatis di peramban dan bisa dicadangkan lewat Simpan .json. Tahap pertama pilih templat dan lihat cetak biru sampul langsung. Tahap kedua isi identitas, pengesahan dan deklarasi AI, abstrak atau ringkasan, bab, dan daftar pustaka via Crossref DOI atau BibTeX. Tahap ketiga pratinjau hasil Word secara utuh lalu unduh .docx atau paket LaTeX .zip untuk Overleaf.',
  },
  {
    id: '05-abstrak-tabel',
    number: '05',
    title: 'Alat Bantu: Penyusun Abstrak & Tabel',
    subtitle: 'Rangkai abstrak 5 komponen, terjemahkan otomatis ID↔EN, dan salin/sisip tabel terbuka langsung ke Word.',
    targetTab: 'studio',
    targetTabLabel: 'Buka Alat Bantu',
    audioSrc: '/audio/05-abstrak-tabel.mp3',
    durationSec: 85,
    steps: [
      {
        title: '1. Penyusun Abstrak 5 Komponen + Auto-Translate',
        detail: 'Isi Latar Belakang, Tujuan, Metode, Hasil Utama, dan Implikasi. Sistem merangkai paragraf ≤200 kata, menyortir kata kunci abjad, dan menyediakan Auto-Translate ID↔EN.',
      },
      {
        title: '2. Kirim ke Buat Baru atau Unduh .docx Abstrak',
        detail: 'Hasil abstrak bilingual (ID + EN italic) bisa langsung dikirim ke menu Buat Baru dalam 1 klik atau diunduh sebagai file .docx terpisah.',
      },
      {
        title: '3. Penyusun Tabel Terbuka (Suplemen 5)',
        detail: 'Buka "Penyusun Tabel" di sidebar Alat Bantu. Klik "Tempel dari Excel / CSV" untuk langsung memasukkan data dari Excel, Google Sheets, atau SPSS.',
      },
      {
        title: '4. Salin, Unduh, atau Sisipkan ke .docx',
        detail: 'Atur perataan tiap kolom, isi sumber & catatan kaki bertingkat, lalu klik "Salin Tabel", "Unduh Word (.docx)", atau "Pilih .docx & Sisipkan Tabel".',
      },
    ],
    proTip: 'Tombol "Salin Tabel" sudah mereset margin & indent (0 cm) supaya tidak berantakan saat ditempel langsung ke paragraf Word berformat PPTA.',
    transcript:
      'Bab lima: menggunakan Penyusun Abstrak dan Penyusun Tabel di menu Alat Bantu. Di Penyusun Abstrak, isi lima komponen wajib PPTA: latar belakang, tujuan, metode, hasil, dan implikasi, lalu kirim ke Buat Baru atau unduh terpisah. Di Penyusun Tabel, kamu bisa langsung tempel data dari Excel, Google Sheets, atau SPSS, lalu salin ke Word, unduh sebagai .docx, atau sisipkan langsung ke naskah .docx yang sudah ada.',
  },
  {
    id: '06-panduan-suplemen',
    number: '06',
    title: 'Alat Bantu Lainnya & Panduan PPTA 2026',
    subtitle: 'Cek ejaan KBBI VI lokal, uji satuan SI, cek 300 DPI, sitasi & penerbit, kalkulator TKT, serta unduhan CSL.',
    targetTab: 'guide',
    targetTabLabel: 'Buka Panduan & Tutorial',
    audioSrc: '/audio/06-panduan-suplemen.mp3',
    durationSec: 92,
    steps: [
      {
        title: '1. Tata Letak, Warna Sampul, & Kaidah Penulisan',
        detail: 'Buka menu Panduan & Tutorial untuk melihat aturan PPTA 2026, daftar warna sampul resmi fakultas/sekolah, kaidah angka & satuan, serta tabel/gambar/sitasi.',
      },
      {
        title: '2. Cek Ejaan KBBI VI (EYD V) & Uji Angka/Satuan',
        detail: 'Di menu Alat Bantu, periksa typo offline memakai 118.512 lema KBBI VI lokal serta perbaiki penulisan angka dan satuan SI per paragraf.',
      },
      {
        title: '3. Pemeriksa Resolusi Gambar (300 DPI) & TKT',
        detail: 'Unggah PNG/JPG sebelum masuk Word untuk mengecek DPI pada lebar cetak 14 cm, hitung judul ≤6 kata inti, dan nilai TKT 1–9 lintas 6 domain prototipe.',
      },
      {
        title: '4. File CSL Zotero/Mendeley & Kamus Penerbit',
        detail: 'Unduh ipb.csl & ipb-en.csl di Panduan, lalu pakai Format Sitasi & Penerbit di Alat Bantu untuk membuat sitasi CSE 9th via Crossref DOI dan cek singkatan penerbit.',
      },
    ],
    proTip: 'Untuk gambar selebar penuh halaman A4 (14 cm), pastikan lebar gambarmu minimal 1654 piksel agar tetap tajam di 300 DPI saat dicetak atau diekspor ke PDF.',
    transcript:
      'Bab enam: alat bantu pemeriksaan dan dokumentasi PPTA 2026. Di menu Panduan & Tutorial kamu dapat memeriksa aturan tata letak, warna sampul fakultas, kaidah angka dan satuan, serta mengunduh file CSL resmi IPB untuk Zotero dan Mendeley. Di menu Alat Bantu tersedia pemeriksa ejaan KBBI VI lokal, uji angka dan satuan SI, pemeriksa resolusi gambar 300 DPI, format sitasi dan kamus penerbit, serta penilaian TKT 1 sampai 9. Selamat menyusun tugas akhir!',
  },
];
