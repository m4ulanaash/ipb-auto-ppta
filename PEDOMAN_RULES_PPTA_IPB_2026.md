# Pedoman Aturan PPTA IPB University 2026 (Single Source of Truth)

Dokumen ini merangkum aturan teknis yang diimplementasikan di **IPB Auto PPTA 2026** beserta rujukan sumber resminya agar tim pengembang dan kontributor memiliki satu acuan pasti.

**Sumber Resmi:**
1. **Buku Utama:** *Pedoman Penyajian Tugas Akhir Institut Pertanian Bogor* (Cetakan 1, Januari 2026, PT Penerbit IPB Press, QRCBN `62-2677-7420-151`, Peraturan Rektor IPB No. 48 Tahun 2025, 15 Desember 2025).
2. **Suplemen 1–9 (ID & EN):** Diakses melalui `https://ipb.link/suplemen-ppta`, termasuk 18 templat resmi `.dotx` `[20260812]`.

---

## 1. Dasar Hukum & Ruang Lingkup (Bab I, hal. 1–6)
- **Masa Berlaku:** Peraturan Rektor IPB No. 48 Tahun 2025 mencabut PPKI IV 2019 dan wajib berlaku paling lambat **Semester Ganjil 2026/2027** (Pasal 3).
- **Jenis Tugas Akhir (Tabel 2):**
  1. **Skripsi, Tesis, Disertasi** (Model I pola umum & Model II pola rangkaian penelitian).
  2. **Prototipe:** Prototipe Fisik, Desain, Perangkat Lunak (dilengkapi TKT Suplemen 3).
  3. **Proyek:** Rencana Bisnis (*Business Plan*), Produk Multimedia, Studi Kasus, Risalah Kebijakan (*Policy Brief*).
- **Tugas Akhir Berkelompok (§1.3, Tabel 1):** Khusus Sarjana & Sarjana Terapan, **2–5 mahasiswa**, pembimbing utama wajib dosen IPB.

## 2. Etika, Klirens Etik, & Deklarasi AI (Bab II, hal. 7–11)
- **Klirens Etik (§2.1.6):** Riset manusia/hewan/sosial humaniora wajib melampirkan nomor persetujuan komite etik (KEPK, KEH, KEPSH di `https://kep.ipb.ac.id/`).
- **Deklarasi Generative AI (§2.2, Tabel 3, hal. 11):** Wajib dicantumkan pada Halaman Pernyataan & Hak Cipta (alat/layanan yang dipakai, alasan penggunaan, dan pernyataan tanggung jawab penuh penulis).

## 3. Tata Letak, Margin, Tipografi, & Sampul (Bab III §3.1.4 + Suplemen 1 `.dotx`)
Buku utama menyerahkan detail tata letak teknis kepada **Templat Resmi (Suplemen 1 `.dotx`)**:
- **Kertas:** A4 (`21,0 × 29,7 cm`).
- **Margin:** Dalam `4 cm`, Luar/Atas/Bawah `3 cm`, mode cetak bolak-balik (*mirror margins*).
- **Tipografi:** Times New Roman `12 pt` untuk badan teks, `14 pt` tebal kapital untuk judul bab (tanpa awalan `BAB`), `11 pt` untuk isi tabel, `10 pt` untuk catatan kaki tabel, dan Courier New `11 pt` khusus kode/keluaran komputer.
- **Sampul Digital (Tabel 4, hal. 14):** Latar putih dengan **penanda hak cipta / watermark resmi IPB pada bagian kiri halaman** (aset resmi dari `ipb.link/pengesahan-tugasakhir`).
- **Batas Panjang:**
  - *Sorotan (Highlights):* **3–5 poin** (Bab III, Tabel 4).
  - *Riwayat Hidup:* **Maksimal 1 halaman** (Bab III, Tabel 4).
  - *Kemutakhiran Pustaka:* **≥ 80% dalam 1–10 tahun terakhir** (Bab III, Tabel 4, hal. 16).
  - *Abstrak ≤ 200 kata, Judul ≤ 15 kata inti, Highlights ≤ 100 karakter/poin:* merujuk ketentuan teknis pada templat `.dotx` resmi.

## 4. Kebahasaan & EYD V (Bab IV, hal. 47–57)
- Acuan: **EYD Edisi V (2022)** dan **KBBI Edisi VI** (tertanam luring di `public/data/kbbi-v6-lema.txt`).
- **Kosakata & Peluluhan (Tabel 21–22):** `analisis` (bukan *analisa*), `risiko` (*resiko*), `budi daya` (*budidaya*), `mikrob` (*mikroba*), `mengonsumsi` (*mengkonsumsi*), `memengaruhi` (*mempengaruhi*), `di dalam` (*didalam*), `dilakukan` (*di lakukan*).
- **Frasa Baku (Tabel 25):** `terdiri atas` (bukan *terdiri dari*), `bergantung pada` (*tergantung pada*), `disebabkan oleh` (*disebabkan karena*), `bertujuan ...` tanpa *untuk*, hindari `dimana` sebagai kata hubung, dan jangan gunakan `sedangkan/sehingga/tetapi/dan` di awal kalimat (§4.5).

## 5. Angka, Satuan SI, & Tata Nama Ilmiah (Bab V, hal. 59 + Suplemen 4)
- Desimal bahasa Indonesia memakai **koma** (`3,14`), bahasa Inggris memakai **titik** (`3.14`).
- Bilangan `0–10` dalam teks ditulis huruf kecuali diikuti satuan/data teknis (`3 kg`, `20 °C`, `100 N`).
- Takson bakteri dari ordo hingga spesies dicetak miring; genus dan di bawah genus (tumbuhan/hewan) dicetak miring, tidak termasuk nama penemu (Tabel 20, hal. 49).

## 6. Ilustrasi: Tabel, Gambar, Foto, & Peta (Bab VI, hal. 61–65 + Suplemen 5–6)
- **Tabel (§6.2, Tabel 29):** Tabel terbuka tanpa garis vertikal; garis horizontal utama memisahkan header kolom dan baris terbawah; judul tabel di **atas** tabel tanpa diakhiri titik; catatan kaki di bawah tabel.
- **Gambar & Foto (§6.3):** Judul di **bawah** gambar, rata tengah, nomor gambar tanpa titik diikuti **2 ketukan spasi** sebelum judul; resolusi foto cetak minimal **300 ppi/dpi** (§6.3.2).
- **Perujukan (§6.5):** Wajib dirujuk minimal sekali sebelum kemunculannya dengan huruf kapital (`Tabel 1`, `Gambar 2`).

## 7. Kepustakaan: CSE Edisi ke-9 (Bab VII, hal. 67–80 + Suplemen 7–9)
- **Sistem:** Harvard (nama-tahun) gaya **CSE Edisi ke-9 (2024)**.
- **Kutipan Teks (§7.1.3):** 1 penulis `(Keraf 2001)`, 2 penulis `(Rusmana dan Nedwell 2024)`, >2 penulis `(Aulia et al. 2024)` dengan *et al.* cetak miring.
- **Daftar Pustaka (§7.2.1.1):** 2–5 penulis ditulis semua; **>5 penulis ditulis 5 penulis pertama diikuti `, et al.`** (tanpa kata `dan`).
- **Tipe Khusus (§7.2.5):**
  - **Paten (§7.2.5a):** `Nama penemu, penemu; Lembaga pemegang paten. Tahun Bulan Tanggal. Judul paten. Paten Negara Kode Nomor.`
  - **Surat Kabar (§7.2.5b–d):** Tanpa penulis → judul di awal (dilarang menulis `Anonim`).
  - **Dokumen Legal (§7.2.5f):** Diawali nama dokumen legal + tahun (contoh acuan: `(Permen 2025)`, `(UU 2023)`, ditambah `a, b, c` bila tahun sama).
  - **Pangkalan Data & Perangkat Lunak (§7.2.5g–h):** **Tidak ditulis di Daftar Pustaka**; cukup disebutkan langsung di badan tulisan (mis. nomor akses GenBank, nama & versi perangkat lunak seperti IBM SPSS / Blast).
