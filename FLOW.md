# Docenti - All-in-One PDF & Word Suite

Aplikasi web statis modern berbasis browser dengan antarmuka minimalis, elegan, dan profesional bernuansa **biru (Blue Theme)**, dengan sebagian besar alat berjalan di browser. Konversi PDF ke Word dan kompres PDF bisa memakai server Docenti.

---

## Tampilan Antarmuka Baru

1. **Tema Warna Biru Modern (Blue Theme):**
   - Seluruh elemen utama (tombol CTA, logo, sorotan navigasi aktif, kartu pilihan, dan batas seret) menggunakan palet warna biru profesional (`#2563eb` / `blue-600`).

2. **Footer Elegan & Tautan Personal:**
   - Menampilkan identitas *"Docenti"* dan kredit pembuat:
     **"Made with [SVG Heart] by [oktovaaaaa](https://oktovaaaaa.id)"** yang mengarah langsung ke domain Anda.

3. **Halaman Utama Polos & Terfokus:**
   - Menampilkan judul alat dinamis, deskripsi fungsi, tombol utama biru besar (*"Pilih file"*), serta area *drag and drop* yang responsif.

4. **Navigasi Atas Cepat & Dropdown Terstruktur:**
   - **Tautan Langsung:** Gabungkan PDF, Pisahkan PDF, Kompres PDF.
   - **Dropdown Konversi PDF:** PDF ke Word (.docx) dengan rekonstruksi layout, gambar asli, dan tabel; serta Gabungkan Word (.docx).
   - **Mega Dropdown Semua Fitur PDF:** Dikelompokkan rapi ke dalam Organisasi Halaman, Edit & Format, Keamanan & e-Sign, serta Optimasi & Perbaikan.

5. **Bebas Emoji 100% & Menggunakan Ikon SVG Bawaan Kode:**
   - Seluruh antarmuka menggunakan grafis vektor SVG terintegrasi langsung di dalam kode HTML tanpa emoji.

---

## Daftar Lengkap Fitur

### 1. Menggabungkan & Memisahkan PDF (Merge & Split)
* **Gabungkan PDF:** Menggabungkan beberapa berkas PDF menjadi satu dokumen utuh dengan fitur seret untuk mengatur urutan.
* **Pisahkan PDF (Split PDF):** Ekstrak rentang halaman kustom atau pisahkan berkas setiap N halaman.
* **Hapus & Atur Halaman (Visual):** Pratinjau grid tiap halaman, hapus halaman tertentu dengan satu klik, dan susun urutan halaman sebelum mengunduh hasil PDF baru.

### 2. Konversi Cerdas PDF & Word
* **Konverter PDF ke Word (.docx):**
  * **Smart Reconstruction Mode:** Mendeteksi paragraf, gambar raster beresolusi tinggi (`paintImageXObject`), tabel otomatis (`<w:tbl>`), serta perataan teks tengah.
  * **Visual HD Mode:** Mengubah tiap halaman PDF menjadi grafis vektor resolusi tinggi di dalam Word untuk menjaga kemiripan layout 100%.
* **Gabungkan Microsoft Word (.docx):** Menggabungkan beberapa berkas Word menjadi satu dokumen utuh dengan pemisah halaman (*page break*) otomatis.

### 2b. Konversi ke PDF (diproses di browser)
* **JPG ke PDF:** Foto/gambar (JPG, PNG, WEBP) menjadi satu PDF dengan ukuran halaman, orientasi, dan margin pilihan.
* **Word ke PDF (.docx):** Dirender dengan `docx-preview`, ukuran halaman mengikuti dokumen asli.
* **PowerPoint ke PDF (.pptx):** Dirender dengan `pptx-preview`, satu slide per halaman.
* **Excel ke PDF (.xlsx, .xls, .ods, .csv):** Dibaca dengan SheetJS. Setiap lembar dimulai di halaman baru, diperkecil agar muat selebar kertas, dan dipotong di batas baris.
* **HTML ke PDF:** Unggah berkas `.html` atau tempel kode HTML. Skrip di dalamnya tidak dijalankan (iframe ber-*sandbox*).
* Semua alat di atas bisa memproses banyak berkas sekaligus (satu PDF gabungan atau ZIP), dengan kualitas 150/200/300 DPI. Logikanya ada di `office-to-pdf.js`, dan pustaka (`html2canvas`, `docx-preview`, `pptx-preview`, `xlsx`) baru dimuat saat alat dipakai.
* **Batasan:** Hasil PDF berupa gambar per halaman, jadi teksnya tidak bisa dipilih/dicari. Format lama (.doc, .ppt) belum didukung, dan font yang tidak terpasang diganti font lain.

### 3. Edit & Tambah Elemen
* **Edit & Coret PDF (Kanvas Interaktif):** Tambahkan teks catatan, coretan pensil bebas, bentuk geometris (kotak), memo, dan stempel langsung di atas halaman PDF.
* **Tambahkan Nomor Halaman:** Penomoran otomatis dengan pilihan posisi dan format angka kustom.
* **Tambahkan Tanda Air (Watermark):** Mendukung watermark Teks dan Gambar/Logo kustom, grid interaktif 3x3 untuk menentukan posisi/letak bebas (Kiri Atas, Tengah, Kanan Bawah, dll.), kontrol margin tepi, skala gambar, warna teks, sudut rotasi (0°, 45°, -45°, 90°), serta transparansi/opasitas halus.
* **Putar PDF (Rotate):** Fleksibel dengan 3 mode:
  * **Semua Halaman:** Memutar seluruh dokumen sekaligus (90° Kanan, 180° Balik, 270° Kiri).
  * **Halaman Tertentu:** Memutar hanya nomor/rentang halaman tertentu yang diketik (misal: `1, 3, 5-7`).
  * **Satu per Satu (Visual):** Menampilkan grid thumbnail tiap halaman dengan tombol putar per halaman (`-90°` dan `+90°`) yang langsung berputar secara visual di layar.

### 4. Keamanan & Proteksi
* **Proteksi PDF:** Enkripsi berkas PDF menggunakan kata sandi (*user password*) standar algoritma AES.
* **Buka PDF Terkunci (Unlock):** Buka proteksi kata sandi dengan memasukkan sandi akses untuk menghasilkan salinan PDF bersih bebas sandi secara instan.
* **Tanda Tangan Elektronik (e-Sign):** Gambar tanda tangan langsung pada kanvas sentuh/mouse, atur posisi serta ukuran tanda tangan pada halaman target PDF.

### 5. Kompres & Perbaikan (Optimasi)
* **Kompres PDF:** Perkecil ukuran dokumen PDF dengan menghapus duplikasi objek dan mengompresi struktur stream internal.
* **Perbaiki PDF (Repair):** Rekonstruksi struktur katalog PDF, xref table, dan objek stream yang korup atau rusak.

---

## Lisensi & Pembuat

* **Pembuat:** [oktovaaaaa](https://oktovaaaaa.id)
* **Keamanan:** Sebagian besar alat memproses berkas di browser. Konversi PDF ke Word dan kompres PDF bisa mengirim berkas ke server Docenti.
