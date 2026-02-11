# 📊 Stock Balance Data Cleaner

Aplikasi web sederhana untuk membersihkan dan memproses data Stock Balance dari Crystal Report secara otomatis. Alat ini mengubah data mentah menjadi format Excel yang rapi dan siap dianalisis.

## Fitur Utama

### 1. Pembersihan Data Otomatis

- Mengkonversi file `.xls` (Crystal Report) ke `.xlsx`.
- Menghapus baris header berulang, total, dan baris kosong.
- Mengambil data inventaris hanya dari Divisi **PSHOP**.
- Memisahkan data berdasarkan Warehouse (**GS** dan **GGS**).

### 2. Mode Pengolahan

Aplikasi ini memiliki dua mode operasi:

- **📁 Single Period**:
  - Digunakan untuk memproses 1 file laporan.
  - Cocok untuk data bulanan atau tahunan tunggal.

- **📁📁 Merge 2 Periods**:
  - Menggabungkan 2 file laporan (misalnya: Data Tahun Lalu + Data Tahun Berjalan).
  - Otomatis menggabungkan _Qty In_, _Value In_, _Qty Out_, dan _Value Out_ untuk produk yang sama.
  - Menandai produk baru (hanya ada di file ke-2) atau produk tidak aktif (hanya ada di file ke-1).

### 3. Kalkulasi Analisa Stock

Selain membersihkan data, aplikasi juga menambahkan kolom analisa:

- **Average**: Rata-rata stok akhir per bulan (`Ending Qty / Jumlah Bulan`).
- **Turnover**: Rasio perputaran stok (`Qty Out / (Beginning Qty + Qty In)`).
- **Remarks**: Status pergerakan barang berdasarkan Turnover:
  - 🟢 **FAST MOVING**: Jika Turnover ≥ 30%.
  - 🔴 **SLOW MOVING**: Jika Turnover < 30%.

## Cara Penggunaan

1.  **Buka Aplikasi**
    Buka `index.html` atau akses melalui localhost jika menggunakan XAMPP (misal: `http://localhost/stock-cleaner/`).

2.  **Pilih Mode**
    - Klik **Single Period** jika hanya ingin membersihkan 1 file.
    - Klik **Merge 2 Periods** jika ingin menggabungkan 2 file.

3.  **Input Jumlah Bulan**
    Masukkan angka pada kolom **Jumlah Bulan Data**.
    - Contoh: Jika data adalah Januari-Maret, masukkan `3`.
    - Angka ini digunakan untuk menghitung nilai **Average**.

4.  **Upload File**
    - Klik area upload atau drag & drop file Excel (`.xls` atau `.xlsx`) Anda.
    - Jika mode Merge dipilih, upload File 1 (Periode Awal) dan File 2 (Periode Berikutnya).

5.  **Proses Data**
    Klik tombol **🚀 Bersihkan Data**. Tunggu hingga proses selesai.

6.  **Download Hasil**
    Setelah sukses, ringkasan data akan muncul. Klik tombol **📥 Download File Bersih** untuk mengunduh hasil dalam format Excel.

## Struktur Output Excel

File hasil akan memiliki kolom-kolom berikut:

- **Inv Code, Product Name, Division, Warehouse, Unit**: Identitas produk.
- **Beginning Qty/Value**: Stok awal.
- **Qty/Value In**: Penambahan stok.
- **Qty/Value Out**: Pengurangan stok (penjualan/keluar).
- **Ending Qty/Value**: Stok akhir.
- **Average**: Rata-rata stok.
- **Turnover**: Persentase perputaran.
- **Remarks**: Fast/Slow Moving.
