=================================================================
STOCK BALANCE DATA CLEANER - Web Application
=================================================================

DESKRIPSI:
Web app untuk membersihkan data stock balance dari Crystal Report
secara otomatis. Support single file dan merge 2 periode.

=================================================================
INSTALASI
=================================================================

1. REQUIREMENTS:
   - XAMPP (sudah terinstall)
   - Python 3.x
   - Python packages: pandas, openpyxl

2. INSTALL PYTHON PACKAGES:
   Buka Command Prompt (CMD) dan jalankan:
   
   pip install pandas openpyxl

   ATAU jika pip tidak dikenali:
   
   python -m pip install pandas openpyxl

3. COPY FILES:
   Copy folder "stock-cleaner" ke dalam folder htdocs XAMPP:
   
   C:\xampp\htdocs\stock-cleaner\
   
   Struktur folder:
   htdocs/stock-cleaner/
   ├── index.html
   ├── process.php
   ├── clean_data.py
   ├── uploads/ (akan dibuat otomatis)
   ├── outputs/ (akan dibuat otomatis)
   └── README.txt

4. KONFIGURASI PHP (jika perlu):
   Edit file process.php, line 6:
   
   $python_path = 'python';
   
   Jika Python tidak dikenali, ganti dengan full path:
   
   $python_path = 'C:\Python312\python.exe';
   
   (Sesuaikan dengan lokasi Python di komputer Anda)

5. START XAMPP:
   - Buka XAMPP Control Panel
   - Start Apache

=================================================================
CARA MENGGUNAKAN
=================================================================

1. Buka browser (Chrome, Firefox, Edge)

2. Akses aplikasi:
   http://localhost/stock-cleaner/

3. Pilih mode:
   - Single Period: Upload 1 file
   - Merge 2 Periods: Upload 2 file (misal Jan-Dec 2025 + Jan 2026)

4. Upload file:
   - Klik area upload atau drag & drop file
   - Format: .xls atau .xlsx

5. Klik "Bersihkan Data"

6. Download hasil:
   - Klik tombol "Download File Bersih"
   - File akan tersimpan dengan nama: stock_clean_[timestamp].xlsx

=================================================================
FITUR
=================================================================

✅ Auto-detect multi-warehouse (GS & GGS)
✅ Membersihkan baris kosong dan duplikat
✅ Menghapus summary/total
✅ Menggabungkan data 2 periode otomatis
✅ Format Excel dengan color coding
✅ Auto filter & freeze panes
✅ File lama otomatis terhapus (1 jam)

=================================================================
TROUBLESHOOTING
=================================================================

MASALAH: "Python script error"
SOLUSI: 
- Pastikan Python sudah terinstall
- Test Python dengan: python --version di CMD
- Install packages: pip install pandas openpyxl

MASALAH: "File tidak ditemukan"
SOLUSI:
- Pastikan folder uploads/ dan outputs/ ada
- Set permission folder (777 di Linux/Mac)

MASALAH: "Upload gagal"
SOLUSI:
- Cek upload_max_filesize di php.ini
- Cek post_max_size di php.ini
- Restart Apache setelah edit php.ini

MASALAH: File lama tidak terhapus
SOLUSI:
- Cek permission folder uploads/ dan outputs/
- Hapus manual jika perlu

=================================================================
SUPPORT
=================================================================

Untuk pertanyaan atau masalah, hubungi tim IT.

=================================================================
VERSION HISTORY
=================================================================

v1.0 (2026-02-08)
- Initial release
- Support single & merge mode
- Multi-warehouse support (GS & GGS)
- Auto-clean old files

=================================================================
