KOSKITA MANAGER - VERSI ALTERNATIF
=================================

Versi ini dibuat sebagai aplikasi TERPISAH. Folder dan database KosKita lama tidak perlu dihapus atau ditimpa. Aplikasi alternatif berjalan di port 5001, sehingga aplikasi lama tetap dapat memakai port 5000.

FITUR
-----
- Login dan logout dengan akun yang sudah ada di database duplikat.
- Dashboard ringkasan kamar, okupansi, pemasukan bulan berjalan, dan peringatan operasional.
- Pengelolaan data pemilik, penghuni, gedung, kamar, fasilitas, akun, kontrak, tagihan, pembayaran, dan keluhan.
- Area penghuni untuk melihat kamar, fasilitas, kontrak, tagihan, pembayaran, keluhan, dan profil.
- Pencarian, filter, pagination, ekspor CSV/Excel, dan cetak.
- Laporan pemasukan tahunan dan tingkat hunian per gedung.
- Label kamar yang mudah dibaca (Nama Gedung - Kamar N).
- Kamar yang sudah memiliki kontrak aktif tidak ditawarkan lagi pada formulir kontrak baru.
- Status kamar diselaraskan saat kontrak ditambah, diedit, atau dihapus.
- Akun penghuni/pemilik yang sudah terhubung tidak ditawarkan lagi saat membuat akun baru.
- CSRF protection, password hash kompatibel dengan hash Werkzeug yang dipakai aplikasi sebelumnya, dan pembatasan akses berdasarkan role.

PERSIAPAN
---------
1. Ekstrak ZIP ini ke folder baru, misalnya:
   C:\python\UAS BASIS DATA\KosKita_Alternatif

2. Pastikan Laragon dan MySQL aktif.

3. Buat file konfigurasi:
   - Duplikat .env.example
   - Ubah nama salinannya menjadi .env
   - Isi DB_NAME dengan NAMA DATABASE DUPLIKAT yang sudah kamu buat.
   - Isi DB_USER, DB_PASSWORD, DB_HOST, dan DB_PORT sesuai koneksi Laragon yang kamu pakai.
   - Isi SECRET_KEY dengan string acak yang panjang.

   Jangan arahkan DB_NAME ke database asli jika tujuanmu menjaga aplikasi lama tetap terpisah.

4. Buka CMD/Laragon Terminal:
   cd /d "C:\python\UAS BASIS DATA\KosKita_Alternatif"
   python -m venv venv
   venv\Scripts\activate.bat
   python -m pip install -r requirements.txt
   python app.py

5. Buka browser:
   http://127.0.0.1:5001

LOGIN
-----
Gunakan username dan password yang sudah tersimpan di database duplikat. Aplikasi ini tidak membuat ulang akun dan tidak mengubah hash password yang ada.

CATATAN PENTING
---------------
- Tidak perlu import ulang file SQL jika database duplikat sudah berisi seluruh tabel dan data.
- Jangan menyalin file .env dari ZIP lama ke publik atau membagikannya. Simpan rahasia koneksi di file .env lokal.
- Jangan hapus folder proyek lama. Jalankan versi alternatif dari folder baru.
- Versi ini menggunakan struktur tabel yang sama seperti dump kos_kosan yang diberikan. Tidak ada migrasi skema wajib.
- Pengujian yang dilakukan di sini meliputi pemeriksaan sintaks Python, kompilasi template Jinja, dan integritas ZIP. Koneksi langsung ke MySQL Laragon di komputer pengguna tidak dapat diuji dari sini. Lakukan uji login dan alur transaksi di database duplikat.
