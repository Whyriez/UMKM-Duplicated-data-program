# Sistem Deteksi Duplikasi UMKM (Excel Processor)

Aplikasi web berbasis **Python Flask** untuk mendeteksi data usaha ganda (duplikat) dalam file Excel direktori usaha dengan tetap **mempertahankan format asli** (header, warna, merge cells).

---

## 🚀 PANDUAN INSTALASI & PENGGUNAAN

Ikuti langkah-langkah di bawah ini secara berurutan di Terminal / CMD.

### Langkah 1: Siapkan Folder
Pastikan Anda memiliki 3 file di dalam folder proyek Anda:
1. `app.py` (Kode program)
2. `requirements.txt` (Daftar library)
3. `README.md` (File ini)
4. Buat folder baru bernama `templates` dan masukkan file `index.html` (desain web) di dalamnya.

### Langkah 2: Buat Virtual Environment (Agar komputer bersih)
* **Windows (CMD):**
  python -m venv venv
  venv\Scripts\activate

* **Mac / Linux:**
  python3 -m venv venv
  source venv/bin/activate

*(Jika berhasil, akan muncul tulisan `(venv)` di kiri baris perintah)*

### Langkah 3: Install Library
Ketik perintah ini:
pip install -r requirements.txt

### Langkah 4: Jalankan Aplikasi
Ketik perintah ini:
python app.py

### Langkah 5: Buka di Browser
Buka Google Chrome atau browser lain, lalu akses alamat:
http://127.0.0.1:5000

---

## ⚙️ KONFIGURASI PENTING (Cek File app.py)

Jika hasil output Excel Anda berantakan atau header-nya tertimpa, buka file `app.py` dan ubah angka pada bagian ini:

1. **DATA_START_ROW_EXCEL = 5**
   * Ini adalah baris di mana data toko *pertama kali* muncul di Excel.
   * Jika header Anda sangat panjang/lebar, naikkan angka ini (misal jadi 6 atau 7) agar Python tidak menimpa header tersebut.

2. **THRESHOLD = 0.98**
   * Ini adalah tingkat kemiripan (98%).
   * Data dianggap duplikat HANYA JIKA:
     * Kemiripan Nama Usaha ≥ 98%
     * **DAN** Kemiripan Alamat ≥ 98%

---

## 🧠 LOGIKA SISTEM

1. **Normalisasi:**
   Sistem otomatis memperbaiki kata:
   * `JL` -> `JALAN`
   * `KOMPLEK` -> `KOMPLEKS`
   * `WR` -> `TOKO`
   * Menghapus titik, koma, dan spasi ganda.

2. **Pencocokan:**
   Sistem membandingkan baris demi baris. Jika Nama dan Alamat sangat mirip (walaupun ada typo sedikit), sistem akan menandainya sebagai:
   * **Status 9 (Duplikat)**
   * Mengisi kolom `idsbr_master` dengan ID data utama.