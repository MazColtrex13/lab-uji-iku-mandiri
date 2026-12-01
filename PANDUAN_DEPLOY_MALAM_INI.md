# Panduan Deploy Malam Ini (Tanpa Docker) — Lab Uji Sumber Data 11 IKU Mandiri

Folder `d:\CP 2\lab_uji_iku_mandiri\` adalah proyek **mandiri & siap deploy** yang menggantikan Web 3 (`157-66-9-31.sslip.io`) **tanpa Docker**:
- **Saat dijalankan di laptop bersama Laragon**: otomatis membaca *live* dari **MySQL Laragon** (`siakad`, `lppm_mbkm`) & **PostgreSQL Laragon** (`simpeg`, `keuangan`) + Excel + JSON.
- **Saat di-deploy ke Cloud (Render/Railway)**: otomatis memakai database SQLite tertanam di `data/sqlite/`, Excel `data/excel/`, dan JSON `data/json/` sehingga **seluruh 8 kartu sumber data langsung AKTIF (HIJAU)**!

---

## OPSI 1 (TERBAIK & PERMANEN GRATIS) — Deploy ke Render.com (5 Menit, Tanpa Docker)

1. **Buat repositori GitHub baru** (misalnya `lab-uji-iku-mandiri`).
2. **Upload / push isi folder `d:\CP 2\lab_uji_iku_mandiri\`** ke repositori GitHub tersebut:
   ```powershell
   cd "d:\CP 2\lab_uji_iku_mandiri"
   git init
   git add .
   git commit -m "Deploy Lab Uji Sumber Data 11 IKU Mandiri"
   git branch -M main
   git remote add origin https://github.com/<username-github-anda>/lab-uji-iku-mandiri.git
   git push -u origin main
   ```
3. Buka **https://render.com** → Login dengan GitHub → klik **`New +`** → pilih **`Web Service`**.
4. Pilih repositori `lab-uji-iku-mandiri` Anda, lalu pastikan pengaturannya:
   - **Runtime**: `Python 3`
   - **Build Command**: `pip install -r requirements.txt`
   - **Start Command**: `uvicorn app:app --host 0.0.0.0 --port $PORT`
   - **Instance Type**: `Free`
   - **Environment Variables** *(opsional, sudah ada default)*:
     - `PREFER_LARAGON` = `false`
     - `ADMIN_USER` = `admin`
     - `ADMIN_PASS` = `admin123`
5. Klik **`Create Web Service`** → tunggu 2–3 menit hingga status **`Live`**.
6. Buka URL publik Anda, mis. `https://lab-uji-iku-mandiri.onrender.com`:
   - Login dengan **`admin`** / **`admin123`** → **semua 8 kartu sumber data langsung HIJAU (`aktif / siap`)**!
   - Buka `/docs` untuk melihat Swagger seluruh REST API & Neo Feeder.

---

## OPSI 2 (INSTAN 10 DETIK DARI LAPTOP LARAGON) — Pakai Ngrok Bawaan Laragon

Cocok jika ingin langsung demo malam ini dengan koneksi **LIVE ke MySQL & PostgreSQL Laragon** di laptop Anda:
1. Pastikan **Laragon (MySQL + PostgreSQL)** menyala.
2. Jalankan aplikasi lokal di port `8088`:
   ```powershell
   powershell -ExecutionPolicy Bypass -File "d:\CP 2\lab_uji_iku_mandiri\jalankan_lokal_laragon.ps1"
   ```
3. Buka terminal baru dan jalankan Ngrok bawaan Laragon:
   ```powershell
   C:\laragon\bin\ngrok\ngrok.exe http 8088
   ```
   *(Catatan: Jika muncul error `unknown version '3'`, buka `C:\Users\ASUS\AppData\Local\ngrok\ngrok.yml` di Notepad dan ubah baris `version: "3"` menjadi `version: "2"`, lalu simpan dan jalankan ulang.)*
4. Salin URL HTTPS `https://xxxx.ngrok-free.app` yang muncul — web Anda langsung bisa diakses dari internet!

---

## BONUS — Cara Menghubungkan Web Deploy Anda ke `https://157-66-9-30.sslip.io/superadmin/sumber-data`

Setelah Anda mendapat domain publik (misalnya `lab-uji-iku-mandiri.onrender.com`), Anda bisa langsung menyambungkannya ke Panel Admin Datains milik teman Anda:

1. **Tambah Sumber `REST API` (API SINTA / Anjani / Agregat 11 IKU)**:
   - Masuk ke `https://157-66-9-30.sslip.io/superadmin/sumber-data` → **`Tambah Sumber Data Baru`**
   - **Tipe Database**: `REST API`
   - **URL Dasar API**: `https://lab-uji-iku-mandiri.onrender.com`
   - **Nama Header API Key**: `X-API-Key`
   - **Token / API Key**: `uji-rahasia-123`
   - Klik **`Uji Koneksi`** → **`Simpan Koneksi`**.

2. **Tambah Sumber `Neo Feeder PDDikti`**:
   - **Tipe Database**: `Neo Feeder PDDikti`
   - **Host**: `lab-uji-iku-mandiri.onrender.com`
   - **Port**: `443`
   - **Path Web Service**: `/ws/live2.php`
   - **Gunakan HTTPS**: ✅ Aktif
   - **Username Feeder**: `admin_feeder`
   - **Password**: `FeederUji2026`
   - Klik **`Uji Koneksi`** → **`Simpan Koneksi`**.
