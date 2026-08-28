# Pemformat Dokumen Akademik — Versi Website

Versi web dari aplikasi desktop `pemformat_dokumen.py`. Mesin pemformatan
yang dipakai **sama persis** dengan versi desktop — file `format_engine.py`
di folder induk dipakai ulang apa adanya (di-import langsung, bukan
disalin/ditulis ulang), jadi seluruh fitur (deteksi & koreksi judul,
ukuran halaman, nomor halaman romawi + ganjil/genap per BAB, footnote,
Daftar Isi otomatis, dan halaman administratif Sampul/Pernyataan/
Persetujuan/Pengesahan) bekerja identik dengan aplikasi Tkinter.

## Cara menjalankan (lokal)

```bash
cd webapp
pip install -r requirements.txt
python app.py
```

Lalu buka **http://127.0.0.1:5000** di browser.

## Alur pakai

1. **1. Dokumen** — unggah `.docx` polos, atur nama berkas hasil (opsional).
2. Atur pengaturan di 5 tab (Ukuran Halaman, Font & Paragraf, Judul/Heading,
   Nomor Halaman & Lainnya, Halaman Administratif) — persis seperti versi
   desktop.
3. Klik **"Pindai Dokumen"** — server membaca paragraf & menandai kandidat
   judul, tabel hasil pindaian muncul di browser.
4. **Koreksi bila perlu**: centang baris di tabel, lalu klik salah satu
   tombol level ("BAB", "Sub A/B/C", "Bukan judul", dst) untuk mengubahnya.
5. Klik **"Terapkan Format & Unduh"** — browser mengirim ULANG berkas yang
   sama (masih ada di kolom unggah) beserta koreksi & pengaturan, dan
   dokumen hasil langsung terunduh. Kalau berkas di kolom unggah diganti
   sesudah langkah 3, aplikasi akan meminta Anda memindai ulang.

## Arsitektur singkat — sepenuhnya *stateless*

- `app.py` — backend Flask. **Tidak menyimpan dokumen apa pun di server**
  di antara request — setiap endpoint mandiri:
  - `POST /api/scan` — terima `.docx` + pengaturan → balas daftar kandidat
    judul. Berkas dibuang begitu respons dikirim.
  - `POST /api/process` — terima **ulang** `.docx` yang sama + pengaturan
    final + daftar judul (sudah dikoreksi) + (opsional) data halaman
    administratif & logo → balas file `.docx` hasil.
- `templates/index.html` + `static/app.js` + `static/style.css` — antarmuka
  satu halaman (tab-tab meniru persis GUI Tkinter), memanggil kedua
  endpoint di atas lewat `fetch`, dan menyimpan berkas asli di kolom
  unggah (bukan di server) supaya bisa dikirim ulang saat "Terapkan Format".

Desain stateless ini sengaja dipilih supaya aplikasi bisa dijalankan di
platform APA PUN — termasuk platform serverless (tiap request boleh
mendarat di instance berbeda) maupun server biasa dengan banyak
worker/proses paralel — tanpa perlu database atau penyimpanan sesi
bersama (Redis, dsb).

## Deploy ke Render.com (direkomendasikan)

Repo ini sudah menyertakan `render.yaml` (Blueprint) + `webapp/Procfile`.

1. Push repo ini ke GitHub (lihat langkah di root README/percakapan setup).
2. Di [dashboard.render.com](https://dashboard.render.com), klik
   **New +** → **Blueprint**, lalu pilih repo GitHub ini. Render akan
   membaca `render.yaml` secara otomatis (root dir `webapp`, build
   `pip install -r requirements.txt`, start `gunicorn app:app`).
3. Klik **Apply** / **Create**. Deploy pertama makan waktu beberapa menit
   (memasang lxml dkk). Setelah selesai, situs bisa diakses di URL
   `https://<nama-service>.onrender.com`.
4. Push berikutnya ke branch utama akan auto-deploy ulang.

Kalau tidak pakai Blueprint, bisa juga setup manual: **New Web Service**
→ hubungkan repo → **Root Directory**: `webapp` → **Build Command**:
`pip install -r requirements.txt` → **Start Command**:
`gunicorn app:app --bind 0.0.0.0:$PORT`.

Paket **Free** Render akan "tidur" setelah ~15 menit tanpa trafik (permintaan
pertama sesudahnya jadi lambat ~30-60 detik untuk bangun lagi) — cukup untuk
pemakaian pribadi/demo. Untuk selalu aktif, naik ke paket berbayar (mulai
~$7/bulan).

## Deploy ke PythonAnywhere (gratis, tanpa kartu kredit)

Alternatif Render yang tetap gratis selamanya tanpa perlu kartu kredit.
Setup-nya manual lewat konsol web mereka (tidak perlu install apa pun di
komputer sendiri). Fakta penting: paket gratis "Beginner" PythonAnywhere
membatasi 100 detik CPU/hari, tapi batas itu **hanya berlaku untuk
konsol/scheduled task, bukan untuk web app** — jadi web app di paket
gratis tetap langsung merespons tiap saat, tidak "tidur" seperti Render.
Batas ukuran unggahan globalnya 100 MB (jauh di atas default `MAX_UPLOAD_MB=40`
di app ini).

1. Daftar akun gratis di
   [pythonanywhere.com/registration/register/beginner](https://www.pythonanywhere.com/registration/register/beginner/).
2. Buka tab **Consoles** → **Bash**, lalu clone repo ini:
   ```bash
   git clone https://github.com/santrirevo-droid/pemformat-dokumen-akademik.git
   ```
3. Buat virtualenv & pasang dependensi (sesuaikan versi Python dengan yang
   tersedia di akun Anda, mis. 3.10/3.11):
   ```bash
   mkvirtualenv --python=/usr/bin/python3.10 pemformat-env
   pip install -r pemformat-dokumen-akademik/webapp/requirements.txt
   ```
   (`gunicorn` di requirements tidak dipakai di sini — PythonAnywhere punya
   server WSGI sendiri — aman diabaikan.)
4. Buka tab **Web** → **Add a new web app** → pakai domain gratis
   `<username>.pythonanywhere.com` → pilih **Manual configuration**
   (BUKAN wizard "Flask") → pilih versi Python yang sama dengan virtualenv.
5. Di halaman konfigurasi yang muncul, isi (ganti `<username>` dengan
   username Anda):
   - **Virtualenv**: `/home/<username>/.virtualenvs/pemformat-env`
   - **Code → Source code**: `/home/<username>/pemformat-dokumen-akademik/webapp`
   - **Code → WSGI configuration file**: klik link-nya, hapus semua isinya,
     ganti dengan:
     ```python
     import sys
     path = '/home/<username>/pemformat-dokumen-akademik/webapp'
     if path not in sys.path:
         sys.path.insert(0, path)
     from app import app as application
     ```
   - (Opsional, biar CSS/JS lebih cepat) di **Static files**, tambah
     mapping URL `/static/` → Directory
     `/home/<username>/pemformat-dokumen-akademik/webapp/static`
6. Klik tombol hijau **Reload** di atas halaman Web, lalu buka
   `https://<username>.pythonanywhere.com`.

**Update setelah push ke GitHub berikutnya:** buka Bash console →
`cd pemformat-dokumen-akademik && git pull` → klik **Reload** lagi di
tab Web.

## Deploy ke platform lain

Karena backend-nya Flask + gunicorn standar (bukan format khusus Render),
config yang sama juga jalan hampir tanpa ubah di **Railway**, **Fly.io**,
**Koyeb**, **Google Cloud Run**, atau VPS mana pun yang mendukung
Python 3.11+: cukup `pip install -r webapp/requirements.txt` lalu jalankan
perintah di `webapp/Procfile`.

**Vercel** (serverless) BISA menjalankan aplikasi ini karena sudah
stateless, tapi punya dua batasan penting yang perlu disadari:
- Ukuran request Serverless Function dibatasi (~4,5 MB) — dokumen
  skripsi/tesis dengan banyak gambar bisa melebihi itu dan ditolak.
- Waktu eksekusi dibatasi (10-60 detik tergantung paket) — dokumen
  sangat panjang berisiko timeout.

Kalau dokumen yang diproses biasanya kecil (tanpa banyak gambar) dan tidak
terlalu panjang, Vercel tetap bisa dipakai; kalau tidak, Render/PythonAnywhere/
Railway/VPS lebih aman.

## Catatan lain

- Batas ukuran unggahan diatur lewat env var `MAX_UPLOAD_MB` (bawaan 40).
  Turunkan ini kalau platform hosting Anda membatasi ukuran request lebih
  kecil dari itu.
- `app.py` otomatis memakai `debug=False` kecuali env var `FLASK_DEBUG=1`
  diset — jangan nyalakan `debug` di depan internet publik.
