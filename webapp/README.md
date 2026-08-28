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

## Deploy ke platform lain

Karena backend-nya Flask + gunicorn standar (bukan format khusus Render),
config yang sama juga jalan hampir tanpa ubah di **Railway**, **Fly.io**,
**PythonAnywhere**, atau VPS mana pun yang mendukung Python 3.11+:
cukup `pip install -r webapp/requirements.txt` lalu jalankan perintah di
`webapp/Procfile`.

**Vercel** (serverless) BISA menjalankan aplikasi ini karena sudah
stateless, tapi punya dua batasan penting yang perlu disadari:
- Ukuran request Serverless Function dibatasi (~4,5 MB) — dokumen
  skripsi/tesis dengan banyak gambar bisa melebihi itu dan ditolak.
- Waktu eksekusi dibatasi (10-60 detik tergantung paket) — dokumen
  sangat panjang berisiko timeout.

Kalau dokumen yang diproses biasanya kecil (tanpa banyak gambar) dan tidak
terlalu panjang, Vercel tetap bisa dipakai; kalau tidak, Render/Railway/VPS
lebih aman.

## Catatan lain

- Batas ukuran unggahan diatur lewat env var `MAX_UPLOAD_MB` (bawaan 40).
  Turunkan ini kalau platform hosting Anda membatasi ukuran request lebih
  kecil dari itu.
- `app.py` otomatis memakai `debug=False` kecuali env var `FLASK_DEBUG=1`
  diset — jangan nyalakan `debug` di depan internet publik.
