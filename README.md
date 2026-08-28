# Pemformat Dokumen Akademik

Aplikasi desktop (Windows/Mac/Linux) untuk mengubah dokumen Word **polos**
(tanpa format khusus) menjadi dokumen **berformat akademik rapi** —
misalnya mengikuti pedoman skripsi/tesis kampus: ukuran kertas & margin
tertentu, font & spasi konsisten, judul BAB/sub-judul berjenjang, serta
penomoran halaman (angka Romawi di bagian awal, angka biasa mulai BAB I).

Pengaturan bawaan aplikasi ini sudah disesuaikan dengan pola dari contoh
dokumen "sebelum" dan "sesudah" yang diberikan (ukuran kertas B5 17,6×25 cm,
font Times New Roman 12pt, dst) — tapi **semua bisa diubah** lewat
antarmuka aplikasi untuk mengikuti pedoman kampus lain.

> ⚠️ **Penting:** ekstrak/unduh **semua file dalam satu folder yang sama**
> (jangan dipisah-pisah). `pemformat_dokumen.py` butuh `format_engine.py`
> persis di sebelahnya untuk bisa berjalan.

---

## 1. Cara Menjalankan

### Windows
1. Pastikan **Python 3.9 atau lebih baru** sudah terpasang. Jika belum,
   unduh di [python.org/downloads](https://python.org/downloads) — **saat
   instalasi, centang kotak "Add python.exe to PATH"**.
2. Dobel-klik **`Jalankan_Windows.bat`**.
   File ini akan otomatis memasang `python-docx` (sekali saja, perlu
   internet) lalu membuka aplikasinya.

### Mac
1. Pastikan Python 3 terpasang (Mac versi baru biasanya sudah ada, atau
   pasang lewat [python.org](https://python.org/downloads) / `brew install python-tk`).
2. Dobel-klik **`jalankan_mac_linux.command`**.
   (Jika muncul peringatan keamanan macOS, klik kanan file → **Open**,
   lalu **Open** sekali lagi.)

### Linux
```bash
sudo apt install python3 python3-tk python3-pip   # sekali saja
pip install python-docx
python3 pemformat_dokumen.py
```

### Menjalankan manual lewat terminal (semua sistem operasi)
```bash
pip install python-docx
python pemformat_dokumen.py
```

> **Catatan:** `format_engine.py` dan `pemformat_dokumen.py` harus berada
> di folder yang sama — yang kedua memuat logika dari yang pertama.

---

## 2. Cara Pakai

1. **Pilih Dokumen** — klik "Pilih berkas…" dan arahkan ke file `.docx`
   yang masih polos/belum diformat. Nama berkas hasil akan terisi
   otomatis (bisa diganti lewat "Simpan sebagai…").
2. **Atur pengaturan** (opsional) di 4 tab yang tersedia:
   - **Ukuran Halaman** — ukuran kertas & margin (ada preset B5/A4/Letter/Folio).
   - **Font & Paragraf** — font Latin & Arab, ukuran, spasi baris, indentasi,
     rata kiri-kanan.
   - **Judul / Heading** — pola judul mana yang dideteksi otomatis
     (BAB, A./B./C., 1./2./3., a./b./c.), serta gaya tampilannya.
   - **Nomor Halaman & Lainnya** — posisi nomor halaman, opsi angka Romawi
     untuk bagian awal, dan penyisipan Daftar Isi otomatis.
3. Klik **"2. Pindai Dokumen"**. Aplikasi akan membaca seluruh paragraf
   dan menandai baris yang kemungkinan judul.
4. **Tinjau hasil pemindaian** di tabel: setiap baris menunjukkan cuplikan
   teks dan level yang terdeteksi (BAB / Judul Bab / Sub A/B/C / Sub 1/2/3
   / Sub a/b/c). Jika ada yang salah deteksi, **pilih baris itu lalu klik
   tombol level yang benar** (termasuk "Bukan judul" untuk membatalkan).
5. Klik **"4. Terapkan Format & Simpan"**. Proses berjalan di latar
   belakang (progress bar berputar); untuk dokumen ratusan halaman biasanya
   perlu beberapa detik. Catatan proses tampil di kotak log paling bawah.
6. Buka file hasil di Word untuk pengecekan akhir.

---

## 3. Yang Otomatis Diformat

- **Seluruh paragraf isi**: font, ukuran, rata kiri-kanan, indentasi baris
  pertama, spasi baris — termasuk teks di dalam tabel (bila ada), dengan
  dukungan font terpisah untuk teks berbahasa Arab dalam paragraf yang sama.
- **Judul berjenjang**: BAB dibuat tebal-tengah-huruf besar dengan halaman
  baru; sub-judul A./B./C., 1./2./3., a./b./c. diberi gaya tebal berjenjang.
  Baris yang jelas merupakan entri Daftar Isi (mis. `"A.  Latar Belakang ... 1"`)
  otomatis **tidak** ikut dideteksi sebagai judul.
- **Ukuran halaman & margin** sesuai pengaturan.
- **Nomor halaman**, termasuk mode dua-bagian (angka Romawi → angka biasa
  mulai BAB pertama) bila diaktifkan.

## 4. Yang PERLU Dirapikan Manual

Karena hanya mengenali pola teks (bukan makna dokumen), beberapa bagian
sebaiknya diperiksa/dirapikan sendiri setelah diproses:
- **Halaman sampul, lembar pengesahan, dsb.** — barisnya (judul skripsi,
  "Oleh:", nama, dst.) tidak mengikuti pola BAB/A./1./a., jadi tidak
  otomatis ditengahkan. Tinggal blok teksnya di Word lalu klik rata-tengah.
- **Kutipan/catatan kaki (footnote)** — aplikasi ini murni memformat
  tampilan, **tidak** menambahkan sitasi/catatan kaki baru.
- **Deteksi "1./2./3." dan "a./b./c."** mati secara bawaan karena berisiko
  salah kena daftar bernomor biasa (mis. daftar pustaka, urutan ucapan
  terima kasih). Nyalakan hanya jika perlu, dan periksa hasil pemindaian
  sebelum menerapkan.
- **Gambar/logo** pada dokumen sumber ikut disalin ke hasil, tapi tata
  letaknya (mis. logo di halaman sampul) tidak diubah otomatis.

---

## 5. Menjadikannya Aplikasi ".exe" Klik-Langsung (Opsional, Windows)

Bagi yang ingin file `.exe` tunggal tanpa perlu mengetik apa pun:

```bash
pip install pyinstaller
pyinstaller --onefile --windowed --name "PemformatDokumen" ^
    --add-data "format_engine.py;." pemformat_dokumen.py
```

Hasilnya ada di folder `dist/PemformatDokumen.exe`. Berkas ini sudah bisa
dibawa/disalin ke komputer Windows lain tanpa perlu memasang Python di sana.

---

## 6. Pemecahan Masalah

| Masalah | Solusi |
|---|---|
| `ModuleNotFoundError: No module named 'docx'` | Jalankan `pip install python-docx` (bukan `pip install docx` — beda paket!) |
| `No module named pip` saat memasang python-docx | Python Anda terpasang tanpa `pip` (biasa pada instalasi minimal/embeddable, **atau Python "stub" dari Microsoft Store** — lihat baris di bawah). Jalankan dulu `python -m ensurepip --upgrade`, baru `python -m pip install python-docx`. Versi terbaru `Jalankan_Windows.bat`/`jalankan_mac_linux.command` sudah mencoba ini otomatis. |
| `ensurepip` juga gagal / muncul peringatan "Python dari Microsoft Store" | Jalankan `where python` di Command Prompt — kalau hasilnya mengandung `WindowsApps`, itu memang stub Microsoft Store yang sering rusak. Perbaikan (perlu **keduanya**): (1) pasang Python asli dari python.org dengan centang "Add python.exe to PATH", **lalu** (2) buka Settings → "Kelola alias eksekusi aplikasi" / "App execution aliases" → matikan toggle `python.exe` & `python3.exe`. Langkah (2) sering terlewat dan membuat `python` tetap memanggil versi Store meski Python asli sudah terpasang. |
| Linux: pip gagal dengan pesan "externally-managed-environment" | Sudah ditangani otomatis oleh `jalankan_mac_linux.command` (mencoba `--user` lalu `--break-system-packages`). Manual: `pip install --break-system-packages python-docx` |
| Tidak menemukan format_engine.py / `ImportError` saat membuka aplikasi | **Penyebab paling umum.** Pastikan SEMUA file (terutama `pemformat_dokumen.py` dan `format_engine.py`) berada di **folder yang sama** — jangan diunduh/dipindah terpisah. Ekstrak dari ZIP ke satu folder, jangan pindahkan sebagian filenya saja. |
| Tombol "python tidak dikenali" di Windows | Python belum masuk PATH — pasang ulang Python dan centang "Add to PATH". `Jalankan_Windows.bat` versi terbaru juga otomatis mencoba perintah `py` sebagai cadangan. |
| Jendela hitam terbuka lalu langsung tertutup | Sudah diperbaiki di versi terbaru `Jalankan_Windows.bat`/`jalankan_mac_linux.command` — jendela sekarang selalu menunggu Anda menekan Enter sebelum tertutup, supaya pesan error sempat terbaca. Jika masih terjadi, jalankan lewat Command Prompt manual (lihat di bawah) supaya pesannya tidak hilang. |
| Muncul pesan "tkinter tidak tersedia" | Instalasi Python Anda tidak menyertakan Tkinter (biasa terjadi pada Python dari Microsoft Store). Pasang ulang dari python.org (Windows/Mac), atau `sudo apt install python3-tk` (Linux). |
| Aplikasi terasa lambat saat memindai dokumen sangat panjang (500+ halaman) | Wajar, tunggu beberapa detik — progress bar akan tetap bergerak |
| Hasil deteksi judul kurang tepat | Gunakan tabel tinjauan di langkah 3 untuk mengoreksi manual sebelum klik "Terapkan" |
| Ingin format berbeda dari bawaan (mis. A4, spasi 1,5) | Ubah di tab pengaturan sebelum memindai — semua bisa disesuaikan |

**Cara melihat pesan error lengkap secara manual (Windows):**
1. Buka folder aplikasi, ketik `cmd` di kotak alamat Explorer lalu Enter (ini membuka Command Prompt langsung di folder itu).
2. Ketik `python pemformat_dokumen.py` (atau `py pemformat_dokumen.py`) lalu Enter.
3. Salin/screenshot pesan error yang muncul untuk ditelusuri lebih lanjut.

---

## 7. Struktur Berkas

```
PemformatDokumen/
├── pemformat_dokumen.py      # Antarmuka aplikasi (GUI)
├── format_engine.py          # Logika pemformatan inti
├── requirements.txt          # Daftar dependensi Python
├── Jalankan_Windows.bat      # Peluncur otomatis utk Windows
├── jalankan_mac_linux.command# Peluncur otomatis utk Mac/Linux
└── README.md                 # Berkas ini
```
