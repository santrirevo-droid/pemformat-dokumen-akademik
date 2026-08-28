#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pemformat Dokumen Akademik
===========================
Aplikasi desktop (Windows/Mac/Linux) untuk mengubah dokumen Word "polos"
(tanpa format khusus) menjadi dokumen berformat akademik yang rapi -
misalnya mengikuti pedoman skripsi/tesis kampus: ukuran kertas & margin
tertentu, font & spasi konsisten, judul BAB/sub-judul yang berjenjang,
serta penomoran halaman (romawi di bagian awal, angka mulai BAB I).

Cara pakai (lihat juga README.md):
    1. Pasang Python 3.9+ (sudah ada di Windows/Mac versi baru, atau unduh
       di python.org - saat instalasi centang "Add Python to PATH").
    2. Buka Command Prompt / Terminal di folder ini, lalu jalankan:
           pip install python-docx
           python pemformat_dokumen.py
       (Atau di Windows, cukup dobel-klik "Jalankan.bat")

File ini HANYA berisi antarmuka (GUI). Seluruh logika pemformatan ada
di format_engine.py pada folder yang sama.
"""
from __future__ import annotations

import os
import queue
import sys
import threading
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from format_engine import (
        LEVEL_LABEL,
        DataAdministratif,
        KandidatJudul,
        PengaturanFormat,
        muat_dokumen,
        scan_dokumen,
        terapkan_format,
    )
except ImportError as exc:  # pragma: no cover - pesan bantuan utk pengguna awam
    import tkinter.messagebox as _mb
    _root = tk.Tk()
    _root.withdraw()
    _mb.showerror(
        "Modul tidak ditemukan",
        "Tidak bisa memuat format_engine.py atau python-docx.\n\n"
        "Pastikan:\n"
        "1) File format_engine.py ada di folder yang sama dengan file ini.\n"
        "2) python-docx sudah terpasang, jalankan:\n"
        "   pip install python-docx\n\n"
        f"Detail error: {exc}",
    )
    sys.exit(1)


APP_TITLE = "Pemformat Dokumen Akademik"

LEVEL_KE_LABEL_SINGKAT = {
    "bab": "BAB",
    "judul_bab": "Judul Bab",
    "a": "Sub A/B/C",
    "num": "Sub 1/2/3",
    "low": "Sub a/b/c",
    None: "Bukan judul",
}

PRESET_KERTAS = {
    "B5 (seperti contoh - 17,6 x 25 cm)": (17.6, 25.0),
    "A4 (21 x 29,7 cm)": (21.0, 29.7),
    "Letter/US (21,59 x 27,94 cm)": (21.59, 27.94),
    "F4/Folio (21,59 x 33 cm)": (21.59, 33.0),
}

PRESET_MARGIN = {
    "Seperti contoh (2,5 cm rata)": (2.5, 2.5, 2.5, 2.5),
    "Standar skripsi umum (4-3-3-3)": (4.0, 3.0, 3.0, 4.0),
    "Sempit (2 cm rata)": (2.0, 2.0, 2.0, 2.0),
}

POSISI_NOMOR_LABEL = {
    "bawah-tengah": "Tengah bawah",
    "atas-kanan": "Kanan atas",
    "atas-tengah": "Tengah atas",
}


def cm(v):
    return f"{v:.2f}".rstrip("0").rstrip(".")


class AplikasiPemformat(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1040x820")
        self.minsize(760, 480)

        self.doc = None
        self.kandidat: list[KandidatJudul] = []
        self.path_masuk = tk.StringVar()
        self.path_keluar = tk.StringVar()
        self.status = tk.StringVar(value="Silakan pilih dokumen Word yang ingin diformat.")

        self._antrian: "queue.Queue[tuple[str, object]]" = queue.Queue()
        self._sedang_proses = False

        self._bangun_variabel_pengaturan()
        self._bangun_ui()
        self.after(100, self._poll_antrian)

    # ------------------------------------------------------------------
    # Variabel pengaturan (terhubung ke widget)
    # ------------------------------------------------------------------
    def _bangun_variabel_pengaturan(self):
        p = PengaturanFormat()

        self.v_preset_kertas = tk.StringVar(value="B5 (seperti contoh - 17,6 x 25 cm)")
        self.v_lebar = tk.DoubleVar(value=p.lebar_kertas_cm)
        self.v_tinggi = tk.DoubleVar(value=p.tinggi_kertas_cm)

        self.v_preset_margin = tk.StringVar(value="Seperti contoh (2,5 cm rata)")
        self.v_margin_atas = tk.DoubleVar(value=p.margin_atas_cm)
        self.v_margin_bawah = tk.DoubleVar(value=p.margin_bawah_cm)
        self.v_margin_kiri = tk.DoubleVar(value=p.margin_kiri_cm)
        self.v_margin_kanan = tk.DoubleVar(value=p.margin_kanan_cm)

        self.v_font_latin = tk.StringVar(value=p.font_latin)
        self.v_ukuran_latin = tk.DoubleVar(value=p.ukuran_font_latin_pt)
        self.v_font_arab = tk.StringVar(value=p.font_arab)
        self.v_ukuran_arab = tk.DoubleVar(value=p.ukuran_font_arab_pt)
        self.v_spasi = tk.StringVar(value="1.0 (Tunggal, seperti contoh)")
        self.v_indent = tk.DoubleVar(value=p.indentasi_baris_pertama_cm)
        self.v_rata = tk.BooleanVar(value=p.rata_kiri_kanan)
        self.v_spasi_setelah = tk.DoubleVar(value=p.spasi_setelah_paragraf_pt)

        self.v_deteksi_bab = tk.BooleanVar(value=p.deteksi_bab)
        self.v_deteksi_a = tk.BooleanVar(value=p.deteksi_huruf_besar)
        self.v_deteksi_num = tk.BooleanVar(value=p.deteksi_angka)
        self.v_deteksi_low = tk.BooleanVar(value=p.deteksi_huruf_kecil)
        self.v_halaman_baru_bab = tk.BooleanVar(value=p.halaman_baru_tiap_bab)
        self.v_besar_judul_bab = tk.BooleanVar(value=p.huruf_besar_judul_bab)
        self.v_jarak_atas_bab = tk.DoubleVar(value=p.jarak_atas_judul_bab_cm)
        self.v_ukuran_bab = tk.DoubleVar(value=p.ukuran_font_bab_pt)
        self.v_ukuran_a = tk.DoubleVar(value=p.ukuran_font_subbab_a_pt)
        self.v_ukuran_num = tk.DoubleVar(value=p.ukuran_font_subbab_angka_pt)
        self.v_ukuran_low = tk.DoubleVar(value=p.ukuran_font_subbab_huruf_kecil_pt)
        self.v_spasi_subbab_a = tk.DoubleVar(value=p.spasi_sebelum_subbab_a_pt)
        self.v_spasi_transisi = tk.DoubleVar(value=p.spasi_transisi_judul_pt)

        self.v_nomor_aktif = tk.BooleanVar(value=p.nomor_halaman_aktif)
        self.v_posisi_nomor = tk.StringVar(value=POSISI_NOMOR_LABEL[p.posisi_nomor_halaman])
        self.v_romawi = tk.BooleanVar(value=p.romawi_untuk_bagian_awal)
        self.v_ganjil_genap = tk.BooleanVar(value=p.nomor_halaman_ganjil_genap)
        self.v_footnote_restart_bab = tk.BooleanVar(value=p.catatan_kaki_mulai_ulang_tiap_bab)

        self.v_footnote_aktif = tk.BooleanVar(value=p.format_catatan_kaki_aktif)
        self.v_ukuran_footnote = tk.DoubleVar(value=p.ukuran_font_catatan_kaki_pt)
        self.v_ukuran_footnote_arab = tk.DoubleVar(value=p.ukuran_font_catatan_kaki_arab_pt)

        self.v_toc = tk.BooleanVar(value=p.sisipkan_daftar_isi)

        # --- Halaman administratif (opsional) ---
        da = DataAdministratif()
        self.v_admin_cover = tk.BooleanVar(value=False)
        self.v_admin_pernyataan = tk.BooleanVar(value=False)
        self.v_admin_persetujuan = tk.BooleanVar(value=False)
        self.v_admin_pengesahan = tk.BooleanVar(value=False)
        self.v_admin_jenis_karya = tk.StringVar(value=da.jenis_karya)
        self.v_admin_judul = tk.StringVar(value="")
        self.v_admin_nama = tk.StringVar(value="")
        self.v_admin_nim = tk.StringVar(value="")
        self.v_admin_prodi = tk.StringVar(value="")
        self.v_admin_konsentrasi = tk.StringVar(value="")
        self.v_admin_prodi_lengkap = tk.StringVar(value="")
        self.v_admin_strata = tk.StringVar(value=da.strata)
        self.v_admin_gelar = tk.StringVar(value=da.gelar)
        self.v_admin_kota = tk.StringVar(value=da.kota)
        self.v_admin_tanggal = tk.StringVar(value="")
        self.v_admin_pembimbing1 = tk.StringVar(value="")
        self.v_admin_pembimbing2 = tk.StringVar(value="")
        self.v_admin_ketua = tk.StringVar(value="")
        self.v_admin_penguji1 = tk.StringVar(value="")
        self.v_admin_penguji2 = tk.StringVar(value="")
        self.v_admin_sekretaris = tk.StringVar(value="")
        self.v_admin_kampus_lengkap = tk.StringVar(value=da.nama_kampus_lengkap)
        self.v_admin_tahun_m = tk.StringVar(value="")
        self.v_admin_tahun_h = tk.StringVar(value="")
        self.v_admin_sisip_logo = tk.BooleanVar(value=False)
        self.v_admin_path_logo = tk.StringVar(value="")

    def _ambil_data_admin(self):
        """Mengembalikan (DataAdministratif, dict_aktif). dict_aktif berisi
        kunci 'cover'/'pernyataan'/'persetujuan'/'pengesahan' -> bool."""
        aktif = {
            "cover": self.v_admin_cover.get(),
            "pernyataan": self.v_admin_pernyataan.get(),
            "persetujuan": self.v_admin_persetujuan.get(),
            "pengesahan": self.v_admin_pengesahan.get(),
        }
        if not any(aktif.values()):
            return None, aktif
        data = DataAdministratif(
            jenis_karya=self.v_admin_jenis_karya.get().strip() or "TESIS",
            judul=self.v_admin_judul.get().strip(),
            nama=self.v_admin_nama.get().strip(),
            nim=self.v_admin_nim.get().strip(),
            program_studi=self.v_admin_prodi.get().strip(),
            konsentrasi=self.v_admin_konsentrasi.get().strip(),
            nama_program_lengkap=self.v_admin_prodi_lengkap.get().strip(),
            strata=self.v_admin_strata.get().strip() or "Strata Satu",
            gelar=self.v_admin_gelar.get().strip(),
            kota=self.v_admin_kota.get().strip() or "Jakarta",
            tanggal=self.v_admin_tanggal.get().strip(),
            pembimbing_1=self.v_admin_pembimbing1.get().strip(),
            pembimbing_2=self.v_admin_pembimbing2.get().strip(),
            ketua_sidang=self.v_admin_ketua.get().strip(),
            penguji_1=self.v_admin_penguji1.get().strip(),
            penguji_2=self.v_admin_penguji2.get().strip(),
            sekretaris=self.v_admin_sekretaris.get().strip(),
            nama_kampus_lengkap=self.v_admin_kampus_lengkap.get().strip()
            or "PASCASARJANA UNIVERSITAS PTIQ JAKARTA",
            tahun_masehi=self.v_admin_tahun_m.get().strip(),
            tahun_hijriah=self.v_admin_tahun_h.get().strip(),
            sisipkan_logo=self.v_admin_sisip_logo.get(),
            path_logo=self.v_admin_path_logo.get().strip(),
        )
        return data, aktif

    def _ambil_pengaturan(self) -> PengaturanFormat:
        peta_posisi = {v: k for k, v in POSISI_NOMOR_LABEL.items()}
        try:
            spasi = float(self.v_spasi.get().split()[0])
        except (ValueError, IndexError):
            spasi = 1.0
        return PengaturanFormat(
            lebar_kertas_cm=self.v_lebar.get(),
            tinggi_kertas_cm=self.v_tinggi.get(),
            margin_atas_cm=self.v_margin_atas.get(),
            margin_bawah_cm=self.v_margin_bawah.get(),
            margin_kiri_cm=self.v_margin_kiri.get(),
            margin_kanan_cm=self.v_margin_kanan.get(),
            font_latin=self.v_font_latin.get().strip() or "Times New Roman",
            ukuran_font_latin_pt=self.v_ukuran_latin.get(),
            font_arab=self.v_font_arab.get().strip() or "Traditional Arabic",
            ukuran_font_arab_pt=self.v_ukuran_arab.get(),
            spasi_baris=spasi,
            indentasi_baris_pertama_cm=self.v_indent.get(),
            rata_kiri_kanan=self.v_rata.get(),
            spasi_setelah_paragraf_pt=self.v_spasi_setelah.get(),
            deteksi_bab=self.v_deteksi_bab.get(),
            deteksi_huruf_besar=self.v_deteksi_a.get(),
            deteksi_angka=self.v_deteksi_num.get(),
            deteksi_huruf_kecil=self.v_deteksi_low.get(),
            halaman_baru_tiap_bab=self.v_halaman_baru_bab.get(),
            huruf_besar_judul_bab=self.v_besar_judul_bab.get(),
            jarak_atas_judul_bab_cm=self.v_jarak_atas_bab.get(),
            ukuran_font_bab_pt=self.v_ukuran_bab.get(),
            ukuran_font_subbab_a_pt=self.v_ukuran_a.get(),
            ukuran_font_subbab_angka_pt=self.v_ukuran_num.get(),
            ukuran_font_subbab_huruf_kecil_pt=self.v_ukuran_low.get(),
            spasi_sebelum_subbab_a_pt=self.v_spasi_subbab_a.get(),
            spasi_transisi_judul_pt=self.v_spasi_transisi.get(),
            nomor_halaman_aktif=self.v_nomor_aktif.get(),
            posisi_nomor_halaman=peta_posisi.get(self.v_posisi_nomor.get(), "bawah-tengah"),
            romawi_untuk_bagian_awal=self.v_romawi.get(),
            nomor_halaman_ganjil_genap=self.v_ganjil_genap.get(),
            catatan_kaki_mulai_ulang_tiap_bab=self.v_footnote_restart_bab.get(),
            format_catatan_kaki_aktif=self.v_footnote_aktif.get(),
            ukuran_font_catatan_kaki_pt=self.v_ukuran_footnote.get(),
            ukuran_font_catatan_kaki_arab_pt=self.v_ukuran_footnote_arab.get(),
            sisipkan_daftar_isi=self.v_toc.get(),
        )

    # ------------------------------------------------------------------
    # UI
    # ------------------------------------------------------------------
    def _bangun_ui(self):
        pad = dict(padx=10, pady=6)

        # Seluruh isi window dibungkus canvas+scrollbar supaya tetap bisa
        # diakses penuh walau di layar/monitor yang lebih kecil.
        luar = ttk.Frame(self)
        luar.pack(fill="both", expand=True)
        canvas = tk.Canvas(luar, highlightthickness=0)
        vsb_utama = ttk.Scrollbar(luar, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb_utama.set)
        vsb_utama.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        induk = ttk.Frame(canvas)
        jendela_id = canvas.create_window((0, 0), window=induk, anchor="nw")

        def _sinkron_scrollregion(_evt=None):
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _sinkron_lebar(evt):
            canvas.itemconfigure(jendela_id, width=evt.width)

        induk.bind("<Configure>", _sinkron_scrollregion)
        canvas.bind("<Configure>", _sinkron_lebar)

        def _roda_mouse(evt):
            delta = -1 if evt.num == 5 or evt.delta < 0 else 1
            canvas.yview_scroll(-delta, "units")

        canvas.bind_all("<MouseWheel>", _roda_mouse)   # Windows/Mac
        canvas.bind_all("<Button-4>", _roda_mouse)      # Linux scroll up
        canvas.bind_all("<Button-5>", _roda_mouse)      # Linux scroll down

        self._induk = induk  # dipakai semua _tab_* & widget berikut sbg parent

        judul = ttk.Label(induk, text=APP_TITLE, font=("", 15, "bold"))
        judul.pack(anchor="w", padx=14, pady=(12, 0))
        sub = ttk.Label(
            induk,
            text="Ubah dokumen Word polos menjadi dokumen berformat akademik rapi.",
            foreground="#555",
        )
        sub.pack(anchor="w", padx=14, pady=(0, 8))

        # ---- Bagian file ----
        frame_file = ttk.LabelFrame(induk, text="1. Dokumen")
        frame_file.pack(fill="x", padx=12, pady=6)
        frame_file.columnconfigure(1, weight=1)

        ttk.Label(frame_file, text="Dokumen sumber (.docx):").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(frame_file, textvariable=self.path_masuk).grid(row=0, column=1, sticky="ew", **pad)
        ttk.Button(frame_file, text="Pilih berkas…", command=self._pilih_file_masuk).grid(
            row=0, column=2, **pad
        )

        ttk.Label(frame_file, text="Simpan hasil sebagai:").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(frame_file, textvariable=self.path_keluar).grid(row=1, column=1, sticky="ew", **pad)
        ttk.Button(frame_file, text="Simpan sebagai…", command=self._pilih_file_keluar).grid(
            row=1, column=2, **pad
        )

        # ---- Bagian pengaturan (tab) ----
        notebook = ttk.Notebook(induk)
        notebook.pack(fill="x", padx=12, pady=6)
        self._tab_halaman(notebook)
        self._tab_teks(notebook)
        self._tab_judul(notebook)
        self._tab_nomor_lainnya(notebook)
        self._tab_administratif(notebook)

        # ---- Tombol pindai ----
        frame_aksi1 = ttk.Frame(induk)
        frame_aksi1.pack(fill="x", padx=12, pady=(8, 2))
        self.btn_pindai = ttk.Button(
            frame_aksi1, text="2. Pindai Dokumen (deteksi judul)", command=self._mulai_pindai
        )
        self.btn_pindai.pack(side="left")
        ttk.Label(
            frame_aksi1,
            text="  Pindai dulu supaya Anda bisa meninjau/mengoreksi judul yang terdeteksi.",
            foreground="#666",
        ).pack(side="left")

        # ---- Panel hasil pindai ----
        frame_hasil = ttk.LabelFrame(induk, text="3. Tinjau judul yang terdeteksi (opsional - boleh dikoreksi)")
        frame_hasil.pack(fill="both", padx=12, pady=6)

        kolom = ("no", "cuplikan", "level")
        self.tabel = ttk.Treeview(frame_hasil, columns=kolom, show="headings", selectmode="extended", height=6)
        self.tabel.heading("no", text="#")
        self.tabel.heading("cuplikan", text="Cuplikan teks paragraf")
        self.tabel.heading("level", text="Level terdeteksi")
        self.tabel.column("no", width=50, anchor="center", stretch=False)
        self.tabel.column("cuplikan", width=560, anchor="w")
        self.tabel.column("level", width=140, anchor="center", stretch=False)
        vsb = ttk.Scrollbar(frame_hasil, orient="vertical", command=self.tabel.yview)
        self.tabel.configure(yscrollcommand=vsb.set)
        self.tabel.grid(row=0, column=0, sticky="nsew", padx=(10, 0), pady=8)
        vsb.grid(row=0, column=1, sticky="ns", pady=8, padx=(0, 10))
        frame_hasil.rowconfigure(0, weight=1)
        frame_hasil.columnconfigure(0, weight=1)

        frame_ubah = ttk.Frame(frame_hasil)
        frame_ubah.grid(row=1, column=0, columnspan=2, sticky="w", padx=10, pady=(0, 8))
        ttk.Label(frame_ubah, text="Ubah baris terpilih jadi:").pack(side="left", padx=(0, 6))
        for level, label in [
            ("bab", "BAB"), ("judul_bab", "Judul Bab"), ("a", "Sub A/B/C"),
            ("num", "Sub 1/2/3"), ("low", "Sub a/b/c"), (None, "Bukan judul"),
        ]:
            ttk.Button(
                frame_ubah, text=label, width=11,
                command=lambda lv=level: self._ubah_level_terpilih(lv),
            ).pack(side="left", padx=2)

        # ---- Tombol proses akhir ----
        frame_aksi2 = ttk.Frame(induk)
        frame_aksi2.pack(fill="x", padx=12, pady=(2, 6))
        self.btn_proses = ttk.Button(
            frame_aksi2, text="4. Terapkan Format & Simpan", command=self._mulai_proses,
            state="disabled",
        )
        self.btn_proses.pack(side="left")
        self.progress = ttk.Progressbar(frame_aksi2, mode="indeterminate", length=200)
        self.progress.pack(side="left", padx=10)

        # ---- Log ----
        frame_log = ttk.LabelFrame(induk, text="Catatan proses")
        frame_log.pack(fill="both", padx=12, pady=(0, 10))
        self.log = tk.Text(frame_log, height=4, wrap="word", state="disabled",
                            bg="#f7f7f7", relief="flat")
        self.log.pack(fill="both", expand=True, padx=8, pady=6)

        ttk.Label(induk, textvariable=self.status, foreground="#333").pack(
            anchor="w", padx=16, pady=(0, 8)
        )

    def _tab_halaman(self, notebook):
        f = ttk.Frame(notebook, padding=12)
        notebook.add(f, text="Ukuran Halaman")
        pad = dict(padx=6, pady=5, sticky="w")

        ttk.Label(f, text="Preset ukuran kertas:").grid(row=0, column=0, **pad)
        combo = ttk.Combobox(f, textvariable=self.v_preset_kertas, values=list(PRESET_KERTAS),
                              width=34, state="readonly")
        combo.grid(row=0, column=1, columnspan=3, sticky="w", padx=6, pady=5)
        combo.bind("<<ComboboxSelected>>", self._terapkan_preset_kertas)

        ttk.Label(f, text="Lebar (cm):").grid(row=1, column=0, **pad)
        ttk.Entry(f, textvariable=self.v_lebar, width=8).grid(row=1, column=1, sticky="w", padx=6, pady=5)
        ttk.Label(f, text="Tinggi (cm):").grid(row=1, column=2, **pad)
        ttk.Entry(f, textvariable=self.v_tinggi, width=8).grid(row=1, column=3, sticky="w", padx=6, pady=5)

        ttk.Separator(f, orient="horizontal").grid(row=2, column=0, columnspan=4, sticky="ew", pady=10)

        ttk.Label(f, text="Preset margin:").grid(row=3, column=0, **pad)
        combo2 = ttk.Combobox(f, textvariable=self.v_preset_margin, values=list(PRESET_MARGIN),
                               width=34, state="readonly")
        combo2.grid(row=3, column=1, columnspan=3, sticky="w", padx=6, pady=5)
        combo2.bind("<<ComboboxSelected>>", self._terapkan_preset_margin)

        ttk.Label(f, text="Atas (cm):").grid(row=4, column=0, **pad)
        ttk.Entry(f, textvariable=self.v_margin_atas, width=8).grid(row=4, column=1, sticky="w", padx=6, pady=5)
        ttk.Label(f, text="Bawah (cm):").grid(row=4, column=2, **pad)
        ttk.Entry(f, textvariable=self.v_margin_bawah, width=8).grid(row=4, column=3, sticky="w", padx=6, pady=5)
        ttk.Label(f, text="Kiri (cm):").grid(row=5, column=0, **pad)
        ttk.Entry(f, textvariable=self.v_margin_kiri, width=8).grid(row=5, column=1, sticky="w", padx=6, pady=5)
        ttk.Label(f, text="Kanan (cm):").grid(row=5, column=2, **pad)
        ttk.Entry(f, textvariable=self.v_margin_kanan, width=8).grid(row=5, column=3, sticky="w", padx=6, pady=5)

    def _terapkan_preset_kertas(self, *_):
        lebar, tinggi = PRESET_KERTAS[self.v_preset_kertas.get()]
        self.v_lebar.set(lebar)
        self.v_tinggi.set(tinggi)

    def _terapkan_preset_margin(self, *_):
        atas, bawah, kiri, kanan = PRESET_MARGIN[self.v_preset_margin.get()]
        self.v_margin_atas.set(atas)
        self.v_margin_bawah.set(bawah)
        self.v_margin_kiri.set(kiri)
        self.v_margin_kanan.set(kanan)

    def _tab_teks(self, notebook):
        f = ttk.Frame(notebook, padding=12)
        notebook.add(f, text="Font & Paragraf")
        pad = dict(padx=6, pady=5, sticky="w")

        ttk.Label(f, text="Font teks Latin:").grid(row=0, column=0, **pad)
        ttk.Entry(f, textvariable=self.v_font_latin, width=22).grid(row=0, column=1, sticky="w", padx=6, pady=5)
        ttk.Label(f, text="Ukuran (pt):").grid(row=0, column=2, **pad)
        ttk.Entry(f, textvariable=self.v_ukuran_latin, width=6).grid(row=0, column=3, sticky="w", padx=6, pady=5)

        ttk.Label(f, text="Font teks Arab:").grid(row=1, column=0, **pad)
        ttk.Entry(f, textvariable=self.v_font_arab, width=22).grid(row=1, column=1, sticky="w", padx=6, pady=5)
        ttk.Label(f, text="Ukuran (pt):").grid(row=1, column=2, **pad)
        ttk.Entry(f, textvariable=self.v_ukuran_arab, width=6).grid(row=1, column=3, sticky="w", padx=6, pady=5)
        ttk.Label(f, text="(dipakai otomatis hanya utk huruf Arab dalam teks)",
                  foreground="#777").grid(row=2, column=0, columnspan=4, sticky="w", padx=6)

        ttk.Separator(f, orient="horizontal").grid(row=3, column=0, columnspan=4, sticky="ew", pady=10)

        ttk.Label(f, text="Spasi baris:").grid(row=4, column=0, **pad)
        ttk.Combobox(
            f, textvariable=self.v_spasi, state="readonly", width=26,
            values=[
                "1.0 (Tunggal, seperti contoh)", "1.15 (Rapat)",
                "1.5 (Satu setengah)", "2.0 (Ganda)",
            ],
        ).grid(row=4, column=1, columnspan=2, sticky="w", padx=6, pady=5)

        ttk.Label(f, text="Indentasi baris pertama (cm):").grid(row=5, column=0, **pad)
        ttk.Entry(f, textvariable=self.v_indent, width=8).grid(row=5, column=1, sticky="w", padx=6, pady=5)

        ttk.Checkbutton(f, text="Rata kiri-kanan (justify)", variable=self.v_rata).grid(
            row=6, column=0, columnspan=2, sticky="w", padx=6, pady=5
        )

        ttk.Label(f, text="Spasi setelah paragraf (pt):").grid(row=7, column=0, **pad)
        ttk.Entry(f, textvariable=self.v_spasi_setelah, width=8).grid(row=7, column=1, sticky="w", padx=6, pady=5)

    def _tab_judul(self, notebook):
        f = ttk.Frame(notebook, padding=12)
        notebook.add(f, text="Judul / Heading")

        box1 = ttk.LabelFrame(f, text="Deteksi otomatis judul berdasarkan pola teks")
        box1.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(box1, text="Judul BAB, misalnya \u201cBAB I\u201d", variable=self.v_deteksi_bab).pack(
            anchor="w", padx=10, pady=3
        )
        ttk.Checkbutton(
            box1, text="Sub-judul \u201cA.  B.  C.\u201d (risiko salah-deteksi rendah)",
            variable=self.v_deteksi_a,
        ).pack(anchor="w", padx=10, pady=3)
        ttk.Checkbutton(
            box1,
            text="Sub-judul \u201c1.  2.  3.\u201d (\u26a0 bisa salah kena daftar/nomor urut biasa - periksa hasil pindai)",
            variable=self.v_deteksi_num,
        ).pack(anchor="w", padx=10, pady=3)
        ttk.Checkbutton(
            box1,
            text="Sub-judul \u201ca.  b.  c.\u201d (\u26a0 bisa salah kena daftar/nomor urut biasa - periksa hasil pindai)",
            variable=self.v_deteksi_low,
        ).pack(anchor="w", padx=10, pady=3)

        box2 = ttk.LabelFrame(f, text="Gaya judul BAB (sesuai Pedoman Penulisan)")
        box2.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(box2, text="Mulai halaman baru setiap BAB", variable=self.v_halaman_baru_bab).grid(
            row=0, column=0, columnspan=4, sticky="w", padx=10, pady=3
        )
        ttk.Checkbutton(
            box2, text="Tulis BAB & judul bab dengan HURUF BESAR semua", variable=self.v_besar_judul_bab
        ).grid(row=1, column=0, columnspan=4, sticky="w", padx=10, pady=3)
        ttk.Label(box2, text="Jarak dari atas halaman ke judul BAB (cm):").grid(
            row=2, column=0, sticky="w", padx=10, pady=5
        )
        ttk.Entry(box2, textvariable=self.v_jarak_atas_bab, width=6).grid(row=2, column=1, sticky="w", pady=5)
        ttk.Label(box2, text="(Pedoman: margin atas 10cm \u2192 disimulasikan sbg 7,5cm tambahan "
                              "di atas margin normal 2,5cm)", foreground="#777").grid(
            row=3, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 5)
        )
        ttk.Label(box2, text="Jarak sebelum sub-judul A./B./C. (pt):").grid(row=4, column=0, sticky="w", padx=10, pady=5)
        ttk.Entry(box2, textvariable=self.v_spasi_subbab_a, width=6).grid(row=4, column=1, sticky="w", pady=5)
        ttk.Label(box2, text="(Pedoman: \u201ctiga spasi\u201d)", foreground="#777").grid(
            row=4, column=2, sticky="w", padx=6
        )
        ttk.Label(box2, text="Jarak transisi judul lainnya (pt):").grid(row=5, column=0, sticky="w", padx=10, pady=5)
        ttk.Entry(box2, textvariable=self.v_spasi_transisi, width=6).grid(row=5, column=1, sticky="w", pady=5)
        ttk.Label(box2, text="(Pedoman: \u201c1,5 spasi\u201d)", foreground="#777").grid(
            row=5, column=2, sticky="w", padx=6
        )

        box3 = ttk.LabelFrame(f, text="Ukuran font tiap level judul (pt)")
        box3.pack(fill="x")
        for i, (label, var) in enumerate([
            ("Judul BAB", self.v_ukuran_bab),
            ("Sub A/B/C", self.v_ukuran_a),
            ("Sub 1/2/3", self.v_ukuran_num),
            ("Sub a/b/c", self.v_ukuran_low),
        ]):
            ttk.Label(box3, text=label + ":").grid(row=0, column=i * 2, sticky="w", padx=(10, 2), pady=8)
            ttk.Entry(box3, textvariable=var, width=5).grid(row=0, column=i * 2 + 1, sticky="w", padx=(0, 10))

    def _tab_nomor_lainnya(self, notebook):
        f = ttk.Frame(notebook, padding=12)
        notebook.add(f, text="Nomor Halaman & Lainnya")

        box1 = ttk.LabelFrame(f, text="Penomoran halaman - bagian awal (Romawi)")
        box1.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(box1, text="Tambahkan nomor halaman", variable=self.v_nomor_aktif).grid(
            row=0, column=0, columnspan=2, sticky="w", padx=10, pady=4
        )
        ttk.Label(box1, text="Posisi (bagian awal):").grid(row=1, column=0, sticky="w", padx=10, pady=4)
        ttk.Combobox(
            box1, textvariable=self.v_posisi_nomor, state="readonly", width=16,
            values=list(POSISI_NOMOR_LABEL.values()),
        ).grid(row=1, column=1, sticky="w", pady=4)
        ttk.Checkbutton(
            box1,
            text="Angka Romawi (i, ii, iii, \u2026) utk halaman sebelum BAB pertama",
            variable=self.v_romawi,
        ).grid(row=2, column=0, columnspan=2, sticky="w", padx=10, pady=(4, 0))
        ttk.Label(
            box1, text="lalu mulai ulang 1, 2, 3, \u2026 dari BAB pertama", foreground="#666",
        ).grid(row=3, column=0, columnspan=2, sticky="w", padx=(30, 10), pady=(0, 4))

        box_bab = ttk.LabelFrame(f, text="Penomoran halaman - bagian isi/BAB (sesuai Pedoman Penulisan)")
        box_bab.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(
            box_bab,
            text="Pakai aturan resmi: ganjil di kanan-atas, genap di kiri-atas,",
            variable=self.v_ganjil_genap,
        ).grid(row=0, column=0, sticky="w", padx=10, pady=(4, 0))
        ttk.Label(
            box_bab, text="kecuali halaman pertama tiap BAB di tengah-bawah "
                          "(tiap BAB otomatis jadi section tersendiri)",
            foreground="#666",
        ).grid(row=1, column=0, sticky="w", padx=(30, 10), pady=(0, 4))
        ttk.Checkbutton(
            box_bab, text="Nomor catatan kaki mulai ulang dari 1 di tiap BAB",
            variable=self.v_footnote_restart_bab,
        ).grid(row=2, column=0, sticky="w", padx=10, pady=(4, 6))
        ttk.Label(
            box_bab,
            text="\u26a0 Pratinjau lokal aplikasi ini (LibreOffice) kadang tidak menampilkan nomor\n"
                 "halaman pertama tiap BAB dgn sempurna akibat keterbatasan mesin pratinjau -\n"
                 "berkasnya sendiri sudah benar dan akan tampil normal saat dibuka di Word.",
            foreground="#a06000", justify="left",
        ).grid(row=3, column=0, sticky="w", padx=10, pady=(0, 6))

        box_fn = ttk.LabelFrame(f, text="Catatan kaki (footnote)")
        box_fn.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(
            box_fn, text="Rapikan format catatan kaki (font & rata kiri-kanan)",
            variable=self.v_footnote_aktif,
        ).grid(row=0, column=0, columnspan=4, sticky="w", padx=10, pady=4)
        ttk.Label(box_fn, text="Ukuran font Latin (pt):").grid(row=1, column=0, sticky="w", padx=10, pady=4)
        ttk.Entry(box_fn, textvariable=self.v_ukuran_footnote, width=6).grid(row=1, column=1, sticky="w", pady=4)
        ttk.Label(box_fn, text="Ukuran font Arab (pt):").grid(row=1, column=2, sticky="w", padx=10, pady=4)
        ttk.Entry(box_fn, textvariable=self.v_ukuran_footnote_arab, width=6).grid(row=1, column=3, sticky="w", pady=4)

        box2 = ttk.LabelFrame(f, text="Lainnya")
        box2.pack(fill="x")
        ttk.Checkbutton(
            box2,
            text="Sisipkan bidang Daftar Isi otomatis (di paragraf berjudul \u201cDAFTAR ISI\u201d, "
                 "perlu di-update sekali di Word)",
            variable=self.v_toc,
        ).pack(anchor="w", padx=10, pady=6)

    def _tab_administratif(self, notebook):
        f = ttk.Frame(notebook, padding=12)
        notebook.add(f, text="Halaman Administratif")
        pad = dict(padx=6, pady=4, sticky="w")

        box0 = ttk.LabelFrame(f, text="Halaman yang disisipkan (menggantikan bagian berjudul sama bila ada)")
        box0.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(box0, text="Sampul (Cover)", variable=self.v_admin_cover).grid(
            row=0, column=0, sticky="w", padx=10, pady=4
        )
        ttk.Checkbutton(box0, text="Pernyataan Keaslian", variable=self.v_admin_pernyataan).grid(
            row=0, column=1, sticky="w", padx=10, pady=4
        )
        ttk.Checkbutton(box0, text="Tanda Persetujuan", variable=self.v_admin_persetujuan).grid(
            row=0, column=2, sticky="w", padx=10, pady=4
        )
        ttk.Checkbutton(box0, text="Tanda Pengesahan (+ tabel penguji)", variable=self.v_admin_pengesahan).grid(
            row=0, column=3, sticky="w", padx=10, pady=4
        )
        ttk.Label(box0, text="Jenis karya:").grid(row=1, column=0, sticky="w", padx=10, pady=(0, 6))
        ttk.Combobox(
            box0, textvariable=self.v_admin_jenis_karya, state="readonly", width=12,
            values=["TESIS", "SKRIPSI"],
        ).grid(row=1, column=1, sticky="w", pady=(0, 6))

        box_cover = ttk.LabelFrame(f, text="Khusus halaman Sampul (Cover)")
        box_cover.pack(fill="x", pady=(0, 10))
        ttk.Label(box_cover, text="Nama kampus lengkap (baris terakhir sampul):").grid(
            row=0, column=0, sticky="w", padx=10, pady=4
        )
        ttk.Entry(box_cover, textvariable=self.v_admin_kampus_lengkap, width=42).grid(
            row=0, column=1, columnspan=3, sticky="w", padx=6, pady=4
        )
        ttk.Label(box_cover, text="Tahun Masehi:").grid(row=1, column=0, sticky="w", padx=10, pady=4)
        ttk.Entry(box_cover, textvariable=self.v_admin_tahun_m, width=10).grid(
            row=1, column=1, sticky="w", padx=6, pady=4
        )
        ttk.Label(box_cover, text="(kosongkan utk tahun berjalan)", foreground="#777").grid(
            row=1, column=2, sticky="w"
        )
        ttk.Label(box_cover, text="Tahun Hijriah:").grid(row=2, column=0, sticky="w", padx=10, pady=4)
        ttk.Entry(box_cover, textvariable=self.v_admin_tahun_h, width=10).grid(
            row=2, column=1, sticky="w", padx=6, pady=4
        )
        ttk.Label(box_cover, text="(kosongkan utk tidak menampilkan \u201c.../... H.\u201d)", foreground="#777").grid(
            row=2, column=2, sticky="w"
        )
        ttk.Checkbutton(
            box_cover, text="Sisipkan logo kampus (rata tengah, di atas \u201cOleh:\u201d)",
            variable=self.v_admin_sisip_logo,
        ).grid(row=3, column=0, columnspan=2, sticky="w", padx=10, pady=(8, 4))
        ttk.Label(box_cover, text="Berkas logo:").grid(row=4, column=0, sticky="w", padx=10, pady=4)
        ttk.Entry(box_cover, textvariable=self.v_admin_path_logo, width=32).grid(
            row=4, column=1, columnspan=2, sticky="w", padx=6, pady=4
        )
        ttk.Button(box_cover, text="Pilih berkas\u2026", command=self._pilih_logo).grid(
            row=4, column=3, sticky="w", padx=6, pady=4
        )
        ttk.Label(
            box_cover, text="Kosongkan utk pakai logo Universitas PTIQ Jakarta bawaan aplikasi.",
            foreground="#777",
        ).grid(row=5, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 4))

        box1 = ttk.LabelFrame(f, text="Data umum (dipakai di beberapa halaman sekaligus)")
        box1.pack(fill="x", pady=(0, 10))
        baris = [
            ("Judul lengkap:", self.v_admin_judul, 46),
            ("Nama mahasiswa:", self.v_admin_nama, 30),
            ("NIM:", self.v_admin_nim, 20),
            ("Program Studi:", self.v_admin_prodi, 30),
            ("Konsentrasi:", self.v_admin_konsentrasi, 30),
            ("Nama lengkap prodi (utk \u201cDiajukan kepada \u2026\u201d):", self.v_admin_prodi_lengkap, 46),
            ("Strata (mis. Strata Satu/Dua):", self.v_admin_strata, 20),
            ("Gelar (mis. Sarjana Agama (S.Ag.)):", self.v_admin_gelar, 30),
            ("Kota:", self.v_admin_kota, 20),
            ("Tanggal (kosongkan utk titik-titik):", self.v_admin_tanggal, 20),
        ]
        for i, (label, var, lebar) in enumerate(baris):
            ttk.Label(box1, text=label).grid(row=i, column=0, **pad)
            ttk.Entry(box1, textvariable=var, width=lebar).grid(row=i, column=1, sticky="w", padx=6, pady=4)

        box2 = ttk.LabelFrame(f, text="Pembimbing (Tanda Persetujuan & Tanda Pengesahan)")
        box2.pack(fill="x", pady=(0, 10))
        ttk.Label(box2, text="Pembimbing I:").grid(row=0, column=0, **pad)
        ttk.Entry(box2, textvariable=self.v_admin_pembimbing1, width=34).grid(row=0, column=1, padx=6, pady=4)
        ttk.Label(box2, text="Pembimbing II:").grid(row=0, column=2, **pad)
        ttk.Entry(box2, textvariable=self.v_admin_pembimbing2, width=34).grid(row=0, column=3, padx=6, pady=4)

        box3 = ttk.LabelFrame(f, text="Tim penguji (Tanda Pengesahan)")
        box3.pack(fill="x")
        ttk.Label(box3, text="Ketua sidang:").grid(row=0, column=0, **pad)
        ttk.Entry(box3, textvariable=self.v_admin_ketua, width=34).grid(row=0, column=1, padx=6, pady=4)
        ttk.Label(box3, text="Sekretaris/Panitia:").grid(row=0, column=2, **pad)
        ttk.Entry(box3, textvariable=self.v_admin_sekretaris, width=34).grid(row=0, column=3, padx=6, pady=4)
        ttk.Label(box3, text="Penguji I:").grid(row=1, column=0, **pad)
        ttk.Entry(box3, textvariable=self.v_admin_penguji1, width=34).grid(row=1, column=1, padx=6, pady=4)
        ttk.Label(box3, text="Penguji II:").grid(row=1, column=2, **pad)
        ttk.Entry(box3, textvariable=self.v_admin_penguji2, width=34).grid(row=1, column=3, padx=6, pady=4)

    # ------------------------------------------------------------------
    # Aksi file
    # ------------------------------------------------------------------
    def _pilih_logo(self):
        path = filedialog.askopenfilename(
            title="Pilih berkas logo kampus",
            filetypes=[("Gambar", "*.png *.jpg *.jpeg *.bmp *.gif"), ("Semua berkas", "*.*")],
        )
        if path:
            self.v_admin_path_logo.set(path)
            self.v_admin_sisip_logo.set(True)

    def _pilih_file_masuk(self):
        path = filedialog.askopenfilename(
            title="Pilih dokumen Word",
            filetypes=[("Dokumen Word", "*.docx"), ("Semua berkas", "*.*")],
        )
        if not path:
            return
        self.path_masuk.set(path)
        if not self.path_keluar.get():
            p = Path(path)
            self.path_keluar.set(str(p.with_name(p.stem + "_terformat.docx")))
        self.doc = None
        self.kandidat = []
        self._muat_tabel()
        self.btn_proses.configure(state="disabled")
        self.status.set("Dokumen dipilih. Klik \u201cPindai Dokumen\u201d untuk mendeteksi judul.")

    def _pilih_file_keluar(self):
        path = filedialog.asksaveasfilename(
            title="Simpan hasil sebagai",
            defaultextension=".docx",
            filetypes=[("Dokumen Word", "*.docx")],
        )
        if path:
            self.path_keluar.set(path)

    # ------------------------------------------------------------------
    # Log & status helper (aman dipanggil dari thread lain lewat antrian)
    # ------------------------------------------------------------------
    def _tulis_log(self, teks: str):
        self.log.configure(state="normal")
        self.log.insert("end", teks + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _poll_antrian(self):
        try:
            while True:
                jenis, payload = self._antrian.get_nowait()
                if jenis == "log":
                    self._tulis_log(payload)
                elif jenis == "status":
                    self.status.set(payload)
                elif jenis == "pindai_selesai":
                    self.kandidat = payload
                    self._muat_tabel()
                    self._akhiri_proses(True)
                    n_bab = sum(1 for k in self.kandidat if k.level == "bab")
                    n_lain = sum(1 for k in self.kandidat if k.level not in ("bab", None))
                    self.status.set(
                        f"Pemindaian selesai: {n_bab} judul BAB, {n_lain} sub-judul terdeteksi. "
                        "Periksa tabel di bawah, lalu klik \u201cTerapkan Format & Simpan\u201d."
                    )
                    self.btn_proses.configure(state="normal")
                elif jenis == "proses_selesai":
                    self._akhiri_proses(True)
                    self.status.set(f"Selesai! Dokumen tersimpan di: {self.path_keluar.get()}")
                    messagebox.showinfo(
                        APP_TITLE,
                        f"Dokumen berhasil diformat dan disimpan di:\n{self.path_keluar.get()}",
                    )
                elif jenis == "error":
                    self._akhiri_proses(False)
                    self.status.set("Terjadi kesalahan. Lihat catatan proses di bawah.")
                    messagebox.showerror(APP_TITLE, payload)
        except queue.Empty:
            pass
        self.after(100, self._poll_antrian)

    def _akhiri_proses(self, sukses: bool):
        self._sedang_proses = False
        self.progress.stop()
        self.btn_pindai.configure(state="normal")
        if sukses:
            self.btn_proses.configure(state="normal" if self.kandidat or self.doc else "disabled")

    # ------------------------------------------------------------------
    # Tabel hasil pindai
    # ------------------------------------------------------------------
    def _muat_tabel(self):
        for item in self.tabel.get_children():
            self.tabel.delete(item)
        for pos, k in enumerate(self.kandidat):
            self.tabel.insert(
                "", "end", iid=str(pos),
                values=(k.index_paragraf, k.cuplikan, LEVEL_KE_LABEL_SINGKAT.get(k.level, "?")),
            )

    def _ubah_level_terpilih(self, level_baru):
        terpilih = self.tabel.selection()
        if not terpilih:
            messagebox.showinfo(APP_TITLE, "Pilih dulu satu atau beberapa baris di tabel.")
            return
        for iid in terpilih:
            pos = int(iid)
            self.kandidat[pos].level = level_baru
            self.tabel.item(
                iid,
                values=(
                    self.kandidat[pos].index_paragraf,
                    self.kandidat[pos].cuplikan,
                    LEVEL_KE_LABEL_SINGKAT.get(level_baru, "?"),
                ),
            )

    # ------------------------------------------------------------------
    # Alur: pindai
    # ------------------------------------------------------------------
    def _mulai_pindai(self):
        if self._sedang_proses:
            return
        path = self.path_masuk.get().strip()
        if not path:
            messagebox.showwarning(APP_TITLE, "Pilih dokumen Word terlebih dulu.")
            return
        if not os.path.isfile(path):
            messagebox.showerror(APP_TITLE, f"Berkas tidak ditemukan:\n{path}")
            return

        self._sedang_proses = True
        self.btn_pindai.configure(state="disabled")
        self.btn_proses.configure(state="disabled")
        self.progress.start(12)
        self.status.set("Memindai dokumen…")
        self._tulis_log(f"Memindai: {path}")

        pengaturan = self._ambil_pengaturan()
        threading.Thread(target=self._kerja_pindai, args=(path, pengaturan), daemon=True).start()

    def _kerja_pindai(self, path, pengaturan):
        try:
            doc = muat_dokumen(path)
            hasil = scan_dokumen(doc, pengaturan)
            self.doc = doc
            self._antrian.put(("log", f"Ditemukan {len(doc.paragraphs)} paragraf, "
                                       f"{len(hasil)} kandidat judul."))
            self._antrian.put(("pindai_selesai", hasil))
        except Exception:
            self._antrian.put(("error", "Gagal memindai dokumen:\n\n" + traceback.format_exc()))

    # ------------------------------------------------------------------
    # Alur: terapkan & simpan
    # ------------------------------------------------------------------
    def _mulai_proses(self):
        if self._sedang_proses:
            return
        if self.doc is None:
            messagebox.showwarning(APP_TITLE, "Pindai dokumen terlebih dulu.")
            return
        path_keluar = self.path_keluar.get().strip()
        if not path_keluar:
            messagebox.showwarning(APP_TITLE, "Tentukan nama berkas hasil terlebih dulu.")
            return
        if os.path.abspath(path_keluar) == os.path.abspath(self.path_masuk.get()):
            if not messagebox.askyesno(
                APP_TITLE,
                "Nama berkas hasil sama dengan dokumen sumber, artinya dokumen "
                "asli akan DITIMPA. Lanjutkan?",
            ):
                return

        self._sedang_proses = True
        self.btn_pindai.configure(state="disabled")
        self.btn_proses.configure(state="disabled")
        self.progress.start(12)
        self.status.set("Menerapkan format…")

        pengaturan = self._ambil_pengaturan()
        daftar_judul = list(self.kandidat)
        data_admin, admin_aktif = self._ambil_data_admin()
        threading.Thread(
            target=self._kerja_proses,
            args=(pengaturan, daftar_judul, path_keluar, data_admin, admin_aktif),
            daemon=True,
        ).start()

    def _kerja_proses(self, pengaturan, daftar_judul, path_keluar, data_admin=None, admin_aktif=None):
        try:
            laporan = terapkan_format(
                self.doc, pengaturan, daftar_judul,
                progres=lambda msg: self._antrian.put(("log", msg)),
                data_admin=data_admin, halaman_admin_aktif=admin_aktif,
            )
            self.doc.save(path_keluar)
            self._antrian.put(("log", (
                f"Selesai. Paragraf isi diformat: {laporan.paragraf_isi_diformat}, "
                f"judul BAB: {laporan.judul_bab}, sub-judul A/B/C: {laporan.judul_subbab_a}, "
                f"sub-judul 1/2/3: {laporan.judul_subbab_angka}, "
                f"sub-judul a/b/c: {laporan.judul_subbab_huruf_kecil}."
            )))
            for pesan in laporan.pesan:
                self._antrian.put(("log", "\u2022 " + pesan))
            self._antrian.put(("proses_selesai", None))
        except Exception:
            self._antrian.put(("error", "Gagal memformat dokumen:\n\n" + traceback.format_exc()))


def main():
    try:
        app = AplikasiPemformat()
        app.mainloop()
    except Exception:
        # Jaring pengaman terakhir: kalau ada error tak terduga saat aplikasi
        # dibuka, tampilkan pesannya lewat kotak dialog (bukan cuma di
        # jendela hitam yang bisa langsung tertutup), supaya bisa
        # di-screenshot/dilaporkan.
        pesan = traceback.format_exc()
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror(
                APP_TITLE,
                "Aplikasi mengalami error tak terduga dan harus ditutup:\n\n" + pesan,
            )
        except Exception:
            pass
        print(pesan, file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
