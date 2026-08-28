#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
app.py — Versi Website "Pemformat Dokumen Akademik"
=====================================================
Backend Flask yang memakai ULANG format_engine.py (persis sama dengan
versi desktop) supaya semua fitur — deteksi & koreksi judul, ukuran
halaman, nomor halaman romawi/ganjil-genap, catatan kaki, Daftar Isi
otomatis, dan halaman administratif (Sampul/Pernyataan/Persetujuan/
Pengesahan) — bekerja identik dengan aplikasi Tkinter.

Alur pemakaian (lihat static/app.js untuk sisi klien) — SEPENUHNYA
STATELESS, tidak ada dokumen yang disimpan di server di antara request:
    1. POST /api/scan     -> unggah .docx + pengaturan -> balas daftar
                              kandidat judul. Dokumen dibuang sesudahnya.
    2. (opsional) pengguna mengoreksi level tiap baris di tabel web.
    3. POST /api/process  -> unggah ULANG .docx yang SAMA + pengaturan
                              final + daftar judul (sudah dikoreksi) ->
                              server memuat ulang dokumen dari awal,
                              menerapkan format, lalu mengembalikan file
                              .docx hasil. Dokumen & berkas sementara
                              dibuang begitu respons selesai dikirim.

Sengaja dibuat stateless (bukan menyimpan dokumen di memori antar-request
lewat token sesi) supaya aplikasi ini bisa dijalankan di platform APAPUN
tanpa syarat "harus satu proses" — termasuk platform serverless (tiap
request boleh mendarat di instance mana pun) maupun server biasa dengan
banyak worker/proses paralel.

Jalankan:
    pip install -r requirements.txt
    python app.py
lalu buka http://127.0.0.1:5000 di browser.
"""
from __future__ import annotations

import base64
import dataclasses
import io
import json
import os
import sys
import tempfile
import traceback

from flask import Flask, jsonify, render_template, request, send_file

# format_engine.py ada satu folder di atas webapp/ (di root proyek, sebelah
# pemformat_dokumen.py) — tambahkan ke sys.path supaya bisa diimpor tanpa
# perlu menyalin/menduplikasi filenya.
_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from format_engine import (  # noqa: E402
    DataAdministratif,
    KandidatJudul,
    PengaturanFormat,
    muat_dokumen,
    scan_dokumen,
    terapkan_format,
)

APP_TITLE = "Pemformat Dokumen Akademik — Website"

app = Flask(__name__)
# Batas unggahan (dokumen skripsi/tesis + logo). Bisa dipersempit lewat env
# var MAX_UPLOAD_MB kalau platform hosting membatasi ukuran request (mis.
# beberapa penyedia serverless membatasi ~4-5 MB per request).
app.config["MAX_CONTENT_LENGTH"] = int(os.environ.get("MAX_UPLOAD_MB", "40")) * 1024 * 1024


# ---------------------------------------------------------------------
# Bantuan: bangun dataclass dari dict JSON milik klien, dengan whitelist
# nama field (supaya field asing dari klien tak menyebabkan TypeError)
# dan pengisian nilai bawaan bila field tak dikirim.
# ---------------------------------------------------------------------

def _bangun_dataclass(cls, data: dict | None):
    data = data or {}
    nama_field = [f.name for f in dataclasses.fields(cls)]
    default = cls()
    kwargs = {}
    for nama in nama_field:
        if nama not in data:
            continue
        nilai = data[nama]
        nilai_bawaan = getattr(default, nama)
        try:
            if isinstance(nilai_bawaan, bool):
                nilai = bool(nilai)
            elif isinstance(nilai_bawaan, float):
                nilai = float(nilai)
            elif isinstance(nilai_bawaan, int):
                nilai = int(nilai)
            elif isinstance(nilai_bawaan, str):
                nilai = str(nilai) if nilai is not None else ""
        except (TypeError, ValueError):
            nilai = nilai_bawaan
        kwargs[nama] = nilai
    return cls(**kwargs)


def _pengaturan_dari_json(data: dict | None) -> PengaturanFormat:
    return _bangun_dataclass(PengaturanFormat, data)


def _data_admin_dari_json(data: dict | None) -> DataAdministratif:
    return _bangun_dataclass(DataAdministratif, data)


def _muat_json_field(nama_field: str, wajib: bool = False):
    mentah = request.form.get(nama_field) or request.values.get(nama_field)
    if mentah is None or mentah == "":
        if wajib:
            raise ValueError(f"Field '{nama_field}' wajib diisi.")
        return None
    try:
        return json.loads(mentah)
    except json.JSONDecodeError as exc:
        raise ValueError(f"Field '{nama_field}' bukan JSON yang valid: {exc}") from exc


def _ambil_berkas_docx():
    berkas = request.files.get("file")
    if berkas is None or not berkas.filename:
        raise ValueError("Pilih berkas .docx terlebih dulu.")
    if not berkas.filename.lower().endswith(".docx"):
        raise ValueError("Berkas harus berformat .docx (Word).")
    return berkas


# =====================================================================
# Routes: halaman
# =====================================================================

@app.get("/")
def index():
    return render_template("index.html", judul=APP_TITLE)


# =====================================================================
# Routes: API
# =====================================================================

@app.post("/api/scan")
def api_scan():
    try:
        berkas = _ambil_berkas_docx()
        pengaturan = _pengaturan_dari_json(_muat_json_field("settings"))
    except ValueError as exc:
        return jsonify(error=str(exc)), 400

    tmp_path = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
            berkas.save(tmp)
            tmp_path = tmp.name

        doc = muat_dokumen(tmp_path)
        kandidat = scan_dokumen(doc, pengaturan)

        return jsonify(
            nama_asal=berkas.filename,
            jumlah_paragraf=len(doc.paragraphs),
            candidates=[dataclasses.asdict(k) for k in kandidat],
        )
    except Exception:
        app.logger.exception("Gagal memindai dokumen")
        return jsonify(error="Gagal memindai dokumen:\n" + traceback.format_exc(limit=3)), 500
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


@app.post("/api/process")
def api_process():
    try:
        berkas = _ambil_berkas_docx()
        pengaturan = _pengaturan_dari_json(_muat_json_field("settings"))
        candidates_raw = _muat_json_field("candidates", wajib=True)
        data_admin_raw = _muat_json_field("data_admin")
        admin_aktif_raw = _muat_json_field("halaman_admin_aktif")
    except ValueError as exc:
        return jsonify(error=str(exc)), 400

    daftar_judul = [
        KandidatJudul(
            index_paragraf=int(c["index_paragraf"]),
            cuplikan=str(c.get("cuplikan", "")),
            level=c.get("level") or None,
            level_asli=c.get("level_asli") or None,
        )
        for c in (candidates_raw or [])
    ]

    data_admin_obj = None
    halaman_admin_aktif = None
    logo_tmp_path = None
    if data_admin_raw and admin_aktif_raw and any(admin_aktif_raw.values()):
        halaman_admin_aktif = {
            "cover": bool(admin_aktif_raw.get("cover")),
            "pernyataan": bool(admin_aktif_raw.get("pernyataan")),
            "persetujuan": bool(admin_aktif_raw.get("persetujuan")),
            "pengesahan": bool(admin_aktif_raw.get("pengesahan")),
        }
        berkas_logo = request.files.get("logo")
        if berkas_logo is not None and berkas_logo.filename:
            _, ext = os.path.splitext(berkas_logo.filename)
            with tempfile.NamedTemporaryFile(suffix=ext or ".png", delete=False) as tmp_logo:
                berkas_logo.save(tmp_logo)
                logo_tmp_path = tmp_logo.name
            data_admin_raw = {**data_admin_raw, "path_logo": logo_tmp_path, "sisipkan_logo": True}
        data_admin_obj = _data_admin_dari_json(data_admin_raw)

    tmp_path = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
            berkas.save(tmp)
            tmp_path = tmp.name

        doc = muat_dokumen(tmp_path)
        laporan = terapkan_format(
            doc, pengaturan, daftar_judul,
            progres=None,
            data_admin=data_admin_obj,
            halaman_admin_aktif=halaman_admin_aktif,
        )

        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)

        nama_dasar = os.path.splitext(berkas.filename)[0]
        nama_keluar = (request.form.get("output_filename") or "").strip() or f"{nama_dasar}_terformat.docx"
        if not nama_keluar.lower().endswith(".docx"):
            nama_keluar += ".docx"

        ringkas = {
            "paragraf_isi_diformat": laporan.paragraf_isi_diformat,
            "judul_bab": laporan.judul_bab,
            "judul_subbab_a": laporan.judul_subbab_a,
            "judul_subbab_angka": laporan.judul_subbab_angka,
            "judul_subbab_huruf_kecil": laporan.judul_subbab_huruf_kecil,
            "pesan": laporan.pesan,
        }
        header_ringkas = base64.b64encode(json.dumps(ringkas).encode("utf-8")).decode("ascii")

        respon = send_file(
            buf,
            as_attachment=True,
            download_name=nama_keluar,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        respon.headers["X-Laporan-Ringkas-B64"] = header_ringkas
        respon.headers["Access-Control-Expose-Headers"] = "X-Laporan-Ringkas-B64"
        return respon
    except Exception:
        app.logger.exception("Gagal memformat dokumen")
        return jsonify(error="Gagal memformat dokumen:\n" + traceback.format_exc(limit=3)), 500
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        if logo_tmp_path and os.path.exists(logo_tmp_path):
            try:
                os.remove(logo_tmp_path)
            except OSError:
                pass


@app.errorhandler(413)
def terlalu_besar(_e):
    batas_mb = app.config["MAX_CONTENT_LENGTH"] // (1024 * 1024)
    return jsonify(error=f"Berkas terlalu besar (maksimum {batas_mb} MB)."), 413


if __name__ == "__main__":
    debug = os.environ.get("FLASK_DEBUG") == "1"
    port = int(os.environ.get("PORT", "5000"))
    app.run(debug=debug, host="127.0.0.1" if debug else "0.0.0.0", port=port)
