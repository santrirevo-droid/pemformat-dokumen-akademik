#!/usr/bin/env bash
# Dobel-klik file ini di Mac Finder untuk menjalankan aplikasi.
# (Di Linux: klik kanan -> Run as program, atau lewat terminal:
#  bash jalankan_mac_linux.command)
cd "$(dirname "$0")"

echo "============================================"
echo "  Pemformat Dokumen Akademik - Memulai..."
echo "============================================"
echo "Folder aplikasi: $(pwd)"
echo

tekan_enter_lalu_keluar() {
    echo
    read -p "Tekan Enter untuk menutup jendela ini..." _
    exit 1
}

# --- 0. Pastikan format_engine.py ada di folder yang sama ---
if [ ! -f "format_engine.py" ]; then
    echo "[GAGAL] Tidak menemukan format_engine.py di folder ini."
    echo
    echo "File jalankan_mac_linux.command, pemformat_dokumen.py, dan"
    echo "format_engine.py HARUS berada di folder yang SAMA. Kemungkinan"
    echo "besar saat mengunduh, file-filenya tercecer di folder yang"
    echo "berbeda-beda - pindahkan/unduh ulang semuanya ke satu folder,"
    echo "lalu jalankan lagi file ini."
    tekan_enter_lalu_keluar
fi

# --- 1. Cari perintah Python yang benar-benar berfungsi ---
PYTHON=""
for kandidat in python3 python; do
    if command -v "$kandidat" >/dev/null 2>&1 && "$kandidat" --version >/dev/null 2>&1; then
        PYTHON="$kandidat"
        break
    fi
done

if [ -z "$PYTHON" ]; then
    echo "[GAGAL] Python tidak ditemukan di komputer ini."
    echo "Mac  : pasang lewat https://python.org/downloads, atau 'brew install python-tk'"
    echo "Linux: sudo apt install python3 python3-tk python3-pip"
    tekan_enter_lalu_keluar
fi

echo "Python ditemukan: $PYTHON ($($PYTHON --version 2>&1))"
echo

# --- 2. Pastikan Tkinter tersedia ---
if ! "$PYTHON" -c "import tkinter" >/dev/null 2>&1; then
    echo "[GAGAL] Modul \"tkinter\" tidak tersedia pada instalasi Python ini."
    echo "Mac  : brew install python-tk"
    echo "Linux: sudo apt install python3-tk"
    tekan_enter_lalu_keluar
fi

# --- 3. Pasang python-docx bila belum ada ---
if ! "$PYTHON" -c "import docx" >/dev/null 2>&1; then
    if ! "$PYTHON" -m pip --version >/dev/null 2>&1; then
        echo "Modul \"pip\" belum ada, mencoba memasangnya dulu lewat ensurepip..."
        "$PYTHON" -m ensurepip --upgrade >/dev/null 2>&1
        if ! "$PYTHON" -m pip --version >/dev/null 2>&1; then
            echo
            echo "[GAGAL] Tidak bisa memasang pip secara otomatis."
            echo "Linux: sudo apt install python3-pip"
            echo "Mac  : pasang ulang Python dari https://python.org/downloads"
            tekan_enter_lalu_keluar
        fi
        echo "pip berhasil dipasang."
    fi

    echo "Memasang python-docx (perlu koneksi internet, sekali saja)..."
    if ! "$PYTHON" -m pip install python-docx 2>/tmp/_pdx_err.$$; then
        cat /tmp/_pdx_err.$$ 2>/dev/null
        if grep -qi "externally-managed-environment" /tmp/_pdx_err.$$ 2>/dev/null; then
            echo "Terdeteksi proteksi \"externally-managed-environment\" (umum di"
            echo "Ubuntu/Debian terbaru) - mencoba pasang khusus untuk pengguna ini..."
            rm -f /tmp/_pdx_err.$$
            if ! "$PYTHON" -m pip install --user python-docx; then
                echo "Mencoba sekali lagi dengan --break-system-packages..."
                "$PYTHON" -m pip install --break-system-packages python-docx
            fi
        fi
    fi
    rm -f /tmp/_pdx_err.$$
    if ! "$PYTHON" -c "import docx" >/dev/null 2>&1; then
        echo
        echo "[GAGAL] Pemasangan python-docx gagal (lihat pesan error di atas)."
        echo "Coba jalankan manual di terminal:"
        echo "    $PYTHON -m pip install python-docx"
        tekan_enter_lalu_keluar
    fi
else
    echo "python-docx sudah terpasang."
fi

echo
echo "Membuka aplikasi..."
echo "------------------------------------------------"
"$PYTHON" pemformat_dokumen.py
KODE_KELUAR=$?
echo "------------------------------------------------"

if [ "$KODE_KELUAR" -ne 0 ]; then
    echo
    echo "Aplikasi berhenti dengan kode error $KODE_KELUAR."
    echo "Jika ada pesan error di atas, mohon salin/screenshot pesan tsb."
fi

echo
read -p "Tekan Enter untuk menutup jendela ini..." _
