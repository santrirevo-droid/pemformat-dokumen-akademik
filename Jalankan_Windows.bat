@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul
title Pemformat Dokumen Akademik
cd /d "%~dp0"

echo ============================================
echo   Pemformat Dokumen Akademik - Memulai...
echo ============================================
echo Folder aplikasi: %cd%
echo.

rem --- 0. Pastikan format_engine.py ada di folder yang sama ---
if not exist "format_engine.py" (
    echo [GAGAL] Tidak menemukan format_engine.py di folder ini.
    echo.
    echo File Jalankan_Windows.bat, pemformat_dokumen.py, dan format_engine.py
    echo HARUS berada di folder yang SAMA. Kemungkinan besar saat mengunduh,
    echo file-filenya tercecer di folder yang berbeda-beda ^(mis. folder
    echo Downloads^) - pindahkan/unduh ulang semuanya ke satu folder yang sama,
    echo lalu jalankan lagi file ini.
    echo.
    pause
    exit /b 1
)

rem --- 1. Cari perintah Python yang benar-benar berfungsi & BUKAN stub Store ---
rem     (di banyak PC Windows, perintahnya "py" bukan "python"; dan kadang
rem     "python" yang terdaftar di PATH cuma alias kosong dari Microsoft
rem     Store - jadi semua kandidat dicoba dulu, baru pilih yang paling baik)
set "PYEXE="
set "PYEXE_STUB="
for %%P in (python py python3) do (
    %%P --version >nul 2>nul
    if !errorlevel! equ 0 (
        set "KANDIDAT_PATH="
        for /f "delims=" %%A in ('where %%P 2^>nul') do (
            if not defined KANDIDAT_PATH set "KANDIDAT_PATH=%%A"
        )
        echo !KANDIDAT_PATH! | findstr /i "WindowsApps" >nul
        if !errorlevel! equ 0 (
            if not defined PYEXE_STUB set "PYEXE_STUB=%%P"
        ) else (
            if not defined PYEXE set "PYEXE=%%P"
        )
    )
)

if not defined PYEXE (
    if defined PYEXE_STUB (
        set "PYEXE=!PYEXE_STUB!"
        echo [PERINGATAN] Hanya menemukan Python dari Microsoft Store, yang
        echo sering gagal memasang pip/paket lain. Sangat disarankan:
        echo   1^) Pasang Python asli dari https://python.org/downloads
        echo      ^(WAJIB centang "Add python.exe to PATH"^)
        echo   2^) Buka Settings -^> "Kelola alias eksekusi aplikasi" / "App
        echo      execution aliases", lalu MATIKAN toggle "python.exe" dan
        echo      "python3.exe" ^(supaya tidak lagi memakai versi Store^)
        echo   3^) Jalankan lagi file ini
        echo.
        echo Tetap mencoba lanjut dengan versi ini, tapi kemungkinan besar gagal...
        echo.
    ) else (
        echo [GAGAL] Python tidak ditemukan di komputer ini.
        echo.
        echo Silakan pasang Python terlebih dahulu dari https://python.org/downloads
        echo PENTING saat instalasi:
        echo   1^) Centang kotak "Add python.exe to PATH"
        echo   2^) Pilih "Install Now" ^(bukan Microsoft Store^)
        echo Setelah Python terpasang, TUTUP jendela ini dan jalankan lagi file ini.
        echo.
        pause
        exit /b 1
    )
)

echo Python ditemukan: !PYEXE!
!PYEXE! --version
echo.

rem --- 2. Pastikan Tkinter (utk tampilan GUI) tersedia ---
!PYEXE! -c "import tkinter" >nul 2>nul
if !errorlevel! neq 0 (
    echo [GAGAL] Modul "tkinter" tidak tersedia pada instalasi Python ini.
    echo.
    echo Ini biasa terjadi bila Python dipasang dari Microsoft Store atau versi
    echo minimal/embeddable. Solusi: pasang ulang Python dari
    echo https://python.org/downloads ^(installer resmi sudah termasuk tkinter^),
    echo lalu jalankan lagi file ini.
    echo.
    pause
    exit /b 1
)

rem --- 3. Pasang python-docx bila belum ada ---
!PYEXE! -c "import docx" >nul 2>nul
if !errorlevel! neq 0 (
    rem pip sendiri kadang belum ada (mis. instalasi Python minimal/embeddable/Store)
    !PYEXE! -m pip --version >nul 2>nul
    if !errorlevel! neq 0 (
        echo Modul "pip" belum ada, mencoba memasangnya dulu lewat ensurepip...
        !PYEXE! -m ensurepip --upgrade >nul 2>nul
        !PYEXE! -m pip --version >nul 2>nul
        if !errorlevel! neq 0 (
            echo.
            echo Percobaan diam-diam gagal, mencoba sekali lagi sambil
            echo menampilkan pesan errornya supaya bisa ditelusuri:
            echo ------------------------------------------------
            !PYEXE! -m ensurepip --upgrade
            echo ------------------------------------------------
            echo.
            echo [GAGAL] Tidak bisa memasang pip secara otomatis ^(lihat pesan
            echo error persis di atas^).
            echo.
            echo Solusi paling andal: pasang ulang Python dari
            echo https://python.org/downloads ^(gunakan installer resmi, JANGAN
            echo pilih "Windows embeddable package" ataupun Microsoft Store^),
            echo lalu jalankan lagi file ini.
            echo.
            pause
            exit /b 1
        )
        echo pip berhasil dipasang.
    )

    echo Memasang python-docx ^(perlu koneksi internet, sekali saja^)...
    !PYEXE! -m pip install python-docx
    if !errorlevel! neq 0 (
        echo.
        echo [GAGAL] Pemasangan python-docx gagal ^(lihat pesan error di atas^).
        echo Kemungkinan penyebab: tidak ada koneksi internet, atau firewall/proxy
        echo kantor/kampus memblokir pip. Coba jalankan manual di Command Prompt:
        echo     !PYEXE! -m pip install python-docx
        echo.
        pause
        exit /b 1
    )
) else (
    echo python-docx sudah terpasang.
)

echo.
echo Membuka aplikasi...
echo ------------------------------------------------
!PYEXE! pemformat_dokumen.py
set "KODE_KELUAR=!errorlevel!"
echo ------------------------------------------------

if not "!KODE_KELUAR!"=="0" (
    echo.
    echo Aplikasi berhenti dengan kode error !KODE_KELUAR!.
    echo Jika ada pesan error di atas, mohon salin/screenshot pesan tsb.
    echo.
)

pause
