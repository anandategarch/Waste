@echo off
setlocal EnableExtensions
chcp 65001 >nul
title Waste Anomaly Detection - SETUP (One-Time)
color 0B
cls
echo ============================================================
echo   SETUP - Install Dependencies (One-Time) - v2.22.2
echo ============================================================
echo.
echo  Menginstall dependencies untuk Waste Anomaly Detection:
echo    - pandas          (data processing)
echo    - numpy           (numerical computation)
echo    - openpyxl        (Excel I/O)
echo    - python-calamine (Excel READ engine cepat, Rust-based)
echo    - PySide6         (framework UI Qt6)
echo.
echo  Install dilakukan ke .venv lokal di folder ini.
echo  Keuntungan: tidak mencemari Python global, dan menghindari
echo  batas panjang path Windows 260 karakter yang bikin pip gagal
echo  menulis file PySide6 di Python Microsoft Store.
echo.
echo  Tekan ENTER untuk mulai install...
pause >nul
REM v2.22.2 - PRE-FLIGHT KONEKSI PYPI + TRIAGE ERROR BENAR (laporan
REM user nyata: WARNING Retrying NameResolutionError 'Failed to
REM resolve pypi.org (getaddrinfo failed)' berujung 'No matching
REM distribution found for pandas' - pip tidak bisa menjangkau PyPI
REM alias DNS/koneksi mati, tapi :pipfail lalu menampilkan advis
REM MAX_PATH path-260 yang tidak relevan). Kini: (1) langkah [3/6]
REM menguji koneksi ke pypi.org DI MUKA via urllib timeout 15 dtk
REM (dulu pip retry 5x per paket = menit sebelum mati); (2) label
REM :netfail = diagnosa koneksi/DNS + solusi konkret; (3) advis
REM MAX_PATH hanya tampil bila PyPI HIDUP (kasus path panjang
REM asli); (4) PIP_INDEX_URL aktif = cek pypi.org dilewati (user
REM memakai mirror sendiri).
REM v2.22.1 - versi kode disinkronkan (instalasi dependensi tidak
REM berubah dari v2.22.0).

cd /d "%~dp0"

echo [1/6] Cek Python...
REM v2.7.0: fallback launcher "py -3" bila "python" tidak ada di PATH
REM (umum di Windows: python.org installer hanya memasang py.exe).
set "PYCMD="
python --version >nul 2>&1
if not errorlevel 1 set "PYCMD=python"
if not defined PYCMD (
    py -3 --version >nul 2>&1
    if not errorlevel 1 set "PYCMD=py -3"
)
if not defined PYCMD (
    echo [ERROR] Perintah "python" maupun "py -3" tidak ditemukan di PATH.
    echo         Install Python 3.10+ dari https://python.org atau dari
    echo         Microsoft Store, lalu jalankan SETUP.bat lagi.
    pause
    exit /b 1
)
%PYCMD% --version

echo.
echo [2/6] Buat virtual environment .venv...
if exist ".venv\Scripts\python.exe" (
    echo        .venv sudah ada - dipakai ulang.
) else (
    %PYCMD% -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Gagal membuat .venv. Cek error di atas.
        pause
        exit /b 1
    )
)
set "PY=%~dp0.venv\Scripts\python.exe"

REM v2.7.0: validasi .venv benar-benar bisa jalan — .venv setengah jadi
REM (instalasi python Microsoft Store di-upgrade / antivirus menghapus
REM file) membuat langkah berikutnya gagal dengan pesan membingungkan.
"%PY%" -c "import sys; print(sys.version)"
if errorlevel 1 (
    echo [WARN] .venv rusak / tidak bisa dijalankan.
    echo        Membuat ulang .venv satu kali secara otomatis...
    rd /s /q ".venv"
    %PYCMD% -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Gagal membuat ulang .venv. Hapus folder .venv secara
        echo         manual, lalu jalankan SETUP.bat lagi.
        pause
        exit /b 1
    )
    "%PY%" -c "import sys; print(sys.version)"
    if errorlevel 1 (
        echo [ERROR] .venv baru tetap tidak bisa dijalankan - cek
        echo         instalasi Python %PYCMD%, lalu jalankan SETUP.bat lagi.
        pause
        exit /b 1
    )
)

echo.
echo [3/6] Cek koneksi ke PyPI...
REM v2.22.2: PIP_INDEX_URL aktif = user memakai mirror sendiri, jadi
REM menguji pypi.org justru salah sasaran - dilewati.
if defined PIP_INDEX_URL goto :netok
"%PY%" -c "import urllib.request; urllib.request.urlopen('https://pypi.org/simple/', timeout=15)" >nul 2>&1
if errorlevel 1 goto :netfail
echo        OK - pypi.org bisa dihubungi.
:netok

echo.
echo [4/6] Upgrade pip...
"%PY%" -m pip install --upgrade pip
if errorlevel 1 goto :pipfail

echo.
echo [5/6] Install dependencies ke .venv...
"%PY%" -m pip install -r requirements.txt
if errorlevel 1 goto :pipfail

echo.
echo [6/6] Verifikasi instalasi...
"%PY%" -c "import pandas, numpy, openpyxl, python_calamine, PySide6; print('OK: pandas', pandas.__version__, '| numpy', numpy.__version__, '| openpyxl', openpyxl.__version__, '| PySide6', PySide6.__version__, '| calamine OK')"
if errorlevel 1 (
    echo [ERROR] Verifikasi gagal. Coba jalankan SETUP.bat ulang.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   SETUP SELESAI!
echo   Dependensi terpasang di .venv - aplikasi tetap offline.
echo   Sekarang jalankan MULAI.bat untuk membuka aplikasi.
echo ============================================================
echo.
pause
endlocal
exit /b 0

:pipfail
echo.
echo [ERROR] Gagal install Python packages ke .venv.
echo.
REM v2.22.2: dulu blok ini SELALU menampilkan advis MAX_PATH walau
REM penyebab aslinya DNS/koneksi. Kini koneksi diuji ulang dulu:
REM mati = :netfail (diagnosa benar); hidup = advis MAX_PATH.
if defined PIP_INDEX_URL goto :maxpath
"%PY%" -c "import urllib.request; urllib.request.urlopen('https://pypi.org/simple/', timeout=15)" >nul 2>&1
if errorlevel 1 goto :netfail
echo  PyPI bisa dihubungi - jadi ini BUKAN masalah koneksi.
echo  Cek pesan error pip lengkap di layar di atas.
echo.
:maxpath
echo  Kalau errornya menyebut "No such file or directory" di file
echo  PySide6, itu batas panjang path Windows = 260 karakter
echo  MAX_PATH. Pilih salah satu solusi:
echo.
echo   A. Pindahkan folder repo ini ke path pendek, contoh:
echo         C:\Waste
echo      lalu jalankan SETUP.bat lagi dari lokasi baru.
echo.
echo   B. Aktifkan Windows Long Path support:
echo      1. Jalankan CMD sebagai Administrator
echo      2. Copy perintah ini lalu Enter:
echo         reg add "HKLM\SYSTEM\CurrentControlSet\Control\FileSystem" /v LongPathsEnabled /t REG_DWORD /d 1 /f
echo      3. RESTART PC
echo      4. Jalankan SETUP.bat lagi.
echo.
echo  Info lengkap: https://pip.pypa.io/warnings/enable-long-paths
echo.
pause
exit /b 1

:netfail
echo.
echo [ERROR] KONEKSI KE PYPI GAGAL - pip tidak bisa menjangkau
echo         pypi.org, jadi tidak ada daftar paket yang bisa
echo         diunduh. Tandanya di log pip (kasus nyata user):
echo           WARNING: Retrying ... NameResolutionError ...
echo           Failed to resolve 'pypi.org' (getaddrinfo failed)
echo           ERROR: No matching distribution found for pandas...
echo.
echo  Itu masalah KONEKSI/DNS di PC ini - BUKAN batas path
echo  Windows 260 karakter (MAX_PATH), jadi solusi pindah
echo  folder / long path TIDAK akan menolong di kasus ini.
echo.
echo  Solusi, coba berurutan:
echo   1. Cek internet: buka https://pypi.org di browser.
echo      Tidak kebuka? Ganti jaringan / hotspot dulu.
echo   2. Flush cache DNS: buka CMD, jalankan perintah
echo         ipconfig /flushdns
echo      lalu jalankan SETUP.bat lagi.
echo   3. Masih gagal? Ganti DNS jaringan ke 8.8.8.8 (Google)
echo      atau 1.1.1.1 (Cloudflare): Settings, Network, adaptor,
echo      Properties, IPv4, DNS manual.
echo   4. VPN / proxy / antivirus bisa memblok PyPI: matikan
echo      dulu, atau kalau wajib lewat proxy kantor, set dulu:
echo         set HTTPS_PROXY=http://proxy-kantor:8080
echo   5. Jaringan kantor membatasi pypi.org? Pakai mirror yang
echo      diizinkan, lalu jalankan SETUP.bat lagi:
echo         set PIP_INDEX_URL=https://mirror-kantor/simple
echo      (saat PIP_INDEX_URL aktif, SETUP.bat melewati cek
echo      pypi.org dan pip langsung memakai mirror itu).
echo.
pause
exit /b 1
