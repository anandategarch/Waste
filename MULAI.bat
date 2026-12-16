@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
REM v2.25.1 - CRITICAL FIXES: stale mapping, Mode Aman+ambigu, atomic guard
REM (pemetaan = pilihan widget aktual; Mode Aman memblokir staging bila ada
REM transfer ambigu; kolom identitas hilang = RAISE, file byte-identical).
REM v2.25.0 - MASS TRANSFER: reliability, safety (Mode Aman/Parsial) & UX
REM (dialog responsif QScrollArea + footer permanen; pemetaan tanpa
REM default otomatis + filter transparan; MODE AMAN/PARSIAL; total per
REM SATUAN; preview sebelum-sesudah per hari + ekspor lengkap;
REM performa 100rb baris 4x lebih cepat + worker background).
REM v2.24.0 - PINDAH KETERANGAN MASSAL: banyak SOURCE DATA sekaligus
REM (pemetaan asal-tujuan per SD + filter + semua hari bernilai; staging
REM massal satu broadcast) + Semua Baris yang Cocok utk koreksi grup.
REM v2.23.2 - UI CLEANUP: caption meta bergaya "AI slop" dicabut
REM ([KPI terfilter: X dari Y baris], "Satuan - ... (agregat lintas
REM satuan, indikatif)", subjudul judul tabel Hari, label hitungan
REM "(dari M baris data)" / "K dari M anomali punya bukti hari",
REM bullet Bantuan "Jawaban untuk: ...").
REM v2.23.1 - DEEP AUDIT: fix 28 kegagalan CI (serialisasi openpyxl
REM tanpa lxml: <v /> & <dimension /> ber-spasi) + 10 perbaikan
REM audit engine transfer (baris sparse, preferensi basi, calcChain
REM rels, validasi hari, entitas XML).
REM v2.23.0 - PINDAH KETERANGAN: transfer nilai antar kategori via
REM staging Update nilai (satu transaksi per file).
REM v2.22.0 - Update nilai: TRUE BATCH WRITER (satu file = satu
REM transaksi) + progres real-time + anti-korupsi grup multi-baris.
REM v2.22.1 - commit file MURNI ATOMIK: fallback in-place dihapus
REM (file asli tak pernah ditulis langsung; hasil gagal commit
REM diselamatkan _KOREKSI.xlsx) + fix leak handle Windows +
REM edit grup tuntas semantik (nilai lama level baris terpilih).

REM v2.17.0 - Waste Anomaly Detection (5 tab: Pipeline, Anomali, Hari
REM Mencurigakan, Banding Periode, Follow Up).
REM
REM v2.17.6 - jalankan TANPA jendela CMD hitam (pythonw + ui_app.pyw).
REM Double-click ui_app.pyw JUGA langsung buka GUI (no console).
REM Untuk DEBUG dgn console (lihat log stdout): python ui_app.py
REM v2.18.1 - chcp 65001: pesan error UTF-8 Indonesia tidak jadi
REM mojibake di console OEM codepage (pola SETUP/BUILD_EXE).
REM v2.18.2 - Proses dari Folder: pemilihan sheet rekap berbasis
REM skor (file dgn sheet seksi DEVIASI tak lagi salah baca).
REM v2.18.3 - kolom TOTAL blank di file gabungan folder kini
REM diisi otomatis (jumlah kolom hari; sel sumber kosong).
REM v2.18.4 - Banding Periode: match resto lintas sumber
REM (nama file 'BJMHAS' = kode DBS '1216.BJMHAS').
REM v2.18.5 - Banding Periode: hanya cabang yang ada di KEDUA bulan
REM (resto baru/tutup disembunyikan); sort Naik = besar dulu;
REM filter: klik-ganda nilai = pilih hanya itu; tab Scorecard
REM Cabang dihapus (permintaan user).
REM v2.18.7 - Kolom JENIS selalu tampil + skor keluar tabel Anomali;
REM            combo Tampilkan: (Sudah Follow Up); Impor File Ekspor (auto-centang)
REM (klik tunggal tak sengaja tak lagi memunculkan pop-up);
REM pop-up banding (resto/item) kini punya kolom centang
REM Follow Up.

if exist ".venv\Scripts\pythonw.exe" (
    start "" ".venv\Scripts\pythonw.exe" ui_app.pyw
) else (
    where pythonw >nul 2>&1
    if errorlevel 1 (
        where py >nul 2>&1
        if errorlevel 1 (
            echo [ERROR] pythonw / py tidak ditemukan.
            echo   Jalankan SETUP.bat dulu, atau install Python 3.10+.
            pause
        ) else (
            start "" py -3 ui_app.pyw
        )
    ) else (
        start "" pythonw ui_app.pyw
    )
)
endlocal
