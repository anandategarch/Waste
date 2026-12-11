# Waste Anomaly Detection

**Anomaly workbench** Python + PySide6 (Qt) untuk deteksi anomali waste di cabang resto — replika 1:1 pipeline Power Query M code. Membaca rekap waste bulanan (Excel), menjalankan 14-stage pipeline in-memory, men-skor setiap baris dengan **12 sinyal anomali**, dan menyajikan hasilnya di UI 6 tab interaktif + export Excel 10 sheet.

> Versi **v2.24.1** · 1.517 test (pytest) · CI GitHub Actions (matrix Python × OS) · MIT License

## Fitur Utama

- **Sekali jalan** — pilih file rekap mentah → pipeline langsung, tanpa file olahan antara
- **Proses dari Folder** — pindai seluruh folder `.xlsx` (format BJMHAS, nama resto dari nama file), gabung jadi satu dataset
- **12 sinyal anomali** (S1–S12) + composite score → status Prioritas Tinggi / Potensi Anomali / Perlu Review / Normal
- **6 tab analisa**: Pipeline · Anomali · Hari Mencurigakan · Banding Periode · Follow Up · Update nilai
- **Edit nilai langsung ke file Excel sumber (REKAP MENTAH)** — ubah angka hari di pop-up detail → tampung di tab Update nilai → *Proses semua* menulis SEKALIGUS per file sumber dalam SATU transaksi atomik (validasi → patch XML → 1× tulis → 1× ganti atomik → verifikasi; TOTAL dihitung ulang, formula terjaga) dengan progres real-time per tahap + tombol Batal yang aman
- **Pindah Keterangan (transfer nilai antar kategori)** — pindahkan NILAI hari dari satu KETERANGAN (mis. Handling) ke KETERANGAN lain (mis. Over Stock) pada identitas barang·resto·JENIS·satuan·source-data sama: baris asal → 0, baris tujuan = nilai LAMA + dipindah (tidak ditimpa), baris tujuan baru dibuat bila belum ada, TOTAL kedua baris dihitung ulang, JENIS/SATUAN/SOURCE DATA tidak pernah berubah; ditampung dulu ke tab Update nilai lalu ditulis dalam transaksi batch yang sama dengan koreksi nilai + validasi ulang anti-stale (nilai berubah sejak staging → konflik dilaporkan, bukan ditimpa diam-diam)
- **⇄ Pindah Keterangan Massal (v2.24.0)** — transfer BANYAK baris sekaligus berdasarkan **SOURCE DATA**: centang beberapa SOURCE DATA (nilai sebenarnya workbook), pemetaan KETERANGAN asal → tujuan (bisa berbeda per SOURCE DATA atau satu pemetaan untuk semua), filter opsional (JENIS / NAMA BARANG / NAMA RESTO / KETERANGAN), hari (semua hari bernilai > 0 atau manual), preview ringkasan + tabel → seluruh entry ditampung SEKALIGUS ke tab Update nilai lalu ditulis **satu transaksi per file**. SOURCE DATA tidak pernah bercampur (WASTE BAHAN hanya dipasangkan dengan baris WASTE BAHAN); tiap baris Excel dipindah dengan nilai aktualnya sendiri; tujuan ambigu (>1 kandidat) dilewati & dilaporkan — tidak pernah dipilih acak
- **Semua Baris yang Cocok (v2.24.0)** — grup multi-baris kini bisa dikoreksi SEKALIGUS per baris (tabel nilai aktual per baris + input koreksi masing-masing; nilai agregat grup tidak pernah disebar ke semua baris) — pilihan individual satu baris tetap tersedia
- **Drill-down interaktif** — klik-ganda baris (atau Enter) = pop-up detail (ringkasan, chip sinyal, peta nilai per hari 1–31, tombol fokus cabang/item/alasan)
- **Filter funnel di judul semua kolom tabel** — daftar nilai bercentang + pencarian + Pilih Semua + **klik-ganda nilai = pilih hanya itu** + tombol ◉ Hanya Ini (hasil cari)
- **Banding multi-bulan** (1 file = 1 bulan; mode 📊 Tipikal = median gabungan ≥2 bulan) — hanya cabang yang ada di **kedua** bulan (resto baru/tutup disembunyikan, jumlahnya dilaporkan)
- **Follow Up** — centang ✓ baris mencurigakan → shortlist rekap + ekspor + **impor file ekspor (auto-centang)** + filter "Sudah masuk Follow Up" di tab Anomali
- **Data quality otomatis** — 7+1 pemeriksaan jalan di setiap run & ikut ke export
- **Tabel virtualized** — 25.901+ baris tanpa cap, sort numerik, warna status per baris

## Mulai Cepat (Windows)

```
1. Download & ekstrak repo (Code → Download ZIP)
2. Jalankan SETUP.bat        ← sekali saja: buat .venv + install 5 paket
3. Jalankan MULAI.bat        ← tiap kali pakai (tanpa jendela CMD hitam)
```

**Persyaratan:** Python 3.10+ · Windows (`.bat`) · internet saat SETUP (unduh paket dari PyPI — aplikasi sendiri tetap offline). Mac/Linux: `python ui_app.py`.
**Dependensi:** pandas, numpy, openpyxl, PySide6, python-calamine (semua di-install `SETUP.bat`).

## Tiga Cara Memuat Data (tab Pipeline)

| Tombol | Untuk File | Perilaku |
|--------|-----------|----------|
| Telusuri… | `DATA_WASTE.xlsx` standar 53 kolom | Pipeline langsung pada file |
| 🧮 Pilih REKAP MENTAH… | Rekap mentah bulanan (mis. `REKAP MENTAH_01-31 AGUSTUS 2026_TEGAR.xlsx`) | Header diperbaiki, nilai dinormalisasi, TOTAL BOM diambil dari baris BOM — **sekali proses, tanpa file antara**. Jalur utama untuk mengaktifkan **edit kuantiti dari tab Anomali**. |
| 📁 Proses dari Folder… | Folder berisi `.xlsx` format BJMHAS (sheet REKAP MENTAH tanpa kolom NAMA RESTO) | Semua file dipindai, resto disintesis dari nama file, digabung jadi satu dataset |

> **Banding bulan lalu (opsional):** tab Banding Periode → ＋ Tambah File… → pilih beberapa file sekaligus → jalankan pipeline → muncul Ringkasan, per jenis, mover, dan mode 📊 Tipikal.

## Format Input Standar (53 kolom)

| # | Kolom | Wajib? | Contoh |
|---|-------|--------|--------|
| 0–8 | STATUS, HELPER, MAX TOTAL, AVG TOTAL, TOTAL BOM, % to BOM, TOTAL, AVG, MAX | Opsional (dihitung ulang) | kosong |
| 9 | SOURCE DATA | ✅ | WASTE BAHAN DAN PACKAGING |
| 10 | JENIS | ✅ (filter: WASTE/SUSUT/TRIAL) | WASTE |
| 11 | KETERANGAN | ✅ | Cancel Nota, Internal, Kualitas, dll |
| 12 | NAMA BARANG | ✅ | ADONAN GORENG MEKAR |
| 13 | NAMA RESTO | ✅ | B.1001.MLGPAR |
| 14 | SATUAN | ✅ | GR, KG, PORSI |
| 15–45 | 1 .. 31 | ✅ (qty waste per hari) | 0 / 50 / 100 |
| 46–52 | Status2, KETERANGAN GABUNGAN, dll | Opsional (dihitung ulang) | kosong |

**Sheet opsional** untuk mengaktifkan sinyal BOM (S6/S7) & STATUS:

| Sheet | Nama kandidat | Kolom kunci |
|-------|---------------|-------------|
| BOM | `BOM`, `MASTER BOM` | `Nomor #` (=NAMA RESTO), `Nama Barang`, `TOTAL BOM` |
| DATABASE_SATUAN | `DATABASE_SATUAN`, `SATUAN` | `NAMA ITEM` + kategori per jenis |

Tanpa sheet ini pipeline tetap jalan — sinyal BOM & STATUS tidak terpicu. Pipeline **idempotent**: kolom output lama di file di-drop & dihitung ulang otomatis.

## UI — 6 Tab (urutan alur kerja)

| Tab | Fungsi |
|-----|--------|
| ▶ Pipeline | Entry point: pilih workbook/folder, key akhir, Run/⏹Batal, progres per-stage, log, editor threshold |
| 🔍 Anomali | Pusat analisa: KPI strip 6 kartu, tabel ter-ranked skor, pop-up detail (nilai per hari EDITABLE), % to BOM |
| 📅 Hari Mencurigakan | Bukti per-hari: HARI TERSANGKA, tipikal cabang lain, rasio vs bulan lalu |
| 📊 Banding Periode | Banding bulan-ke-bulan + mode Tipikal (median ≥2 bulan); hanya cabang yang ada di kedua bulan |
| ✅ Follow Up | Shortlist baris tercentang ✓ — format rekap, ekspor & impor hasil tindak lanjut |
| ✎ Update nilai | Staging koreksi + transfer (kumpulkan dulu → proses sekaligus): tabel entry 2-jenis (Update nilai / Pindah Keterangan), tombol **⇄ Pindah Keterangan Massal** (multi SOURCE DATA + pemetaan + filter + preview), panel progres 8-10 tahap real-time, live log, ringkasan hasil + lokasi file rescue |

## 12 Sinyal Anomali (S1–S12)

| # | Nama | Trigger | Skor |
|---|------|---------|------|
| S1 | Lonjakan vs rata-rata harian | Count≥2 & MAX/AVG≥3 | 1 |
| S2 | Lonjakan vs hari aktif | Count≥3 & MAX/AVG_AKTIF≥2,5 (≥4→2) | 1–2 |
| S3 | Lonjakan vs nilai tengah | Count≥3 & MAX/MEDIAN_AKTIF≥3 | 2 |
| S4 | Terpusat di satu hari | MAX/TOTAL≥0,70 (≥0,50→1) | 1–2 |
| S5 | Jauh di atas hari kedua | Count≥2 & MAX/SECOND_MAX≥3 | 1 |
| S6 | Puncak harian vs BOM | MAX/TOTAL_BOM≥0,50 (≥0,25→1) | 1–2 |
| S7 | Total bulanan vs BOM | TOTAL/TOTAL_BOM≥1,00 (≥0,50→1) | 1–2 |
| S8 | Puncak vs cabang lain | PeerCount≥3 & MAX/PeerMedMax≥3 (≥2→1) | 1–2 |
| S9 | Total vs cabang lain | PeerCount≥3 & TOTAL/PeerMedTot≥3 | 1 |
| S10 | Waste hanya satu hari | Count=1 & (MaxBOM≥0,10 atau MaxPeer≥2) | 1 |
| S11 | Menumpuk di hari terakhir | LastDay/TOTAL≥0,70 | 1 |
| S12 | Pola 10× (mungkin salah ketik) | heuristik rasio (8–12 / 80–120 / 800–1200 / 8000–12000) | 2 |

**Skor maksimum 18** → status: `≥8` Prioritas Tinggi · `≥5` Potensi Anomali · `≥3` Perlu Review · lainnya Normal.

## Export Excel (10 Sheet)

Klik **💾 Export Excel** di toolbar (background thread, UI tetap responsif):

| Sheet | Isi |
|-------|-----|
| Detail | Semua baris (~70 kolom, urutan Final M code) |
| Anomali Prioritas | Baris Prioritas Tinggi + Potensi Anomali |
| Per Cabang | Ringkasan per resto: total waste, count anomali per status |
| Top Items | Top 20 item by TOTAL waste |
| Pareto Alasan | Group by KETERANGAN + cumulative % |
| Waste per Hari | Total per hari (analisa temporal) |
| Alasan x Hari | Matriks alasan × tanggal |
| Money View | Prioritas magnitude (top 100) |
| Data Quality | Hasil 7+1 pemeriksaan |
| Log Run | Timestamp, parameter, ringkasan, log pipeline |

## Struktur Project

```
Waste/
├── MULAI.bat / SETUP.bat / BUILD_EXE.bat   ← entry point, install, build exe
├── ui_app.py                               ← launcher tipis (pythonw, tanpa CMD)
├── ui/                                     ← paket UI PySide6 (13 file):
│   ├── app.py                              ← MainWindow + 6 tab + Bantuan F1
│   ├── view_pipeline / view_anomali / view_hari /
│   │   view_periode / view_followup.py
│   ├── workers.py                          ← QThread: pipeline/export/history
│   ├── models.py                           ← tabel virtualized (PandasTableModel)
│   └── widgets.py, theme.py, state.py, shared.py, followup_table.py, icons.py
├── waste_anomaly/                          ← engine:
│   ├── pipeline.py                         ← orchestrator 14 stage + cancel
│   ├── stages.py                           ← replika M code (idempotent)
│   ├── signals.py                          ← 12 sinyal + composite score
│   ├── rekap_import.py                     ← olah rekap mentah / folder BJMHAS
│   ├── day_focus.py / profile.py           ← bukti hari & profil baris
│   ├── period_history.py / period_compare.py ← banding multi-bulan
│   ├── temporal.py / priority.py / data_quality.py ← sheet analisa
│   ├── exporter.py                         ← xlsx writer + mode streaming
│   ├── schema.py / loader.py / logging_setup.py / frozen.py / utils.py
│   └── config.json                         ← thresholds + nama sheet (editable)
├── tests/                                  ← 69 file, 1.391 test pytest
├── .github/workflows/ci.yml                ← CI matrix Python × OS
├── sample_workbook.xlsx                    ← fixture test in-repo
└── requirements.txt · LICENSE · waste_anomaly.spec
```

> Data asli (rekap resto) **tidak di-track** (`.gitignore`) — letakkan file Anda di mana saja dan browse lewat UI.

## CLI Mode (tanpa UI)

```python
from waste_anomaly.pipeline import run_pipeline
from waste_anomaly.exporter import export_to_excel
from waste_anomaly.utils import load_config

summary = run_pipeline("data/rekap.xlsx", key_akhir=31,
                       progress_callback=lambda msg, pct: print(f"[{pct:.0f}%] {msg}"))
df = summary["df"]  # DataFrame hasil semua stage (in-memory)
print(summary["total_rows"], "baris •", summary["prioritas_count"], "prioritas")

result = export_to_excel(df, "output/Waste_Anomaly_Report.xlsx",
                         config=load_config(), key_akhir=summary["key_akhir"],
                         log_lines=summary["log"].splitlines())
```

## Custom Thresholds

Edit `waste_anomaly/config.json` → section `thresholds` (mis. `TH_SPIKE`, `STATUS_PRIORITAS`), atau pakai **editor threshold di tab Pipeline** (Simpan / Reset Default). Config korup otomatis diperingatkan di log & pipeline lanjut dengan default.

## Testing, CI & Packaging

- **Test:** `python -m pytest tests/ -x -q` — 1.391 test (golden regression, unit sinyal, UI offscreen, validasi skema, dsb.)
- **CI:** GitHub Actions — lint (ruff) + full suite, matrix Python × OS
- **EXE standalone:** jalankan `BUILD_EXE.bat` di Windows → `dist/WasteAnomalyDetection.exe` (jalan tanpa Python, config & log tersimpan berdampingan exe)

## Troubleshooting

| Masalah | Solusi |
|---------|--------|
| Sheet `rekap_mentah` tidak ditemukan | Pastikan ada sheet `DATA_WASTE`/`REKAP_MENTAH`/`DATA`, atau tambah kandidat nama di `config.json` |
| `ModuleNotFoundError: pandas/PySide6` | Jalankan `SETUP.bat` dulu (membuat `.venv` lokal) |
| File `.xls` | Tidak didukung — save-as `.xlsx` dulu |
| Export gagal karena file terbuka di Excel | Tutup filenya, lalu klik Export ulang (pesan errornya menjelaskan) |
| UI error di Linux headless | `export QT_QPA_PLATFORM=offscreen` sebelum `python ui_app.py` |
| `pip install PySide6` gagal (path panjang Windows) | Pakai `SETUP.bat` versi terbaru (otomatis `.venv`); atau pindahkan folder ke path pendek |
| `pip install` gagal: `Failed to resolve 'pypi.org'` / `No matching distribution found` | Masalah **koneksi/DNS** PC Anda — BUKAN path 260: cek internet, `ipconfig /flushdns`, ganti DNS ke 8.8.8.8 / 1.1.1.1, matikan VPN/proxy, atau `set PIP_INDEX_URL=...` (mirror). SETUP.bat v2.22.2 menguji koneksi di muka & memberi pesan yang benar |

## Changelog

**v2.24.1** — **DEEP AUDIT FITUR MASSAL: 4 bug dibongkar & diperbaiki** (permintaan user: audit dalam fitur baru v2.24.0, fix, push). Audit menyentuh seluruh jalur fitur (build_mass_transfer_plan, MassTransferDialog, AllRowsStageDialog, TransferKetDialog mode SEMUA, add_updates_many, write_update_ops, worker batch) + repro live tiap temuan sebelum diperbaiki. **[1] KRITIKAL — tabel "Semua Baris yang Cocok" tampil KOSONG**: `AllRowsStageDialog` membuat `QTableWidget(0, …)` lalu memanggil `setCellWidget` TANPA `insertRow` — Qt diam-diam DROP semua widget (index di luar rowCount = no-op) → user melihat tabel kosong padahal label bilang "N baris akan diproses"; dialog tak terpakai (koreksi tak bisa diatur per baris). Fix: `insertRow(i)` sebelum pasang widget (verifikasi live: rowCount=3, checkbox & spin terlihat di sel, entry terbentuk dari widget tabel). **[2] KRITIKAL — rekursi tak terbatas combo pemetaan-sama**: `_refill_same_tujuan()` memanggil `clear()`+`addItems()` TANPA `blockSignals` → `currentIndexChanged` reentrant ke `_on_same_map_changed` → rekursi bolak-balik index 0↔-1 (RecursionError tersapu Qt ke stderr; dialog beku, rebuild tabel ratusan kali) + saat user mengganti TUJUAN, refill me-reset pilihan user ke item pertama. Fix: `blockSignals` sekitar clear/addItems + pilihan tujuan lama dipertahankan bila masih valid utk asal baru; sinyal dari combo TUJUAN tidak lagi memicu refill (hanya ASAL yang mengubah opsi tujuan). **[3] Pencarian SOURCE DATA membuang centangan tersembunyi SENYAP**: `_selected_sds()` memfilter item `isHidden()` → saat user mencari (mis. "WASTE"), SOURCE DATA lain yg tersembunyi (mis. PACKAGING) hilang dari pemetaan/preview meski masih tercentang — melanggar janji tooltip "tampilan saja — pemilihan tak berubah" dan berisiko transfer PARSIAL tanpa sepengetahuan user. Fix: status centang = satu-satunya sumber kebenaran (hidden tak lagi disaring). **[4] Dedup `__SRC_ROW` duplikat di rencana massal**: `build_mass_transfer_plan` mengiterasi `df.index[mask]` tanpa dedup — dua baris dataset ber-`__SRC_ROW` sama (anomali loader/merge) membuat DUA entry ber-src_rows identik (nilai dihitung 2× di preview; identitas baris pertama dipakai utk baris kedua). Fix: `seen_src_rows` — baris pertama menang (konsisten doktrin `label_by_row`), duplikat dilaporkan jujur ke `skipped`. +6 test regression (test_v241: tabel menampilkan baris + widget terpasang; refill terbatas & pilihan tujuan dipertahankan; pencarian tak membuang pilihan/mappings; plan dedup __SRC_ROW; versi 2.24.1 sinkron). Versi 2.24.1 sinkron semua situs; full suite **1.517 hijau** (45 skip data-real).

**v2.24.0** — **UPDATE NILAI MASSAL & PINDAH KETERANGAN MASSAL** (permintaan user: koreksi nilai maupun Pindah Keterangan secara massal, tanpa buka detail & pilih baris satu per satu). **[A] Dua Opsi Pemilihan Baris** — grup multi-baris kini menawarkan dua opsi saat menampung koreksi: **Pilih Baris Tertentu** (cara lama — satu baris penerima koreksi, nilai per-baris tertera) dan **Semua Baris yang Cocok** (item `▸ SEMUA N BARIS` pertama; dialog `AllRowsStageDialog` menampilkan tabel nilai AKTUAL per baris + input koreksi PER BARIS + centang per baris + jumlah baris yang akan diproses LIVE — nilai agregat grup TIDAK PERNAH ditulis ke seluruh baris; tiap baris = SATU entry staging sendiri via `add_updates_many`). **[B] Pindah Keterangan Massal** — tombol baru **⇄ Pindah Keterangan Massal** di tab Update nilai membuka `MassTransferDialog`: (1) daftar SOURCE DATA dinamis (checkbox multi + Pilih Semua + Kosongkan + pencarian — nilai sebenarnya workbook, tidak dipecah/dibuat); (2) tabel pemetaan KETERANGAN asal → tujuan PER SOURCE DATA (asal = kategori yang benar-benar muncul di SD itu; pemetaan bisa berbeda per SD) + opsi satu pemetaan utk semua SD; (3) filter opsional JENIS/NAMA BARANG/NAMA RESTO/KETERANGAN (kosong = semua, combo + completer); (4) hari: **semua hari bernilai > 0** (default disarankan) atau manual (31 centang + Pilih Semua Hari/Kosongkan); (5) **preview** (spec C): ringkasan jumlah SD/baris sumber/baris tujuan existing/baris tujuan baru/**transfer ambigu**/hari/total nilai + tabel per transfer (SOURCE DATA · BARANG · RESTO · KET ASAL · KET TUJUAN · BARIS SUMBER → TUJUAN · NILAI) dgn cap render 300 + opsi batal; (6) Tampung semua ke staging. **[C] Mesin rencana PURE** `build_mass_transfer_plan(df, src_path, mappings, filters, day_mode, day_sel)` — tanpa Qt, satu pass O(n) indeks identitas×KETERANGAN; identitas transfer = barang×resto×JENIS×satuan×SOURCE DATA (WASTE BAHAN tidak pernah dipasangkan dgn PACKAGING); tiap baris Excel membawa nilai aktualnya sendiri; >1 kandidat tujuan = **ambigu → DILEWATI + dilaporkan** (D.8); 0 kandidat = baris tujuan baru; target_vals staging utk deteksi stale J.8. **[D] Dialog transfer grup** — `TransferKetDialog` kini punya opsi **`▸ SEMUA N BARIS GRUP`** (tiap baris dipindah TERPISAH dgn identitas + baris tujuan per baris; hari = union bernilai dgn nilai per baris di tooltip; preview per baris×hari; ambigu per baris dilewati + dilaporkan; `entries` list + `skipped_ambiguous`). **[E] Batch staging** — `ctx.add_updates_many(entries)` (pola add_followup_many): SATU broadcast `update_staged` + SATU `updates_changed` (bukan N kali rebuild tabel); tombol massal beku saat worker jalan (anti mutasi staging di tengah batch); penulisan TETAP lewat **💾 Proses semua ke file Excel** — engine v2.23.0 `write_update_ops` tak berubah (satu transaksi per file, validasi J.7/J.8/J.10, akumulasi J.9, verifikasi baca-ulang) — beberapa SOURCE DATA dalam satu workbook = SATU ZIP rewrite. **[F] Kolom Detail nilai** entry transfer dipotong 6 hari + ringkasan sisa (anti kolom memanjang utk entry massal banyak-hari). Bantuan F1: seksi baru "Tab Update nilai" (staging + dua opsi + transfer + massal + ambigu). +35 test regression (test_v240: TEST 1-14 wajib — satu baris, semua baris nilai individual, WASTE BAHAN≠PACKAGING, SD tak berubah, pemetaan beda per SD, penambahan tujuan, baris baru, akumulasi tanpa gandakan, ambigu tak acak, semua-hari-hanya-bernilai, stale J.7, batal batch file utuh, multi-SD satu transaksi, update lama tanpa regresi + dialog UI & state batch API). Versi 2.24.0 sinkron semua situs; full suite **1.511 hijau** (45 skip data-real).

**v2.23.2** — **UI CLEANUP: caption meta bergaya "AI slop" dicabut** (permintaan user: "klimat kalimat AI slop seperti di atas hapus aja"). Caption meta-statistik verbose di bawah KPI strip tab Anomali dihapus: `[KPI terfilter: X dari Y baris]` (label `lbl_context` + parameter `full_len` `KpiStrip.update_from` ikut dicabut) dan `Satuan — GR: 9.886.195,6 (96,3%) • … (agregat lintas satuan, indikatif)` (label `lbl_units` + metode `_unit_note` — fitur V26-H4 v2.7.0). Judul kartu tabel tab Hari kini polos **"Hari Mencurigakan"** (dulu "— potensi salah angka per tanggal (1–31)"). Keluarga pola meta "X dari Y baris" di label hitungan ikut dibersihkan: tab Anomali "{n} grup item×cabang tampil (dari {m} baris data)" → "{n} grup item×cabang tampil"; tab Hari "{n} baris tampil • {k} dari {m} anomali punya bukti hari" → "{n} baris tampil" (jumlah bukti hari sudah tampil di kartu KPI ADA BUKTI HARI — duplikat). Bullet Bantuan (F1) "Jawaban untuk: … tanggal berapa (1–31)?" dihapus (frasa meta; bullet fungsional "Bukti hari = …" tetap). Yang BUKAN slop dan tetap utuh: pesan 0-baris kontekstual, suffix ambang skor, tooltip, subjudul fungsional ("Banding Periode — bulan berjalan vs bulan-bulan sebelumnya"). 3 test lama TestV270KpiUnitNote (mengunci fitur breakdown satuan) dihapus bersama fiturnya; +9 test baru (test_v2232: label/metode caption hilang, update_from 1-arg + TypeError utk 2-arg lama, string slop absen di sumber UI, versi sinkron). Versi 2.23.2 semua situs + banner MULAI.bat + pin test versi; full suite **1.476 hijau** (45 skip data-real).

**v2.23.1** — **DEEP AUDIT: 28 kegagalan CI dibongkar sampai akar + 10 perbaikan audit engine transfer**. Push v2.23.0 MERAH di 4 matriks CI (28 test di test_v230 gagal: `VERIFIKASI-TEMP GAGAL … baca-ulang None`) padahal lokal hijau — direproduksi penuh lokal via blokir import lxml. **[A] AKAR #1** — serialisasi openpyxl bergantung ketersediaan lxml (BUKAN dependensi requirements.txt): tanpa lxml, `etree_write_cell` menulis sel formula tanpa cache sbg `<v />` (self-closing **ber-spasi**) & `<dimension … />` ber-spasi; regex engine `<v(?:/>|…)>` TAK match bentuk ber-spasi → cabang tambah → **DUA anak `<v>` = XML invalid** → verifikasi baca-ulang None. Fix: `\s*/>` di `_replace_cell_v_xml` + `_V_PAT` + `_read_row_typed`. **[B] AKAR #2** — `<dimension>` ber-spasi tak ter-update saat baris tujuan baru dibuat → openpyxl read_only (max_row dari dimension) tak melihat baris baru ("baris tak terbaca"). Fix: `\s*/>` di `dim_pat`. **[C] Audit #1 (HIGH)** — baris sumber SPARSE (sel hari absen, ekspor non-Excel): baris tujuan baru kini menyisipkan SEMUA 31 sel hari (absen = 0) + sel di-sort urut kolom (dulu: verifikasi gagal "file MUNGKIN korup" → seluruh transaksi file batal). **[D] Audit #2** — preferensi baris tujuan BASI (dari dialog, identitas berubah sejak staging) kini GAGAL jujur dgn pesan kandidat (dulu: retarget diam-diam ke satu-satunya kandidat lain — melanggar spec D pilihan eksplisit; kandidat kosong dulu diam-diam jatuh ke cabang "baris baru"). **[E] Audit #5** — hari transfer di luar kolom header → gagal per-entry dgn pesan ramah (dulu: `KeyError` mentah). **[F] Audit #3** — Relationship calcChain di `xl/_rels/workbook.xml.rels` ikut dibuang saat part calcChain di-drop (dulu: rels menggantung menunjuk part terhapus = OPC invalid, risiko dialog "repair" Excel). **[G] Audit #4** — `<dimension ref="A1"/>` degenerate: mapping header kini pakai batas eksplisit `max_col=128` (dulu: header terpangkas 1 sel → semua transfer ditolak "kolom identitas tak ada"). **[H] Audit #6** — `_xml_unescape` kini dekode `&apos;` `&quot;` + entitas numerik desimal/heksa (guard surrogate D800-DFFF utk UTF-8). **[I] Audit #9** — `_rebuild_shared_strings_xml`: atribut count/uniqueCount hanya disentuh pada TAG `<sst>` (dulu: regex `count="…"` pertama-mana-saja bisa mengubah TEKS user dalam `<si>` bila tag sst tanpa atribut count); `<si/>` self-closing ikut dihitung (dulu: entri terakhir terduplikasi). **[J] Audit #7 (regresi UI v2.23.0)** — grid checklist tahap TAK di-rebuild saat worker jalan (dulu: `mark_update_status` per-entry memicu rebuild → semua tanda ✓/▶ terkumpul reset ke "pending" + tanda gagal hilang). **[K] Audit #10** — worker: file ok = ok ENGINE (early-return semua-invalid kini dihitung file bermasalah — dulu ringkasan "0 file bermasalah" padahal semua entry gagal); konfirmasi proses tak lagi menghitung ganda pending+failed (dulu 3+2 ditampilkan "7 operasi"). **[M]** +22 test deterministik (test_v231: raw-XML konvensi `<v />` ber-spasi — TIDAK bergantung lxml di mesin test; sparse, pref basi, validasi hari, calcChain rels, dimension degenerate, unescape, sst, worker jujur, grid, konfirmasi); full suite **1.470 hijau di DUA mode serialisasi** (dgn & tanpa lxml — diverifikasi lokal via blokir meta-path). Data-real workbook aktual tetap hijau. Audit tersisa didokumentasikan sbg risiko diterima: formula clone non-TOTAL di baris baru tetap menunjuk baris sumber (workbook aktual: formula hanya di TOTAL — ditulis segar), 1e-9 toleransi J.7/J.8, cap 1e9.

**v2.23.0** — **PINDAH KETERANGAN: transfer nilai antar kategori (Update nilai v2)**. Fitur baru di pop-up detail tab Anomali: tombol **⇄ Pindah Keterangan** — memindahkan NILAI hari terpilih dari satu KETERANGAN ke KETERANGAN lain pada identitas record sama (NAMA BARANG × NAMA RESTO × JENIS × SATUAN × SOURCE DATA — audit workbook aktual membuktikan SOURCE DATA pembeda; KETERANGAN sengaja dikecualikan karena itulah kolom yg dibedakan). **[A] Semantik transfer (spec A/C)** — nilai PENUH sel sumber dipindah (asal → 0); baris tujuan = nilai LAMA + dipindah (DILARANG menimpa — 40+255=295, bukan 255); hari tak terpilih tak tersentuh; JENIS/SATUAN/SOURCE DATA/NAMA BARANG/RESTO/PIC TIDAK PERNAH berubah (SUSUT & TRIAL adalah nilai JENIS sah — dua kolom tak tertukar). **[B] Pencarian baris tujuan (spec D)** — kandidat = identitas sama + KETERANGAN tujuan; tepat 1 → dipakai; >1 → entry GAGAL jujur dgn daftar nomor baris (pop-up meminta pilih eksplisit, tak boleh acak/menggabung diam-diam); 0 → **BARIS TUJUAN BARU dibuat** (clone identitas + teks + style baris sumber, KETERANGAN tujuan via sharedStrings t="s" / inlineStr sesuai konvensi workbook, hanya hari terpilih terisi, TOTAL formula reguler `=SUM(I..AM)` + cached value) di AKHIR sheetData (append — insert tengah menggeser nomor baris = merusak formula shared blok TOTAL, range pivot & mapping staging lain). **[C] Engine `write_update_ops()`** — generalisasi true-batch v2.22.0: koreksi nilai + transfer bercampur dalam SATU transaksi per file (1× resolve sheet, 1× full ZIP rewrite multi-part: sheet + sharedStrings + [Content_Types] + DROP calcChain saat baris formula baru, 1× commit atomik, verifikasi ganda baca-ulang); `write_day_edits_batch()` jadi wrapper (kontrak lama utuh — 9 fase, test lama hijau). **[D] Validasi ulang saat tulis (spec J — anti-stale)** — KETERANGAN asal, nilai sumber (J.7) & nilai tujuan (J.8) dicek ULANG dari file saat diproses: berubah sejak staging → entry GAGAL dgn pesan konflik (bukan last-write-wins); nilai 0 = no-op jujur (J.4); dua transfer sel sumber sama tujuan beda → konflik dua arah (J.10); dua transfer ke sel tujuan sama → dijumlah konsisten se-transaksi (J.9); transfer vs koreksi absolut sel sama → transfer gagal jujur. Entry invalid gagal PER-ENTRY (operasi tak terlibat tetap jalan — file tak tersentuh bila semua invalid). **[E] Progres 11 fase** — RESOLVING_SOURCE_ROWS & RESOLVING_TARGET_ROWS baru (mencari baris sumber/tujuan) dipancar HANYA utk batch ber-transfer (batch nilai murni tetap 9 fase — kontrak test lama); checklist UI dinamis 8→10 tahap; tabel staging 10 kolom dgn kolom Jenis (Update nilai / Pindah Keterangan) + detail transfer per hari (sumber 255 → 0 · tujuan 40 → 295). **[F] Dialog transfer** — info identitas + combo KETERANGAN tujuan (nilai unik kanonik workbook — 'Over Stock' bukan 'Overstock': penulisan konsisten data sumber) + centang hari bernilai > 0 + preview tujuan lama → sesudah + info baris tujuan (nomor baris / BARIS BARU) + opsi pembatalan; grup multi-baris memilih SATU baris sumber (nilai per-baris tertera). Integritas: pivot parts + sheet lain byte-identical, sharedStrings count/uniqueCount akurat, calcChain di-drop + Override dibersihkan saat baris formula baru, semua part XML parse-valid pasca-tulis. +50 test (test_v230: TEST 1-17 spec K pada workbook sintetis inline & shared-strings + salinan sementara workbook aktual — ADONAN PANGSIT row3→row2, konflik J.1-J.10, worker E2E 11 fase, dialog & staging UI, 1 ZIP rewrite multi-transfer); full suite 1.448 hijau.

**v2.22.2** — **SETUP.bat pre-flight koneksi PyPI: diagnosis DNS dipisah dari advis MAX_PATH** (laporan user nyata: `WARNING: Retrying ... NameResolutionError ... Failed to resolve 'pypi.org' ([Errno 11003] getaddrinfo failed)` berujung `ERROR: No matching distribution found for pandas<3,>=2.2` — PC user tak bisa resolve pypi.org (DNS/koneksi mati), tapi `:pipfail` SELALU menampilkan advis **MAX_PATH path-260 yang tak relevan** + suruhan pindah folder/aktifkan long-path). **[A] Langkah `[3/6]` baru (pre-flight)** — `pypi.org/simple/` diuji via urllib venv (timeout 15 dtk) SEBELUM pip jalan — dulu pip retry 5× per paket (= menit) sebelum mati; `PIP_INDEX_URL` aktif = cek dilewati (user pakai mirror sendiri). **[B] Triage `:pipfail` jujur** — koneksi diuji ulang saat install gagal: PyPI mati → blok **`:netfail`** (diagnosa koneksi/DNS + solusi berurutan: cek browser, `ipconfig /flushdns`, ganti DNS 8.8.8.8/1.1.1.1, VPN/proxy → `HTTPS_PROXY`, mirror → `PIP_INDEX_URL`); PyPI hidup → advis MAX_PATH lama tetap (kasus path panjang asli). **[C] Versi 2.22.2 semua situs** (APP_VERSION/`__version__`/config.json/14 pin test) + banner SETUP.bat v2.17.0→v2.22.2 (prosedur install berubah — pola audit banner .bat) + baris Troubleshooting koneksi/DNS + kolom Persyaratan kini menyebut butuh internet saat SETUP. +5 test regresi (test_v2222: banner & 6 langkah, netfail+triage MAX_PATH, CRLF, versi sinkron, README sync); full suite 1.396 hijau.

**v2.22.1** — **Ronde validasi 4 isu user: commit file MURNI ATOMIK + CI hijau 4-matriks + semantik grup tuntas + README sinkron**. **[A] Keamanan commit — fallback in-place DIHAPUS TOTAL** (`_overwrite_in_place()` v2.19.4): commit kini **os.replace (retry ~9 dtk) → rescue `_KOREKSI.xlsx` → raise** — file asli **tidak pernah lagi dibuka mode tulis** (dulu crash di tengah salin in-place + `backup=False` = satu-satunya salinan data user hancur). **[B] Akar WinError 5 CI Windows dibongkar (LEAK HANDLE)**: iterator `iter_rows` openpyxl read-only yang tak habis dikonsumsi menahan fd file sumber terbuka — di Windows handle tanpa `FILE_SHARE_DELETE` memblokir `MoveFileExW` → os.replace gagal 9× → commit jatuh ke fallback berbahaya (terukur via diagnosa `/proc/self/fd` + log CI: semua commit CI Windows memakai jalur in-place!). Fix: SEMUA iterator ditutup eksplisit (`gen.close()` — header/target/verify, jalur lama + batch) + test lock `/proc/self/fd` saat `os.replace`. **[C] CI hijau (5 test merah dibuang akarnya, semua 4 matrik OS×Python)**: (1) formula-total test regex kini toleran serialisasi openpyxl **dengan/tanpa lxml** (`<v></v>` vs `<v />` — lxml bukan dependensi requirements, CI vs lokal beda bentuk XML); (2) test memori `resource` (modul POSIX-only) kini `importorskip` jujur di Windows; (3) pre-check `os.open` kini retry singkat 2× (kunci transien AV/OneDrive — errno 13 sesaat di file baru, terukur di CI Windows); (4) **BUG KRITIS sejak v2.19.4 dibongkar probe CI**: `_file_is_readonly` salah nama field — `os.stat_result` Windows memakai **`st_file_attributes`** (dua underscore; terbukti `dir(st)` di CI), kode memanggil `st_fileattributes` → deteksi read-only TIDAK PERNAH jalan → fitur "bersihkan read-only otomatis" (v2.19.4) **no-op senyap selama 7 versi** — file download/CD read-only ditolak dgn pesan menyesatkan "dibuka di Excel"; kini benar + test regresi nama field + terverifikasi hijau di CI Windows. **[D] Edit grup tuntas SEMANTIK**: dialog pilih baris menampilkan **nilai AKTUAL tiap anggota** utk hari yang diubah (h5=40 dst — bukan lagi menebak), nilai lama entry staging **di-rebase ke nilai BARIS terpilih** (tabel Update nilai menampilkan lama→baru yang benar-benar ditulis: "35 → 55", bukan "100 → 55" menyesatkan), konfirmasi menampilkan **dampak total grup** (baris #12: 40 → 55 · total grup 100 → 115), fallback jujur bila nilai per-baris tak terpetakan. **[E] README sinkron** (banner v2.18.7→v2.22.1 + 6 tab + tabel tab Update nilai + bullet fitur edit-ke-Excel + placeholder jumlah test terisi + changelog) + `.bat` banner + versi 2.22.1 semua situs. +6 test regresi (atomicity murni/guard-no-write-mode/leak-fd/grup×3); full suite 1.391 hijau (45 skip data-real).

**v2.22.0** — **TRUE BATCH WRITER "Update nilai" + progres real-time + anti-korupsi grup** (audit mendalam: docs/AUDIT_V2220_UPDATE_NILAI.md). **[A] SATU FILE = SATU TRANSAKSI** — `write_day_edits_batch()` baru menggantikan loop `write_day_edits()` per baris di `BatchUpdateWorker`: koreksi dikelompokkan per canonical source path, validasi semua patch + deteksi konflik sel (baris×hari diminta dua nilai beda → GAGAL jujur, bukan silent last-wins) → resolve sheet 1× → patch XML single-pass per baris (splicing, TOTAL hanya baris terdampak, formula `<f>` terjaga) → 1× full ZIP rewrite → verifikasi file sementara → 1× commit atomik (retry→in-place→rescue; **v2.22.1: in-place dihapus — murni atomik**) → verifikasi final; entry ditandai `done` HANYA setelah verifikasi tuntas. **Benchmark 50rb baris × 10 koreksi: 409s → 58s (7,1×), full rewrite 10→1, commit 10→1, openpyxl opens 20→3** (tests/bench_update_nilai.py; akurasi identik jalur lama). **[B] Progres transparan** — signal stage terstruktur (phase/current_file/file/entry/row/cell counters/percent/message; 11 fase VALIDATING…CANCELLED, throttled 60ms) + panel progres tab Update nilai: progress bar persen nyata, checklist 8 tahap (pending/running/completed/failed/cancelled), counter koreksi/baris/sel, live log, tombol Batal (checkpoint aman — tak memotong os.replace; entry sisa tetap pending), ringkasan hasil + lokasi file rescue. **[C] Anti-korupsi grup multi-baris** — dulu nilai agregat grup ditulis IDENTIK ke SEMUA baris anggota (total grup tergandakan); kini pop-up detail meminta PILIH SATU baris sumber (anggota lain tak disentuh), worker menolak entry multi-baris warisan lama dgn pesan jelas. **[D] Baris sparse didukung** — sel hari kosong di XML DISISIPKAN pada posisi kolom benar (dulu ditolak). **[E] closeEvent gap** — UpdateView kini ber-flag `_running` (worker batch dikumpulkan saat tutup app). API lama `write_day_edits()` tetap utuh (dipakai test/compat); +38 test regresi (test_v2220: batch/akurasi/atomicity/grup/progress/performance-counts); full suite 1387 hijau.

**v2.21.1** — Deep audit final pasca-grouping keterangan (3 audit paralel: ubah nilai/follow-up/model+funnel): **[A] sort header stabil (KRITIS)** — `model.sort` kini `mergesort` STABLE: klik judul KETERANGAN (kolom pertama + kunci pemisah) dengan sort tak-stabil lama memfragmentasi blok item → tabel DIBANJIRI pemisah palsu (repro 6 ket×40 item×30 resto: ±1.081 pemisah, seharusnya 239); **[B] filter keterangan "(kosong)" pulih lintas-tab** — `_apply_filters` kini mem-normalisasi NaN baris → "" (sama dgn pilihan "(kosong)" funnel; dulu `astype(str)` mengubah NaN jadi teks "nan" → 0 baris di tab Hari/KPI) + mask grup tab Anomali kini FALLBACK-AWARE (pilihan "(kosong)" mencocokkan klaster SUSUT/TRIAL — dulu tab Anomali 0 baris); **[C] tombol "🏷 Fokus alasan ini" dijauhi dari nilai fallback** — grup 1-anggota ber-keterangan = JENIS ("SUSUT"/"TRIAL") memasang filter global yang memmatch 0 baris mentah → tab Hari/KPI kosong; **[D] staging "Update nilai" kini ber-kolom "Keterangan"** — entri beda klaster alasan (Handling vs Cancel Nota vs SUSUT) utk item×resto sama kini TERBEDAKAN (dulu label sama semua) + label entry = keterangan·barang·resto; **[E] pop-up ringkas tak lagi "SUSUT · SUSUT"** (dedup jenis==keterangan). Komentar basi era-join ('A | B', split '|') dibersihkan; tooltip GABUNGAN disegarkan. Follow Up & rantai simpan aman (staging + tulis-balik berbasis nomor baris Excel — tak tersentuh kunci grup). +22 test regresi (test_v2212); full suite 1349 hijau.

**v2.21.0** — **Grouping tabel Anomali = KETERANGAN dulu, lalu nama barang** (permintaan user: "grouping pakai keterangan terus nama barang — misal keterangan Alat/Mesin = 1 group dan di group lagi per nama barang"): kunci grup (JENIS, BARANG, RESTO) → **(KETERANGAN, BARANG, RESTO)** — semua baris ber-alasan sama membentuk satu klaster besar, di dalamnya per barang, di dalamnya per cabang; pemisah antar (KETERANGAN, BARANG). Fallback keterangan kosong → JENIS kini PER BARIS SEBELUM groupby (SUSUT/TRIAL = klaster sendiri). Grup WASTE ber-alasan beda kini TERPISAH (dulu digabung dgn keterangan join "Handling | Cancel Nota"). RANGKING WASTE kelas peringkat → (KETERANGAN, BARANG). BULAN LALU grup: fix BUG dobel (anggota same-(jenis,ket) join baris baseline sama → sum menggandakan baseline). Sheet ekspor 'Anomali Grup' + _build_grouped_layout_df diikuti layout baru. +19 test (test_v2211); full suite 1327 hijau.

**v2.20.1** — **Kolom JENIS diganti KETERANGAN** di tabel Anomali (vocabulary 9 nilai: Alat/Mesin, Cancel Nota, Handling, Kualitas, Kualitas Eksternal, Kualitas Internal, Over Stock, SUSUT, TRIAL — SUSUT/TRIAL via fallback keterangan kosong → JENIS; JENIS tetap di df model = kunci grup/sort/funnel, hanya disembunyikan dari tabel) + **heatmap lebih sensitif** (gamma √t + ramp 5 stop: hijau pucat → kuning → kuning emas → oranye → merah (238,112,99); p99 kolom tetap). +19 test (test_v2210).

**v2.20.0** — **Heatmap |% to BOM|** + **kolom RANGKING WASTE** (port kode Power Query user 'TambahRangkingFast': Top 3 Total & Top 3 % BOM per item lintas cabang — label gabungan; kolom paling kanan tabel, sebelah PROFIL) + **hide/unhide kolom** (tombol ⇔ Kolom — mekanisme visible_cols, PERSISTEN lintas auto-fit).

**v2.19.3** — 2 laporan user pasca-v2.19.2: **[D] Simpan koreksi gagal `WinError 5`** (file rekap terbuka di Excel mengunci `os.replace` SETELAH semua kerja tulis — tmp tercecer, user baru tahu di akhir): kini **pre-check kunci tulis DI MUKA** (pesan langsung jelas "TUTUP dulu file-nya di Excel" sebelum penulisan jalan — tanpa file tercecer) + **retry os.replace 4×0,4 dtk** utk kunci transien (antivirus/OneDrive); kunci permanen → pesan ramah + lokasi file hasil utk pemulihan manual (asli tetap utuh — atomik). **[E] Tabel tab Anomali kini ber-SPASI antar grup** (permintaan "insert blank line after each item label dari kolom jenis dan nama barang"): urutan default tabel = **(JENIS, NAMA BARANG, NAMA RESTO)** + **BARIS KOSONG pemisah** antar grup — persis layout SAMPEL TAMPILAN BARU.xlsx / sheet "Anomali Grup". Baris pemisah tak selectable/tak masuk funnel/record=None; sort by skor/angka lain tetap tersedia via SortControl/klik judul (pemisah otomatis dibuang — tabel ter-ranked); **"(urut default)" kini benar-benar mengembalikan layout grup+spasi** (dulu no-op senyap); memo LRU objek df ber-pemisah supaya cache fit tak tersentuh.

**v2.19.2** — 3 permintaan user: **[A] edit kuantiti PULIH di tab Anomali** (regresi v2.19.0: grouping selalu membentuk __FPS tuple → tombol Simpan disabled total; kini `__SRC_ROWS` dipakai — grup 1-anggota editable langsung, multi-anggota menulis koreksi ke SEMUA baris anggota); **[B] sheet Excel baru "Anomali Grup"** (layout SAMPEL TAMPILAN BARU.xlsx: satu baris per grup item, urut, baris kosong pemisah, 11 kolom sampel, format ribuan/persen); **[C] tombol "🧮 Pilih REKAP MENTAH…"** (label diperjelas dari "Olah & Jalankan REKAP MENTAH" — terasa hilang; F1 Bantuan/tooltip/README ikut disegarkan). +10 test regresi (test_v2192).

**v2.18.7** — 3 permintaan user (tab Anomali + Follow Up): (1) **kolom JENIS (WASTE/SUSUT/TRIAL) kini selalu tampil** di tabel Anomali (dulu tersembunyi responsif di layar sempit) & **kolom Anomali Score dihapus dari tabel** — skor tetap jadi dasar ranking, filter "Skor ≥", dan pop-up detail; efek samping: KETERANGAN kini umumnya tetap muat di layar sempit (bekas lebar kolom skor); (2) **combo "Tampilkan:"** di tab Anomali — *Semua* / *✓ Sudah masuk Follow Up* (filter tampilan; saat aktif, lepas centang ✓ = baris langsung hilang; ikut di-reset oleh ✕ Hapus Filter & dataset baru); (3) **📥 Impor File Ekspor** di tab Follow Up — baca kembali file 💾 Ekspor APA ADANYA (format sama persis) → semua barisnya otomatis di-centang kembali (pulihkan daftar kemarin / pindah antar komputer). Fitur **"Impor Hasil TL" dihapus total** (belum pernah terpakai) bersama state-nya (followup_resolved.json, kolom STATUS TL/PIC); penggantinya memakai hook mixin `_followup_filter_active` (kontrak konsolidasi v2.13.8 utuh). Bantuan F1 ikut disegarkan.

**v2.18.6** — UX pop-up detail (2 permintaan user): (1) **pop-up hanya terbuka lewat klik-ganda atau Enter** — dulu klik 1× langsung membuka pop-up sehingga klik tak sengaja sering memunculkannya; kini klik tunggal tak memicu apa pun (saat pop-up sudah terbuka, klik/panah tetap mengganti isinya), sel ✓ tetap murni aksi centang; (2) **pop-up Banding Periode (rincian resto/item) kini punya kolom ✓ Follow Up** — satu centang = semua baris anomali resto/item terkait masuk ke daftar Follow Up (sidik jari diagregasi lintas jenis; level per-hari tanpa ✓); ✓ pop-up ikut bersinkron saat follow-up berubah di mana pun. Bantuan F1 & banner ikut disegarkan.

**v2.18.5** — UX Banding Periode + pembersihan (permintaan user): (1) **hanya cabang yang ada di kedua bulan** yang tampil — resto yang hanya ada bulan ini (belum ada pembanding) atau hanya di pembanding (tutup/ganti nama) disembunyikan dari semua tabel banding, jumlahnya dilaporkan di baris status; (2) **tombol sort dibalik** sesuai intuisi user — *Urut Naik* = nilai **terbesar** dulu, *Urut Turun* = terkecil dulu (dulu mengikuti konvensi Excel yang terasa kebalik; label kini eksplisit); (3) **pilih 1 nilai cepat** di menu filter funnel: klik-ganda nilai = tampilkan hanya itu + tombol ◉ *Hanya Ini* (centang hanya hasil pencarian) — tanpa uncek satu per satu; (4) **tab Scorecard Cabang dihapus** bersama dead code-nya (`ui/view_scorecard.py`, `waste_anomaly/insights.py`, alias `PEER_KEYS`).
**v2.18.4** — Fix Banding Periode lintas sumber: pencocokan cabang kini memakai *stem* kode resto di semua join (`BJMHAS` dari alur “Proses dari Folder” = `1216.BJMHAS` / `B.1001.MLGPAR` dari file pembanding DBS/Power Query) — dulu join exact 0-cocok → SELURUH item tampil BARU/HILANG palsu (v2.18.1 hanya memberi peringatan). Tercakup: Ringkasan/Cabang/Item/Baru/Hilang, drill-down (`compare_level` + `drill_day_detail`), kolom BULAN LALU di tab Anomali (`change_vs_history`) & NILAI BULAN LALU di tab Hari (`day_evidence_vs_history`); kolom tampil tetap nama asli sumber; nama wajar bertitik (`V.20`, `NO.1`) tak distrip; +23 test regresi.

**v2.18.3** — Fix kolom `TOTAL` blank pada file hasil "Proses dari Folder": sel TOTAL kosong di file gabungan kini diisi otomatis dengan jumlah kolom hari 1–31 (sel TOTAL memang dibiarkan kosong di file sumber — terukur 22/48.202 baris — atau kolom TOTAL tidak ada di sheet); baris tanpa satu pun nilai hari tetap kosong (jujur, tanpa fabrikasi 0). Nilai TOTAL yang sudah terisi dipertahankan. Analisa tidak berubah (pipeline & Banding Periode selalu menghitung ulang TOTAL dari kolom hari sesuai Key Akhir) — murni kejujuran file output; log folder + summary kini mencatat jumlah sel yang diisi; +8 test regresi.

**v2.18.2** — Fix "Proses dari Folder" salah baca sheet: pemilihan sheet rekap kini berbasis skor bukti (nama sheet, kolom `SOURCE DATA`, JENIS kanonik) — file workbook yang sheet seksi DEVIASI-nya muncul lebih duluan tidak lagi salah terbaca (bukti: 5/20 file folder DEVIASI WEEKLY salah data → Banding Periode salah semua); baris kosong interleaved dibuang; log folder kini menampilkan sheet terpilih + peringatan utk sheet meragukan; +19 test regresi.

**v2.18.1** — Audit tab Banding Periode: 4 bug fix — (1) file pembanding kini melewati helper pipeline yang sama (JENIS `'2.WASTE'` tidak lagi terbuang; header tergesar tergeser dimuat); (2) `key_akhir` pembanding dihitung dari baris waste saja (baris BOM di luar periode tak menggelembungkan); (3) peringatan eksplisit saat 0 cabang cocok (alur folder memakai nama file vs kode resto di pembanding); (4) +8 test regresi.

Riwayat lengkap per versi: lihat [Commit History](https://github.com/anandategarch/Waste/commits/main) — setiap rilis didokumentasikan detail di pesan commit.

## License

[MIT](LICENSE)
