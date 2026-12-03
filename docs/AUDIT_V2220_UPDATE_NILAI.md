# AUDIT v2.22.0 — Fitur "Update Nilai" (tab Update nilai → tulis ke file Excel sumber)

Dokumen ini adalah hasil audit mendalam SEBELUM perubahan (Bagian 1 tugas).
Rantai eksekusi yang diaudit:

```
DetailPanel._on_stage_edits()          (ui/view_anomali.py)
  → AppContext.add_update()            (ui/state.py — staging list in-memory)
  → UpdateView._on_process()           (ui/view_update.py — tombol "Proses semua")
  → BatchUpdateWorker.run()            (ui/workers.py)
  → write_day_edits() × R × N          (waste_anomaly/source_writer.py)
  → full ZIP rewrite + os.replace + verify  (per baris!)
```

## 1. Hitungan per satu `write_day_edits()` (SATU baris Excel, satu dict day_edits)

| # | Operasi | Biaya | Lokasi |
|---|---------|-------|--------|
| 1 | `_assert_writable()` — os.open O_RDWR | murah | source_writer.py:95 |
| 2 | `_resolve_sheet()` → `find_rekap_sheet()` → `_scan_best_rekap_sheet()` → `_peek_rekap()` = `pd.read_excel` per sheet kandidat | 1× buka workbook (pandas/calamine) per panggilan | rekap_import.py:329-449 |
| 3 | `load_workbook(src, read_only=True, data_only=True)` — baca header + nilai lama baris target | 1× openpyxl load workbook PENUH | source_writer.py:592 |
| 4 | `zipfile.ZipFile(src)` + `zf.read(sheet_xml_path)` — sheet XML dibaca utuh ke string (±67 MB utk 54rb baris) | 1× dekompresi sheet XML | source_writer.py:689-691 |
| 5 | `_replace_cell_v_xml()` per sel hari + TOTAL — setiap panggilan regex `re.search` MENGHENTIKAN SELURUH STRING XML lalu membangun string BARU (concatenation) → **O(D × len(XML)) + D × salinan string penuh** | (D+1) × full scan + (D+1) × salinan 67 MB | source_writer.py:383-450, dipanggil 712-756 |
| 6 | `_write_zip_replaced_sheet()` — **FULL ZIP REWRITE**: baca SEMUA entry xlsx & tulis ZIP baru ZIP_DEFLATED (semua sheet lain dikompresi ulang) | 1× full rewrite workbook | source_writer.py:453-477 |
| 7 | `os.replace()` + retry backoff (0,3→2,0 s, total ±9 s bila PermissionError berulang) + fallback in-place + rescue | 1× commit | source_writer.py:788-825 |
| 8 | `load_workbook(src, read_only=True)` lagi — VERIFIKASI | 1× openpyxl load workbook PENUH (kedua) | source_writer.py:831 |

**Ringkasan per 1 baris sumber: 2× openpyxl full-open + 1× peek-pandas + 1× full ZIP rewrite + 1× os.replace.**

## 2. Perilaku loop `BatchUpdateWorker.run()` lama (ui/workers.py:426-464)

```python
for i, entry in enumerate(self._entries):        # N entry
    for r in src_rows:                            # R baris anggota grup
        write_day_edits(source, int(r), day_edits, backup=False)
```

→ **N × R panggilan `write_day_edits()`**, SETIAP panggilan melakukan poin 1-8 di atas.

Untuk skenario umum user (20 koreksi ditampung → 1 file REKAP MENTAH 9-54 MB):

| Metrik | Nilai lama (20 koreksi × 1 baris) |
|--------|-----------------------------------|
| Workbook dibuka (openpyxl) | **40×** (2 per baris) |
| Peek sheet resolve (pandas read_excel) | 20× (1 per panggilan) |
| Sheet XML dibaca & didecode | 20× |
| Full-scan regex XML | 20 × (D+1) kali |
| Full ZIP rewrite (recompress semua entry) | **20×** |
| os.replace (commit) | 20× |
| Verifikasi workbook | 20× |
| Potensi retry-lock sleep | 20 × up to 9 s |

TOTAL di file besar = puluhan detik hingga menit; UI hanya tahu progress
**setelah entry selesai** (`progress.emit(i, ok, msg)` di akhir entry) —
tidak ada fase, tidak ada intra-file progress, tidak ada tombol batal yang
efektif di tengah file besar (cancel hanya antar-entry).

## 3. Masalah integritas data yang ditemukan

### 3a. Grup multi-baris: nilai agregat ditulis IDENTIK ke semua anggota (KRITIS)
- Pop-up detail (tab Anomali, `group_anomali_display`) MENJUMLAHKAN kolom hari
  semua anggota grup (`agg[c] = "sum"`, grouping.py:216).
- Pop-up membiarkan user mengedit nilai JUMLAH itu, lalu
  `BatchUpdateWorker` menulis nilai baru yang SAMA ke SETIAP baris anggota
  (`for r in src_rows: write_day_edits(source, r, day_edits)`).
- Akibat: grup 3 anggota ber-total hari-5 = 300 dikoreksi jadi 100 →
  SETIAP anggota ditulis 100 → total grup menjadi 300 (3×100) —
  koreksi user TIDAK terjadi & anggota lain dirusak tanpa persetujuan.
- `SaveEditsWorker` (jalur legacy v2.16.1) punya perilaku sama.

### 3b. Konflik sel tidak dideteksi
- Dua staging entry menarget baris+hari sama dengan nilai berbeda →
  ditulis berurutan, nilai TERAKHIR menang diam-diam (silent last-wins).

### 3c. Commit per baris, bukan per file
- "Gagal di tengah jalan" meninggalkan file sumber dalam keadaan
  SEBAGIAN terkoreksi (beberapa baris sudah ditulis, sisanya belum) —
  konsistensi batch tidak terjamin.

### 3d. closeEvent gap
- `UpdateView` tidak men-set `_running` → `MainWindow.closeEvent`
  (app.py:729-733) TIDAK mengumpulkan `BatchUpdateWorker` yang hidup →
  tutup app saat batch berjalan = risiko QThread destroyed-while-running.

## 4. Mengapa progres hanya muncul setelah entry selesai
- `progress = Signal(int, bool, str)` hanya dipancar SETELAH
  `write_day_edits()` kembali (sukses/gagal) — worker tidak punya
  visibilitas intra-operasi (fase baca/tulis/replace/verify), dan
  `write_day_edits` tidak punya progress_callback sama sekali.

## 5. Hal yang SUDAH benar (dipertahankan)
- Penulisan XML surgical (bukan openpyxl write mode) — hemat memori
  di workbook 54rb×42kolom; formula `<f>` TOTAL dipertahankan.
- Rantai tmp → `os.replace` ATOMIK + fallback in-place + rescue
  `_KOREKSI.xlsx` + pre-check kunci tulis + retry backoff — solid.
- Verifikasi post-write baca-ulang (anti silent-error).
- `backup=False` default jalur UI (permintaan user v2.19.4).
- Idempotensi entry `done` (skip saat Proses ulang).

## 6. Target arsitektur baru (v2.22.0)

1. `write_day_edits_batch(source_path, updates, progress_callback,
   cancel_check, ...)` — SATU transaksi batch per file sumber:
   validasi semua → konflik detection → resolve sheet 1× → baca XML 1× →
   patch SEMUA sel single-pass per baris → TOTAL hanya baris terdampak →
   1× build tmp → verifikasi tmp → 1× os.replace → verifikasi final.
2. `BatchUpdateWorker` baru: kelompokkan entry per canonical path,
   pre-validasi konflik, panggil batch writer per file, sinyal progres
   terstruktur (phase/counter/percent), checkpoint batal di titik aman.
3. UI tab Update nilai: progress bar, daftar tahap (8 fase), counter
   file/entry/baris/sel, live log, tombol batal, ringkasan hasil.
4. Aturan grup: edit agregat multi-baris kini meminta PILIHAN baris sumber
   (dialog) — tidak pernah menulis nilai identik ke semua anggota.
5. Target terukur: 1 full ZIP rewrite + 1 commit + 2 open verifikasi
   per file sumber per batch (vs N×R sebelumnya).
