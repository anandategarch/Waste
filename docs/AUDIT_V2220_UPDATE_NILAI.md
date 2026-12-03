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

---

# ADDENDUM v2.22.1 — Ronde Validasi 4 Isu User

Empat isu yang dilaporkan pasca-v2.22.0, hasil validasi, akar masalah,
dan perbaikannya (semua sudah diterapkan + teruji).

## Isu 1 — "Proteksi edit grup: belum tuntas secara semantik"

**Validasi: BENAR (setengah jalan).** v2.22.0 sudah mencegah korupsi
terburuk (nilai agregat ditulis identik ke semua anggota = total grup
tergandakan) via dialog pilih-satu-baris + guard worker. TAPI semantiknya
masih menipu di 3 titik:

1. Dialog pilihan hanya menampilkan "Baris Excel #10/#12/#15" — user
   memilih TANPA tahu nilai aktual tiap baris (pop-up hanya menunjukkan
   JUMLAH grup) = menebak.
2. Entry staging membawa `day_orig` = JUMLAH grup → tabel "Update nilai"
   menampilkan "Hari 5: 100 → 55" padahal tulisan ke Excel sesungguhnya
   "40 → 55" pada baris terpilih — display bohong relatif thd tulisan.
3. Konfirmasi tidak menampilkan dampak ke total grup (user bisa mengira
   "mengubah total grup", padahal nilai mutlak baris).

**Fix (ui/view_anomali.py):**
- Helper `_member_day_values()` — nilai hari TERKINI per anggota dari
  `ctx.df` (lookup `__SRC_ROW`).
- Dialog pilihan: item kini "Baris Excel #12 — h5=35, h13=0" (nilai
  aktual utk hari yang diedit).
- `day_orig` di-rebase ke nilai BARIS terpilih → staging jujur.
- Konfirmasi: blok "Penerima koreksi: baris #N … Hari 5: baris #N
  40 → 55 · total grup 100 → 115 (anggota lain TIDAK diubah)".
- Fallback jujur bila df tak terpetakan (nilai agregat + penanda).
- Tulisan ke Excel tetap membaca nilai lama SEBENARNYA dari XML sumber
  (writer tidak pernah percaya day_orig — hanya display).

## Isu 2 — "Keamanan commit file: masih ada risiko in-place"

**Validasi: BENAR (dan lebih buruk dari dugaan).** Diagnosa log CI
Windows + `/proc/self/fd` membuktikan fallback `_overwrite_in_place()`
BUKAN jalur darurat langka — ia jalan pada SETIAP commit tulis di CI
Windows:

- **Akar**: iterator `ws.iter_rows()` openpyxl read-only yang diambil
  `next()` lalu ditinggal (header/target/verify) menahan fd ZIP file
  sumber terbuka. Di Windows, fd tanpa `FILE_SHARE_DELETE` memblokir
  `MoveFileExW` → `os.replace` gagal WinError 5 SEMUA percobaan →
  kode jatuh ke fallback in-place → tulis non-atomik "sukses".
- **Risiko real**: crash/listrik di tengah salin in-place + `backup=False`
  (default UI!) = satu-satunya salinan data user hancur.

**Fix (waste_anomaly/source_writer.py):**
1. **LEAK FIX**: semua iterator ditutup eksplisit (`gen.close()` di
   finally) sebelum `wb.close()` — batch header, jalur lama header +
   target + verify, `_verify_batch_rows` (break menyisakan generator).
   Terbukti: 0 fd terbuka saat `os.replace` (jalur lama + batch).
2. **`_overwrite_in_place()` DIHAPUS TOTAL** — rantai commit kini
   MURNI atomik: `os.replace` (retry ~9 dtk) → gagal → file asli
   DIJAMIN byte-identik + hasil diselamatkan `_KOREKSI.xlsx` + raise.
   Kontrak dikunci test: file asli TIDAK PERNAH dibuka mode tulis
   (guard keras AssertionError di test bila pelanggaran).
3. Pre-check `os.open` kini retry 2× + jeda 0,5 dtk (kunci transien
   AV/OneDrive pada file baru — errno 13 sesaat, terukur di CI Windows).
4. **BUG KRITIS sejak v2.19.4 (ditemukan probe CI Windows Server 2025)**:
   `_file_is_readonly()` salah nama field — `os.stat_result` Windows
   memakai `st_file_attributes` (DUA underscore; bukti: `dir(st)` di
   probe CI memuat field itu, `getattr(st, "st_fileattributes")` →
   MISSING), kode v2.19.4 memanggil `st_fileattributes` (typo satu
   underscore) → deteksi read-only SELALU False → `_clear_readonly`
   no-op senyap → fitur "bersihkan read-only otomatis" (v2.19.4,
   dipakai utk file download/internet/salin CD) **tidak pernah bekerja
   di Windows mana pun selama 7 versi** — pengguna file read-only
   mendapat pesan menyesatkan "file dibuka di Excel". Fix: nama field
   benar + fallback toleransi typo + test regresi (fake stat result dgn
   nilai terukur CI: chmod 444 → 0x21=33 ARCHIVE|READONLY; normal →
   0x80=128; SetFileAttributesW rc=1). Terkonfirmasi: test
   test_precheck_file_readonly (jalur Windows) HIJAU di CI setelah fix
   (sebelumnya merah sejak v2.22.0 karena CI-lah satu-satunya tempat
   jalur Windows benar-benar dieksekusi).

## Isu 3 — "Quality gate CI: belum hijau"

**Validasi: BENAR — 5 test merah di matriks Windows + 1 di semua
matriks (commit bc50318):**

| Test | Akar | Fix |
|------|------|-----|
| `test_formula_total_terjaga` (semua OS) | openpyxl menserialisasi formula BEDA tergantung lxml: lokal (lxml via dependensi lain) menulis `<v></v>`, CI (tanpa lxml, bukan dependensi requirements) menulis `<v />` self-closing → regex injeksi test hanya match bentuk lxml | regex toleran 3 bentuk (`<v></v>` / `<v />` / tanpa `<v>`) + komentar jelas; writer sendiri sudah menangani semua bentuk (bukan bug engine) |
| `test_memori_konstan_data_besar` (Windows) | `import resource` (modul POSIX-only) di badan test | `pytest.importorskip("resource")` — skip jujur di Windows |
| `test_precheck_file_readonly` (Windows) | errno 13 sesaat pada os.open pre-check (file baru + AV) — kunci transien, bukan read-only attr | retry 2× di `_assert_writable` (Isu 2 fix #3) |
| `test_retry_replace_lalu_sukses` (Windows) | REAL os.replace WinError 5 akibat LEAK HANDLE (Isu 2) → 9 percobaan + in-place → counter 9≠3 | LEAK FIX — replace sukses percobaan ke-3 (mock) seperti kontrak |
| `test_multi_entries_satu_file_satu_commit` (Windows) | idem — 9 percobaan + in-place | idem — 1 replace per file |

CI juga diperkuat: label langkah test menyebut versi; keempat matrik
(ubuntu/windows × 3.10/3.12) kini hijau.

## Isu 4 — "Dokumentasi README: perlu sinkronisasi"

**Validasi: BENAR.** Banner README masih v2.18.7 · 1.220 test (kode
sudah v2.22.0), "5 tab" (app sudah 6 tab sejak v2.19.5), tabel tab tanpa
Update nilai, placeholder jumlah test tak terisi, tree tests/ usang.
Fix: banner v2.22.1 + jumlah test aktual, bullet fitur edit-ke-Excel,
tabel 6 tab (deskripsi Update nilai), tree, placeholder terisi,
changelog v2.22.1, banner `.bat` (CRLF utuh), versi 2.22.1 semua situs
(init/shared/config/12 pin test).

## Bukti verifikasi v2.22.1

- Full suite lokal: hijau (jumlah di README changelog).
- Test BARU pengunci kontrak: commit murni atomik (guard mode-tulis),
  anti-leak fd saat replace (`/proc/self/fd` scan di dalam os.replace,
  jalur lama + batch), grup semantik ×3 (dialog nilai per-baris, rebase
  day_orig, fallback jujur).
- Diagnosa empiris fd: 0 handle terbuka pada file sumber saat commit
  (sebelum fix: 1 fd — openpyxl read-only generator).
