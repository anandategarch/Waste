# AUDIT v2.25.1 — CRITICAL MASS TRANSFER MAPPING & ATOMIC SAFETY FIXES

Corrective patch atas **tiga temuan kritis** pada fitur Pindah Keterangan
Massal pasca-v2.25.0. Bukan redesign dan bukan pengembangan fitur baru;
seluruh peningkatan v2.25.0 (QScrollArea + footer permanen, placeholder
pemetaan, filter transparan, Mode Aman/Parsial, preview sebelum/sesudah,
ekspor preview, agregasi per satuan, worker background, progress real-time)
dipertahankan penuh. Baseline: v2.25.0 (1.562 test hijau).
Hasil: **v2.25.1, 1.590 test hijau + 45 skip data-real**.

Lingkup perubahan: `ui/view_anomali.py` (MassTransferDialog — pemetaan &
status tombol Tampung), `waste_anomaly/source_writer.py` (urutan atomic
guard), `tests/test_v251.py` (regresi baru, 28 test),
`tests/bench_mass_transfer.py` (benchmark render-preview memakai jalur
widget nyata), versi sinkron semua situs. Arsitektur tidak dirombak.
**Backup tetap `False`** — tidak ada mekanisme backup baru, tidak ada
checkbox backup (kebijakan eksplisit repo dipertahankan).

---

## 1. TIGA ROOT CAUSE (dengan bukti reproduksi SEBELUM fix)

Setiap bug direproduksi dulu pada kode v2.25.0 (script repro internal
dijalankan pra-fix; hasil di bawah dicetak apa adanya), lalu perbaikan
diverifikasi ulang oleh test regresi `tests/test_v251.py`.

### P1-A — Stale mapping: UI dan data internal bisa berbeda

**Skenario:** user memilih `Handling → Over Stock` untuk satu SOURCE DATA
(tersimpan di `_map_state`). User lalu mengganti **asal** menjadi
`Over Stock`. Karena asal == tujuan lama, dropdown tujuan dikembalikan ke
placeholder. Pemetaan lama `Handling → Over Stock` **tetap tersimpan** di
`_map_state`.

**Reproduksi pada v2.25.0 (dialog live, interaksi widget):**

```
tujuan kini: '(Pilih KETERANGAN tujuan)'   ← widget: pemetaan tak lengkap
_map_state  : ('Handling', 'Over Stock')   ← state lama masih ada  (BUG)
valid_for   : True                          ← _map_valid_for percaya state
mappings()  : [{'source_data': 'WASTE BAHAN', 'ket_asal': 'Handling',
                'ket_tujuan': 'Over Stock'}]  ← dikirim ke preview/staging
```

**Akibat:** user melihat pemetaan belum lengkap, tetapi sistem masih punya
pemetaan lama — preview/staging memakai pemetaan yang tidak lagi tampil di
dropdown. Tiga mekanisme lama yang memungkinkan:

1. `_store_map()` hanya MENYIMPAN pemetaan valid; ia tidak pernah
   MENGHAPUS pemetaan lama saat pilihan menjadi tidak valid.
2. `_on_map_combo_changed()` memakai `continue` saat asal masih placeholder
   (tanpa menghapus pemetaan lama SD itu).
3. `_map_valid_for()` / `_current_mappings()` hanya membaca `_map_state`
   — keberadaan data lama dipercaya sebagai validitas.

**Perbaikan (P1-A, `ui/view_anomali.py`):**

- **Pilihan aktual widget = SATU-SATUNYA sumber kebenaran.** Helper baru
  `_map_row_for(sd)` (baris tabel untuk SD) dan `_widget_map_for(sd)`
  (pasangan `(asal, tujuan)` dari `currentText()`/`currentData()` combo
  baris itu; `None` bila baris/widget tidak ada atau pilihan tidak
  lengkap/tidak valid).
- `_store_map(sd, asal, tujuan)` kini **simpan-atau-hapus**: menyimpan bila
  pilihan valid; selain itu **`_map_state.pop(sd, None)`** — pemetaan lama
  untuk SOURCE DATA itu DIHAPUS saat: placeholder asal dipilih, placeholder
  tujuan dipilih, asal diganti sehingga tujuan lama tidak valid, asal ==
  tujuan (setelah normalisasi), atau pemetaan tidak bisa direpresentasikan
  baris tabel (opsi tak tersedia lagi saat rebuild).
- `_map_valid_for(sd)`: bila SD punya baris di tabel pemetaan → validitas
  dibaca dari widget; fallback `_map_state` hanya untuk SD tanpa baris
  (tidak terpilih — tidak relevan untuk staging).
- `_current_mappings()` hanya mengirim pemetaan yang dibaca dari widget —
  pemetaan basi tidak pernah sampai ke `build_mass_transfer_plan`/staging.
- `_mappings_complete()` (via `_map_valid_for`) memeriksa seluruh SOURCE
  DATA terpilih terhadap widget.
- **Ketika asal berubah** (dikenali via `self.sender()` — hanya combo asal
  baris itu): `_refill_tujuan_cb()` mengisi ulang opsi tujuan untuk asal
  baru — **tujuan lama DIPERTAHANKAN bila masih valid & tersedia** untuk
  asal baru; bila tujuan lama == asal baru atau tidak tersedia → kembali ke
  placeholder (tidak pernah auto-pilih kategori pertama); `blockSignals`
  mencegah rekursi/re-entry signal. Perubahan combo TUJUAN tidak memicu
  refill — pilihan placeholder tujuan oleh user adalah keputusan yang
  dihormati (pemetaan dihapus, tidak dikembalikan otomatis).
- Mode "Gunakan pemetaan yang sama untuk SEMUA SOURCE DATA":
  `_apply_same_map()` tetap hanya menyimpan pemetaan valid eksplisit;
  kombinasi invalid (placeholder / asal == tujuan) tidak menyimpan dan
  tidak menghidupkan kembali pemetaan lama yang sudah dihapus;
  `_on_same_toggled` memanggil `_sync_same_combos()` agar tampilan combo
  sama-mapping konsisten dengan state per-SD.
- Pemetaan tidak lengkap → tombol Tampung nonaktif, preview dibersihkan
  (`_clear_plan_ui`), label status menyebut SOURCE DATA yang belum lengkap,
  dan staging tidak menerima pemetaan lama (`_current_mappings` berbasis
  widget).

**Perilaku sebelum → sesudah (skenario utama):**

| Aspek | v2.25.0 | v2.25.1 |
|---|---|---|
| `_map_state[SD]` setelah asal→tujuan-lama | `('Handling','Over Stock')` tertinggal | **terhapus** (`pop`) |
| `_map_valid_for(SD)` | `True` (percaya state basi) | `False` (baca widget) |
| `_current_mappings()` | mengirim pemetaan basi | hanya pemetaan yg cocok dgn dropdown |
| `_mappings_complete()` (bila SD lain lengkap) | bisa `True` palsu | `False` jujur |
| Tombol Tampung / preview | bisa aktif dgn pemetaan tak tampil | nonaktif + preview kosong |

### P1-B — Mode Aman masih mengizinkan staging saat ada transfer ambigu

**Skenario:** preview memuat transfer siap (valid), transfer ambigu
(>1 baris tujuan — sudah dikeluarkan dari `plan["entries"]` sejak tahap
rencana), dan transfer dilewati. Tombol Tampung tetap aktif dalam Mode
Aman; `_on_ok()` menampung entry valid.

**Reproduksi pada v2.25.0 (dialog live, 1 baris tujuan duplikat → 3 valid
+ 1 ambigu):**

```
n_ambiguous: 1 | entries: 3
mode aman   : True
btn_ok      : True   ← BUG: Mode Aman + ambigu masih boleh staging
```

**Akibat:** user menjalankan Mode Aman (janji: "tidak ada yang ditampung
sebagian") namun sebagian baris yang dipilihnya sebenarnya tidak ikut
ditampung — tanpa pemblokiran dan tanpa peringatan eksplisit di titik
staging. Entry ambigu memang tidak masuk `plan["entries"]` (tidak pernah
dipilih acak), tetapi Mode Aman tidak boleh diam-diam menampung sebagian.

**Perbaikan (P1-B, `ui/view_anomali.py`):**

- `_ambigu_block_active()`: `True` bila Mode Aman aktif DAN plan TERKINI
  memuat `n_ambiguous > 0` (selalu membaca `self._plan` terbaru — jumlah
  ambigu dari preview lama tidak dipakai).
- `_refresh_ok_button()`: status tombol Tampung = ada plan + ada entry +
  pemetaan lengkap + **(Mode Aman) nol ambigu**. Dipanggil dari
  `_render_plan()` (setelah setiap recompute) dan dari `_on_mode_changed()`
  (ganti mode → evaluasi ulang SEKARANG, tidak menunggu debounce).
- Mode Aman + ambigu → label preview menambahkan baris blokir: jumlah
  ambigu + alasan + instruksi ("selesaikan baris ambigu lewat pemilihan
  baris tujuan manual (pop-up Pindah Keterangan) atau perbaiki cakupan
  pemilihan, lalu buat preview ulang; Mode Parsial tetap dapat menampung
  transfer valid saja"). Preview dan ekspor lengkap tetap tersedia
  (bertanya-tanya dulu bukan alasan menyembunyikan data).
- `_on_ok()` menolak defensif (tombol sudah nonaktif — lapis kedua):
  MessageBox warning "MODE AMAN TIDAK DAPAT MELANJUTKAN … Ditemukan N
  transfer ambigu dari M rencana. Tidak ada operasi yang ditampung…" —
  tidak ada entry yang dihasilkan.
- Mode Parsial + ambigu → tetap boleh staging entry valid, dengan
  pemberitahuan EKSPLISIT di konfirmasi: "N transfer ambigu TIDAK ikut
  diproses (…tetap tampil di preview & diekspor lengkap). HANYA M transfer
  VALID yg ditampung — BUKAN seluruh baris terpilih." Baris ambigu tetap
  terlihat di preview dan terekspor lengkap; tidak pernah dipilih acak.
- Ganti SOURCE DATA / filter / hari → recompute → `_render_plan` →
  `_refresh_ok_button` memakai plan baru (ambigu hilang → Mode Aman boleh
  staging lagi; ambigu bertambah → blokir lagi). Mode sama-mapping
  mengikuti aturan yang sama (mapping diterapkan → recompute → aturan
  ambigu tetap dievaluasi).

**Perilaku sebelum → sesudah (2 valid + 1 ambigu, Mode Aman):**

| Aspek | v2.25.0 | v2.25.1 |
|---|---|---|
| Tombol Tampung | aktif | **nonaktif** |
| `_on_ok()` defensif | menampung 2 valid | menolak; `entries == []` |
| Informasi ambigu | hanya baris peringatan di preview | jumlah + alasan + instruksi + blokir |
| Mode Parsial | menampung valid (tanpa penegasan) | menampung valid + pemberitahuan eksplisit |

### P1-C — Atomic guard terlalu cepat: partial write saat kolom identitas hilang

**Root cause (`waste_anomaly/source_writer.py`, jalur "kolom transfer
wajib")**: urutan lama pada deteksi kolom identitas transfer yang hilang
(SOURCE DATA / KETERANGAN / SATUAN — kolom yang tidak diwajibkan schema
deteksi sheet):

```python
if missing_cols:
    _atomic_guard("validasi kolom identitas sheet")   # ① guard DULU
    for s in specs:
        _terr(s["entry_ref"], "...")                  # ② baru catat gagal
    specs = []
```

Guard memeriksa `atomic_failures` — yang **masih kosong** karena `_terr()`
belum dipanggil → guard lolos → `specs=[]` → bila `merged` (day_updates)
tidak kosong, writer melanjutkan ke jalur penulisan **update nilai biasa**.

**Reproduksi pada v2.25.0 (workbook kolom SOURCE DATA dihapus; 1 transfer
+ 1 day update baris lain; `atomic=True`):**

```
TIDAK RAISE (BUG!) — ok: True rows_written: 2 transfers_failed: 1
sha sama? False                                   ← file BERUBAH
day_updates ditulis → partial write di Mode Aman: True
```

**Akibat:** Mode Aman berjanji "satu transfer gagal → SELURUH transaksi
file dibatalkan", tetapi day_update di workbook yang sama tetap ditulis
(`ok=True`, `rows_written=2`, SHA berubah) — partial write.

**Perbaikan (P1-C):** urutan dibalik sesuai spesifikasi —

```python
if missing_cols:
    for s in specs:
        _terr(s["entry_ref"], "…kolom identitas transfer…", src_row=…)
        s["invalid"] = True                # tandai invalid per-entry
    specs = [s for s in specs if not s.get("invalid")]
    _atomic_guard("validasi kolom identitas sheet")   # guard SETELAH catat
```

- Mode Aman (`atomic=True`): guard melihat kegagalan → **RAISE
  `SourceWriteError`** sebelum file tersentuh — SELURUH transaksi file
  dibatalkan (day_update & transfer valid lain di file yang sama ikut
  batal), pesan memuat "MODE AMAN … DIBATALKAN SELURUHNYA" + nama kolom
  yang hilang. File asli terbukti **byte-identical** (SHA256 sebelum ==
  sesudah).
- Mode Parsial (`atomic=False`): guard no-op; transfer gagal dilaporkan
  jujur per-entry (`transfer_results` menyebut kolom yang hilang), day
  update valid tetap diproses sesuai kontrak lama; file tidak korup.

**Audit ulang seluruh early-return `write_update_ops`** (persyaratan §5.F):
urutan "catat kegagalan → guard" kini konsisten di SEMUA jalur kegagalan
transfer pra-tulis:

| Jalur kegagalan | `_terr` → guard? | Catatan |
|---|---|---|
| Validasi input (J.1–J.3, konflik staging) | ✓ guard "validasi input" | sudah benar di v2.25.0 |
| Hari transfer tak ada di header sheet | ✓ guard "validasi kolom sheet" | sudah benar |
| **Kolom identitas/KETERANGAN hilang** | ✓ guard "validasi kolom identitas sheet" | **DIPERBAIKI v2.25.1** (dulu guard duluan) |
| Baris sumber tak ada / KETERANGAN sumber berubah | ✓ guard "resolusi baris sumber" | sudah benar |
| Target ambigu / preferensi basi / J.7 / J.8 / konflik tujuan | ✓ guard "resolusi baris tujuan (pra-tulis)" | sudah benar (guard terakhir sebelum APPLYING_EDITS) |
| Baris `merged` (day update) tak ada di sheet | RAISE langsung | kontrak v2.22.0 (masalah struktural nilai = raise) |
| NAMA BARANG / NAMA RESTO / JENIS hilang | RAISE lebih awal | schema deteksi sheet strict (NAMA RESTO+JENIS+NAMA BARANG+≥3 hari) menuntut ketiganya → resolusi sheet gagal pra-tulis → invariant sama (raise + file utuh) |

Kondisi Mode Aman yang kini terverifikasi (regresi + jalur yang ada):
SOURCE DATA tidak tersedia ✓, KETERANGAN tidak tersedia ✓, kolom identitas
transfer hilang ✓, baris sumber tidak ditemukan ✓, baris tujuan ambigu ✓,
nilai sumber stale (J.7) ✓, nilai tujuan stale (J.8) ✓, konflik operasi ✓,
hari tidak tersedia di header ✓, identitas aktual tidak cocok ✓.

---

## 2. AUDIT ULANG ALUR TRANSAKSI (MassTransferDialog → staging → BatchUpdateWorker → write_update_ops)

- **A. Pemetaan yang dilihat pengguna == pemetaan entry staging**:
  `_current_mappings()` membaca widget; `_on_ok()` menampung
  `plan["entries"]` yang dibangun dari pemetaan itu; `_map_state` hanya
  cermin widget (disinkronkan `simpan-atau-hapus` di setiap perubahan
  combo). Test `test_pencarian_sd_tak_menghilangkan_mapping_valid` +
  `test_stale_mapping_dihapus_saat_asal_jadi_tujuan`.
- **B. Preview dan staging memakai rencana yang sama**: `plan` tunggal dari
  `build_mass_transfer_plan` — preview di-render darinya, `entries`
  diambil darinya (`test_preview_sama_dengan_entry_staging` v2.25.0 tetap
  hijau; `test_parsial_ambigu_hanya_valid_masuk_staging` memverifikasi
  hanya entry valid).
- **C. Mode Aman diteruskan sampai writer**: entry staging membawa
  `atomic` → worker `atomic_cache` per file → `write_update_ops(atomic=…)`
  (test worker v2.25.0 tetap hijau; baru `test_worker_aman_kolom_identitas_
  hilang` end-to-end: file gagal, semua entry failed, SHA byte-identical).
- **D. Mode Parsial dipertahankan**: `atomic=False` → transfer gagal
  dilaporkan per-entry, day update valid diproses, entry gagal tetap bisa
  diretry (`test_parsial_kolom_identitas_hilang` + test worker v2.25.0).
- **E. Ambiguitas tidak pernah dipilih acak**: ambigu tetap tidak pernah
  masuk `plan["entries"]`; kini Mode Aman juga tidak menampung "sebagian
  tanpa sadar".
- **F. Kesalahan validasi tidak menghasilkan sukses palsu**: jalur
  early-return `write_update_ops` melaporkan `ok=False` tanpa menulis;
  jalur atomic RAISE (worker menandai seluruh entry file gagal).
- **G. File yang gagal Mode Aman tidak dimodifikasi sama sekali**:
  SHA256 sebelum == sesudah di semua test atomic (6 kolom + stale J.7 +
  target basi + ambigu).
- **H. Entry gagal tetap bisa diperbaiki & diproses ulang**: worker
  menandai `failed` (tetap di staging) — `test_worker_aman_file_utuh_
  semua_gagal` v2.25.0; kolom identitas hilang → perbaiki workbook →
  ulangi.
- **I. Entry yang sudah berhasil tidak ditulis ulang saat retry**:
  `test_worker_entry_done_tidak_ditulis_ulang` v2.25.0 tetap hijau.
- **J. Tidak ada regresi fitur individual**: full suite 1.590 hijau
  (termasuk seluruh test update nilai individual, Pindah Keterangan
  individual, Semua Baris yang Cocok, batch update, Pipeline, Anomali,
  Follow Up, Banding Periode).

---

## 3. REGRESSION TEST BARU (`tests/test_v251.py` — 28 test)

**[A] Stale mapping (9 test)** — semua via interaksi widget aktual
(`setCurrentText`/`setCurrentIndex` → signal Qt sungguhan):

1. `test_stale_mapping_dihapus_saat_asal_jadi_tujuan` — skenario utama 9
   langkah: mapping tersimpan → asal diganti → tujuan placeholder →
   `_map_state` terhapus → `_mappings_complete()` False → preview kosong →
   tombol nonaktif → `_current_mappings()` tak mengirim basi.
2. `test_placeholder_tujuan_menghapus_mapping` — placeholder tujuan
   setelah valid → dihapus (pilihan dihormati, tidak dikembalikan).
3. `test_placeholder_asal_menghapus_mapping` — placeholder asal setelah
   valid → dihapus.
4. `test_ganti_asal_tujuan_lama_tetap_valid_dipertahankan` — fixture
   3-kategori: asal `Eksternal`, tujuan lama `Over Stock` tetap valid →
   dipertahankan (P1-A.D).
5. `test_ganti_asal_menjadi_tujuan_lama_placeholder` — asal diganti ke
   kategori yang sama dengan tujuan lama → placeholder + hapus.
6. `test_mode_sama_mapping_invalid_tak_menghidupkan_lama` — mode
   sama-mapping: usaha invalid tidak menyimpan; valid menyimpan ke semua SD.
7. `test_pencarian_sd_tak_menghilangkan_mapping_valid` — pencarian
   (tampilan) tidak membuang pemetaan valid.
8. `test_mapping_valid_kembali_setelah_placeholder` — pemetaan bisa
   dipilih ulang valid setelah dihapus.
9. `test_asal_tujuan_sama_dihapus_bukan_tersimpan` — normalisasi
   sama (`"  OVER   stock "`) → dihapus.

**[B] Mode Aman + ambigu (9 test)** — fixture 2 valid + 1 ambigu:

1. `test_aman_ambigu_tombol_nonaktif_on_ok_kosong` — tombol nonaktif,
   `_on_ok()` defensif → `entries == []`, label menjelaskan jumlah+alasan,
   baris ambigu tetap tampil di preview.
2. `test_parsial_ambigu_hanya_valid_masuk_staging` — Mode Parsial: tombol
   aktif, hanya 2 valid masuk staging (`atomic=False`), 1 ambigu tetap
   dilaporkan.
3. `test_semua_valid_aman_boleh_staging` — 0 ambigu → Mode Aman boleh.
4. `test_semua_ambigu_aman_blokir` — 0 valid + ambigu → tombol tetap
   nonaktif.
5. `test_filter_hilangkan_ambigu_aman_bokeh_lagi` — filter menyempit →
   ambigu hilang → Mode Aman boleh lagi (plan terkini).
6. `test_filter_tambah_ambigu_aman_blokir_lagi` — ambigu bertambah →
   blokir lagi.
7. `test_ganti_mode_dinamis_aman_parsial_aman` — ganti mode → evaluasi
   ulang tombol sekarang (blokir → boleh → blokir).
8. `test_mode_sama_mapping_ikut_aturan_aman_ambigu` — mode sama-mapping
   mengikuti aturan yang sama.
9. `test_parsial_konfirmasi_jujur_tentang_ambigu` — konfirmasi Parsial
   menyatakan eksplisit "HANYA 2 transfer VALID yg ditampung — BUKAN
   seluruh baris terpilih".

**[C] Atomic guard kolom identitas (10 test)** — workbook sintetis
REKAP-MENTAH-like (hari 1–31, TOTAL, KETERANGAN; satu kolom dihapus):

1–6. `test_aman_{source_data,keterangan,satuan,nama_barang,nama_resto,
jenis}_hilang` — Mode Aman: `SourceWriteError` RAISE; **SHA256 sebelum ==
sesudah** (byte-identical); day update TIDAK tersimpan (nilai tetap 3).
Untuk SOURCE DATA/KETERANGAN/SATUAN pesan memuat "MODE AMAN … DIBATALKAN"
+ nama kolom. Untuk NAMA BARANG/NAMA RESTO/JENIS: schema deteksi sheet
strict menuntut ketiganya → resolusi sheet gagal pra-tulis (raise lebih
awal — invariant Mode Aman sama: raise + byte-identical + tanpa partial
write; dijelaskan di docstring test).
7. `test_parsial_kolom_identitas_hilang` (SOURCE DATA) — transfer gagal
   dilaporkan (error menyebut kolom), day update TERTULIS (h5: 3→7), file
   tidak korup.
8. `test_parsial_keterangan_hilang` — kontrak sama utk KETERANGAN.
9. `test_pure_day_update_tak_terdampak` — jalur nilai murni (tanpa
   transfer) + kolom identitas hilang → tetap normal (kontrak v2.22.0).
10. `test_worker_aman_kolom_identitas_hilang` — end-to-end worker: file
    gagal, semua entry failed (retry-able), SHA byte-identical, pesan
    memuat MODE AMAN + SOURCE DATA.

Catatan benchmark: `tests/bench_mass_transfer.py`
(`test_bench_render_preview_cap_300`) semula menulis `_map_state` langsung
untuk menyiapkan pemetaan. Setelah P1-A, state tanpa widget diabaikan by
design — benchmark diarahkan ke jalur widget nyata (combo baris tabel,
kategori valid per SD). **Anggaran benchmark tidak diubah.**

---

## 4. HASIL VALIDASI

| Pemeriksaan | Hasil |
|---|---|
| `tests/test_v250.py` | 45/45 lulus |
| `tests/test_v240.py` + `tests/test_v241.py` | 41/41 lulus |
| `tests/test_v251.py` (baru) | 28/28 lulus |
| Full suite `python -m pytest tests/ -v` | **1.590 passed, 45 skipped** (skip = data-real lokal tidak tersedia) |
| Benchmark `python -m pytest tests/bench_mass_transfer.py -v` | 6/6 lulus — plan 25k/50k/100k & render 100k & ekspor 25k dalam anggaran (anggaran tak diubah) |
| `ruff check . --select E9,F63,F7,F82` | 0 temuan |
| Smoke import `from ui.app import MainWindow, main; …` | `OK 2.25.1` |
| Versi sinkron | `config.json` 2.25.1 · `__init__.py` 2.25.1 · `ui/shared.py` 2.25.1 · README v2.25.1 · MULAI.bat v2.25.1 · pin 18 test historis dinaikkan |
| Kebijakan backup | `backup=False` tetap; tidak ada mekanisme/checkbox backup baru |

## 5. RISIKO YANG MASIH TERSISA

1. **Kolom NAMA BARANG / NAMA RESTO / JENIS hilang** gagal lebih awal di
   resolusi sheet (schema strict) — invariant Mode Aman tetap terjaga
   (raise + file utuh), tetapi pesannya belum menyebut "MODE AMAN"
   (kegagalan deteksi sheet, bukan validasi transfer). Dibuat issue
   potensi lanjutan: pesan resolusi sheet bisa menyebut mode aktif.
2. `_map_valid_for` untuk SD **tanpa baris tabel** (tidak terpilih) tetap
   fallback ke `_map_state` — jalur itu tidak pernah dipakai staging
   (staging hanya SD terpilih yang selalu punya baris), murni defensive.
3. Benchmark render-preview kini melewati jalur widget (lebih realistis);
   angka waktu masih jauh di bawah anggaran, namun kombinasi 100k baris +
   refill combo tidak di-benchmark khusus (dianggap tidak material).
4. Tidak ada test GUI otomatis (pencarian visual end-to-end) di CI —
   validasi interaksi memakai pytest offscreen (konvensi repo).
