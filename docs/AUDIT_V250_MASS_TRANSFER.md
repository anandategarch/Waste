# AUDIT v2.25.0 — PINDAH KETERANGAN MASSAL: RELIABILITY, SAFETY & UX

Deep-audit menyeluruh fitur **Pindah Keterangan Massal** (v2.24.0/v2.24.1)
berdasarkan task: bug, keamanan transaksi, akurasi preview, performa, UI/UX.
Baseline: v2.24.1 (1.517 test hijau). Hasil: **v2.25.0, 1.562 test hijau**.

Lingkup perubahan: `ui/view_anomali.py`, `ui/view_update.py`, `ui/workers.py`,
`waste_anomaly/source_writer.py`, `tests/` (regresi + benchmark). Arsitektur
tidak dirombak; proteksi data v2.24.1 (identitas, akumulasi, anti-stale
J.7/J.8, atomic file replacement, verifikasi baca-ulang, proteksi konflik,
progress + cancel di checkpoint aman) dipertahankan penuh. **Backup tetap
`False`** (kebijakan eksplisit — tidak ada mekanisme backup baru).

---

## 1. TEMUAN AUDIT & ROOT CAUSE

| # | Temuan | Root cause | Perbaikan |
|---|--------|-----------|-----------|
| P1-1 | Dialog vertikal tanpa `QScrollArea`; `setMinimumSize(780, 640)` melebihi tinggi logis layar 1366×768@125% (±614px) → bagian preview & tombol tindakan di luar viewport | layout `QVBoxLayout` langsung + minimum size fix | seluruh formulir dibungkus `QScrollArea` (widgetResizable) + **footer permanen di luar scroll** (Batal + Tampung selalu terlihat); tinggi maks ±90% layar tersedia, minimum 680×460, grip resize aktif |
| P1-2 | Pemetaan KETERANGAN **terisi otomatis**: `_rebuild_map_table()` memilih `asal_opts[0]` (kategori tersering) sebagai asal, dan tujuan combo terisi item pertama → user bisa tidak sadari SOURCE DATA sudah termapping | tidak ada status "belum dipilih" | placeholder `(Pilih KETERANGAN asal/tujuan)` (item-data sentinel `_PH_DATA` — tidak bentrok dengan nilai workbook); tombol Tampung nonaktif selama ada SD tanpa pemetaan lengkap / asal==tujuan; label status menampilkan SD yang belum lengkap (+tooltip daftar); preview hanya dihitung setelah seluruh pemetaan wajib lengkap |
| P1-3 | Filter bisa menyesatkan: tanpa ringkasan aktif, tanpa reset, tanpa peringatan satu-barang | UI filter murni pasif | ringkasan cakupan selalu tampil (`JENIS: … \| BARANG: … \| RESTO: … \| KETERANGAN: …`); tombol **↺ Reset Semua Filter**; **peringatan bila NAMA BARANG difilter ke satu item**; konfirmasi staging menampilkan SD terpilih · baris sumber cocok · filter aktif · diproses · dilewati; combo filter `StrongFocus` (wheel di atas combo tidak mengganti pilihan tanpa disadari) |
| P1-4 | `write_update_ops()` menulis transfer yang valid meskipun transfer lain gagal validasi (parsial implisit) — berguna, tetapi bukan pilihan eksplisit user | engine tanpa mode transaksi | **MODE AMAN / MODE PARSIAL** (lihat §3) |
| P2-1 | `stats["total_value"]` menjumlah lintas SATUAN (255 GR + 3 KG + 20 PCS = "278") | agregasi tunggal | `stats["total_by_unit"]` per satuan (GR/KG/PCS/…), bucket "Tanpa Satuan" + `n_no_unit`; tampil di label preview, konfirmasi, ekspor; `total_value` tetap (legacy) |
| P2-2 | Preview terlalu ringkas untuk audit perpindahan (hanya "N hari · total") | kolom preview minim | kolom `SEBELUM → SESUDAH (per hari)` (asal 255→0 · tujuan 40→295), nomor baris Excel sumber→tujuan, marker **BARIS BARU**, **panel rincian per-hari expandable** (bukan cuma tooltip), baris DILEWATI tampil dengan alasan |
| P2-3 | Preview dibatasi 300 baris — tak ada cara memeriksa seluruh rencana | hanya render cap | tombol **📥 Ekspor Preview Lengkap** → `export_mass_transfer_preview()`: seluruh rencana (Siap+Ambigu+Dilewati), 19 kolom, freeze + autofilter + lebar kolom + format numerik + sheet Ringkasan per satuan; file BARU — staging & workbook sumber tak tersentuh |
| P2-4 | Tidak ada pencarian/filter pada tabel preview | — | baris filter preview: cari barang/resto + SD + KET asal/tujuan + status (Siap/Ambigu/Dilewati/Tujuan Baru) + Reset; TAMPILAN saja — total operasi tetap ditampilkan, daftar entry tak berubah |
| P2-5 | `build_mass_transfer_plan` loop per baris `.at` (100rb baris = 4,66s → UI freeze) | iterasi `df.index` + `.at` per kolom | pra-hitung vektor per kolom (`map(_tr_norm).tolist()` + matrix hari numpy) → **1,13s @100rb (4,1×)**; dataset ≥20rb baris: rencana dihitung di `QThread` background dengan **generation ID** (anti stale-result) + registry anti-GC-prematur; dataset kecil tetap sinkron (deterministik, jalur test lama utuh) |

## 2. PERILAKU YANG DIPERTAHANKAN (tidak berubah)

- Identitas transfer: barang×resto×JENIS×SATUAN×SOURCE DATA — WASTE BAHAN
  tidak pernah dipasangkan dengan PACKAGING; SOURCE DATA tidak pernah
  berubah; nilai tujuan diakumulasikan (lama + dipindah), tidak ditimpa.
- Baris tujuan ambigu (>1 kandidat) tetap DILEWATI + dilaporkan (tidak
  pernah dipilih acak / digabung diam-diam).
- Validasi ulang anti-stale saat menulis (J.7 sumber, J.8 tujuan, J.1-J.3
  masukan, J.10 konflik dua-arah), atomic file replacement
  (tmp → verify → os.replace), verifikasi baca-ulang final.
- Update nilai individual, Pindah Keterangan individual, Semua Baris yang
  Cocok, batch campuran, pipeline/anomali/follow-up/banding — tanpa
  perubahan perilaku (test lama 100% hijau tanpa diubah, kecuali dua test
  v2.24.0 yang kontraknya sengaja berubah, lihat §6).
- `write_day_edits_batch()` = wrapper `write_update_ops(transfers=())` —
  jalur nilai murni byte-identik.
- Kebijakan tanpa backup (`backup=False`) — tidak ada mekanisme backup baru.

## 3. MODE AMAN & MODE PARSIAL (P1-4)

`write_update_ops(..., atomic: bool = False)`:

- **MODE AMAN** (`atomic=True`, default di dialog): kegagalan transfer
  apa pun (target ambigu, identitas tak cocok, baris sumber/tujuan berubah
  setelah staging, konflik operasi, baris hilang, kolom identitas absen)
  dikumpulkan dan **RAISE `SourceWriteError` di checkpoint pra-tulis** —
  SELURUH transaksi file dibatalkan: tidak ada sel yang ditulis,
  termasuk `day_updates` dan transfer valid lain di file yang sama
  (tidak ada setengah-transaksi). Checkpoint: validasi input → validasi
  kolom sheet → resolusi baris sumber → resolusi baris tujuan (pra-tulis).
- **MODE PARSIAL** (`atomic=False` = perilaku lama): transfer valid tetap
  ditulis; entry gagal dilaporkan per-entry dengan alasan; tidak ada
  silent skip; entry gagal tetap di staging untuk dicoba ulang
  (`pending_unprocessed_count` mencakup failed).
- Alur UI: radio di seksi "5 · Mode transaksi saat ditulis ke Excel"
  (Aman default), penjelasan konsekuensi di label, mode tercetak di
  konfirmasi staging, entry staging membawa kunci `atomic`; worker
  meneruskan `atomic` per file-group; konfirmasi "Proses semua" di tab
  Update nilai menjelaskan bahwa koreksi nilai lain di file yang sama ikut
  batal saat Mode Aman gagal; ringkasan file menandai "MODE AMAN — seluruh
  transaksi file ini dibatalkan utuh".
- Skip normal (baris tanpa nilai > 0 pada hari terpilih) bukan kegagalan —
  dilaporkan sebagai DILEWATI dengan alasan (tabel preview + ekspor).

## 4. PERFORMA (benchmark lokal; anggaran longgar utk CI lambat)

| Operasi | v2.24.1 | v2.25.0 |
|---|---:|---:|
| `build_mass_transfer_plan` 25.000 baris | 1,14s | 0,28s |
| 50.000 baris | 2,27s | 0,54s |
| 100.000 baris | 4,66s | **1,13s** (4,1×) |
| Ekspor 25rb entry (19 kolom) | — | ±9s |
| Render preview (cap 300) | — | < 2s @100rb |

Rencana dataset ≥20rb baris dihitung di QThread background: UI tetap
responsif, indikator "Menghitung…", **generation ID** mencegah hasil
recompute lama menimpa pilihan terbaru, widget Qt hanya diperbarui dari
thread UI (signal queued), registry menjaga QThread hidup dari GC
prematur + pruned saat selesai.

## 5. REGRESSION TEST (v2.25.0)

- **tests/test_v250.py — 45 test, kategori A-G**:
  - [A] QScrollArea membungkus seluruh seksi + footer di luar scroll +
    tinggi maks 90% layar + minimum muat laptop 1366×768@125-150%.
  - [B] placeholder asal/tujuan; Tampung nonaktif sampai lengkap;
    asal==tujuan ditolak; mode sama-mapping eksplisit; pilihan dropdown
    tidak direset tanpa alasan; pencarian SD tidak membuang pemetaan.
  - [C] semua filter default `(semua)`; reset; ringkasan aktif; peringatan
    satu barang; jumlah sesuai cakupan.
  - [D] Mode Aman: satu transfer invalid → RAISE + **file byte-identik**
    (hash) + day_update ikut batal; Mode Parsial: valid tersimpan + gagal
    jujur; stale J.7 terdeteksi; ambigu tidak menulis sebagian; worker:
    semua gagal + file utuh + retry; entry done tidak ditulis ulang.
  - [E] total GR/KG/PCS/Tanpa Satuan terpisah; nilai sebelum/sesudah
    benar; hari di luar pilihan tak berubah; preview == entry staging
    (+`atomic`); marker BARIS BARU; baris DILEWATI + alasan.
  - [F] ekspor: seluruh baris; kolom 19 lengkap; nilai per hari benar
    (h7=255→0 · 40→295); freeze/autofilter/ringkasan; workbook sumber
    tak berubah (hash); tombol dialog jalan.
  - [G] generation ID menolak hasil basi; async worker menghitung plan;
    dataset kecil tetap sinkron.
- **tests/bench_mass_transfer.py — 6 benchmark** (25k/50k/100k plan +
  render cap + ekspor 25k + filter) dengan anggaran longgar CI.
- Manifest `tests/fixtures/ui_methods_manifest.txt` diperbarui (kontrak
  manifest dua-arah).

## 6. KONTRAK LAMA YANG SENGAJA BERUBAH (terdokumentasi)

1. **Default asal pemetaan auto-terpilih → placeholder** (syarat P1-2).
   Dua test v2.24.0 (`test_dialog_membangun_entries`,
   `test_dialog_sama_pemetaan_semua_sd`) di-update dengan alasan di
   docstring masing-masing; semangat asert (pemetaan eksplisit menghasilkan
   4 transfer) tetap.
2. **Versi naik ke 2.25.0** — pin versi per-rilis di test historis
   dinaikkan (konvensi repo: "pin dinaikkan bersama rilis").

## 7. HAL YANG MASIH RISIKO / TIDAK DIBUAT

- Tidak ada backup otomatis (eksplisit dikecualikan task; `backup=False`
  dipertahankan).
- Mode Aman membatalkan transaksi **per file sumber**; file lain dalam
  batch yang sama tetap diproses (kontrak worker: gagal satu file tidak
  menghentikan batch).
- Ambiguitas yang sudah diketahui pada tahap preview tetap tidak masuk
  staging (dilewati + dilaporkan) — ditegakkan di preview, bukan hanya
  saat penulisan.
