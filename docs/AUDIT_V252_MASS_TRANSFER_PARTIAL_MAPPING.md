# Audit v2.25.2 — Pindah Keterangan Massal: partial mapping

## Masalah

Tombol **Tampung semua ke tab Update nilai** dinonaktifkan selama masih ada satu
SOURCE DATA terpilih yang belum memiliki KETERANGAN asal dan tujuan. Guard UI
juga mengosongkan preview pada kondisi tersebut.

Efek sampingnya, satu SOURCE DATA yang belum dipetakan menghalangi SOURCE DATA
lain yang sudah dipetakan dengan benar. Padahal planner
`build_mass_transfer_plan` menerima daftar mapping valid dan memang hanya
membuat rencana untuk SOURCE DATA yang ada di daftar tersebut.

## Perbaikan

- Preview dan status tombol sekarang mensyaratkan **minimal satu** mapping valid
  pada SOURCE DATA yang dipilih.
- SOURCE DATA tanpa mapping valid tidak dikirim ke planner, preview, atau staging.
  Tidak ada asal/tujuan yang dipilih otomatis.
- Setiap perubahan mapping, filter, SOURCE DATA, atau hari langsung
  menginvalidasi preview lama, menonaktifkan tombol, dan menaikkan generation
  ID sebelum debounce. Hasil worker lama tidak dapat dipakai untuk staging.
- Label status, ringkasan preview, dan konfirmasi menampilkan jumlah serta nama
  SOURCE DATA yang belum dipetakan agar cakupan proses tidak ambigu.
- Validasi asal dan tujuan tetap eksplisit dan keduanya harus berbeda.
- Mode Aman tetap menolak seluruh staging ketika preview memiliki transfer
  ambigu; Mode Parsial tetap hanya menampung transfer valid sesuai konfirmasi.
- Penulisan ke workbook tetap dilakukan melalui tombol **Proses semua ke file
  Excel** di tab Update nilai, bukan ketika tombol Tampung ditekan.

## File yang diubah

- `ui/view_anomali.py`: readiness mapping, gate recompute/tombol, status, preview,
  validasi defensif, dan ringkasan konfirmasi.
- `tests/test_v250.py`: regresi untuk pemetaan parsial dan konfirmasi staging.
- `tests/test_v251.py`: audit stale mapping disesuaikan untuk memastikan mapping
  basi tetap dikeluarkan sementara SOURCE DATA lain yang valid tetap bisa
  dipreview dan ditampung.

## Cakupan regresi

- Belum ada mapping valid: tombol tetap nonaktif.
- Satu dari beberapa SOURCE DATA sudah dipetakan: preview dan staging hanya
  memuat SOURCE DATA yang dipetakan.
- Semua SOURCE DATA dipetakan: seluruh cakupan terpilih kembali diproses.
- Konfirmasi menyebut SOURCE DATA yang belum dipetakan dan tidak ikut staging.
- Perubahan input langsung menonaktifkan tombol sampai preview terbaru siap;
  generation ID mencegah hasil worker lama menimpa rencana terkini.
- Mapping basi yang dihapus tidak muncul kembali dalam rencana.
- Pengamanan Mode Aman terhadap transfer ambigu tidak dilonggarkan.

Tidak ada fitur ekspor, penulisan workbook, atau kontrak writer yang dihapus.
