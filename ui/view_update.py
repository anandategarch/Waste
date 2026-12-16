"""view_update.py — v2.22.0 — tab "Update nilai" (staging koreksi batch).

Permintaan user: "bisa gak misal update nilai nya ke file rekap mentah
dikumpulin dulu terus baru proses dari pada proses satu per satu? Jadi
tombol simpan koreksi hari ke file excel diganti aja Pindah ke tab Update
nilai. Di tab update nilai itu buat tampung sementara nilai nilai yang
aku simpan dan akan diproses nanti nya."

ALUR (v2.19.5, staging batch):
  1. User edit nilai hari di pop-up detail (tab Anomali) → klik
     "➡ Pindah ke tab Update nilai" (BUKAN "💾 Simpan koreksi" lagi).
     Grup multi-baris → pop-up meminta PILIH baris sumber (v2.22.0 —
     anti korupsi: nilai agregat tak lagi ditulis identik ke semua
     anggota; lihat _on_stage_edits di view_anomali).
  2. Koreksi ditampung ke ctx.pending_updates (list staging) + tab
     otomatis pindah ke "Update nilai" (signal ctx.update_staged).
  3. Tab Update nilai menampilkan tabel staging: file sumber, item,
     resto, baris Excel, hari (lama→baru), status, waktu ditambah.
  4. User review: hapus baris terpilih / kosongkan semua.
  5. Klik "💾 Proses semua ke file Excel" → BatchUpdateWorker (v2.22.0
     TRUE BATCH): koreksi dikelompokkan per file sumber → SATU
     transaksi per file (write_day_edits_batch: 1× resolve sheet,
     1× full ZIP rewrite, 1× commit atomik, verifikasi penuh).
  6. Hasil: entry 'done' (✓ tersimpan & terverifikasi) / 'failed'
     (✗ alasan). Entry gagal TETAP di staging utk retry setelah user
     tutup Excel; entry sukses bisa dibersihkan (tombol "Buang yg
     sudah tersimpan").

v2.22.0 — AREA PROGRES REAL-TIME (audit user: "revisi kuantiti terlalu
lama", "tidak ada info progres", "tidak tahu sistem sedang baca/tulis/
ganti/verifikasi"):
  - Progress bar + persentase AKTUAL (dari pekerjaan nyata batch writer;
    fase tanpa ukuran jujur tidak menaikkan persen palsu).
  - Checklist 8 tahap (Validasi → Membaca sumber → Resolve sheet →
    Menerapkan → Hitung TOTAL → File sementara → Ganti file →
    Verifikasi) dengan status Pending/Running/Completed/Failed/
    Cancelled.
  - Counter: file ke-i/n, koreksi selesai/total, baris selesai/total,
    sel selesai/total, nama file aktif.
  - Live log tahapan (apa yg BENAR-BENAR sedang dikerjakan).
  - Tombol "Batalkan" (checkpoint aman — tidak memotong os.replace
    atomik; entry belum diproses tetap pending).
  - Ringkasan hasil: file diproses, koreksi ok/gagal, baris & sel
    berubah, durasi, detail per file, lokasi file rescue bila gagal.

Tabel = QTableWidget (bukan DataTable) — list staging kecil + dinamis
(status berubah tiap proses); QTableWidget lebih ringan utk mutasi
baris ad-hoc daripada model pandas.
"""
from __future__ import annotations

import time
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from .state import AppContext
from .widgets import Card, WLabel
from .workers import BatchUpdateWorker

# Kolom tabel staging (urutan = tampil).
# v2.21.1 — kolom 'Keterangan' (alasan pencatatan grup — sejajar layout
# tabel Anomali sejak v2.21.0): entri staging beda klaster alasan
# (Handling vs Cancel Nota vs SUSUT …) utk item×resto sama kini
# TERBEDAKAN — dulu semuanya tampil sebagai baris ber-label sama
# (audit v2.21.1; entri lama tanpa kunci 'keterangan' → kolom kosong).
_COLS = (
    "#", "Jenis", "File sumber", "Item", "Resto", "Keterangan",
    "Baris Excel", "Detail nilai", "Status", "Ditambahkan",
)

# v2.22.0 — checklist tahapan (urutan = BATCH_PHASES minus fase terminal).
# (label pendek, label panjang utk tooltip/log)
_STAGES: tuple[tuple[str, str], ...] = (
    ("validating", "Validasi koreksi"),
    ("reading", "Membaca sumber"),
    ("resolving", "Resolve sheet & kolom"),
    ("applying", "Menerapkan perubahan"),
    ("recalc", "Menghitung TOTAL"),
    ("building", "File sementara"),
    ("replacing", "Mengganti file asli"),
    ("verifying", "Verifikasi hasil"),
)

# v2.23.0 — dua tahapan TAMBAHAN khusus batch yg mengandung PINDAH
# KETERANGAN (mencari baris sumber & baris tujuan transfer — fase
# RESOLVING_SOURCE_ROWS / RESOLVING_TARGET_ROWS di engine). Checklist
# dibangun DINAMIS: batch nilai murni = 8 tahap (kontrak lama), batch
# ber-transfer = 10 tahap.
_STAGES_TRANSFER: tuple[tuple[str, str], ...] = (
    ("resolve_src", "Mencari baris sumber"),
    ("resolve_tgt", "Mencari baris tujuan"),
)

# Pemetaan fase payload → key checklist stage.
_PHASE_TO_STAGE = {
    "VALIDATING": "validating",
    "READING_SOURCE": "reading",
    "RESOLVING_SHEET": "resolving",
    "RESOLVING_SOURCE_ROWS": "resolve_src",
    "RESOLVING_TARGET_ROWS": "resolve_tgt",
    "APPLYING_EDITS": "applying",
    "RECALCULATING_TOTAL": "recalc",
    "BUILDING_TEMP": "building",
    "REPLACING_SOURCE": "replacing",
    "VERIFYING": "verifying",
}

# Urutan stage (utk penandaan 'completed' saat fase berikutnya mulai).
_STAGE_ORDER = [k for k, _lbl in _STAGES]

# v2.23.0 — urutan lengkap dgn tahap transfer (disisip setelah resolving).
_STAGE_ORDER_FULL = (
    _STAGE_ORDER[:3]
    + [k for k, _lbl in _STAGES_TRANSFER]
    + _STAGE_ORDER[3:])

# Render status stage: (ikon, warna).
_STAGE_STYLE = {
    "pending": ("•", QColor("#94a3b8")),
    "running": ("▶", QColor("#0f766e")),
    "completed": ("✓", QColor("#16a34a")),
    "failed": ("✗", QColor("#dc2626")),
    "cancelled": ("⊘", QColor("#64748b")),
}


def _fmt_day_edits(day_edits: dict, day_orig: dict) -> str:
    """Format kolom 'Detail nilai' entry UPDATE: '5: 100 → 55; 13: 0 → 200'."""
    if not day_edits:
        return ""
    parts = []
    for day in sorted(day_edits, key=lambda d: int(d) if str(d).isdigit() else 0):
        new = day_edits[day]
        old = day_orig.get(day, 0.0)
        parts.append(f"{day}: {_fmt_num(old)} → {_fmt_num(new)}")
    return "; ".join(parts)


def _fmt_transfer_details(entry: dict) -> str:
    """v2.23.0 — kolom 'Detail nilai' entry PINDAH KETERANGAN.

    Bentuk: '7: sumber 255 → 0 · tujuan 40 → 295' per hari terpilih
    (nilai sumber PENUH dipindah; tujuan = lama + dipindah — spec C).
    v2.24.0 — entry massal bisa membawa banyak hari; tampilkan 6 hari
    pertama + ringkasan sisanya (total hari & nilai) supaya kolom tak
    memanjang tak terbaca."""
    days = entry.get("days") or {}
    tgt_vals = entry.get("target_vals") or {}
    if not days:
        return ""
    parts = []
    for day in sorted(days, key=lambda d: int(d) if str(d).isdigit() else 0):
        src = days[day]
        tgt_old = tgt_vals.get(day, 0.0)
        parts.append(
            f"h{day}: sumber {_fmt_num(src)} → 0 · "
            f"tujuan {_fmt_num(tgt_old)} → {_fmt_num(float(tgt_old) + float(src))}")
    if len(parts) > 6:
        rest = parts[6:]
        rest_val = sum(
            float(days[d]) for d in days if d not in set(
                sorted(days, key=lambda x: int(x))[:6]))
        parts = parts[:6] + [
            f"… +{len(rest)} hari lagi (total nilai sisa "
            f"{_fmt_num(rest_val)})"]
    return "; ".join(parts)


def _entry_op(entry: dict) -> str:
    """Jenis operasi entry staging: 'transfer' (Pindah Keterangan) vs
    'update' (koreksi nilai hari — default kontrak lama)."""
    return str(entry.get("op") or "update").lower()


def _fmt_num(v) -> str:
    """Format angka: int bulat tanpa desimal, else 2 desimal."""
    try:
        f = float(v)
    except (TypeError, ValueError):
        return str(v) if v is not None else ""
    if f.is_integer():
        return str(int(f))
    return f"{f:.2f}"


class UpdateView(QWidget):
    """Tab 'Update nilai' — tampung sementara koreksi + proses batch
    (v2.22.0: progres real-time per tahap + ringkasan hasil)."""

    def __init__(self, ctx: AppContext, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._ctx = ctx
        self._worker: BatchUpdateWorker | None = None
        self._running = False  # kontrak closeEvent MainWindow (kumpulkan worker)
        self._t_start: float = 0.0
        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(8)

        # ================= KARTU 1: STAGING (struktur lama) =================
        card = Card(self)
        card.setMinimumHeight(240)
        cl = QVBoxLayout(card)
        cl.setContentsMargins(12, 10, 12, 10)
        cl.setSpacing(6)
        title = WLabel(
            "Update nilai — kumpulkan koreksi, proses sekaligus", card)
        title.setObjectName("cardTitle")
        title.setToolTip(
            "Alur (v2.19.5 / batch writer v2.22.0):\n"
            "  1. Edit nilai hari di pop-up detail (tab Anomali).\n"
            "  2. Klik '➡ Pindah ke tab Update nilai' — koreksi ditampung\n"
            "     di tabel ini (BELUM ditulis ke file Excel).\n"
            "  3. Kumpulkan beberapa koreksi (item/hari berbeda).\n"
            "  4. Klik '💾 Proses semua ke file Excel' — semua koreksi\n"
            "     ditulis SEKALIGUS per file sumber (satu transaksi:\n"
            "     validasi → patch → 1× tulis → 1× ganti atomik →\n"
            "     verifikasi; langsung timpa tanpa backup — sesuai\n"
            "     permintaan Anda).\n"
            "  5. Entry gagal (file dibuka Excel?) tetap di daftar utk\n"
            "     diulang setelah Anda tutup Excel lalu klik Proses lagi.\n\n"
            "Tips: tutup file Excel sumber sebelum klik Proses supaya tak\n"
            "kena WinError 5 (akses ditolak).")
        cl.addWidget(title)
        desc = WLabel(
            "Koreksi yang Anda kumpulkan di tab Anomali tertampung di sini. "
            "Saat sudah siap, klik “Proses semua ke file Excel” — semua "
            "koreksi ditulis sekaligus (satu transaksi per file) ke file "
            "REKAP MENTAH sumber, dengan progres tahapan real-time di "
            "bawah.", card)
        desc.setObjectName("hint")
        desc.setWordWrap(True)
        cl.addWidget(desc)

        # Bar kontrol: info jumlah + tombol.
        ctrl = QWidget(card)
        rl = QHBoxLayout(ctrl)
        rl.setContentsMargins(0, 0, 0, 0)
        rl.setSpacing(10)
        self._lbl_info = WLabel("", ctrl)
        self._lbl_info.setObjectName("hint")
        rl.addWidget(self._lbl_info, 1)
        # v2.24.0 — tombol PINDAH KETERANGAN MASSAL (spec B): pilih
        # beberapa SOURCE DATA + pemetaan asal→tujuan + filter + hari →
        # semua entry ditampung SEKALIGUS ke daftar staging ini (BELUM
        # ditulis — tetap lewat "Proses semua" = satu transaksi per file).
        self._btn_mass = QPushButton("⇄ Pindah Keterangan Massal", ctrl)
        self._btn_mass.setStyleSheet(
            "QPushButton { background:#0f766e; color:white; font-weight:700; "
            "border:none; padding:8px 14px; border-radius:5px; }"
            "QPushButton:hover { background:#115e59; }"
            "QPushButton:disabled { background:#cbd5e1; color:#94a3b8; }")
        self._btn_mass.setToolTip(
            "Pindahkan nilai hari antar KETERANGAN utk BANYAK baris "
            "sekaligus.\nAlur cepat (v2.24.0):\n"
            "  1. Pilih SOURCE DATA (centang beberapa — nilai sebenarnya "
            "workbook).\n"
            "  2. Pemetaan KETERANGAN asal → tujuan (per SOURCE DATA atau "
            "sama utk semua).\n"
            "  3. Filter opsional (JENIS / NAMA BARANG / NAMA RESTO / "
            "KETERANGAN).\n"
            "  4. Hari: semua yg bernilai > 0 (default) atau pilih "
            "manual.\n"
            "  5. Periksa preview (jumlah baris, tujuan baru, ambigu).\n"
            "  6. Tampung semua ke daftar ini → klik '💾 Proses semua ke "
            "file Excel'.\n\n"
            "Identitas tiap transfer: barang·resto·JENIS·satuan·SOURCE "
            "DATA sama — hanya KETERANGAN berpindah (nilai sumber → 0, "
            "tujuan = lama + dipindah). SOURCE DATA tidak pernah "
            "dicampur.")
        self._btn_mass.clicked.connect(self._on_mass_transfer)
        rl.addWidget(self._btn_mass)
        self._btn_remove = QPushButton("🗑 Hapus terpilih", ctrl)
        self._btn_remove.setToolTip(
            "Buang baris terpilih dari daftar staging (BELUM ditulis ke "
            "file Excel — aman dibatalkan selama belum diproses).")
        self._btn_remove.clicked.connect(self._on_remove_selected)
        rl.addWidget(self._btn_remove)
        self._btn_clear_done = QPushButton("↺ Buang yg sudah tersimpan", ctrl)
        self._btn_clear_done.setToolTip(
            "Bersihkan entry ber-status ✓ Tersimpan. Entry ✗ Gagal tetap "
            "(utk diulang).")
        self._btn_clear_done.clicked.connect(self._on_clear_done)
        rl.addWidget(self._btn_clear_done)
        self._btn_clear_all = QPushButton("🗑 Kosongkan semua", ctrl)
        self._btn_clear_all.setToolTip(
            "Buang SELURUH daftar staging (pending + hasil). Konfirmasi "
            "diberikan — tindakan tak bisa dibatalkan.")
        self._btn_clear_all.clicked.connect(self._on_clear_all)
        rl.addWidget(self._btn_clear_all)
        self._btn_process = QPushButton("💾 Proses semua ke file Excel", ctrl)
        self._btn_process.setStyleSheet(
            "QPushButton { background:#dc2626; color:white; font-weight:700; "
            "border:none; padding:8px 14px; border-radius:5px; }"
            "QPushButton:hover { background:#b91c1c; }"
            "QPushButton:disabled { background:#cbd5e1; color:#94a3b8; }")
        self._btn_process.setToolTip(
            "Tulis SEMUA koreksi staging ke file Excel sumber (REKAP "
            "MENTAH) sekaligus.\nSatu transaksi per file: validasi semua "
            "patch → tulis 1× →\nganti file atomik 1× → verifikasi penuh "
            "(progres per tahap\nikut tampil di panel bawah).\nLangsung "
            "timpa file asli — tanpa backup (permintaan Anda).\nTutup file "
            "di Excel dulu supaya tak kena WinError 5 (akses ditolak).")
        self._btn_process.clicked.connect(self._on_process)
        rl.addWidget(self._btn_process)
        cl.addWidget(ctrl)

        # Tabel staging (v2.23.0: 10 kolom — kolom 'Jenis' membedakan
        # operasi Update nilai vs Pindah Keterangan; 'Detail nilai'
        # menampilkan lama→baru nilai ATAU rincian transfer per hari).
        self._table = QTableWidget(0, len(_COLS), card)
        self._table.setHorizontalHeaderLabels(list(_COLS))
        self._table.setAlternatingRowColors(True)
        self._table.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(
            QTableWidget.SelectionMode.SingleSelection)
        self._table.setEditTriggers(
            QTableWidget.EditTrigger.NoEditTriggers)
        self._table.verticalHeader().setVisible(False)
        hdr = self._table.horizontalHeader()
        hdr.setStretchLastSection(False)
        hdr.setSectionResizeMode(0, hdr.ResizeMode.ResizeToContents)  # #
        hdr.setSectionResizeMode(1, hdr.ResizeMode.ResizeToContents)  # Jenis
        hdr.setSectionResizeMode(2, hdr.ResizeMode.Stretch)           # File
        hdr.setSectionResizeMode(3, hdr.ResizeMode.ResizeToContents)  # Item
        hdr.setSectionResizeMode(4, hdr.ResizeMode.ResizeToContents)  # Resto
        hdr.setSectionResizeMode(5, hdr.ResizeMode.ResizeToContents)  # Keterangan
        hdr.setSectionResizeMode(6, hdr.ResizeMode.ResizeToContents)  # Baris
        hdr.setSectionResizeMode(7, hdr.ResizeMode.Stretch)           # Detail
        hdr.setSectionResizeMode(8, hdr.ResizeMode.ResizeToContents)  # Status
        hdr.setSectionResizeMode(9, hdr.ResizeMode.ResizeToContents)  # Ditambahkan
        cl.addWidget(self._table, 1)

        lay.addWidget(card)

        # ============ KARTU 2: PROGRES REAL-TIME (v2.22.0) ============
        pcard = Card(self)
        pl = QVBoxLayout(pcard)
        pl.setContentsMargins(12, 10, 12, 10)
        pl.setSpacing(6)
        ptitle = WLabel("Progres penulisan ke file Excel", pcard)
        ptitle.setObjectName("cardTitle")
        pl.addWidget(ptitle)

        # Baris: fase aktif (kiri, kuat) + tombol batal (kanan).
        prow = QWidget(pcard)
        prl = QHBoxLayout(prow)
        prl.setContentsMargins(0, 0, 0, 0)
        prl.setSpacing(10)
        self._lbl_phase = WLabel("Belum ada proses — klik “Proses semua” "
                                 "untuk memulai.", prow)
        self._lbl_phase.setStyleSheet(
            "font-weight:700; color:#0f766e;")
        self._lbl_phase.setWordWrap(True)
        prl.addWidget(self._lbl_phase, 1)
        self._btn_cancel = QPushButton("⛔ Batalkan proses", prow)
        self._btn_cancel.setEnabled(False)
        self._btn_cancel.setToolTip(
            "Batalkan batch di CHECKPOINT AMAN (antar baris / sebelum "
            "file diganti).\nPenggantian file atomik yang sedang berjalan "
            "TIDAK dipotong —\nproses selesai dulu lalu pembatalan "
            "berlaku. Entry yang belum\ndiproses tetap pending (bisa "
            "diproses ulang).")
        self._btn_cancel.clicked.connect(self._on_cancel)
        prl.addWidget(self._btn_cancel)
        pl.addWidget(prow)

        # Progress bar + persentase aktual.
        self._bar = QProgressBar(pcard)
        self._bar.setRange(0, 100)
        self._bar.setValue(0)
        self._bar.setFormat("%p% — persen dari pekerjaan nyata "
                            "(validasi→tulis→ganti→verifikasi)")
        self._bar.setTextVisible(True)
        pl.addWidget(self._bar)

        # File aktif + counter.
        self._lbl_file = WLabel("File: —", pcard)
        self._lbl_file.setObjectName("hint")
        pl.addWidget(self._lbl_file)
        self._lbl_counts = WLabel(
            "Koreksi 0/0 · Baris sumber 0/0 · Sel 0/0", pcard)
        self._lbl_counts.setObjectName("hint")
        pl.addWidget(self._lbl_counts)

        # Checklist tahapan (dinamis v2.23.0: 2 kolom × N baris — batch
        # nilai murni = 8 tahap; batch ber-Pindah Keterangan = 10 tahap
        # dgn 'Mencari baris sumber/tujuan' disisip setelah resolve).
        self._stage_labels: dict[str, QLabel] = {}
        self._stage_grid_host = QWidget(pcard)
        pl.addWidget(self._stage_grid_host)
        self._rebuild_stage_grid(False)

        # Live log tahapan (max 400 baris — anti memori).
        self._log = QPlainTextEdit(pcard)
        self._log.setReadOnly(True)
        self._log.setMaximumBlockCount(400)
        self._log.setPlaceholderText(
            "Log tahapan akan muncul di sini saat proses berjalan "
            "(validasi, baca sumber, patch sel, TOTAL, file sementara, "
            "ganti file, verifikasi)…")
        self._log.setStyleSheet(
            "QPlainTextEdit { font-family:Consolas,monospace; "
            "font-size:12px; background:#f8fafc; border:1px solid "
            "#e2e8f0; border-radius:4px; }")
        pl.addWidget(self._log, 1)

        # Ringkasan hasil (muncul setelah selesai).
        self._lbl_result = WLabel("", pcard)
        self._lbl_result.setWordWrap(True)
        self._lbl_result.hide()
        pl.addWidget(self._lbl_result)

        pcard.setMinimumHeight(260)
        lay.addWidget(pcard)

        # Wire signal ctx — refresh saat staging berubah.
        self._ctx.updates_changed.connect(self.refresh)
        # Initial render (kosong saat startup).
        self.refresh()

    # ------------------------------------------------------------
    # Kontrak lazy-render (test_ui_structure DATA_VIEWS)
    # ------------------------------------------------------------
    def refresh(self) -> None:
        """Re-render tabel dari ctx.pending_updates + update info/badge."""
        entries = self._ctx.pending_updates
        # v2.23.0 — checklist tahap mengikuti campuran operasi staging
        # (ada entry transfer → 10 tahap; murni nilai → 8 tahap).
        # v2.23.1 (audit #7): rebuild grid HANYA saat worker tak jalan.
        # mark_update_status memancarkan updates_changed PER ENTRY di
        # tengah batch (lihat _on_progress) — rebuild saat itu
        # menghancurkan semua tanda tahap ✓/▶ yg terkumpul (grid dibangun
        # ulang → kembali "• pending"), dan tanda FAILED/CANCELLED di
        # tahap berjalan bisa hilang senyap (regresi v2.22.0→v2.23.0 —
        # v2.22.0 membangun grid 1× saat run dimulai). _on_done me-reset
        # _worker=None sebelum memanggil refresh() → grid tetap dibangun
        # ulang setelah run selesai.
        if self._worker is None:
            self._rebuild_stage_grid(any(_entry_op(e) == "transfer"
                                         for e in entries))
        self._table.setRowCount(0)
        for i, e in enumerate(entries):
            self._table.insertRow(i)
            is_tr = _entry_op(e) == "transfer"
            self._set_cell(i, 0, str(i + 1))
            self._set_cell(i, 1, "⇄ Pindah Keterangan" if is_tr
                           else "↧ Update nilai")
            self._set_cell(i, 2, Path(e.get("source", "")).name)
            self._set_cell(
                i, 3,
                f"{e.get('jenis', '')} · {e.get('barang', '')}".strip(" ·"))
            self._set_cell(i, 4, str(e.get("resto", "") or ""))
            if is_tr:
                ket_txt = (f"{e.get('ket_asal', '')} → "
                           f"{e.get('ket_tujuan', '')}")
                self._set_cell(i, 5, ket_txt)
                src_row = (e.get("src_rows") or [None])[0]
                tgt = e.get("target_row")
                tgt_txt = ("— (BARIS BARU akan dibuat)" if tgt is None
                           else f"#{tgt}")
                self._set_cell(i, 6,
                               f"#{src_row} → {tgt_txt}" if src_row else "—")
                self._set_cell(i, 7, _fmt_transfer_details(e))
            else:
                self._set_cell(i, 5, str(e.get("keterangan", "") or ""))
                rows = e.get("src_rows") or []
                self._set_cell(
                    i, 6,
                    ", ".join(f"#{r}" for r in rows) if rows else "—")
                self._set_cell(
                    i, 7,
                    _fmt_day_edits(e.get("day_edits") or {},
                                   e.get("day_orig") or {}))
            status = e.get("status", "pending")
            status_txt, color = _status_render(status, e.get("error"))
            self._set_cell(i, 8, status_txt, color)
            self._set_cell(i, 9, str(e.get("added_at", "")))
        # Info label: jumlah pending/done/failed.
        n_total = len(entries)
        n_done = sum(1 for e in entries if e.get("status") == "done")
        n_fail = sum(1 for e in entries if e.get("status") == "failed")
        n_pending = n_total - n_done - n_fail
        n_tr = sum(1 for e in entries if _entry_op(e) == "transfer")
        self._lbl_info.setText(
            f"Total {n_total} operasi (update {n_total - n_tr} · transfer "
            f"{n_tr}) — pending {n_pending} · "
            f"✓ tersimpan {n_done} · ✗ gagal {n_fail}")
        # Enabled-state tombol (semua beku saat worker jalan — anti
        # mutasi staging di tengah batch).
        busy = self._worker is not None
        has_rows = n_total > 0
        has_pending = n_pending > 0 or n_fail > 0
        self._btn_remove.setEnabled(has_rows and not busy)
        self._btn_clear_done.setEnabled(n_done > 0 and not busy)
        self._btn_clear_all.setEnabled(has_rows and not busy)
        self._btn_process.setEnabled(has_pending and not busy)
        # v2.24.0 — tombol massal beku saat batch jalan (dialog massal
        # mengubah staging — anti mutasi di tengah proses).
        self._btn_mass.setEnabled(not busy)

    def _rebuild_stage_grid(self, with_transfer: bool) -> None:
        """v2.23.0 — bangun ulang checklist tahapan (8 vs 10 tahap).

        Dipanggil saat refresh (campuran staging berubah) dan saat proses
        dimulai (batch yg dijalankan menentukan tahapan nyata). Label lama
        dibuang (deleteLater) supaya state 'pending/running' tak bocor
        antar-batch."""
        host = self._stage_grid_host
        old = host.layout()
        if old is not None:
            while old.count():
                item = old.takeAt(0)
                w = item.widget()
                if w is not None:
                    w.deleteLater()
            gl = old  # reuse layout (QLayout tak boleh dobel di 1 widget)
        else:
            gl = QHBoxLayout(host)
        self._stage_labels = {}
        stages = _STAGES if not with_transfer else (
            _STAGES[:3] + _STAGES_TRANSFER + _STAGES[3:])
        # Urutan stage AKTIF (utk penandaan 'completed' monotonik di
        # _on_stage — fase transfer disisip setelah 'resolving').
        self._stage_order_current = [k for k, _lbl in stages]
        gl.setContentsMargins(0, 0, 0, 0)
        gl.setSpacing(18)
        n_cols = 2
        per_col = (len(stages) + n_cols - 1) // n_cols
        for col_i in range(n_cols):
            colw = QWidget(host)
            col = QVBoxLayout(colw)
            col.setContentsMargins(0, 0, 0, 0)
            col.setSpacing(2)
            for key, label in stages[col_i * per_col:(col_i + 1) * per_col]:
                sl = QLabel(f"•  {label}")
                sl.setToolTip(f"Tahap: {label}")
                self._stage_labels[key] = sl
                col.addWidget(sl)
            col.addStretch(1)
            gl.addWidget(colw, 1)

    def on_shown(self) -> None:
        """Dipanggil MainWindow saat tab dibuka — refresh staging (mungkin
        baru ditambah dari tab Anomali)."""
        self.refresh()

    # ------------------------------------------------------------
    # v2.24.0 — Pindah Keterangan Massal (spec B)
    # ------------------------------------------------------------
    def _on_mass_transfer(self) -> None:
        """Buka MassTransferDialog (pilih beberapa SOURCE DATA + pemetaan
        asal→tujuan + filter + hari → preview) → semua entry ditampung
        SEKALIGUS ke ctx.pending_updates (BELUM tulis Excel — spec D)."""
        if self._worker is not None:
            QMessageBox.information(
                self, "Proses sedang berjalan",
                "Proses batch masih berjalan di background.\n"
                "Tunggu proses selesai sebelum menampung operasi baru.")
            return
        from .view_anomali import (
            MassTransferDialog, _workbook_is_folder_temp)
        src_path = (self._ctx.summary.get("workbook_path")
                    if self._ctx.summary else None)
        if _workbook_is_folder_temp(src_path):
            QMessageBox.information(
                self, "Transfer massal tidak tersedia",
                "File ini adalah file SEMENTERARA hasil gabungan folder "
                "(mode Proses dari Folder).\n\nTransfer Keterangan harus "
                "ditulis ke file asli — pilih file REKAP MENTAH via tab "
                "Pipeline (🧮 Pilih REKAP MENTAH) lalu jalankan ulang.")
            return
        if self._ctx.df is None:
            QMessageBox.information(
                self, "Belum ada data",
                "Belum ada dataset dimuat.\nJalankan pipeline dulu (tab "
                "Pipeline → 🧮 Pilih REKAP MENTAH → Mulai) supaya "
                "SOURCE DATA dan KETERANGAN tersedia.")
            return
        dlg = MassTransferDialog(self._ctx, parent=self)
        dlg.exec()
        entries = list(getattr(dlg, "entries", None) or [])
        dlg.deleteLater()
        if not entries:
            self._ctx.set_status(
                "Pindah Keterangan Massal dibatalkan / tidak ada operasi.",
                "info")
            return
        n = self._ctx.add_updates_many(entries)
        n_days = sum(len(e.get("days") or {}) for e in entries)
        n_new = sum(1 for e in entries if e.get("target_row") is None)
        self._ctx.set_status(
            f"Pindah Keterangan Massal: {n} operasi transfer ({n_days} "
            f"hari nilai, {n_new} baris tujuan baru) ditampung. Klik "
            f"'Proses semua ke file Excel' utk menulis (satu transaksi "
            f"per file).", "info")
        self._ctx.log(
            f"[transfer-massal] STAGE: {n} operasi transfer dari "
            f"{len({e.get('source_data', '') for e in entries})} SOURCE "
            f"DATA ({n_days} hari nilai, {n_new} baris tujuan baru) — "
            f"total staging {self._ctx.pending_count()}.")

    # ------------------------------------------------------------
    # Helper tabel
    # ------------------------------------------------------------
    def _set_cell(self, row: int, col: int, text: str,
                  color: QColor | None = None) -> None:
        item = QTableWidgetItem(text)
        if color is not None:
            item.setForeground(color)
        self._table.setItem(row, col, item)

    def _selected_entry_idx(self) -> int | None:
        """Index ctx.pending_updates dari baris terpilih (atau None)."""
        row = self._table.currentRow()
        if row < 0 or row >= self._table.rowCount():
            return None
        # Kolom # berisi idx+1 (label 1-based); kembali ke 0-based.
        item = self._table.item(row, 0)
        if item is None:
            return None
        try:
            return int(item.text()) - 1
        except ValueError:
            return None

    # ------------------------------------------------------------
    # Aksi tombol
    # ------------------------------------------------------------
    def _on_remove_selected(self) -> None:
        idx = self._selected_entry_idx()
        if idx is None:
            QMessageBox.information(
                self, "Tidak ada baris",
                "Pilih baris di tabel dulu, lalu klik 'Hapus terpilih'.")
            return
        e = self._ctx.pending_updates[idx]
        if _entry_op(e) == "transfer":
            body = (
                f"Hapus operasi Pindah Keterangan ini dari daftar?\n"
                f"  Item: {e.get('barang', '')} · {e.get('resto', '')}\n"
                f"  Dari: {e.get('ket_asal', '')} → "
                f"Ke: {e.get('ket_tujuan', '')}\n"
                f"  {_fmt_transfer_details(e)}\n\n"
                f"(Belum ditulis ke file Excel — aman dibatalkan.)")
        else:
            body = (
                f"Hapus koreksi ini dari daftar?\n"
                f"  Item: {e.get('barang', '')} · {e.get('resto', '')}\n"
                f"  Hari: {_fmt_day_edits(e.get('day_edits') or {}, e.get('day_orig') or {})}\n\n"
                f"(Belum ditulis ke file Excel — aman dibatalkan.)")
        confirm = QMessageBox.question(
            self, "Hapus baris staging", body)
        if confirm == QMessageBox.StandardButton.Yes:
            self._ctx.remove_update(idx)

    def _on_clear_done(self) -> None:
        n = self._ctx.clear_processed_updates()
        if n:
            self._ctx.set_status(
                f"{n} koreksi tersimpan dibersihkan dari daftar.", "done")

    def _on_clear_all(self) -> None:
        if not self._ctx.pending_updates:
            return
        confirm = QMessageBox.question(
            self, "Kosongkan seluruh daftar",
            f"Buang SEMUA {len(self._ctx.pending_updates)} koreksi dari "
            f"daftar staging?\n\n"
            f"Entry ✓ Tersimpan: file Excel SUDAH ditulis (tak terpengaruh).\n"
            f"Entry pending/✗ Gagal: koreksi HILANG dari daftar (belum "
            f"ditulis ke Excel) — harus diinput ulang via tab Anomali.\n\n"
            f"Tindakan tak bisa dibatalkan.")
        if confirm == QMessageBox.StandardButton.Yes:
            n = self._ctx.clear_updates()
            self._ctx.set_status(f"{n} koreksi dibuang dari daftar.", "info")

    def _on_process(self) -> None:
        """Start BatchUpdateWorker — tulis semua staging ke file Excel."""
        if self._worker is not None:
            QMessageBox.information(
                self, "Proses sedang berjalan",
                "Proses batch sebelumnya masih berjalan di background.\n"
                "Tunggu sebentar lalu coba lagi.")
            return
        entries = self._ctx.pending_updates
        # v2.23.1 (audit #10b): pending_unprocessed_count() SUDAH
        # mencakup pending + failed (status != done) — menambah n_fail
        # lagi menghitung ganda (3 pending + 2 failed ditampilkan
        # "5 + 2 retry = 7 operasi" padahal 5).
        n_to_process = self._ctx.pending_unprocessed_count()
        n_fail = sum(1 for e in entries if e.get("status") == "failed")
        n_pending = n_to_process - n_fail
        if n_to_process == 0:
            QMessageBox.information(
                self, "Tidak ada yang diproses",
                "Tidak ada koreksi pending/failed untuk diproses.")
            return
        # Konfirmasi: daftar file yg akan ditulis + jumlah koreksi.
        files = sorted({Path(e["source"]).name
                        for e in entries if e.get("status") != "done"})
        # v2.22.0: deteksi entry grup multi-baris (ditolak worker) —
        # konfirmasi jujur SEBELUM mulai (bukan gagal diam-diam nanti).
        n_multi = sum(
            1 for e in entries
            if e.get("status") != "done" and len(e.get("src_rows") or []) > 1)
        multi_txt = (
            f"\n⚠ {n_multi} entry GRUP MULTI-BARIS akan DITOLAK (nilai "
            f"agregat ambigu —\n  buka pop-up detail & pilih satu baris "
            f"sumber, lalu tampung ulang).\n"
            if n_multi else "")
        # v2.23.0 — rincian campuran operasi + info transfer.
        proc_entries = [e for e in entries if e.get("status") != "done"]
        n_tr = sum(1 for e in proc_entries if _entry_op(e) == "transfer")
        n_upd = len(proc_entries) - n_tr
        n_new_row = sum(
            1 for e in proc_entries
            if _entry_op(e) == "transfer" and e.get("target_row") is None)
        tr_txt = (
            f"\n  Transfer Keterangan: {n_tr} "
            f"({n_new_row} akan MEMBUAT BARIS TUJUAN BARU di akhir sheet)\n"
            if n_tr else "")
        # v2.25.0 — MODE AMAN: entry transfer massal bertanda atomic →
        # transaksi file itu all-or-nothing (jelaskan SEBELUM proses
        # supaya user tahu koreksi nilai lain di file sama ikut batal).
        n_atomic = sum(1 for e in proc_entries
                       if _entry_op(e) == "transfer" and e.get("atomic"))
        atomic_txt = (
            f"\n  🛡 Mode Aman aktif utk {n_atomic} transfer massal: bila "
            f"SATU transfer\n  di file yg sama gagal validasi saat "
            f"penulisan, SELURUH transaksi file itu\n  (termasuk koreksi "
            f"nilai lain) DIBATALKAN — tidak ada yang ditulis.\n"
            if n_atomic else "")
        confirm = QMessageBox(self)
        confirm.setIcon(QMessageBox.Icon.Question)
        confirm.setWindowTitle("Konfirmasi Proses Batch")
        confirm.setText(
            f"Akan menulis {n_to_process} operasi ke file Excel sumber:\n\n"
            f"  File: {', '.join(files)}\n"
            f"  Total entry: {len(entries)} (pending {n_pending} + "
            f"retry failed {n_fail})\n"
            f"  Update nilai: {n_upd}{tr_txt}{atomic_txt}{multi_txt}\n"
            f"\nSatu transaksi per file: validasi semua → tulis 1× → ganti "
            f"atomik 1× →\nverifikasi penuh. TOTAL per baris dihitung "
            f"ulang = sum hari 1-31.\nTransfer: nilai sumber jadi 0, nilai "
            f"tujuan = lama + dipindah.\nLangsung timpa file asli — tanpa "
            f"backup.\n\n"
            f"PENTING: tutup file Excel sumber dulu bila terbuka (anti "
            f"WinError 5). Lanjutkan?")
        confirm.setStandardButtons(
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        confirm.setDefaultButton(QMessageBox.StandardButton.No)
        if confirm.exec() != QMessageBox.StandardButton.Yes:
            self._ctx.set_status("Proses batch dibatalkan user.", "info")
            return
        confirm.deleteLater()
        # Start worker + reset panel progres.
        self._reset_progress_panel()
        self._t_start = time.perf_counter()
        self._worker = BatchUpdateWorker(entries, parent=self)
        self._worker.progress.connect(self._on_progress)
        self._worker.stage.connect(self._on_stage)
        self._worker.done.connect(self._on_done)
        self._worker.summary.connect(self._on_summary)
        self._worker.finished.connect(self._worker.deleteLater)
        # Disable tombol selama proses + aktifkan batal.
        self._running = True
        self._btn_process.setEnabled(False)
        self._btn_process.setText("⏳ Memproses…")
        self._btn_mass.setEnabled(False)
        self._btn_remove.setEnabled(False)
        self._btn_clear_done.setEnabled(False)
        self._btn_clear_all.setEnabled(False)
        self._btn_cancel.setEnabled(True)
        self._btn_cancel.setText("⛔ Batalkan proses")
        self._ctx.set_status(
            f"Memproses {n_to_process} koreksi ke file Excel (background)…",
            "running")
        self._ctx.log(f"[update-nilai] mulai proses batch: {n_to_process} "
                      f"koreksi ke {len(files)} file")
        self._log.appendPlainText(
            f"— Proses batch dimulai: {n_to_process} koreksi, "
            f"{len(files)} file —")
        self._worker.start()

    def _on_cancel(self) -> None:
        """Minta pembatalan (checkpoint aman di worker/batch writer)."""
        if self._worker is None:
            return
        self._btn_cancel.setEnabled(False)
        self._btn_cancel.setText("⏳ Membatalkan…")
        self._worker.cancel()
        self._log.appendPlainText("— Pembatalan diminta (menunggu "
                                  "checkpoint aman…) —")
        self._ctx.set_status(
            "Membatalkan batch di checkpoint aman…", "running")

    # ------------------------------------------------------------
    # Progres terstruktur (v2.22.0) — dipanggil dari worker thread via
    # signal Qt (CROSS-THREAD SAFE; tidak ada operasi UI di worker).
    # ------------------------------------------------------------
    def _reset_progress_panel(self) -> None:
        """Reset panel progres utk run baru."""
        self._bar.setValue(0)
        self._lbl_phase.setText("Menyiapkan batch…")
        self._lbl_phase.setStyleSheet("font-weight:700; color:#0f766e;")
        self._lbl_file.setText("File: —")
        self._lbl_counts.setText("Koreksi 0/0 · Baris sumber 0/0 · Sel 0/0")
        # v2.23.0 — checklist mengikuti campuran batch yg AKAN dijalankan
        # (entry transfer ada → 10 tahap; nilai murni → 8 tahap) lalu
        # seluruh tahap di-reset ke pending.
        proc = [e for e in self._ctx.pending_updates
                if e.get("status") != "done"]
        self._rebuild_stage_grid(any(_entry_op(e) == "transfer"
                                     for e in proc))
        for key, sl in self._stage_labels.items():
            self._set_stage(key, "pending")
        self._lbl_result.hide()
        self._lbl_result.setText("")

    def _set_stage(self, key: str, state: str) -> None:
        """Set status satu tahap checklist (ikon + warna + teks)."""
        sl = self._stage_labels.get(key)
        if sl is None:
            return
        # v2.23.0 — label tahap bisa dari _STAGES MAUPUN _STAGES_TRANSFER
        # (checklist dinamis 8/10 tahap).
        label = dict(_STAGES).get(key) or dict(_STAGES_TRANSFER).get(key) \
            or key
        icon, color = _STAGE_STYLE.get(state, _STAGE_STYLE["pending"])
        text = f"{icon}  {label}"
        if state == "running":
            text = f"{icon}  {label} …"
        sl.setText(text)
        # QLabel tak punya setForeground (itu QTableWidgetItem) — warna
        # via stylesheet hex (QColor.name() → "#rrggbb").
        sl.setStyleSheet(f"color:{color.name()};")

    def _on_stage(self, payload: dict) -> None:
        """Update panel progres dari payload fase batch writer."""
        try:
            phase = str(payload.get("phase", ""))
            msg = str(payload.get("message", ""))
            pct = payload.get("percent", 0.0)
            # Bar: hanya fase non-terminal menggerakkan angka (COMPLETED
            # = 100; FAILED/CANCELLED membekukan posisi terakhir — jujur).
            if phase == "FAILED":
                self._bar.setFormat("GAGAL — %p%")
            elif phase == "CANCELLED":
                self._bar.setFormat("DIBATALKAN — %p%")
            else:
                self._bar.setFormat("%p%")
                if isinstance(pct, (int, float)):
                    self._bar.setValue(max(0, min(100, int(round(pct)))))
            # Fase aktif.
            if msg:
                self._lbl_phase.setText(msg)
            color = "#0f766e"
            if phase == "FAILED":
                color = "#dc2626"
            elif phase == "CANCELLED":
                color = "#64748b"
            elif phase == "COMPLETED":
                color = "#16a34a"
            self._lbl_phase.setStyleSheet(f"font-weight:700; color:{color};")
            # File aktif + counter.
            cf = str(payload.get("current_file", "") or "")
            fi = payload.get("file_index", 0)
            tf = payload.get("total_files", 1)
            self._lbl_file.setText(
                f"File: {cf or '—'}"
                + (f"  (ke-{fi + 1} dari {tf})" if cf else ""))
            self._lbl_counts.setText(
                f"Koreksi {payload.get('processed_entries', 0)}/"
                f"{payload.get('total_entries', 0)} · "
                f"Baris sumber {payload.get('processed_rows', 0)}/"
                f"{payload.get('total_rows', 0)} · "
                f"Sel {payload.get('processed_cells', 0)}/"
                f"{payload.get('total_cells', 0)}")
            # Checklist: fase P menandai stage P running + semua stage
            # SEBELUM P completed (monotonik, tak mundur) — urutan
            # mengikuti checklist AKTIF (8 tahap nilai murni / 10 tahap
            # ber-transfer — v2.23.0).
            stage_key = _PHASE_TO_STAGE.get(phase)
            if stage_key is not None:
                order = getattr(self, "_stage_order_current", _STAGE_ORDER)
                if stage_key in order:
                    pos = order.index(stage_key)
                    for k in order[:pos]:
                        self._set_stage(k, "completed")
                    self._set_stage(stage_key, "running")
            elif phase == "COMPLETED":
                for k in self._stage_labels:
                    self._set_stage(k, "completed")
            elif phase == "FAILED":
                cur = self._current_running_stage()
                if cur is not None:
                    self._set_stage(cur, "failed")
            elif phase == "CANCELLED":
                cur = self._current_running_stage()
                if cur is not None:
                    self._set_stage(cur, "cancelled")
            # Live log (satu baris per event; msg kosong di-skip).
            if msg:
                self._log.appendPlainText(f"[{phase}] {msg}")
        except Exception:  # noqa: BLE001 — UI progres tak boleh crash run
            pass

    def _current_running_stage(self) -> str | None:
        """Stage checklist yang sedang running (atau None)."""
        for key, sl in self._stage_labels.items():
            if sl.text().startswith("▶"):
                return key
        return None

    def _on_progress(self, idx: int, ok: bool, msg: str) -> None:
        """Worker selesai satu entry — update status + log (LEGACY signal,
        dipancar saat status entry berubah: validasi/konflik/commit file)."""
        status = "done" if ok else "failed"
        self._ctx.mark_update_status(idx, status, error=None if ok else msg)
        e = self._ctx.pending_updates[idx]
        mark = "✓" if ok else "✗"
        self._ctx.log(
            f"[update-nilai] {mark} entry #{idx + 1} "
            f"({e.get('barang', '')} · {e.get('resto', '')}): {msg}")
        # refresh() dipicu updates_changed dari mark_update_status — tabel
        # otomatis update status baris.

    def _on_done(self, n_ok: int, n_fail: int) -> None:
        """Worker selesai seluruh batch — ringkasan + reset UI."""
        if self._worker is not None:
            self._worker.deleteLater()
            self._worker = None
        self._running = False
        self._btn_cancel.setEnabled(False)
        self._btn_cancel.setText("⛔ Batalkan proses")
        self._btn_process.setText("💾 Proses semua ke file Excel")
        self._btn_process.setEnabled(self._ctx.pending_unprocessed_count() > 0
                                     or any(e.get("status") == "failed"
                                            for e in self._ctx.pending_updates))
        self._btn_remove.setEnabled(len(self._ctx.pending_updates) > 0)
        self._btn_mass.setEnabled(True)
        self._btn_clear_done.setEnabled(
            any(e.get("status") == "done" for e in self._ctx.pending_updates))
        self._btn_clear_all.setEnabled(len(self._ctx.pending_updates) > 0)
        # Ringkasan dialog.
        total = n_ok + n_fail
        if n_fail == 0:
            self._ctx.set_status(
                f"Selesai: {n_ok} koreksi tersimpan ke file Excel. "
                f"Re-run pipeline utk refresh tabel.", "done")
            QMessageBox.information(
                self, "Proses selesai",
                f"✓ {n_ok} koreksi tersimpan ke file Excel.\n\n"
                f"Re-run pipeline (tab Pipeline → Mulai) supaya tabel "
                f"Anomali/Hari memuat nilai baru.")
        else:
            self._ctx.set_status(
                f"Selesai: {n_ok} tersimpan, {n_fail} gagal (lihat daftar).",
                "error" if n_ok == 0 else "running")
            QMessageBox.warning(
                self, "Proses selesai (parsial)",
                f"✓ {n_ok} koreksi tersimpan ke file Excel.\n"
                f"✗ {n_fail} koreksi GAGAL — lihat kolom Status di tabel.\n\n"
                f"Umumnya gagal karena file Excel sumber sedang DIBUKA di "
                f"Excel (mengunci file). TUTUP file-nya, lalu klik "
                f"'💾 Proses semua' lagi utk mengulang entry gagal "
                f"(entry yg sudah ✓ tersimpan tak akan ditulis ulang).")
        self._ctx.log(
            f"[update-nilai] SELESAI: {n_ok} ok, {n_fail} gagal dari "
            f"{total} entry.")
        self.refresh()

    def _on_summary(self, s: dict) -> None:
        """Ringkasan kaya (v2.22.0) — panel hasil + log detail per file."""
        try:
            status = s.get("status", "completed")
            dur = s.get("duration_s", 0.0)
            files_ok = s.get("files_processed", 0)
            files_failed = s.get("files_failed", 0)
            entries_ok = s.get("entries_ok", 0)
            entries_failed = s.get("entries_failed", 0)
            rows = s.get("rows_written", 0)
            cells = s.get("cells_written", 0)
            totals = s.get("totals_updated", 0)
            file_results = s.get("file_results") or []
            # v2.23.0 — agregat transfer (spec M: bukti pengujian jujur).
            tr_ok = s.get("transfers_ok", 0)
            tr_failed = s.get("transfers_failed", 0)
            rows_created = s.get("rows_created", 0)
            lines = []
            if status == "cancelled":
                lines.append(
                    f"⊘ DIBATALKAN setelah {dur:.1f}s — "
                    f"{entries_ok} koreksi sudah tersimpan; sisanya tetap "
                    f"pending (bisa diproses ulang).")
            elif status == "completed":
                lines.append(
                    f"✓ SELESAI dalam {dur:.1f}s — {files_ok} file sumber "
                    f"diproses: {entries_ok} operasi, {rows} baris, "
                    f"{cells} sel, {totals} TOTAL (semua TERVERIFIKASI "
                    f"baca-ulang).")
                if tr_ok or rows_created:
                    lines.append(
                        f"  Pindah Keterangan: {tr_ok} transfer tersimpan "
                        f"({rows_created} baris tujuan baru dibuat).")
            else:
                lines.append(
                    f"⚠ SELESAI dalam {dur:.1f}s — {entries_ok} koreksi "
                    f"tersimpan, {entries_failed} GAGAL "
                    f"({files_failed} file bermasalah).")
                if tr_failed:
                    lines.append(
                        f"  Transfer gagal: {tr_failed} (lihat kolom Status "
                        f"— umumnya nilai berubah sejak staging / baris "
                        f"tujuan ambigu).")
            for fr in file_results:
                mark = "✓" if fr.get("ok") else "✗"
                if fr.get("ok"):
                    lines.append(
                        f"  {mark} {fr.get('file', '')}: {fr.get('entries', 0)} "
                        f"koreksi · {fr.get('rows', 0)} baris · "
                        f"{fr.get('cells', 0)} sel · {fr.get('totals', 0)} "
                        f"TOTAL"
                        + (f" · transfer {fr.get('transfers_ok', 0)}"
                           f"/"f"{fr.get('transfers_failed', 0)}"
                           f" · {fr.get('rows_created', 0)} baris baru"
                           if (fr.get("transfers_ok", 0)
                               or fr.get("transfers_failed", 0)
                               or fr.get("rows_created", 0)) else ""))
                else:
                    err = str(fr.get("error", "")).split("\n")[0][:120]
                    tag = (" · MODE AMAN — seluruh transaksi file ini "
                           "dibatalkan utuh (file tak diubah)"
                           if fr.get("atomic") else "")
                    lines.append(f"  {mark} {fr.get('file', '')}: "
                                  f"GAGAL — {err}{tag}")
            self._lbl_result.setText("\n".join(lines))
            self._lbl_result.show()
            for ln in lines:
                self._log.appendPlainText(ln)
        except Exception:  # noqa: BLE001 — ringkasan tak boleh crash UI
            pass


def _status_render(status: str, error: str | None) -> tuple[str, QColor]:
    """Render kolom Status: teks + warna fg."""
    if status == "done":
        return "✓ Tersimpan", QColor("#16a34a")
    if status == "failed":
        # Teks error dipotong (tooltip kolom? — tampilkan ringkas).
        err = (error or "").split("\n")[0][:60]
        return f"✗ Gagal — {err}", QColor("#dc2626")
    return "⏳ Pending", QColor("#475569")
