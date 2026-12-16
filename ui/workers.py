"""workers.py — pekerja background (QThread) v2.10.0.

Pipeline/export/history-pembanding tetap berjalan di thread terpisah (UI
tidak freeze) — pola QThread + Signal:
- PipelineWorker : run_pipeline + progress + cancel antar-stage (F9)
- ExportWorker   : export_to_excel + extra_sheets (P1/P2/P6)
- HistoryWorker  : muat N workbook pembanding (kuantiti) + tipikal (v2.10.0
                   menggantikan PeriodWorker — banding kini multi-file,
                   kuantiti tanpa BOM, via waste_anomaly/period_history)
- RekapImportWorker : olah REKAP MENTAH mentah → workbook DATA_WASTE standar
                   (v2.14.0 — menggantikan olahan manual Excel user;
                   jalur waste_anomaly/rekap_import)
- FolderScanWorker  : v2.17.2 — scan folder file BJMHAS-style (.xlsx tanpa
                   kolom NAMA RESTO) → sintesis NAMA RESTO dari nama file →
                   gabung → temp .xlsx (siap di-feed PipelineWorker). Untuk
                   opsi "Proses dari Folder" (permintaan user: folder
                   DEVIASI WEEKLY berisi file bjmhas-style).

v2.15.0 — SEKALI JALAN: tombol 🧮 UI kini menjalankan pipeline LANGSUNG
pada file mentah (rekap_import dipanggil pipeline.py di fase LOAD —
ensure_rekap_header + normalize_rekap_values + inject_bom_from_raw_rows),
TANPA file olahan antara (permintaan user: "aku mau sekali proses aja dan
gak perlu export hasil olahan proses rekap mentah nya"). RekapImportWorker
TETAP tersedia sebagai API berdiri-sendiri (ekspor file olahan untuk
arsip/pemakaian programatik — teruji test_v2140; UI tidak lagi
memanggilnya).
"""
from __future__ import annotations

import os
import time
import traceback
from collections import OrderedDict
from pathlib import Path

import pandas as pd
from PySide6.QtCore import QThread, Signal

from waste_anomaly.exporter import export_to_excel
from waste_anomaly.period_history import load_history_file
from waste_anomaly.pipeline import run_pipeline
from waste_anomaly.rekap_import import (
    RekapImportError,
    convert_rekap_mentah,
    load_rekap_folder,
)
from waste_anomaly.utils import load_config

from waste_anomaly.followup import fingerprint_series


def _extra_sheets(df: pd.DataFrame, key_akhir: int, log) -> dict:
    """Sheet analisa tambahan untuk laporan Excel (logika v2.5.0 port).

    P1: 'Waste per Hari' + 'Alasan x Hari'; P2: 'Money View'; P6: 'Data Quality'.
    Best-effort — modul gagal → sheet di-skip (tercatat di log).
    """
    sheets: dict = {}
    try:
        from waste_anomaly import temporal as wa_temporal
        per_day = wa_temporal.waste_per_day(df, key_akhir=key_akhir)
        if not per_day.empty:
            sheets["Waste per Hari"] = per_day
        reason_day = wa_temporal.reason_by_day(df, key_akhir=key_akhir)
        if not reason_day.empty:
            sheets["Alasan x Hari"] = reason_day
    except Exception as e:  # noqa: BLE001 — sheet opsional best-effort
        log(f"⚠ Sheet temporal untuk export dilewati: {e}")
    try:
        from waste_anomaly import priority as wa_priority
        mv = wa_priority.money_view(df, top_n=100)
        if not mv.empty:
            sheets["Money View"] = mv
    except Exception as e:  # noqa: BLE001
        log(f"⚠ Sheet money view untuk export dilewati: {e}")
    try:
        from waste_anomaly import data_quality as wa_dq
        checks = wa_dq.run_checks(df, key_akhir=key_akhir)
        if checks:
            sheets["Data Quality"] = pd.DataFrame([
                {
                    "Severity": r.severity, "Kode": r.code, "Judul": r.title,
                    "Jumlah": r.count, "Detail": r.detail,
                    "Contoh": " | ".join(r.sample),
                }
                for r in checks
            ])
    except Exception as e:  # noqa: BLE001
        log(f"⚠ Sheet data quality untuk export dilewati: {e}")
    return sheets


def _build_grouped_layout_df(
    df: pd.DataFrame, key_akhir: int, log
) -> pd.DataFrame | None:
    """v2.19.2 — bangun DataFrame grup utk sheet 'Anomali Grup'.

    Memakai ui.grouping.group_anomali_display (agregasi per KETERANGAN×
    NAMA BARANG×NAMA RESTO — sama dgn tampilan tab Anomali; v2.21.0 kunci
    pertama JENIS → KETERANGAN, permintaan user "grouping pakai keterangan
    terus nama barang"). Mencakup SEMUA baris (bukan hanya anomali) —
    sesuai sampel SAMPEL TAMPILAN BARU.xlsx yg menampilkan seluruh
    item×cabang. has_baseline=False (kolom BULAN LALU diisi bila df sudah
    ber-annotate change_vs_history; selain itu kosong).
    """
    if df is None or df.empty:
        return None
    if not all(k in df.columns for k in
               ("KETERANGAN", "NAMA BARANG", "NAMA RESTO")):
        return None
    from .grouping import group_anomali_display
    fps = fingerprint_series(df)
    cfg = load_config()
    grouped = group_anomali_display(
        df, fps, cfg, key_akhir=key_akhir, has_baseline=False)
    if grouped is None or grouped.empty:
        return None
    log(f"[export] sheet 'Anomali Grup': {len(grouped)} grup item×cabang")
    return grouped


class PipelineWorker(QThread):
    """Jalankan pipeline penuh di background thread.

    F9: cancel_check antar-stage — tombol Batal efektif (worker set event;
    pipeline berhenti di gate berikutnya dan mengembalikan cancelled=True).
    """

    progress = Signal(str, float)
    done = Signal(dict)
    failed = Signal(str, str)  # (pesan singkat, traceback)

    def __init__(self, workbook: str, key_akhir: int, parent=None) -> None:
        super().__init__(parent)
        self._workbook = workbook
        self._key_akhir = key_akhir
        self._cancel = False

    def cancel(self) -> None:
        self._cancel = True

    def run(self) -> None:  # noqa: C901 — kontrak worker lama
        try:
            summary = run_pipeline(
                workbook_path=self._workbook,
                key_akhir=self._key_akhir,
                progress_callback=lambda msg, pct: self.progress.emit(str(msg), float(pct)),
                cancel_check=lambda: self._cancel,
            )
            # v2.13.7 (perf-audit B): blob pencarian TIDAK lagi dibangun di
            # worker — kotak cari dihapus dari UI sejak v2.12.4, hasilnya
            # tak pernah terpakai di produksi (terbuang ±1,2 dtk per run
            # di data asli 25.901 baris). State tetap menyediakan jalur
            # pembangunan malas utk pengujian semantik filter (set_search).
            if summary.get("success") and summary.get("df") is not None:
                # v2.12.1 (perf): sidik jari follow-up dataset penuh
                # dibangun DI THREAD WORKER (~0,3 dtk data asli 25.901
                # baris) — sebelumnya dibangun malas di thread UI saat
                # pertama dibutuhkan (prune data_ready / buka tab Follow
                # Up / centang pertama) = beku sesaat pasca-pipeline.
                self.progress.emit("Menyiapkan data follow-up ...", 99)
                summary["followup_fps"] = fingerprint_series(
                    summary["df"])
        except Exception as e:  # noqa: BLE001 — semua error ke UI, bukan crash thread
            self.failed.emit(str(e), traceback.format_exc())
            return
        if summary.get("cancelled") or self._cancel:
            self.failed.emit("Run dibatalkan pengguna", "")
            return
        self.done.emit(summary)


class ExportWorker(QThread):
    """Tulis laporan Excel (6 sheet inti + extra) dari df in-memory (H6)."""

    done = Signal(dict)
    failed = Signal(str)

    def __init__(self, df: pd.DataFrame, path: str, config: dict,
                 key_akhir: int, log_lines: list[str], parent=None) -> None:
        super().__init__(parent)
        self._df = df
        self._path = path
        self._config = config
        self._key_akhir = key_akhir
        self._log_lines = log_lines
        self._log_cb = lambda msg: None

    def set_log(self, log_cb) -> None:
        self._log_cb = log_cb

    def run(self) -> None:
        extra = _extra_sheets(self._df, self._key_akhir, self._log_cb)
        # v2.19.2 — bangun DataFrame grup (layout SAMPEL TAMPILAN BARU) utk
        # sheet 'Anomali Grup'. Best-effort: bila grouping gagal, export
        # tetap jalan tanpa sheet ini (sheet opsional).
        grouped_df = None
        try:
            grouped_df = _build_grouped_layout_df(
                self._df, self._key_akhir, self._log_cb)
        except Exception as e:  # noqa: BLE001 — sheet opsional best-effort
            self._log_cb(f"⚠ Sheet 'Anomali Grup' dilewati: {e}")
        try:
            result = export_to_excel(
                self._df, self._path, self._config, self._key_akhir,
                self._log_lines, extra_sheets=extra,
                grouped_layout_df=grouped_df,
            )
        except Exception as e:  # defensive — kontrak exporter dict
            self.failed.emit(str(e))
            return
        if isinstance(result, dict):
            result.setdefault("extra_sheets_count", 0)
            self.done.emit(result)
        else:
            self.failed.emit(str(result))


class HistoryWorker(QThread):
    """v2.10.0: muat N workbook pembanding (kuantiti) di background.

    Menggantikan PeriodWorker (pipeline penuh per file B, 7,5 dtk/file):
    jalur ringan load_history_file (load + saringan JENIS + agregat hari,
    ±2-3 dtk/file) sesuai kebutuhan user — "hanya bandingkan tanpa angka
    BOM / secara kuantiti". Cancel dicek ANTAR file (efektif ≤ 1 file
    setelah tombol ditekan); file gagal → entri ber-"error" (merah di
    daftar), file lain tetap diproses. Tipikal gabungan dihitung VIEW
    (_finalize) atas set bulan gabungan penuh (cache + baru) — worker
    tidak menghitungnya supaya tidak ada dua jalur kebenaran.
    """

    progress = Signal(str, float)
    done = Signal(list)   # daftar entri bulan (bisa berisi entri error)
    failed = Signal(str, str)

    def __init__(self, entries: list[dict], config: dict | None = None,
                 parent=None) -> None:
        super().__init__(parent)
        # entries: [{"path": str, "label": str | None (override manual)}]
        self._entries = list(entries or [])
        self._config = config if config is not None else load_config()
        self._cancel = False

    def cancel(self) -> None:
        """Batalkan — efektif di gate antar-file."""
        self._cancel = True

    def run(self) -> None:
        try:
            months: list[dict] = []
            total = max(1, len(self._entries))
            for i, ent in enumerate(self._entries):
                if self._cancel:
                    self.failed.emit(
                        "Pemuatan pembanding dibatalkan pengguna", "")
                    return
                path = str(ent.get("path", ""))
                name = Path(path).name if path else "(tanpa nama)"
                self.progress.emit(
                    f"Memuat pembanding {name} … ({i + 1}/{total})",
                    100.0 * i / total)
                entry = load_history_file(path, self._config)
                manual = ent.get("label")
                if manual:
                    entry["label"] = str(manual)
                    entry["label_source"] = "manual"
                months.append(entry)
            self.done.emit(months)
        except Exception as e:  # noqa: BLE001 — semua error ke UI, bukan crash thread
            self.failed.emit(str(e), traceback.format_exc())


class RekapImportWorker(QThread):
    """v2.14.0: olah REKAP MENTAH mentah → workbook DATA_WASTE standar.

    Dulu user harus mengolah manual di Excel (filter JENIS + formula +
    Power Query) supaya jadi struktur 53 kolom — kini satu panggilan
    API. Berjalan di background (pembacaan ±54 ribu baris + tulis
    ±25 ribu baris = ±10-15 dtk — UI tidak boleh freeze); pola sinyal
    mengikuti PipelineWorker/HistoryWorker (done/failed + deleteLater
    D10 di sisi view). Config dilewatkan pemanggil (dict sudah termuat —
    tidak baca-ulang file dari dalam thread).

    v2.15.0 — API BERDIRI-SENDIRI: tombol 🧮 UI kini SEKALI JALAN
    (pipeline memanggil rekap_import di fase LOAD — tanpa file antara),
    jadi worker ini TIDAK lagi dipakai jalur utama UI; tetap tersedia
    untuk ekspor file olahan programatik (teruji test_v2140).

    done → dict ringkasan (lihat convert_rekap_mentah): out_path,
    rows_raw/rows_kept, jenis_counts, bom_pairs/bom_matched, dll.
    failed → (pesan singkat, traceback). RekapImportError sudah ramah
    (pesan siap tampil); traceback kosong untuk kasus itu.
    """

    done = Signal(dict)
    failed = Signal(str, str)

    def __init__(self, source: str,
                 out_path: str | None = None,
                 config: dict | None = None,
                 parent=None) -> None:
        super().__init__(parent)
        self._source = str(source)
        self._out_path = out_path
        self._config = config if config is not None else load_config()

    def run(self) -> None:
        try:
            result = convert_rekap_mentah(
                self._source, out_path=self._out_path,
                config=self._config)
            self.done.emit(result)
        except RekapImportError as e:
            # Pesan sudah user-friendly (daftar masalah + saran) —
            # traceback kosong: tidak ada yang perlu dicocokkan.
            self.failed.emit(str(e), "")
        except Exception as e:  # noqa: BLE001 — error ke UI, bukan crash thread
            self.failed.emit(f"{type(e).__name__}: {e}",
                             traceback.format_exc())


class SaveEditsWorker(QThread):
    """v2.16.1 — tulis koreksi hari ke file Excel di background thread.

    MASALAH: write_day_edits di UI thread membekukan aplikasi ~2 detik
    (file 10MB) → "Not Responding". User: "percepat proses revisi
    kuantiti nya? yang sekarang masih lama dan not responding."

    SOLUSI: jalankan write_day_edits di QThread terpisah. UI tetap responsif
    (status "Menyimpan…" + tombol di-disable selagi worker jalan). Signal
    done/failed dikirim ke UI thread utk update df + dialog hasil.

    backup=False default (permintaan user: "Gak perlu ada back up file aja
    biar cepat dan aku sudah aku yakin dengan perubahan nku"). Verifikasi
    post-write TETAP jalan (anti silent-error — tulis yg salah = raise).
    """

    done = Signal(dict)
    failed = Signal(str, str)  # (pesan singkat, traceback)

    def __init__(self, source_path: str, src_row: int,
                 day_edits: dict, parent=None,
                 src_rows: list[int] | None = None) -> None:
        super().__init__(parent)
        self._source = str(source_path)
        self._day_edits = dict(day_edits)
        # v2.19.2 — dukungan grup MULTI-anggota: bila src_rows (list) akan
        # tulis koreksi yg SAMA ke SEMUA baris Excel anggota grup. src_row
        # tunggal (jalur lama v2.16.0) tetap dipakai bila src_rows=None.
        if src_rows:
            self._src_rows = [int(r) for r in src_rows]
        else:
            self._src_rows = [int(src_row)]

    def run(self) -> None:
        try:
            from waste_anomaly.source_writer import (
                SourceWriteError, write_day_edits)
            results: list[dict] = []
            # Tulis tiap baris anggota grup. Backup dilewati (permintaan user
            # v2.16.1). Bila satu baris gagal — hentikan & lempar (anti
            # sebagian-tulis: file bisa konsisten atau gagal total).
            for r in self._src_rows:
                res = write_day_edits(
                    self._source, r, self._day_edits,
                    logger=None, backup=False)
                results.append(res)
            # Agregat hasil: emit result baris PERTAMA + ringkasan multi-row
            # (cells_written = total seluruh baris; src_rows = semua; total_new
            # = total baris pertama — utk sinkron ctx.df per-anggota di view).
            agg = dict(results[0])
            agg["cells_written"] = sum(r.get("cells_written", 0) for r in results)
            agg["src_rows"] = self._src_rows
            agg["results"] = results
            agg["multi"] = len(self._src_rows) > 1
            self.done.emit(agg)
        except SourceWriteError as e:
            # v2.16.2: sertakan traceback supaya root cause (chained
            # OSError/openpyxl) tak hilang dari log. Sebelumnya: "" (kosong).
            self.failed.emit(str(e), traceback.format_exc())
        except Exception as e:  # noqa: BLE001 — error ke UI, bukan crash thread
            self.failed.emit(f"{type(e).__name__}: {e}",
                             traceback.format_exc())


class BatchUpdateWorker(QThread):
    """v2.22.0 — TRUE BATCH: proses SEMUA koreksi staging per FILE SUMBER.

    AUDIT v2.22.0 (docs/AUDIT_V2220_UPDATE_NILAI.md): run() lama
    memanggil write_day_edits() PER BARIS — file sumber sama dibuka
    2×N×R, seluruh ZIP workbook ditulis ulang N×R, os.replace N×R.
    20 koreksi di satu file = 20 full rewrite (puluhan detik di file
    9-67MB) + progres hanya muncul setelah entry selesai.

    ARSITEKTUR BARU:
      1. Kumpulkan entry staging (skip 'done' — idempoten).
      2. Kelompokkan per CANONICAL absolute source path (realpath —
         entri beda penulisan path ke file yang sama = satu batch).
      3. Pre-validasi entry: kelengkapan field; GUARD grup multi-baris
         (edit agregat ambigu DITOLAK jujur — dulu nilai grup ditulis
         identik ke semua anggota = korupsi total grup; kini pop-up
         meminta PILIH baris sumber saat menampung).
      4. Deteksi KONFLIK: dua entry menarget sel (baris, hari) sama
         dgn nilai beda → entry terlibat GAGAL dgn pesan konflik
         (tidak ada silent last-wins); entry tak terlibat lanjut.
      5. Per file: write_day_edits_batch() — SATU transaksi (validasi
         semua patch → resolve sheet 1× → patch XML single-pass →
         1× build tmp → verifikasi tmp → 1× commit atomik →
         verifikasi final). Entry ditandai 'done' HANYA setelah
         verifikasi tuntas (kontrak anti sukses palsu).
      6. Gagal satu file TIDAK menghentikan file lain; file terkunci
         (Excel dibuka) → entry file itu 'failed' utk retry.

    Signals:
      progress(idx, ok, msg) — LEGACY per-entry (dipertahankan utk
          kompatibilitas pemanggil lama; dipancar saat status entry
          berubah — validasi/konflik/commit file).
      stage(dict)            — v2.22.0 progres terstruktur (phase/
          current_file/file_index/total_files/processed_entries/
          total_entries/processed_rows/total_rows/processed_cells/
          total_cells/percent/message) — throttled anti banjir event
          loop Qt (interval min 60ms; perubahan fase selalu lewat).
      done(n_ok, n_fail)     — LEGACY ringkasan akhir.
      summary(dict)          — v2.22.0 ringkasan kaya: files_processed/
          files_failed/entries_ok/entries_failed/rows_written/
          cells_written/totals_updated/duration_s/file_results
          (nama, ok, error, rescue)/status.

    Pembatalan (cancel()): checkpoint ANTAR file + di DALAM batch
    writer pada titik aman (antar baris, sebelum build/commit — TIDAK
    saat os.replace atomik). Entry yang belum diproses TETAP 'pending'
    (bukan 'failed') — bisa diproses ulang.
    """

    progress = Signal(int, bool, str)
    stage = Signal(dict)
    done = Signal(int, int)
    summary = Signal(dict)

    # Anti-flood event loop Qt: emisi stage dibatasi interval minimum;
    # perubahan FASE selalu dipancar (UI checklist perlu transisi).
    _STAGE_MIN_INTERVAL = 0.06

    def __init__(self, entries: list[dict], parent=None) -> None:
        super().__init__(parent)
        # Snapshot list (referensi dict sama dgn ctx — mutasi status
        # via mark_update_status dilihat UpdateView secara langsung).
        self._entries = list(entries)
        self._cancel = False
        self._last_stage_t = 0.0
        self._last_phase = ""

    def cancel(self) -> None:
        """Batalkan — efektif di checkpoint aman (antar file; di dalam
        batch writer antar baris / sebelum commit; TIDAK saat os.replace
        atomik berlangsung). Dipakai closeEvent supaya close saat batch
        berjalan tak menghancurkan QThread hidup."""
        self._cancel = True

    # ----------------------------------------------------------------
    # Emisi stage ter-throttle
    # ----------------------------------------------------------------
    def _emit_stage(self, payload: dict, force: bool = False) -> None:
        now = time.perf_counter()
        phase = str(payload.get("phase", ""))
        # force=True utk emisi TERMINAL (CANCELLED/FAILED/COMPLETED akhir):
        # pesan ringkasan batch tak boleh tertelan throttle (fase sama dgn
        # event COMPLETED per-file terakhir).
        if (force or phase != self._last_phase
                or now - self._last_stage_t > self._STAGE_MIN_INTERVAL):
            self._last_stage_t = now
            self._last_phase = phase
            self.stage.emit(dict(payload))

    def _stage_payload(self, **kw) -> dict:
        base = {
            "phase": "VALIDATING", "current_file": "",
            "file_index": 0, "total_files": 1,
            "processed_entries": 0, "total_entries": 0,
            "processed_rows": 0, "total_rows": 0,
            "processed_cells": 0, "total_cells": 0,
            "percent": 0.0, "message": "",
        }
        base.update(kw)
        return base

    # ----------------------------------------------------------------
    # run — orkestrasi batch per file
    # ----------------------------------------------------------------
    def run(self) -> None:  # noqa: C901 — orkestrasi multi-fase (kontrak worker)
        from waste_anomaly.source_writer import (
            SourceWriteCancelled, SourceWriteError, write_day_edits_batch,
            write_update_ops)
        t0 = time.perf_counter()
        entries = self._entries
        todo = [(i, e) for i, e in enumerate(entries)
                if e.get("status") != "done"]
        n_ok = 0
        n_fail = 0
        file_results: list[dict] = []
        cancelled = False

        self._emit_stage(self._stage_payload(
            phase="VALIDATING",
            total_entries=len(todo),
            message=f"Memeriksa {len(todo)} operasi staging…"))

        # ---- 1) Pre-validasi entry + GUARD grup multi-baris ----
        # v2.23.0 — dua jenis operasi: "update nilai" (op kosong/'update',
        # kontrak lama) dan "transfer" (op='transfer' — Pindah Keterangan;
        # nilai penuh sel sumber dipindah ke baris KETERANGAN tujuan).
        valid: list[tuple[int, dict]] = []
        for i, e in todo:
            op = str(e.get("op") or "update").lower()
            source = e.get("source")
            src_rows = e.get("src_rows") or []
            if not source or not src_rows:
                n_fail += 1
                self.progress.emit(
                    i, False,
                    "Entry tidak lengkap (source/src_rows kosong).")
                continue
            if len(src_rows) > 1:
                # v2.22.0 — anti korupsi grup: nilai agregat TIDAK
                # ditulis identik ke semua anggota. Pop-up (nilai maupun
                # transfer) meminta PILIHAN SATU baris sumber; entry lama
                # multi-baris ditolak jujur utk di-stage ulang.
                rows_txt = ", ".join(f"#{r}" for r in src_rows)
                n_fail += 1
                self.progress.emit(
                    i, False,
                    f"Entry grup multi-baris ({rows_txt}) DITOLAK — nilai "
                    f"agregat ambigu (pop-up hanya menampilkan JUMLAH "
                    f"anggota). Buka pop-up detail lagi dan pilih SATU "
                    f"baris sumber saat menampung.")
                continue
            try:
                int(src_rows[0])
            except (TypeError, ValueError):
                n_fail += 1
                self.progress.emit(i, False, f"src_row invalid: {src_rows[0]!r}")
                continue
            if op == "transfer":
                # Validasi struktur entry transfer (Pindah Keterangan).
                ket_asal = str(e.get("ket_asal") or "").strip()
                ket_tujuan = str(e.get("ket_tujuan") or "").strip()
                days = e.get("days") or {}
                problems: list[str] = []
                if not ket_asal or not ket_tujuan:
                    problems.append("ket_asal/ket_tujuan kosong")
                elif ket_asal.strip().casefold() == ket_tujuan.strip().casefold():
                    problems.append("KETERANGAN asal = tujuan (tidak boleh)")
                if not days:
                    problems.append("days kosong (tidak ada hari dipilih)")
                for d, v in days.items():
                    ds = str(d).strip()
                    if ds not in {str(x) for x in range(1, 32)}:
                        problems.append(f"hari {d!r} di luar 1-31")
                        break
                    try:
                        fv = float(v)
                    except (TypeError, ValueError):
                        problems.append(f"nilai hari {ds} bukan numerik")
                        break
                    if fv != fv or fv < 0:
                        problems.append(f"nilai hari {ds} negatif/NaN")
                        break
                if problems:
                    n_fail += 1
                    self.progress.emit(
                        i, False,
                        f"Entry transfer tidak valid: {'; '.join(problems)}. "
                        f"Buang entry ini lalu tampung ulang via pop-up "
                        f"Pindah Keterangan.")
                    continue
            else:
                if not (e.get("day_edits") or {}):
                    n_fail += 1
                    self.progress.emit(
                        i, False, "Entry tidak lengkap (day_edits kosong).")
                    continue
            valid.append((i, e))
        if not valid:
            self.done.emit(n_ok, n_fail)
            self.summary.emit({
                "status": "failed" if n_fail else "completed",
                "files_processed": 0, "files_failed": 0,
                "entries_ok": n_ok, "entries_failed": n_fail,
                "rows_written": 0, "cells_written": 0, "totals_updated": 0,
                "transfers_ok": 0, "transfers_failed": 0, "rows_created": 0,
                "duration_s": time.perf_counter() - t0,
                "file_results": file_results,
            })
            return

        # ---- 2) Kelompokkan per canonical absolute source path ----
        # OrderedDict = urutan kemunculan pertama (stabil & prediktabel).
        groups: "OrderedDict[str, list[tuple[int, dict]]]" = OrderedDict()
        for i, e in valid:
            canon = os.path.realpath(str(e["source"]))
            groups.setdefault(canon, []).append((i, e))

        # ---- 3) Deteksi KONFLIK per file (sel sama, nilai beda) ----
        # Entry terlibat konflik GAGAL (pesan menyebut kedua nilai);
        # entry tak terlibat di file yang sama tetap diproses.
        # Konflik terkait TRANSFER (sel sumber vs koreksi nilai / dua
        # transfer tujuan beda / nilai berubah sejak staging) dideteksi
        # ENGINE write_update_ops per-entry (dgn konteks file aktual) —
        # di sini hanya konflik nilai-hari klasik v2.22.0.
        group_updates: dict[str, list[tuple[int, dict]]] = {}
        for canon, members in groups.items():
            cell_map: dict[tuple[int, str], list[tuple[float, int]]] = {}
            for i, e in members:
                if str(e.get("op") or "update").lower() == "transfer":
                    continue  # transfer: konfliknya dicek engine (J.7-J.10)
                row = int(e["src_rows"][0])
                for day, val in (e["day_edits"] or {}).items():
                    try:
                        v = 0.0 if val is None else float(val)
                    except (TypeError, ValueError):
                        v = 0.0
                    cell_map.setdefault((row, str(day)), []).append((v, i))
            conflicted: set[int] = set()
            for (row, day), vals in cell_map.items():
                distinct = []
                for v, _i in vals:
                    if not any(abs(v - d) <= 1e-9 for d in distinct):
                        distinct.append(v)
                if len(distinct) > 1:
                    wants = "; ".join(
                        f"entry #{i + 1} minta {v:g}" for v, i in vals)
                    for _v, i in vals:
                        if i not in conflicted:
                            conflicted.add(i)
                            n_fail += 1
                            self.progress.emit(
                                i, False,
                                f"KONFLIK: baris #{row} hari {day} diminta "
                                f"nilai berbeda ({wants}). Hapus salah satu "
                                f"koreksi lalu ulangi — file TIDAK diubah.")
            keep = [(i, e) for i, e in members if i not in conflicted]
            if keep:
                group_updates[canon] = keep

        # ---- 4) Hitung agregat global (base/total utk payload) ----
        # v2.25.0 — MODE AMAN: entry transfer massal dgn e["atomic"]
        # (dari MassTransferDialog Mode Aman) membuat TRANSAKSI FILE ini
        # atomic — satu transfer gagal validasi → SELURUH transaksi file
        # dibatalkan (write_update_ops raise pra-tulis; tidak ada
        # setengah-transaksi, koreksi nilai lain di file ikut batal).
        per_file: list[tuple[str, list[tuple[int, dict]]]] = list(
            group_updates.items())
        merged_cache: dict[str, dict[int, dict[str, float]]] = {}
        transfers_cache: dict[str, list[dict]] = {}
        atomic_cache: dict[str, bool] = {}
        for canon, members in per_file:
            merged: dict[int, dict[str, float]] = {}
            transfers: list[dict] = []
            file_atomic = False
            for i, e in members:
                row = int(e["src_rows"][0])
                if str(e.get("op") or "update").lower() == "transfer":
                    days = {str(d): (0.0 if v is None else float(v))
                            for d, v in (e.get("days") or {}).items()}
                    transfers.append({
                        "src_row": row,
                        "ket_asal": str(e.get("ket_asal") or "").strip(),
                        "ket_tujuan": str(e.get("ket_tujuan") or "").strip(),
                        "days": days,
                        "target_row": e.get("target_row"),
                        "target_vals": e.get("target_vals") or None,
                        "entry_ref": i,
                    })
                    if e.get("atomic"):
                        file_atomic = True
                else:
                    for day, val in (e["day_edits"] or {}).items():
                        v = 0.0 if val is None else float(val)
                        merged.setdefault(row, {})[str(day)] = v
            merged_cache[canon] = merged
            transfers_cache[canon] = transfers
            atomic_cache[canon] = file_atomic
        total_files = len(per_file)
        total_rows_all = sum(
            len(m) for m in merged_cache.values()) + sum(
            len(t) * 2 for t in transfers_cache.values())
        total_cells_all = sum(
            sum(len(d) for d in m.values()) for m in merged_cache.values()
        ) + sum(
            sum(len(t["days"]) for t in ts) * 2
            for ts in transfers_cache.values())
        total_entries_all = len(todo)
        base_rows = 0
        base_cells = 0

        # ---- 5) Proses per file: SATU transaksi batch ----
        files_done = 0
        for fi, (canon, members) in enumerate(per_file):
            if self._cancel:
                cancelled = True
                break
            src_name = Path(canon).name
            merged = merged_cache[canon]
            transfers = transfers_cache[canon]
            updates = [{"src_row": r, "day_edits": dict(days)}
                       for r, days in sorted(merged.items())]
            rows_f = len(merged) + sum(len(t["days"]) for t in transfers)
            cells_f = (sum(len(d) for d in merged.values())
                       + sum(len(t["days"]) for t in transfers) * 2)
            fctx = {
                "current_file": src_name,
                "file_index": fi,
                "total_files": total_files,
                "processed_entries": n_ok + n_fail,
                "total_entries": total_entries_all,
                "base_rows": base_rows,
                "total_rows": total_rows_all,
                "base_cells": base_cells,
                "total_cells": total_cells_all,
            }
            idxs = [i for i, _e in members]
            try:
                if transfers:
                    # v2.23.0 — file dgn TRANSFER (murni atau campuran dgn
                    # koreksi nilai): SATU transaksi via engine umum.
                    # v2.25.0 — atomic (MODE AMAN) bila ada entry transfer
                    # massal yg menandai atomic (dialog Mode Aman).
                    result = write_update_ops(
                        canon, day_updates=updates, transfers=transfers,
                        progress_callback=self._emit_stage,
                        cancel_check=lambda: self._cancel,
                        logger=None, backup=False, file_context=fctx,
                        atomic=atomic_cache.get(canon, False))
                else:
                    # Jalur nilai murni — engine v2.22.0 (kontrak lama).
                    result = write_day_edits_batch(
                        canon, updates,
                        progress_callback=self._emit_stage,
                        cancel_check=lambda: self._cancel,
                        logger=None, backup=False, file_context=fctx)
                # Entry ditandai done HANYA setelah verifikasi final
                # (engine memverifikasi sebelum return — kontrak anti
                # sukses palsu).
                for i in idxs:
                    e = entries[i]
                    if str(e.get("op") or "update").lower() == "transfer":
                        continue  # transfer: ditandai via transfer_results
                    n_days = len(e.get("day_edits") or {})
                    row = e.get("src_rows", [None])[0]
                    self.progress.emit(
                        i, True,
                        f"{n_days} hari (baris #{row}) tersimpan & "
                        f"terverifikasi ({result['cells_written']} sel, "
                        f"{result['totals_updated']} TOTAL, "
                        f"{result['duration_s']:.1f}s).")
                    n_ok += 1
                # v2.23.0 — hasil per-entry TRANSFER (done/gagal jujur:
                # konflik J.7-J.10, no-op, baris tujuan ambigu, dst.).
                for tr_res in result.get("transfer_results", []):
                    i = tr_res.get("entry_ref")
                    if not isinstance(i, int) or not (
                            0 <= i < len(entries)):
                        continue
                    if tr_res.get("ok"):
                        n_ok += 1
                        if tr_res.get("noop"):
                            msg = ("No-op: nilai sumber 0 / duplikat — "
                                   "tidak ada yang perlu dipindahkan "
                                   "(file tidak diubah oleh entry ini).")
                        else:
                            tgt = tr_res.get("target_row")
                            tgt_txt = (f"baris #{tgt}" if tgt else "?")
                            if tr_res.get("new_row"):
                                tgt_txt = (f"BARIS BARU #{tgt} (dibuat "
                                           f"— identitas sama, KETERANGAN "
                                           f"tujuan)")
                            moved = tr_res.get("days_moved", 0)
                            msg = (f"Pindah Keterangan tersimpan & "
                                   f"terverifikasi: {moved} hari → "
                                   f"{tgt_txt} ({result['duration_s']:.1f}s).")
                        self.progress.emit(i, True, msg)
                    else:
                        n_fail += 1
                        self.progress.emit(
                            i, False,
                            str(tr_res.get("error") or "Transfer gagal."))
                n_tr_failed = sum(
                    1 for tr in result.get("transfer_results", [])
                    if not tr.get("ok"))
                # v2.23.1 (audit #10): ok file = ok ENGINE — jalur early-
                # return write_update_ops (semua entry invalid saat
                # VALIDATING / kolom identitas tak ada) TIDAK raise;
                # dulu file tetap dicatat ok=True → ringkasan "0 file
                # bermasalah" padahal semua entry gagal (sukses palsu
                # tingkat file; entry sendiri sudah jujur gagal).
                file_ok = bool(result.get("ok", True))
                file_results.append({
                    "file": src_name, "ok": file_ok,
                    "rows": result.get("rows_written", rows_f),
                    "cells": result.get("cells_written", cells_f),
                    "totals": result.get("totals_updated", 0),
                    "entries": len(idxs),
                    "error": "" if file_ok else (
                        "semua entry file ini gagal validasi (file tak "
                        "diubah — lihat kolom Status)"),
                    "rescue": "",
                    "transfers_ok": result.get("transfers_ok", 0),
                    "transfers_failed": n_tr_failed,
                    "rows_created": result.get("rows_created", 0),
                    "atomic": atomic_cache.get(canon, False),
                })
            except SourceWriteCancelled:
                cancelled = True
                # File ini GAGAL COMMIT (dibatalkan di checkpoint aman) —
                # entry-nya tetap 'pending' (bukan failed): bisa diproses
                # ulang. Jangan hitung sbg fail.
                self._emit_stage(self._stage_payload(
                    phase="CANCELLED", current_file=src_name,
                    file_index=fi, total_files=total_files,
                    processed_entries=n_ok + n_fail,
                    total_entries=total_entries_all,
                    processed_rows=base_rows, total_rows=total_rows_all,
                    processed_cells=base_cells, total_cells=total_cells_all,
                    message=f"Dibatalkan saat memproses '{src_name}' — "
                            f"file asli utuh, entry tetap pending."),
                force=True)
                break
            except SourceWriteError as exc:
                for i in idxs:
                    self.progress.emit(i, False, str(exc))
                n_fail += len(idxs)
                file_results.append({
                    "file": src_name, "ok": False, "rows": 0, "cells": 0,
                    "totals": 0, "entries": len(idxs), "error": str(exc),
                    "rescue": "",
                })
                # Fase FAILED utk file ini (file lain tetap diproses —
                # kontrak: gagal satu file tak menghentikan batch).
                self._emit_stage(self._stage_payload(
                    phase="FAILED", current_file=src_name,
                    file_index=fi, total_files=total_files,
                    processed_entries=n_ok + n_fail,
                    total_entries=total_entries_all,
                    processed_rows=base_rows, total_rows=total_rows_all,
                    processed_cells=base_cells, total_cells=total_cells_all,
                    message=f"GAGAL '{src_name}': "
                            f"{str(exc).splitlines()[0][:120]}"))
            except Exception as exc:  # noqa: BLE001 — error ke UI, bukan crash
                msg = f"{type(exc).__name__}: {exc}"
                for i in idxs:
                    self.progress.emit(i, False, msg)
                n_fail += len(idxs)
                file_results.append({
                    "file": src_name, "ok": False, "rows": 0, "cells": 0,
                    "totals": 0, "entries": len(idxs), "error": msg,
                    "rescue": "",
                })
                self._emit_stage(self._stage_payload(
                    phase="FAILED", current_file=src_name,
                    file_index=fi, total_files=total_files,
                    processed_entries=n_ok + n_fail,
                    total_entries=total_entries_all,
                    processed_rows=base_rows, total_rows=total_rows_all,
                    processed_cells=base_cells, total_cells=total_cells_all,
                    message=f"GAGAL '{src_name}': {msg[:120]}"))
            else:
                # v2.23.1 (audit #10): file early-return ok=False tak
                # menambah angka progres baris/sel (tak ada yg ditulis)
                # dan tak dihitung sbg file selesai.
                if result.get("ok", True):
                    base_rows += rows_f
                    base_cells += cells_f
                    files_done += 1

        duration = time.perf_counter() - t0
        files_failed = sum(1 for fr in file_results if not fr["ok"])
        n_transfers_ok = sum(fr.get("transfers_ok", 0)
                             for fr in file_results)
        n_transfers_failed = sum(fr.get("transfers_failed", 0)
                                  for fr in file_results)
        rows_created = sum(fr.get("rows_created", 0) for fr in file_results)
        if cancelled:
            self._emit_stage(self._stage_payload(
                phase="CANCELLED",
                processed_entries=n_ok + n_fail,
                total_entries=total_entries_all,
                processed_rows=base_rows, total_rows=total_rows_all,
                processed_cells=base_cells, total_cells=total_cells_all,
                percent=100.0,
                message=f"Batch DIBATALKAN — {n_ok} tersimpan, sisanya "
                        f"tetap pending (bisa diproses ulang)."),
                force=True)
        elif n_fail:
            # Terminal FAILED: ada kegagalan (parsial/total) — fase
            # terakhir BUKAN completed (anti sukses palsu).
            self._emit_stage(self._stage_payload(
                phase="FAILED",
                processed_entries=n_ok + n_fail,
                total_entries=total_entries_all,
                processed_rows=base_rows, total_rows=total_rows_all,
                processed_cells=base_cells, total_cells=total_cells_all,
                percent=100.0,
                message=f"Batch selesai DGN KEGAGALAN — {n_ok} tersimpan, "
                        f"{n_fail} gagal ({files_failed} file) dalam "
                        f"{duration:.1f}s. Lihat kolom Status / panel "
                        f"hasil."),
                force=True)
        else:
            self._emit_stage(self._stage_payload(
                phase="COMPLETED",
                processed_entries=n_ok + n_fail,
                total_entries=total_entries_all,
                processed_rows=base_rows, total_rows=total_rows_all,
                processed_cells=base_cells, total_cells=total_cells_all,
                percent=100.0,
                message=f"Batch selesai — {n_ok} operasi tersimpan "
                        f"({base_rows} baris, {base_cells} sel, "
                        f"{rows_created} baris baru) "
                        f"dalam {duration:.1f}s."),
                force=True)
        self.done.emit(n_ok, n_fail)
        self.summary.emit({
            "status": "cancelled" if cancelled else (
                "failed" if n_fail else "completed"),
            "files_processed": files_done,
            "files_failed": files_failed,
            "entries_ok": n_ok,
            "entries_failed": n_fail,
            "entries_pending": total_entries_all - n_ok - n_fail,
            "rows_written": base_rows,
            "cells_written": base_cells,
            "totals_updated": sum(fr.get("totals", 0) for fr in file_results),
            "transfers_ok": n_transfers_ok,
            "transfers_failed": n_transfers_failed,
            "rows_created": rows_created,
            "duration_s": duration,
            "file_results": file_results,
        })


class FolderScanWorker(QThread):
    """v2.17.2 — scan folder file .xlsx → gabung → temp .xlsx (background).

    Untuk opsi "Proses dari Folder" (permintaan user: folder DEVIASI WEEKLY
    berisi file bjmhas-style). Memanggil waste_anomaly.rekap_import
    .load_rekap_folder — scan .xlsx, deteksi sheet REKAP MENTAH (lenient —
    tanpa NAMA RESTO wajib), sintesis NAMA RESTO dari nama file bila kolom
    absen, gabung semua, tulis temp .xlsx.

    done → dict hasil load_rekap_folder (temp_path, files, rows_total,
    rows_per_file, synthesized, skipped). UI mengisi kolom workbook dgn
    temp_path lalu "Mulai Pipeline" (PipelineWorker) memprosesnya.
    failed → (pesan singkat, traceback). RekapImportError sudah ramah
    (pesan siap tampil); traceback kosong untuk kasus itu.

    Anti silent-error: file tanpa sheet REKAP MENTAH dicatat di
    result["skipped"] (bukan diam-dalam dibuang). NAMA RESTO disintesis
    dicatat di result["synthesized"] (transparan).
    """

    done = Signal(dict)
    failed = Signal(str, str)

    def __init__(self, folder_path: str, config: dict | None = None,
                 parent=None) -> None:
        super().__init__(parent)
        self._folder = str(folder_path)
        self._config = config if config is not None else load_config()
        self._cancel = False

    def cancel(self) -> None:
        """v2.18.0 audit (UI-2): batalkan scan — efektif ANTAR-FILE
        (pola HistoryWorker; dipakai closeEvent supaya close saat scan
        berjalan tidak menghancurkan QThread hidup → qFatal)."""
        self._cancel = True

    def run(self) -> None:
        try:
            result = load_rekap_folder(
                self._folder, self._config, logger=None,
                cancel_check=lambda: self._cancel)
            self.done.emit(result)
        except RekapImportError as e:
            self.failed.emit(str(e), "")
        except Exception as e:  # noqa: BLE001 — error ke UI, bukan crash thread
            self.failed.emit(f"{type(e).__name__}: {e}",
                             traceback.format_exc())
