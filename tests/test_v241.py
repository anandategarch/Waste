"""test_v241.py — v2.24.1 DEEP AUDIT FIX (regresi 4 bug fitur massal).

Audit dalam menyeluruh fitur v2.24.0 menemukan 4 bug (2 kritikal —
semua direproduksi LIVE offscreen sebelum diperbaiki):

  [1] KRITIKAL — AllRowsStageDialog: QTableWidget(0, …) + setCellWidget
      TANPA insertRow → Qt diam-diam DROP semua widget → tabel tampil
      KOSONG (dialog "Semua Baris yang Cocok" tak terpakai).
  [2] KRITIKAL — MassTransferDialog pemetaan-sama: _refill_same_tujuan
      clear()/addItems() tanpa blockSignals → currentIndexChanged
      REENTRANT → rekursi tak terbatas (RecursionError tersapu Qt,
      dialog beku) + refill saat user memilih TUJUAN me-reset pilihan.
  [3] _selected_sds() memfilter item isHidden() → pencarian SOURCE DATA
      membuang centangan tersembunyi SENYAP dari pemetaan (transfer
      parsial tanpa sepengetahuan user — janji tooltip "tampilan saja,
      pemilihan tak berubah" dilanggar).
  [4] build_mass_transfer_plan mengiterasi df.index[mask] tanpa dedup
      __SRC_ROW → dua baris dataset ber-__SRC_ROW sama membuat entry
      ganda (nilai dihitung 2× di preview).
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pandas as pd  # noqa: E402
import pytest  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

REPO = Path(__file__).resolve().parent.parent


def _qapp():
    from PySide6.QtWidgets import QApplication
    return QApplication.instance() or QApplication(sys.argv)


# ============================================================
# Fixture sintetis (pola test_v240 — lokal, tanpa import silang)
# ============================================================

WB_SD = "WASTE BAHAN"
SD_PKG = "PACKAGING"


def _ctx_df(dup_src_row=False) -> pd.DataFrame:
    """df sinkron workbook sintetis (pola _make_ctx_df test_v240).

    dup_src_row=True → __SRC_ROW #2 muncul DUA kali di dataset (anomali
    loader/merge — utk uji dedup plan, bug #4).
    """
    from waste_anomaly.rekap_import import SRC_ROW_COL
    rows = []

    def add(row_no, src, ket, days, resto="R1", jenis="WASTE",
            satuan="GR", barang="AYAM FILET"):
        rec = {
            "SOURCE DATA": src, "JENIS": jenis, "NAMA BARANG": barang,
            "KETERANGAN": ket, "SATUAN": satuan, "NAMA RESTO": resto,
            "TOTAL": sum(days),
        }
        for d in range(1, 32):
            rec[str(d)] = days[d - 1] if d <= len(days) else 0
        rec[SRC_ROW_COL] = row_no
        rows.append(rec)

    add(2, WB_SD, "Handling", [100, 0, 30])            # sumber (R1)
    add(3, WB_SD, "Over Stock", [0] * 31)              # target R1
    add(4, SD_PKG, "Handling", [0, 50, 0, 0, 20])     # sumber PKG
    add(5, SD_PKG, "Over Stock", [0, 10])              # target PKG
    add(6, SD_PKG, "Cancel Nota", [0] * 31)
    add(7, WB_SD, "Handling", [0, 0, 0, 40])
    add(9, WB_SD, "Over Stock", [0] * 31, resto="R2")
    if dup_src_row:
        add(2, WB_SD, "Handling", [100, 0, 30])        # __SRC_ROW #2 dup
    return pd.DataFrame(rows)


def _ctx(df, src_path="/tmp/REKAP MENTAH_SD.xlsx"):
    from ui.state import AppContext
    ctx = AppContext({})
    ctx.df = df
    ctx.summary = {"workbook_path": str(src_path)}
    return ctx


def _mk_mass_dialog(tmp_path, df=None):
    """MassTransferDialog siap pakai (ctx + summary workbook_path)."""
    from ui.view_anomali import MassTransferDialog
    df = df if df is not None else _ctx_df()
    p = tmp_path / "REKAP MENTAH_SD.xlsx"
    p.write_bytes(b"")  # path ada (engine tak dipanggil di test UI)
    ctx = _ctx(df, p)
    dlg = MassTransferDialog(ctx, parent=None)
    return dlg


# ============================================================
# [1] AllRowsStageDialog — tabel tampil + widget terpasang
# ============================================================

class TestAllRowsTableVisible:
    def test_tabel_menampilkan_baris_dan_widget(self, tmp_path):
        """BUG #1: tabel berisi N baris + checkbox/spin BENAR-BENAR
        terpasang di sel (dulu: setCellWidget di-drop senyap → tabel
        kosong, dialog tak terpakai)."""
        _qapp()
        from ui.state import AppContext
        from ui.view_anomali import AllRowsStageDialog
        ctx = AppContext({})
        member_vals = {10: {"5": 40.0}, 12: {"5": 35.0},
                       15: {"5": 25.0}}
        dlg = AllRowsStageDialog(
            ctx, str(tmp_path / "A.xlsx"), [10, 12, 15], member_vals,
            ["5"], jenis="WASTE", barang="AYAM", resto="R1",
            keterangan="Handling")
        try:
            # Tabel menampilkan SATU baris per sumber (dulu rowCount=0).
            assert dlg._table.rowCount() == 3
            # Widget terpasang di sel & IDENTIK dgn dict internal —
            # interaksi lewat TABEL (jalur user nyata) bekerja.
            from PySide6.QtWidgets import QCheckBox, QDoubleSpinBox
            for i, r in enumerate((10, 12, 15)):
                cw = dlg._table.cellWidget(i, 0)
                assert isinstance(cw, QCheckBox), \
                    f"checkbox baris #{r} tak terpasang di sel"
                sw = dlg._table.cellWidget(i, 2)
                assert sw is dlg._spins[r]["5"], \
                    f"spin baris #{r} tak identik dgn dict internal"
                assert isinstance(sw, QDoubleSpinBox)
            # Nilai aktual per baris tampil di tabel.
            assert dlg._table.cellWidget(0, 2).value() == 40.0
            assert dlg._table.cellWidget(2, 2).value() == 25.0
            # Koreksi lewat WIDGET TABEL → entry staging benar.
            dlg._table.cellWidget(0, 2).setValue(55.0)
            entries = dlg._build_entries()
            assert len(entries) == 1
            assert entries[0]["src_rows"] == [10]
            assert entries[0]["day_edits"] == {"5": 55.0}
            assert entries[0]["day_orig"] == {"5": 40.0}
        finally:
            dlg.deleteLater()


# ============================================================
# [2] MassTransferDialog — pemetaan-sama tanpa rekursi
# ============================================================

class TestSameMappingNoRecursion:
    def test_ganti_asal_tidak_rekursi_dan_pilihan_tetap(self, tmp_path):
        """BUG #2: ganti combo ASAL dulu memicu rekursi bolak-balik
        (RecursionError + dialog beku) & me-reset pilihan tujuan."""
        _qapp()
        dlg = _mk_mass_dialog(tmp_path)
        try:
            dlg._set_all_sd(True)
            dlg._cb_same.setChecked(True)
            # Pilih tujuan eksplisit (bukan default pertama).
            idx_tujuan = 1 if dlg._same_tujuan.count() > 1 else 0
            dlg._same_tujuan.setCurrentIndex(idx_tujuan)
            pilihan = dlg._same_tujuan.currentText()
            assert pilihan
            # Hitung refill — dulu ratusan (rekursi) / RecursionError.
            calls = {"n": 0}
            orig = dlg._refill_same_tujuan

            def counting():
                calls["n"] += 1
                orig()
            dlg._refill_same_tujuan = counting
            dlg._same_asal.setCurrentIndex(1)  # user ganti asal via UI
            # Refill SAH: 1× langsung + 1× pemeliharaan _sync_same_combos
            # (dgn blockSignals) — dulu: ratusan (rekursi bolak-balik).
            assert calls["n"] <= 4, \
                f"_refill_same_tujuan terpanggil {calls['n']}× — masih " \
                f"rekursif (dulu ratusan)"
            # Pilihan tujuan DIPERTAHANKAN bila masih valid utk asal baru.
            after = dlg._same_tujuan.currentText()
            assert after, "tujuan tak boleh kosong setelah refill"
            assert (after == pilihan
                    or dlg._same_asal.currentText() == pilihan), \
                "pilihan tujuan user ter-reset diam-diam"
        finally:
            dlg.deleteLater()

    def test_ganti_tujuan_tidak_direset_handler(self, tmp_path):
        """BUG #2b: sinyal dari combo TUJUAN tidak memicu refill-
        reentrancy — pilihan user TIDAK direset ke item pertama oleh
        handler. (Refill pemeliharaan _sync_same_combos masih boleh
        terjadi — ia memasang kembali nilai yg BARU user pilih.)"""
        _qapp()
        dlg = _mk_mass_dialog(tmp_path)
        try:
            dlg._set_all_sd(True)
            dlg._cb_same.setChecked(True)
            # User mengubah TUJUAN — pilihan HARUS tetap di tempatnya.
            dlg._same_tujuan.setCurrentIndex(1)
            chosen = dlg._same_tujuan.currentText()
            assert chosen and chosen == dlg._same_tujuan.itemText(1), \
                "pilihan tujuan user ter-reset oleh handler"
            # Tidak ada badai refill (rekursi) — refill dlm batas wajar.
            calls = {"n": 0}
            orig = dlg._refill_same_tujuan

            def counting():
                calls["n"] += 1
                orig()
            dlg._refill_same_tujuan = counting
            dlg._same_tujuan.setCurrentIndex(0)
            assert calls["n"] <= 2, \
                f"perubahan TUJUAN memicu {calls['n']}× refill — " \
                f"badai refill (dulu ratusan via rekursi)"
            assert dlg._same_tujuan.currentText() == \
                dlg._same_tujuan.itemText(0), \
                "pilihan tujuan terakhir user tak dipertahankan"
        finally:
            dlg.deleteLater()


# ============================================================
# [3] Pencarian SOURCE DATA — tampilan saja, pilihan tetap
# ============================================================

class TestSearchKeepsSelection:
    def test_pencarian_tidak_membuang_pilihan(self, tmp_path):
        """BUG #3: item tersembunyi pencarian TIDAK boleh hilang dari
        _selected_sds/_current_mappings (dulu: PACKAGING dibuang senyap
        saat cari 'WASTE' → transfer parsial tanpa sepengetahuan)."""
        _qapp()
        dlg = _mk_mass_dialog(tmp_path)
        try:
            dlg._set_all_sd(True)  # WASTE BAHAN + PACKAGING
            assert set(dlg._selected_sds()) == {WB_SD, SD_PKG}
            # Isi pemetaan kedua SD dulu (state disimpan).
            for i in range(dlg._map_table.rowCount()):
                dlg._map_table.cellWidget(i, 1).setCurrentText("Handling")
                dlg._map_table.cellWidget(i, 2).setCurrentText("Over Stock")
            # Cari → PACKAGING tersembunyi tapi TETAP terpilih.
            dlg._sd_search.setText("WASTE")
            assert dlg._sd_list.item(1).isHidden(), \
                "item PACKAGING harus tersembunyi oleh pencarian"
            assert set(dlg._selected_sds()) == {WB_SD, SD_PKG}, \
                "pilihan tersembunyi dibuang senyap (bug #3)"
            maps_now = {m["source_data"]
                        for m in dlg._current_mappings()}
            assert maps_now == {WB_SD, SD_PKG}, \
                f"pemetaan kehilangan SD senyap: {maps_now}"
            # Bersihkan pencarian → tetap utuh.
            dlg._sd_search.setText("")
            assert set(dlg._selected_sds()) == {WB_SD, SD_PKG}
        finally:
            dlg.deleteLater()


# ============================================================
# [4] build_mass_transfer_plan — dedup __SRC_ROW duplikat
# ============================================================

class TestPlanDedupSrcRow:
    def test_duplikat_src_row_diproses_sekali(self):
        """BUG #4: dua baris dataset ber-__SRC_ROW sama → SATU entry
        transfer (dulu: dua entry identik — nilai dihitung 2×)."""
        from ui.view_anomali import build_mass_transfer_plan
        df = _ctx_df(dup_src_row=True)
        assert (df["__SRC_ROW"] == 2).sum() == 2  # duplikat nyata
        plan = build_mass_transfer_plan(
            df, "/tmp/REKAP MENTAH_SD.xlsx",
            [{"source_data": WB_SD, "ket_asal": "Handling",
              "ket_tujuan": "Over Stock"}])
        assert plan["error"] is None
        rows_2 = [e for e in plan["entries"] if e["src_rows"] == [2]]
        assert len(rows_2) == 1, \
            f"baris #2 diproses {len(rows_2)}× — harus sekali (bug #4)"
        # Nilai sumber TIDAK digandakan oleh duplikat dataset.
        assert rows_2[0]["days"] == {"1": 100.0, "3": 30.0}
        # Duplikat dilaporkan jujur (bukan senyap).
        dup_skips = [s for s in plan["skipped"]
                     if s.get("src_row") == 2
                     and "duplikat" in str(s.get("alasan", "")).lower()]
        assert dup_skips, "duplikat __SRC_ROW tak dilaporkan ke skipped"
        # Statistik transfer jujur: #2 sekali (nilai 130), #7 sekali.
        assert plan["stats"]["n_transfers"] == 2
        assert plan["stats"]["total_value"] == 130.0 + 40.0


# ============================================================
# VERSI — sinkronisasi v2.24.1
# ============================================================

class TestVersi241:
    def test_versi_241_sinkron(self):
        """Versi 2.24.1 sinkron semua situs (konvensi repo)."""
        import json
        from ui.shared import APP_VERSION
        from waste_anomaly import __version__
        cfg = json.loads((REPO / "waste_anomaly" / "config.json").read_text(
            encoding="utf-8"))
        assert APP_VERSION == __version__ == cfg.get("version") == "2.24.1"
        bat = (REPO / "MULAI.bat").read_text(encoding="utf-8")
        assert "v2.24.1" in bat
        readme = (REPO / "README.md").read_text(encoding="utf-8")
        assert "**v2.24.1**" in readme
