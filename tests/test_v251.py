"""test_v251.py — v2.25.1 CRITICAL MASS TRANSFER MAPPING & ATOMIC SAFETY.

Regression test tiga perbaikan kritis (tiap bug direproduksi dulu oleh
perilaku lama v2.25.0, lalu dijepret oleh assertion baru):

  [A] STALE MAPPING (P1-A, ui/view_anomali.py) — pemetaan lama
      'Handling → Over Stock' tertinggal di _map_state saat asal
      diganti menjadi 'Over Stock' (tujuan kembali placeholder):
      _map_valid_for() masih True & _current_mappings() masih
      mengirim pemetaan basi → preview/staging memakai pemetaan yg
      TIDAK lagi tampil di dropdown. Fix: pilihan aktual widget =
      SATU-SATUNYA sumber kebenaran; pemetaan tak-valid DIHAPUS
      (pop) saat: placeholder asal / placeholder tujuan / asal
      diganti membuat tujuan lama tak valid / asal==tujuan.

  [B] MODE AMAN + TRANSFER AMBIGU (P1-B, ui/view_anomali.py) —
      preview memuat transfer ambigu (>1 baris tujuan) + Mode Aman
      masih mengizinkan staging entry valid → user tak sadar
      sebagian baris pilihannya tak ikut ditampung. Fix: Mode Aman +
      ambigu = tombol Tampung NONAKTIF + _on_ok() defensif menolak;
      Mode Parsial tetap boleh menampung transfer valid saja dgn
      pemberitahuan eksplisit.

  [C] ATOMIC GUARD KOLOM IDENTITAS (P1-C, source_writer.py) —
      _atomic_guard() dipanggil SEBELUM kegagalan kolom identitas
      tercatat (_terr) → Mode Aman lolos & day_update di workbook
      sama TETAP ditulis (partial write). Fix: catat kegagalan +
      tandai invalid DULU, baru guard → RAISE → file byte-identical.

Semua test dialog memakai interaksi widget AKTUAL (setCurrentText/
setCurrentIndex → signal Qt beneran), bukan memanggil fungsi internal
secara terisolasi. Konvensi & fixture mengikuti test_v250.py.
"""
from __future__ import annotations

import hashlib
import os
import sys
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl  # noqa: E402
import pandas as pd  # noqa: E402
import pytest  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

REPO = Path(__file__).resolve().parent.parent


def _qapp():
    from PySide6.QtWidgets import QApplication
    return QApplication.instance() or QApplication(sys.argv)


def _suppress_msgbox(monkeypatch):
    from PySide6.QtWidgets import QMessageBox
    SB = QMessageBox.StandardButton
    monkeypatch.setattr(QMessageBox, "information", lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "warning", lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "critical", lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **kw: SB.Yes)
    monkeypatch.setattr(QMessageBox, "exec", lambda *a, **kw: SB.Yes)


def _sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


# ============================================================
# FIXTURES (pola test_v250 + varian ambigu & 3-kategori)
# ============================================================

_DAY_COLS = list(range(1, 32))
WB_SD = "WASTE BAHAN"
SD_PKG = "PACKAGING"
R1 = "B.1041.BDGUKU"
# Kolom header fixture: 1=KATEGORI 2=SOURCE DATA 3=JENIS 4=STATUS
# 5=NAMA BARANG 6=KETERANGAN 7=PENYEBAB 8=SATUAN 9..39=hari 1..31
# 40=NAMA RESTO 41=PIC 42=TOTAL.
_COL_SD, _COL_JENIS, _COL_BARANG = 2, 3, 5
_COL_KET, _COL_SATUAN, _COL_RESTO = 6, 8, 40


def _make_wb(tmp_path, name="REKAP MENTAH_MASS.xlsx") -> Path:
    """Workbook sintetis (identik test_v250 — baseline bersama)."""
    p = tmp_path / name
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "REKAP MENTAH"
    ws.append(["KATEGORI", "SOURCE DATA", "JENIS", "STATUS", "NAMA BARANG",
               "KETERANGAN", "PENYEBAB", "SATUAN"] + _DAY_COLS
              + ["NAMA RESTO", "PIC", "TOTAL"])

    def row(r_no, src, ket, days, resto=R1, satuan="GR",
            barang="ADONAN PANGSIT"):
        vals = ["COM DEVIASI", src, "WASTE", "DEVIASI", barang, ket,
                f"{barang} Karena {ket}", satuan]
        vals += list(days) + [resto, "TEGAR", None]
        ws.append(vals)
        r = ws.max_row
        ws.cell(row=r, column=42).value = f"=SUM(I{r}:AM{r})"

    row(2, WB_SD, "Handling", [0] * 6 + [255, 100, 50] + [0] * 22)
    row(3, WB_SD, "Over Stock", [0] * 6 + [40, 20] + [0] * 23)
    row(4, WB_SD, "Handling", [0] * 4 + [3] * 3 + [0] * 24,
        satuan="KG", barang="SAUS")
    row(5, WB_SD, "Over Stock", [0] * 4 + [1] + [0] * 26,
        satuan="KG", barang="SAUS")
    row(6, SD_PKG, "Handling", [0] * 2 + [20, 12] + [0] * 27,
        satuan="PCS", barang="MINUMAN")
    row(7, SD_PKG, "Handling", [0] * 9 + [5] + [0] * 21,
        satuan="", barang="TANPA SATUAN BRG")
    row(8, SD_PKG, "Handling", [0] * 31, barang="KERTAS")
    wb.save(p)
    return p


def _make_df() -> pd.DataFrame:
    from waste_anomaly.rekap_import import SRC_ROW_COL
    rows = []

    def add(row_no, src, ket, days, resto=R1, satuan="GR",
            barang="ADONAN PANGSIT"):
        rec = {
            "SOURCE DATA": src, "JENIS": "WASTE", "NAMA BARANG": barang,
            "KETERANGAN": ket, "SATUAN": satuan, "NAMA RESTO": resto,
            "PIC": "TEGAR", "TOTAL": sum(days),
        }
        for d in range(1, 32):
            rec[str(d)] = days[d - 1] if d <= len(days) else 0
        rec[SRC_ROW_COL] = row_no
        rows.append(rec)

    add(2, WB_SD, "Handling", [0] * 6 + [255, 100, 50])
    add(3, WB_SD, "Over Stock", [0] * 6 + [40, 20])
    add(4, WB_SD, "Handling", [0] * 4 + [3, 3, 3], satuan="KG",
        barang="SAUS")
    add(5, WB_SD, "Over Stock", [0] * 4 + [1], satuan="KG",
        barang="SAUS")
    add(6, SD_PKG, "Handling", [0] * 2 + [20, 12], satuan="PCS",
        barang="MINUMAN")
    add(7, SD_PKG, "Handling", [0] * 9 + [5], satuan="",
        barang="TANPA SATUAN BRG")
    add(8, SD_PKG, "Handling", [0] * 31, barang="KERTAS")
    return pd.DataFrame(rows)


def _ctx(df, src_path):
    from ui.state import AppContext
    ctx = AppContext({})
    ctx.df = df
    ctx.summary = {"workbook_path": str(src_path)}
    return ctx


def _mk_dlg(tmp_path, df=None):
    from ui.view_anomali import MassTransferDialog
    p = _make_wb(tmp_path)
    df = df if df is not None else _make_df()
    ctx = _ctx(df, p)
    dlg = MassTransferDialog(ctx, parent=None)
    return dlg, ctx, p


# --- varian 3-kategori (asal lain tetap membuat tujuan lama valid) ---

def _make_wb3(tmp_path) -> tuple[Path, pd.DataFrame]:
    """Fixture 3-kategori utk P1-A (kategori 'Eksternal') + baris tujuan
    duplikat (ambigu #2: kandidat #3 & #10) + baris #7 dinol-kan agar
    preview memuat TEPAT 2 transfer valid (#4 SAUS, #6 MINUMAN) +
    1 ambigu (#2) — skenario spec §4."""
    p = _make_wb(tmp_path, "REKAP MENTAH_V251.xlsx")
    wb = openpyxl.load_workbook(p)
    ws = wb["REKAP MENTAH"]
    # #7 dinol-kan (h10 → 0) — bukan transfer (tanpa nilai).
    ws.cell(row=7, column=8 + 10).value = 0
    # #9 kategori ketiga (Eksternal) — ADONAN GR, h2=7.
    ws.append(["COM DEVIASI", WB_SD, "WASTE", "DEVIASI",
               "ADONAN PANGSIT", "Eksternal", "x", "GR"]
              + [0, 7] + [0] * 29 + [R1, "TEGAR", "=SUM(I9:AM9)"])
    # #10 duplikat identitas 'Over Stock' → #2 jadi ambigu.
    ws.append(["COM DEVIASI", WB_SD, "WASTE", "DEVIASI",
               "ADONAN PANGSIT", "Over Stock", "x", "GR"]
              + [0] * 31 + [R1, "TEGAR", "=SUM(I10:AM10)"])
    wb.save(p)
    wb.close()
    df = _make_df()
    df.loc[df["__SRC_ROW"] == 7, "10"] = 0  # #7 sinkron dgn workbook

    def extra(row_no, ket, days, satuan="GR", barang="ADONAN PANGSIT"):
        rec = {
            "SOURCE DATA": WB_SD, "JENIS": "WASTE", "NAMA BARANG": barang,
            "KETERANGAN": ket, "SATUAN": satuan, "NAMA RESTO": R1,
            "PIC": "TEGAR", "TOTAL": sum(days),
        }
        for d in range(1, 32):
            rec[str(d)] = days[d - 1] if d <= len(days) else 0
        rec["__SRC_ROW"] = row_no
        return rec

    df = pd.concat([df, pd.DataFrame([
        extra(9, "Eksternal", [0, 7] + [0] * 29),
        extra(10, "Over Stock", [0] * 31)])], ignore_index=True)
    return p, df


def _read_value_hdr(p: Path, r: int, day: int):
    """Baca nilai hari dr workbook yg kolom-kolomnya bisa bergeser
    (hapus kolom) — cari kolom hari dr header (baris 1)."""
    wb = openpyxl.load_workbook(p, data_only=True)
    ws = wb["REKAP MENTAH"]
    col = None
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if v is not None and str(v).strip() == str(day):
            col = c
            break
    out = ws.cell(row=r, column=col).value if col else None
    wb.close()
    return out


# ============================================================
# [A] P1-A — STALE MAPPING FIX (interaksi widget aktual)
# ============================================================

class TestStaleMappingFix:
    """P1-A: pilihan aktual widget = sumber kebenaran; pemetaan basi
    dihapus saat dropdown tak lagi merepresentasikannya."""

    def test_stale_mapping_dihapus_saat_asal_jadi_tujuan(self, tmp_path):
        """Skenario utama spec §3: Handling→Over Stock tersimpan; asal
        diganti ke Over Stock → tujuan placeholder; pemetaan lama
        DIHAPUS; _mappings_complete False; preview tetap boleh memuat
        SOURCE DATA lain yang masih valid, tanpa entry stale WB_SD."""
        _qapp()
        from ui.view_anomali import _PH_DATA
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            for i in range(dlg._map_table.rowCount()):
                dlg._map_table.cellWidget(i, 1).setCurrentText("Handling")
                dlg._map_table.cellWidget(i, 2).setCurrentText("Over Stock")
            # 1-2. mapping tersimpan.
            assert dlg._map_state[WB_SD] == ("Handling", "Over Stock")
            dlg._recompute()
            assert dlg._plan is not None  # preview hidup saat lengkap
            # 3. Ubah asal menjadi Over Stock (baris WB_SD).
            dlg._map_table.cellWidget(0, 1).setCurrentText("Over Stock")
            # 4. Tujuan kembali ke placeholder.
            tujuan_cb = dlg._map_table.cellWidget(0, 2)
            assert tujuan_cb.currentData() == _PH_DATA
            # 5. Pemetaan lama DIHAPUS dari _map_state (v2.25.0: masih
            #    tertinggal ('Handling','Over Stock') = BUG).
            assert WB_SD not in dlg._map_state
            assert not dlg._map_valid_for(WB_SD)
            # 6. _mappings_complete() False.
            assert not dlg._mappings_complete()
            # 7. Preview tetap memuat SD lain yang masih valid; mapping
            #    basi WB_SD tidak boleh muncul dalam rencana.
            dlg._recompute()
            assert dlg._plan is not None
            assert dlg._plan["stats"]["n_mappings"] == 1
            assert dlg._plan["entries"]
            assert {e["source_data"] for e in dlg._plan["entries"]} == {
                SD_PKG}
            assert dlg._preview.rowCount() > 0
            # 8. Tombol aktif untuk entry SD_PKG yang valid saja.
            assert dlg._btn_ok.isEnabled()
            # 9. _current_mappings() tidak mengirim mapping lama.
            maps = dlg._current_mappings()
            assert all(m["source_data"] != WB_SD for m in maps)
        finally:
            dlg.deleteLater()

    def test_placeholder_tujuan_menghapus_mapping(self, tmp_path):
        """User memilih placeholder tujuan SETELAH mapping valid →
        pilihan itu dihormati (tidak dikembalikan otomatis), pemetaan
        dihapus, mapping tak valid."""
        _qapp()
        from ui.view_anomali import _PH_DATA, _PH_KET_TUJUAN
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            dlg._map_table.cellWidget(0, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            assert dlg._map_state[WB_SD] == ("Handling", "Over Stock")
            # Pilih placeholder tujuan secara eksplisit.
            dlg._map_table.cellWidget(0, 2).setCurrentText(_PH_KET_TUJUAN)
            assert dlg._map_table.cellWidget(0, 2).currentData() == _PH_DATA
            assert WB_SD not in dlg._map_state
            assert not dlg._map_valid_for(WB_SD)
            assert dlg._current_mappings() == [] or all(
                m["source_data"] != WB_SD for m in dlg._current_mappings())
            assert not dlg._btn_ok.isEnabled()
        finally:
            dlg.deleteLater()

    def test_placeholder_asal_menghapus_mapping(self, tmp_path):
        """User memilih placeholder asal SETELAH mapping valid → pemetaan
        dihapus (tujuan lama boleh tampil tapi tak dipakai)."""
        _qapp()
        from ui.view_anomali import _PH_DATA, _PH_KET_ASAL
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            dlg._map_table.cellWidget(0, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            assert dlg._map_state[WB_SD] == ("Handling", "Over Stock")
            # Pilih placeholder asal.
            dlg._map_table.cellWidget(0, 1).setCurrentText(_PH_KET_ASAL)
            assert dlg._map_table.cellWidget(0, 1).currentData() == _PH_DATA
            assert WB_SD not in dlg._map_state
            assert not dlg._map_valid_for(WB_SD)
            assert not dlg._mappings_complete()
            assert not dlg._btn_ok.isEnabled()
        finally:
            dlg.deleteLater()

    def test_ganti_asal_tujuan_lama_tetap_valid_dipertahankan(
            self, tmp_path):
        """Asal diganti ke kategori LAIN (Eksternal) dgn tujuan lama yg
        tetap valid (Over Stock) → tujuan lama DIPERTAHANKAN (P1-A.D),
        pemetaan baru tersimpan, lengkap."""
        _qapp()
        p, df = _make_wb3(tmp_path)
        dlg = None
        try:
            from ui.view_anomali import MassTransferDialog
            ctx = _ctx(df, p)
            dlg = MassTransferDialog(ctx, parent=None)
            dlg._set_all_sd(True)
            dlg._map_table.cellWidget(0, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            # Ganti asal ke Eksternal — Over Stock tetap valid tujuan.
            dlg._map_table.cellWidget(0, 1).setCurrentText("Eksternal")
            assert dlg._map_table.cellWidget(0, 2).currentText() == \
                "Over Stock"
            assert dlg._map_state[WB_SD] == ("Eksternal", "Over Stock")
            assert dlg._map_valid_for(WB_SD)
            # Lengkap utk SD ini (SD kedua belum terisi).
            assert not dlg._mappings_complete()
        finally:
            if dlg is not None:
                dlg.deleteLater()

    def test_ganti_asal_menjadi_tujuan_lama_placeholder(self, tmp_path):
        """Asal diganti ke kategori yg SAMA dgn tujuan lama → tujuan
        kembali placeholder (bukan auto-pilih kategori pertama) +
        pemetaan dihapus (dipakai oleh skenario utama; varian 3-kategori
        memastikan jalur keep-logic tak salah menyimpan)."""
        _qapp()
        from ui.view_anomali import _PH_DATA
        p, df = _make_wb3(tmp_path)
        dlg = None
        try:
            from ui.view_anomali import MassTransferDialog
            ctx = _ctx(df, p)
            dlg = MassTransferDialog(ctx, parent=None)
            dlg._set_all_sd(True)
            dlg._map_table.cellWidget(0, 1).setCurrentText("Eksternal")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            assert dlg._map_state[WB_SD] == ("Eksternal", "Over Stock")
            # Asal → Over Stock (== tujuan lama) → placeholder + hapus.
            dlg._map_table.cellWidget(0, 1).setCurrentText("Over Stock")
            assert dlg._map_table.cellWidget(0, 2).currentData() == _PH_DATA
            assert WB_SD not in dlg._map_state
        finally:
            if dlg is not None:
                dlg.deleteLater()

    def test_mode_sama_mapping_invalid_tak_menghidupkan_lama(
            self, tmp_path):
        """Mode 'pemetaan sama utk semua SD': usaha pemetaan invalid
        (placeholder / asal==tujuan) TIDAK menyimpan & TIDAK
        menghidupkan kembali mapping lama yg sudah dihapus."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            # Mapping per-SD valid, lalu dibatalkan (asal → tujuan lama).
            dlg._map_table.cellWidget(0, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            dlg._map_table.cellWidget(0, 1).setCurrentText("Over Stock")
            assert WB_SD not in dlg._map_state
            # Aktifkan mode sama-mapping (combo reset placeholder).
            dlg._cb_same.setChecked(True)
            assert not dlg._mappings_complete()
            # Coba pemetaan invalid (asal == tujuan) → tak tersimpan.
            dlg._same_asal.setCurrentText("Handling")
            dlg._same_tujuan.setCurrentText("Handling")
            assert WB_SD not in dlg._map_state
            assert not dlg._mappings_complete()
            # Pemetaan VALID → tersimpan utk semua SD terpilih.
            dlg._same_tujuan.setCurrentText("Over Stock")
            assert dlg._mappings_complete()
            assert dlg._map_state[WB_SD] == ("Handling", "Over Stock")
            assert dlg._map_state[SD_PKG] == ("Handling", "Over Stock")
        finally:
            dlg.deleteLater()

    def test_pencarian_sd_tak_menghilangkan_mapping_valid(
            self, tmp_path):
        """Pencarian SOURCE DATA (tampilan saja) tidak membuang pemetaan
        valid — kontrak v2.24.1 #3 dipertahankan setelah fix P1-A."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            for i in range(dlg._map_table.rowCount()):
                dlg._map_table.cellWidget(i, 1).setCurrentText("Handling")
                dlg._map_table.cellWidget(i, 2).setCurrentText("Over Stock")
            dlg._sd_search.setText("WASTE")
            assert dlg._sd_list.item(1).isHidden()
            assert dlg._mappings_complete()
            maps_now = {m["source_data"] for m in dlg._current_mappings()}
            assert maps_now == {WB_SD, SD_PKG}
        finally:
            dlg.deleteLater()

    def test_mapping_valid_kembali_setelah_placeholder(self, tmp_path):
        """Setelah pemetaan dihapus (placeholder), memilih ulang asal &
        tujuan valid → tersimpan lagi & tombol aktif (fix tak membuat
        state 'nyangkut' tak bisa dipakai)."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            dlg._map_table.cellWidget(0, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            dlg._map_table.cellWidget(0, 1).setCurrentText("Over Stock")
            assert WB_SD not in dlg._map_state
            # Pilih ulang valid.
            dlg._map_table.cellWidget(0, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            assert dlg._map_state[WB_SD] == ("Handling", "Over Stock")
            assert dlg._map_valid_for(WB_SD)
        finally:
            dlg.deleteLater()

    def test_asal_tujuan_sama_dihapus_bukan_tersimpan(self, tmp_path):
        """Pemetaan asal==tujuan (normalisasi) dihapus, bukan dibiarkan
        tertinggal di _map_state (varian normalisasi spasi/huruf)."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            dlg._map_table.cellWidget(0, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            # Tujuan 'di-normalisasi sama' dgn asal baru.
            dlg._map_table.cellWidget(0, 1).setCurrentText("Over Stock")
            dlg._map_table.cellWidget(0, 2).setCurrentText(
                "  OVER   stock ")
            assert WB_SD not in dlg._map_state
            assert not dlg._map_valid_for(WB_SD)
        finally:
            dlg.deleteLater()


# ============================================================
# [B] P1-B — MODE AMAN MEMBLOKIR STAGING SAAT ADA AMBIGU
# ============================================================

def _mk_ambigu_dlg(tmp_path):
    """Dialog dgn preview: 2 transfer valid + 1 ambigu (baris #2;
    kandidat tujuan #3 & #10)."""
    from ui.view_anomali import MassTransferDialog
    p, df = _make_wb3(tmp_path)
    ctx = _ctx(df, p)
    dlg = MassTransferDialog(ctx, parent=None)
    dlg._set_all_sd(True)
    for i in range(dlg._map_table.rowCount()):
        dlg._map_table.cellWidget(i, 1).setCurrentText("Handling")
        dlg._map_table.cellWidget(i, 2).setCurrentText("Over Stock")
    dlg._recompute()
    return dlg, p


class TestModeAmanAmbiguBlock:
    def test_aman_ambigu_tombol_nonaktif_on_ok_kosong(self, tmp_path,
                                                     monkeypatch):
        """Mode Aman + preview (2 valid + 1 ambigu) → tombol Tampung
        NONAKTIF; _on_ok() defensif → TIDAK ada entry; pesan blokir
        menjelaskan jumlah ambigu."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, p = _mk_ambigu_dlg(tmp_path)
        try:
            st = dlg._plan["stats"]
            assert st["n_ambiguous"] == 1
            assert len(dlg._plan["entries"]) == 2  # 2 valid + 1 ambigu
            # Mode Aman default aktif.
            assert dlg._atomic_mode()
            assert not dlg._btn_ok.isEnabled()
            # Panggil _on_ok() secara defensif → tidak ada entry.
            dlg._on_ok()
            assert dlg.entries == []
            # Label preview menjelaskan blokir (jumlah + alasan).
            txt = dlg._lbl_prev.text()
            assert "MODE AMAN" in txt
            assert "1 transfer ambigu" in txt
            # Baris ambigu tetap TERLIHAT di preview (tidak disembunyikan).
            col4 = [dlg._preview.item(r, 4).text()
                    for r in range(dlg._preview.rowCount())]
            assert "⚠ DILEWAT" in col4
        finally:
            dlg.deleteLater()

    def test_parsial_ambigu_hanya_valid_masuk_staging(self, tmp_path,
                                                      monkeypatch):
        """Mode Parsial + ambigu → tombol aktif; hanya 2 transfer VALID
        masuk staging (atomic=False); 1 baris ambigu tetap dilaporkan."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, p = _mk_ambigu_dlg(tmp_path)
        try:
            dlg._rb_parsial.setChecked(True)
            assert dlg._btn_ok.isEnabled()
            dlg._on_ok()
            assert len(dlg.entries) == 2  # hanya transfer valid
            assert all(not e["atomic"] for e in dlg.entries)
            assert {e["src_rows"][0] for e in dlg.entries} == {4, 6}
            # 1 baris ambigu tetap dilaporkan (plan + preview).
            assert len(dlg._plan["ambiguous"]) == 1
            col4 = [dlg._preview.item(r, 4).text()
                    for r in range(dlg._preview.rowCount())]
            assert "⚠ DILEWAT" in col4
        finally:
            dlg.deleteLater()

    def test_semua_valid_aman_boleh_staging(self, tmp_path, monkeypatch):
        """Semua transfer valid (0 ambigu) → Mode Aman BOLEH staging."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            for i in range(dlg._map_table.rowCount()):
                dlg._map_table.cellWidget(i, 1).setCurrentText("Handling")
                dlg._map_table.cellWidget(i, 2).setCurrentText("Over Stock")
            dlg._recompute()
            assert dlg._plan["stats"]["n_ambiguous"] == 0
            assert dlg._atomic_mode()
            assert dlg._btn_ok.isEnabled()
            dlg._on_ok()
            assert len(dlg.entries) == 4
            assert all(e["atomic"] for e in dlg.entries)
        finally:
            dlg.deleteLater()

    def test_semua_ambigu_aman_blokir(self, tmp_path, monkeypatch):
        """Filter menyisakan HANYA baris ambigu (0 valid) → tombol tetap
        nonaktif + _on_ok defensif kosong."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, p = _mk_ambigu_dlg(tmp_path)
        try:
            dlg._flt_barang.setCurrentText("ADONAN PANGSIT")
            dlg._recompute()
            st = dlg._plan["stats"]
            assert st["n_ambiguous"] == 1
            assert len(dlg._plan["entries"]) == 0
            assert not dlg._btn_ok.isEnabled()
            dlg._on_ok()
            assert dlg.entries == []
        finally:
            dlg.deleteLater()

    def test_filter_hilangkan_ambigu_aman_bokeh_lagi(self, tmp_path,
                                                     monkeypatch):
        """Filter diubah sehingga ambiguitas HILANG → Mode Aman kembali
        boleh staging (jumlah ambigu dr plan TERKINI, bukan lama)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, p = _mk_ambigu_dlg(tmp_path)
        try:
            assert not dlg._btn_ok.isEnabled()  # masih ada ambigu
            dlg._flt_barang.setCurrentText("SAUS")
            dlg._recompute()
            assert dlg._plan["stats"]["n_ambiguous"] == 0
            assert dlg._btn_ok.isEnabled()  # ambigu hilang → boleh lagi
        finally:
            dlg.deleteLater()

    def test_filter_tambah_ambigu_aman_blokir_lagi(self, tmp_path,
                                                   monkeypatch):
        """Filter diubah sehingga ambiguitas BERTAMBAH → Mode Aman
        kembali memblokir staging."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, p = _mk_ambigu_dlg(tmp_path)
        try:
            dlg._flt_barang.setCurrentText("SAUS")
            dlg._recompute()
            assert dlg._btn_ok.isEnabled()  # 0 ambigu
            # Lepas filter → ambigu kembali muncul → blokir lagi.
            dlg._flt_barang.setCurrentText("(semua)")
            dlg._recompute()
            assert dlg._plan["stats"]["n_ambiguous"] == 1
            assert not dlg._btn_ok.isEnabled()
        finally:
            dlg.deleteLater()

    def test_ganti_mode_dinamis_aman_parsial_aman(self, tmp_path,
                                                  monkeypatch):
        """Aman (blokir) → Parsial (boleh) → Aman lagi (blokir lagi) —
        evaluasi ulang tombol SEKARANG saat mode berganti."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, p = _mk_ambigu_dlg(tmp_path)
        try:
            assert dlg._atomic_mode()
            assert not dlg._btn_ok.isEnabled()
            dlg._rb_parsial.setChecked(True)
            assert dlg._btn_ok.isEnabled()  # parsial + ambigu = boleh
            dlg._rb_aman.setChecked(True)
            assert not dlg._btn_ok.isEnabled()  # aman lagi = blokir lagi
        finally:
            dlg.deleteLater()

    def test_mode_sama_mapping_ikut_aturan_aman_ambigu(self, tmp_path,
                                                       monkeypatch):
        """Mode sama-mapping + ambigu → aturan sama: Mode Aman blokir,
        Mode Parsial boleh (valid saja)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, p = _mk_ambigu_dlg(tmp_path)
        try:
            dlg._cb_same.setChecked(True)
            dlg._same_asal.setCurrentText("Handling")
            dlg._same_tujuan.setCurrentText("Over Stock")
            dlg._recompute()
            assert dlg._plan["stats"]["n_ambiguous"] == 1
            assert dlg._atomic_mode()
            assert not dlg._btn_ok.isEnabled()
            dlg._rb_parsial.setChecked(True)
            assert dlg._btn_ok.isEnabled()
        finally:
            dlg.deleteLater()

    def test_parsial_konfirmasi_jujur_tentang_ambigu(self, tmp_path,
                                                     monkeypatch):
        """Mode Parsial + ambigu: pesan konfirmasi menyatakan EKSPLISIT
        bahwa hanya transfer VALID yg ditampung (bukan seluruh baris
        terpilih)."""
        _qapp()
        captured = {}
        from PySide6.QtWidgets import QMessageBox
        SB = QMessageBox.StandardButton

        def fake_exec(self):
            captured["text"] = self.text()
            return SB.Yes

        monkeypatch.setattr(QMessageBox, "exec", fake_exec)
        dlg, p = _mk_ambigu_dlg(tmp_path)
        try:
            dlg._rb_parsial.setChecked(True)
            dlg._on_ok()
            txt = captured.get("text", "")
            assert "transfer ambigu" in txt
            assert "TIDAK ikut diproses" in txt
            assert "HANYA 2 transfer VALID" in txt
        finally:
            dlg.deleteLater()


# ============================================================
# [C] P1-C — ATOMIC GUARD SAAT KOLOM IDENTITAS WORKBOOK HILANG
# ============================================================

_TR = [{"src_row": 2, "ket_asal": "Handling", "ket_tujuan": "Over Stock",
        "days": {"7": 255.0}, "target_row": None, "entry_ref": 0}]
_DU = [{"src_row": 4, "day_edits": {"5": 7.0}}]
# Baris 4 (SAUS KG) h5 asli = 3 → day edit ke 7 (baris BERBEDA dr
# transfer #2 — tanpa konflik input, kegagalan murni kolom identitas).


def _make_wb_missing(tmp_path, col_idx: int,
                     name="REKAP MENTAH_NOIDENT.xlsx") -> Path:
    """Workbook REKAP-MENTAH-like dgn SATU kolom dihapus (identitas
    transfer / KETERANGAN). Data hari 1-31 + TOTAL + KETERANGAN tetap
    ada; kolom terhapus menyebabkan write_update_ops gagal resolusi
    kolom identitas transfer."""
    p = _make_wb(tmp_path, name)
    wb = openpyxl.load_workbook(p)
    ws = wb["REKAP MENTAH"]
    ws.delete_cols(col_idx)
    wb.save(p)
    wb.close()
    return p


class TestAtomicGuardMissingColumns:
    """P1-C: kolom identitas hilang → Mode Aman RAISE + file
    byte-identical (tidak partial write); Mode Parsial melaporkan
    transfer gagal + day update valid tetap diproses.

    Catatan kolom JENIS / NAMA BARANG / NAMA RESTO: schema deteksi
    sheet rekap (strict: NAMA RESTO + JENIS + NAMA BARANG + ≥3 hari)
    menuntut ketiganya — menghapus salah satunya membuat resolusi sheet
    gagal LEBIH AWAL (SourceWriteError pra-tulis). Test utk ketiganya
    menjepret INVARIANT Mode Aman yg sama: RAISE + file byte-identical
    + day update tidak tersimpan (tak ada partial write)."""

    def _assert_aman_blocks(self, tmp_path, col_idx, col_name,
                            expect_mode_aman=True):
        from waste_anomaly.source_writer import (
            SourceWriteError, write_update_ops)
        p = _make_wb_missing(tmp_path, col_idx,
                             f"REKAP MENTAH_AMAN_{col_name}.xlsx")
        before = _sha(p)
        with pytest.raises(SourceWriteError) as ei:
            write_update_ops(str(p), day_updates=_DU, transfers=_TR,
                             atomic=True)
        msg = str(ei.value)
        if expect_mode_aman:
            # Jalur cek kolom identitas dlm write_update_ops — pesan
            # MODE AMAN + pembatalan transaksi menyeluruh + kolom busi.
            assert "MODE AMAN" in msg, msg
            assert "DIBATALKAN" in msg
            assert col_name in msg
        else:
            # Jalur resolusi sheet (schema strict) — gagal pra-tulis.
            assert "resolve sheet" in msg or "Sheet" in msg, msg
        # File asli TERBUKTI byte-identical (SHA256 sama).
        assert _sha(p) == before
        # Day update TIDAK ikut tersimpan (partial write dilarang).
        assert _read_value_hdr(p, 4, 5) == 3
        return p

    def test_aman_source_data_hilang(self, tmp_path):
        """Skenario utama spec §5: kolom SOURCE DATA dihapus → cek
        kolom identitas transfer → RAISE MODE AMAN + file utuh."""
        self._assert_aman_blocks(tmp_path, _COL_SD, "SOURCE DATA")

    def test_aman_keterangan_hilang(self, tmp_path):
        self._assert_aman_blocks(tmp_path, _COL_KET, "KETERANGAN")

    def test_aman_satuan_hilang(self, tmp_path):
        self._assert_aman_blocks(tmp_path, _COL_SATUAN, "SATUAN")

    def test_aman_nama_barang_hilang(self, tmp_path):
        """NAMA BARANG dihapus → resolusi sheet gagal pra-tulis →
        invariant Mode Aman tetap: raise + byte-identical + tanpa
        partial write."""
        self._assert_aman_blocks(tmp_path, _COL_BARANG, "NAMA BARANG",
                                 expect_mode_aman=False)

    def test_aman_nama_resto_hilang(self, tmp_path):
        self._assert_aman_blocks(tmp_path, _COL_RESTO, "NAMA RESTO",
                                 expect_mode_aman=False)

    def test_aman_jenis_hilang(self, tmp_path):
        self._assert_aman_blocks(tmp_path, _COL_JENIS, "JENIS",
                                 expect_mode_aman=False)

    def test_parsial_kolom_identitas_hilang(self, tmp_path):
        """Mode Parsial: transfer gagal DILAPORKAN per-entry (kolom
        hilang disebut); update nilai valid tetap diproses sesuai
        kontrak; file tak korup."""
        from waste_anomaly.source_writer import write_update_ops
        p = _make_wb_missing(tmp_path, _COL_SD,
                              "REKAP MENTAH_PARSIAL_SD.xlsx")
        res = write_update_ops(str(p), day_updates=_DU, transfers=_TR,
                               atomic=False)
        assert res["ok"] is True  # file-level: day update diproses
        assert res["transfers_failed"] == 1
        tr_bad = [t for t in res["transfer_results"] if not t["ok"]]
        assert len(tr_bad) == 1
        assert "SOURCE DATA" in tr_bad[0]["error"]
        # Day update valid TERTULIS (baris 4 h5: 3 → 7).
        assert _read_value_hdr(p, 4, 5) == 7
        # File tidak korup — bisa dibuka & hari sumber tak tersentuh
        # oleh transfer yg gagal.
        assert _read_value_hdr(p, 2, 7) == 255

    def test_parsial_keterangan_hilang(self, tmp_path):
        """Mode Parsial, kolom KETERANGAN hilang — kontrak sama."""
        from waste_anomaly.source_writer import write_update_ops
        p = _make_wb_missing(tmp_path, _COL_KET,
                              "REKAP MENTAH_PARSIAL_KET.xlsx")
        res = write_update_ops(str(p), day_updates=_DU, transfers=_TR,
                               atomic=False)
        assert res["transfers_failed"] == 1
        assert any("KETERANGAN" in t["error"]
                   for t in res["transfer_results"] if not t["ok"])
        assert _read_value_hdr(p, 4, 5) == 7

    def test_pure_day_update_tak_terdampak(self, tmp_path):
        """Jalur nilai murni (tanpa transfer) + kolom identitas hilang
        → tetap diproses normal (kontrak v2.22.0 dijaga)."""
        from waste_anomaly.source_writer import write_update_ops
        p = _make_wb_missing(tmp_path, _COL_SD,
                              "REKAP MENTAH_PURE_SD.xlsx")
        res = write_update_ops(str(p), day_updates=_DU, transfers=[],
                               atomic=True)
        assert res["ok"] is True
        assert _read_value_hdr(p, 4, 5) == 7


class TestAtomicGuardWorkerLevel:
    """Audit §6: Mode Aman diteruskan sampai writer — worker melaporkan
    seluruh file gagal + entry gagal (tetap di staging utk retry) saat
    kolom identitas hilang; file byte-identical."""

    def _run(self, entries):
        from ui.workers import BatchUpdateWorker
        w = BatchUpdateWorker(entries, parent=None)
        out = {"progress": [], "summary": None, "done": None}
        w.progress.connect(lambda i, ok, m: out["progress"].append(
            (i, ok, m)))
        w.summary.connect(lambda s: out.update(summary=s))
        w.done.connect(lambda ok, fail: out.update(done=(ok, fail)))
        w.run()
        w.wait(0)
        for i, ok, msg in out["progress"]:
            if 0 <= i < len(entries):
                entries[i]["status"] = "done" if ok else "failed"
                entries[i]["error"] = None if ok else msg
        return out

    def test_worker_aman_kolom_identitas_hilang(self, tmp_path):
        """Worker + Mode Aman + kolom SOURCE DATA hilang: file gagal,
        semua entry failed (retry-able), file byte-identical."""
        from ui.view_anomali import build_mass_transfer_plan
        p = _make_wb_missing(tmp_path, _COL_SD,
                             "REKAP MENTAH_WK_SD.xlsx")
        df = _make_df()  # df tetap punya kolom (staging dibuat normal)
        plan = build_mass_transfer_plan(
            df, str(p), [
                {"source_data": WB_SD, "ket_asal": "Handling",
                 "ket_tujuan": "Over Stock"},
                {"source_data": SD_PKG, "ket_asal": "Handling",
                 "ket_tujuan": "Over Stock"},
            ])
        assert not plan["error"]
        entries = [dict(e, atomic=True) for e in plan["entries"]]
        before = _sha(p)
        out = self._run(entries)
        done, fail = out["done"]
        assert done == 0
        assert fail == len(entries)
        sm = out["summary"]
        assert sm["files_failed"] == 1
        msgs = [m for (i, ok, m) in out["progress"] if not ok]
        assert any("MODE AMAN" in m for m in msgs)
        assert any("SOURCE DATA" in m for m in msgs)
        assert _sha(p) == before
        assert all(e["status"] == "failed" for e in entries)
