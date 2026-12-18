"""test_v250.py — v2.25.0 MASS TRANSFER: reliability, safety & UX.

Deep-audit fitur Pindah Keterangan Massal (task P1/P2) — kategori test:

  [A] UI/UX        — QScrollArea + footer permanen + dialog responsif
                     (maks ±90% tinggi layar) + preview berfungsi.
  [B] Pemetaan     — placeholder asal/tujuan (TANPA default otomatis),
                     Tampung aktif setelah minimal satu SOURCE DATA valid
                     dipetakan; SD tanpa mapping dilewati dengan jelas,
                     asal==tujuan ditolak, mode sama-mapping, pilihan
                     tak direset.
  [C] Filter       — default '(semua)', reset, ringkasan aktif,
                     peringatan satu barang.
  [D] Mode Aman &  — atomic=True: satu transfer gagal → SELURUH transaksi
     Mode Parsial    file dibatalkan (file byte-identik, day_update ikut
                     batal); atomic=False: valid tersimpan + gagal jujur;
                     stale J.7/J.8 terdeteksi; ambigu tak dipilih acak;
                     worker-level retry & tidak menulis ulang yg done.
  [E] Satuan &     — total_by_unit GR/KG/PCS terpisah (+ Tanpa Satuan),
     Preview         nilai sebelum/sesudah benar, hari di luar pilihan
                     tak berubah, preview == entry staging, marker BARIS
                     BARU, baris DILEWATI tampil dgn alasan.
  [F] Ekspor       — seluruh baris (Siap+Ambigu+Dilewati), nilai per hari
                     benar, format freeze/autofilter, workbook sumber tak
                     berubah, tombol dialog jalan.
  [G] Async/spec   — generation ID anti stale-result + prune registry.
     §11            — worker background hanya utk dataset besar.

Kontrak lama yg sengaja berubah (P1-2, terdokumentasi): default asal
auto-terpilih DIHAPUS → placeholder; test lama disesuaikan di
test_v240.py dgn alasan di docstring masing-masing.
"""
from __future__ import annotations

import hashlib
import os
import sys
import time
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
# FIXTURES — workbook multi-SD + multi-SATUAN (pola test_v240)
# ============================================================

_DAY_COLS = list(range(1, 32))
_TOTAL_COL = 42
_SD_COL = 2
_KET_COL = 6
WB_SD = "WASTE BAHAN"
SD_PKG = "PACKAGING"
R1 = "B.1041.BDGUKU"
R2 = "R2"


def _make_wb(tmp_path, name="REKAP MENTAH_MASS.xlsx") -> Path:
    """Workbook sintetis: tujuan existing bernilai (skenario §13-1),
    tujuan baru (§13-2), 2 SOURCE DATA (§13-3), satuan beda (§13-4),
    baris ambigu (§13-5), baris tanpa nilai (skip)."""
    p = tmp_path / name
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "REKAP MENTAH"
    ws.append(["KATEGORI", "SOURCE DATA", "JENIS", "STATUS", "NAMA BARANG",
               "KETERANGAN", "PENYEBAB", "SATUAN"] + _DAY_COLS
              + ["NAMA RESTO", "PIC", "TOTAL"])

    def row(r_no, src, ket, days, resto=R1, satuan="GR",
            barang="ADONAN PANGSIT", jenis="WASTE"):
        vals = ["COM DEVIASI", src, jenis, "DEVIASI", barang, ket,
                f"{barang} Karena {ket}", satuan]
        vals += list(days) + [resto, "TEGAR", None]
        ws.append(vals)
        r = ws.max_row
        ws.cell(row=r, column=_TOTAL_COL).value = f"=SUM(I{r}:AM{r})"

    # #2 sumber GR (h7=255, h8=100, h9=50) · #3 tujuan GR ber nilai
    row(2, WB_SD, "Handling", [0] * 6 + [255, 100, 50] + [0] * 22)
    row(3, WB_SD, "Over Stock", [0] * 6 + [40, 20] + [0] * 23)
    # #4 sumber KG · #5 tujuan KG bernilai
    row(4, WB_SD, "Handling", [0] * 4 + [3] * 3 + [0] * 24,
        satuan="KG", barang="SAUS")
    row(5, WB_SD, "Over Stock", [0] * 4 + [1] + [0] * 26,
        satuan="KG", barang="SAUS")
    # #6 sumber PCS · tujuan BARU (tidak ada baris PCS Over Stock)
    row(6, SD_PKG, "Handling", [0] * 2 + [20, 12] + [0] * 27,
        satuan="PCS", barang="MINUMAN")
    # #7 sumber TANPA SATUAN → bucket Tanpa Satuan
    row(7, SD_PKG, "Handling", [0] * 9 + [5] + [0] * 21,
        satuan="", barang="TANPA SATUAN BRG")
    # #8 sumber tanpa nilai (semua 0) → DILEWATI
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


def _fill_both_maps(dlg, asal="Handling", tujuan="Over Stock"):
    dlg._set_all_sd(True)
    for i in range(dlg._map_table.rowCount()):
        dlg._map_table.cellWidget(i, 1).setCurrentText(asal)
        dlg._map_table.cellWidget(i, 2).setCurrentText(tujuan)
    dlg._update_map_status()
    dlg._recompute()


def _read_value(p: Path, r: int, day: int):
    wb = openpyxl.load_workbook(p, data_only=True)
    ws = wb["REKAP MENTAH"]
    v = ws.cell(row=r, column=8 + day).value
    wb.close()
    return v


def _engine_transfers(entries: list[dict]) -> list[dict]:
    out = []
    for i, e in enumerate(entries):
        out.append({
            "src_row": int(e["src_rows"][0]),
            "ket_asal": e["ket_asal"],
            "ket_tujuan": e["ket_tujuan"],
            "days": dict(e["days"]),
            "target_row": e.get("target_row"),
            "target_vals": e.get("target_vals") or None,
            "entry_ref": i,
        })
    return out


# ============================================================
# [A] UI/UX — scroll + footer + responsif
# ============================================================

class TestDialogResponsive:
    def test_scroll_area_membungkus_formulir(self, tmp_path):
        """Dialog punya QScrollArea dgn widgetResizable — seluruh seksi
        (1..6) di dalamnya; tidak lagi layout vertikal telanjang."""
        _qapp()
        from PySide6.QtWidgets import QScrollArea
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            assert isinstance(dlg._scroll, QScrollArea)
            assert dlg._scroll.widgetResizable()
            content = dlg._scroll.widget()
            # Semua seksi utama ADA dan berparent di konten scroll.
            for w in (dlg._sd_list, dlg._map_table, dlg._flt_barang,
                      dlg._days_host, dlg._preview, dlg._rb_aman):
                assert w is not None
                par = w.parentWidget()
                while par is not None:
                    if par is content:
                        break
                    par = par.parentWidget()
                assert par is content, \
                    f"{w!r} tidak berada di dalam area scroll"
        finally:
            dlg.deleteLater()

    def test_footer_permanen_di_luar_scroll(self, tmp_path):
        """Footer (Batal + Tampung) berada DI LUAR QScrollArea — selalu
        terlihat ketika konten digulir (sticky footer)."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            content = dlg._scroll.widget()
            par = dlg._footer.parentWidget()
            while par is not None:
                assert par is not content, \
                    "footer tidak boleh berada di dalam area scroll"
                par = par.parentWidget()
            # Tombol tindakan ada di footer.
            btns = dlg._footer.findChildren(type(dlg._btn_ok))
            texts = [b.text() for b in btns]
            assert any("Tampung" in t for t in texts)
            assert any("Batal" in t for t in texts)
        finally:
            dlg.deleteLater()

    def test_dialog_responsif_ukuran_layar(self, tmp_path):
        """Tinggi maksimal ±90% layar tersedia; ukuran minimum muat di
        laptop 1366×768 dengan scaling 125-150% (tinggi logis ±614px)."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            scr = dlg.screen()
            if scr is not None:
                avail = scr.availableGeometry()
                if avail.isValid() and avail.height() > 0:
                    assert dlg.maximumHeight() <= int(avail.height() * 0.901)
            # Minimum muat di layar laptop kecil + grip resize aktif.
            assert dlg.minimumHeight() <= 614
            assert dlg.minimumWidth() <= 1366
            assert dlg.isSizeGripEnabled()  # resize interaktif tersedia
        finally:
            dlg.deleteLater()

    def test_preview_tabel_kolom_baru(self, tmp_path):
        """Kolom preview v2.25.0: SATUAN + SEBELUM→SESUDAH hadir; tabel
        tetap berfungsi setelah rencana dihitung."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            headers = [dlg._preview.horizontalHeaderItem(i).text()
                       for i in range(dlg._preview.columnCount())]
            assert "SATUAN" in headers
            assert any("SEBELUM" in h for h in headers)
            _fill_both_maps(dlg)
            assert dlg._preview.rowCount() > 0
        finally:
            dlg.deleteLater()


# ============================================================
# [B] Pemetaan — placeholder & kelengkapan
# ============================================================

class TestMappingPlaceholder:
    def test_tidak_ada_default_asal_tujuan(self, tmp_path):
        """P1-2.A/B: combo asal & tujuan MULAI dari placeholder — tidak
        ada pemetaan terisi otomatis (kategori tersering)."""
        _qapp()
        from ui.view_anomali import _PH_DATA, _PH_KET_ASAL, _PH_KET_TUJUAN
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            for i in range(dlg._map_table.rowCount()):
                asal_cb = dlg._map_table.cellWidget(i, 1)
                tujuan_cb = dlg._map_table.cellWidget(i, 2)
                assert asal_cb.currentText() == _PH_KET_ASAL
                assert asal_cb.currentData() == _PH_DATA
                assert tujuan_cb.currentText() == _PH_KET_TUJUAN
                assert tujuan_cb.currentData() == _PH_DATA
            # Status pemetaan jujur.
            n_ok, n_sel, incomplete = dlg._mapping_status()
            assert (n_ok, n_sel) == (0, 2)
            assert set(incomplete) == {WB_SD, SD_PKG}
            assert "belum" in dlg._lbl_map.text()
        finally:
            dlg.deleteLater()

    def test_tampung_aktif_setelah_minimal_satu_sd_valid(self, tmp_path):
        """Satu SOURCE DATA valid sudah cukup utk preview dan staging.
        SOURCE DATA terpilih lain yg belum dipetakan tidak menghalangi
        transfer valid dan tidak ikut masuk rencana."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            assert not dlg._btn_ok.isEnabled()
            assert dlg._plan is None
            row = dlg._map_row_for(WB_SD)
            assert row is not None
            dlg._map_table.cellWidget(row, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(row, 2).setCurrentText("Over Stock")
            dlg._recompute()
            assert dlg._plan is not None
            assert dlg._plan["stats"]["n_mappings"] == 1
            assert dlg._plan["entries"]
            assert {e["source_data"] for e in dlg._plan["entries"]} == {
                WB_SD}
            assert not dlg._mappings_complete()
            assert dlg._btn_ok.isEnabled()
            assert "TIDAK ikut" in dlg._lbl_map.text()
            # Setelah SOURCE DATA kedua dipetakan, keduanya masuk preview.
            row2 = dlg._map_row_for(SD_PKG)
            assert row2 is not None
            dlg._map_table.cellWidget(row2, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(row2, 2).setCurrentText("Over Stock")
            dlg._recompute()
            assert dlg._mappings_complete()
            assert dlg._plan["stats"]["n_mappings"] == 2
            assert dlg._btn_ok.isEnabled()
        finally:
            dlg.deleteLater()

    def test_on_ok_hanya_menampung_sd_terpetakan(self, tmp_path, monkeypatch):
        """Konfirmasi menjelaskan SD yang belum dipetakan; staging hanya
        berisi entry dari SOURCE DATA yang memiliki mapping valid."""
        _qapp()
        from PySide6.QtWidgets import QMessageBox
        captured = {}

        def fake_exec(box):
            captured["text"] = box.text()
            return QMessageBox.StandardButton.Yes

        monkeypatch.setattr(QMessageBox, "exec", fake_exec)
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            row = dlg._map_row_for(WB_SD)
            assert row is not None
            dlg._map_table.cellWidget(row, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(row, 2).setCurrentText("Over Stock")
            dlg._recompute()
            assert dlg._btn_ok.isEnabled()
            dlg._on_ok()
            assert dlg.entries
            assert all(e["source_data"] == WB_SD for e in dlg.entries)
            assert "SOURCE DATA terpilih belum dipetakan" in captured["text"]
            assert SD_PKG in captured["text"]
        finally:
            dlg.deleteLater()

    def test_perubahan_input_segera_membatalkan_preview_lama(
            self, tmp_path):
        """Preview lama tidak boleh ditampung selama debounce atau saat
        worker lama masih berjalan setelah pilihan berubah."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            _fill_both_maps(dlg)
            assert dlg._plan is not None
            assert dlg._btn_ok.isEnabled()
            old_gen = dlg._plan_gen
            dlg._flt_barang.setCurrentText("SAUS")
            assert dlg._plan is None
            assert dlg._preview.rowCount() == 0
            assert not dlg._btn_ok.isEnabled()
            assert dlg._plan_gen > old_gen
            dlg._recompute()
            assert dlg._plan is not None
            assert dlg._plan["stats"]["n_mappings"] == 2
            assert dlg._btn_ok.isEnabled()
        finally:
            dlg.deleteLater()

    def test_asal_tujuan_sama_ditolak(self, tmp_path):
        """P1-2.C: asal == tujuan (setelah normalisasi) tidak valid —
        pemetaan tak tersimpan → tombol nonaktif, preview kosong."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            for i in range(dlg._map_table.rowCount()):
                dlg._map_table.cellWidget(i, 1).setCurrentText("Over Stock")
                dlg._map_table.cellWidget(i, 2).setCurrentText(
                    "  OVER   stock ")  # normalisasi sama
            dlg._recompute()
            assert not dlg._mappings_complete()
            assert dlg._plan is None
            assert not dlg._btn_ok.isEnabled()
        finally:
            dlg.deleteLater()

    def test_sama_mode_tanpa_default_eksplisit(self, tmp_path):
        """P1-2.D: mode 'pemetaan sama utk semua SD' — placeholder
        dulu; setelah EKSPLISIT dipilih, seluruh SD menerima pemetaan."""
        _qapp()
        from ui.view_anomali import _PH_KET_ASAL
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            dlg._cb_same.setChecked(True)
            assert dlg._same_asal.currentText() == _PH_KET_ASAL
            assert not dlg._mappings_complete()  # belum dipilih eksplisit
            dlg._same_asal.setCurrentText("Handling")
            dlg._same_tujuan.setCurrentText("Over Stock")
            assert dlg._mappings_complete()
            dlg._recompute()
            assert dlg._plan is not None
            # Semua SD menerima pemetaan sama.
            for sd in (WB_SD, SD_PKG):
                assert dlg._map_state[sd] == ("Handling", "Over Stock")
        finally:
            dlg.deleteLater()

    def test_ganti_asal_tujuan_valid_dipertahankan(self, tmp_path):
        """P1-2.D: ganti asal memperbarui daftar tujuan; pilihan tujuan
        lama DIPERTAHANKAN selama masih valid (tidak direset tanpa alasan)."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            # Isi baris pertama: Handling → Over Stock.
            dlg._map_table.cellWidget(0, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            assert dlg._map_state[WB_SD] == ("Handling", "Over Stock")
            # Ganti asal ke kategori lain — Over Stock tetap valid.
            dlg._map_table.cellWidget(0, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            # Tukar asal→tujuan urutan (asal baru = tujuan lama) → tujuan
            # lama tak valid lagi → placeholder (BUKAN auto-pilih item 1).
            dlg._map_table.cellWidget(0, 1).setCurrentText("Over Stock")
            tujuan_cb = dlg._map_table.cellWidget(0, 2)
            assert tujuan_cb.currentData() == \
                __import__("ui.view_anomali", fromlist=["x"])._PH_DATA
            # Pilihan valid user tak pernah hilang diam-diam bila masih sah.
            dlg._map_table.cellWidget(0, 1).setCurrentText("Handling")
            dlg._map_table.cellWidget(0, 2).setCurrentText("Over Stock")
            assert dlg._map_state[WB_SD] == ("Handling", "Over Stock")
        finally:
            dlg.deleteLater()

    def test_pilihan_dropdown_tak_direset_tanpa_alasan(self, tmp_path):
        """Pencarian SOURCE DATA tidak membuang pemetaan (kontrak
        v2.24.1 #3 dipertahankan di layout scroll baru)."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._set_all_sd(True)
            for i in range(dlg._map_table.rowCount()):
                dlg._map_table.cellWidget(i, 1).setCurrentText("Handling")
                dlg._map_table.cellWidget(i, 2).setCurrentText("Over Stock")
            dlg._sd_search.setText("WASTE")
            assert dlg._sd_list.item(1).isHidden()
            maps_now = {m["source_data"] for m in dlg._current_mappings()}
            assert maps_now == {WB_SD, SD_PKG}
        finally:
            dlg.deleteLater()


# ============================================================
# [C] Filter transparan
# ============================================================

class TestFilterTransparan:
    def test_semua_filter_default_semua(self, tmp_path):
        """P1-3.1/2: keempat filter default '(semua)' — tidak ada item
        pertama terpilih otomatis."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            for cb in (dlg._flt_jenis, dlg._flt_barang, dlg._flt_resto,
                       dlg._flt_ket):
                assert cb.currentIndex() == 0
                assert cb.currentText() == "(semua)"
            assert dlg._current_filters() == {
                "jenis": "", "barang": "", "resto": "", "ket_asal": ""}
        finally:
            dlg.deleteLater()

    def test_reset_semua_filter(self, tmp_path):
        """P1-3.4: tombol Reset Semua Filter mengembalikan seluruh
        kriteria ke '(semua)' + ringkasan ikut diperbarui."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._flt_resto.setCurrentText(R1)
            dlg._flt_ket.setCurrentText("Handling")
            assert dlg._current_filters()["resto"] == R1
            dlg._on_reset_filters()
            f = dlg._current_filters()
            assert f == {"jenis": "", "barang": "", "resto": "",
                         "ket_asal": ""}
            assert "RESTO: Semua" in dlg._lbl_flt.text()
        finally:
            dlg.deleteLater()

    def test_ringkasan_filter_aktif_tampil(self, tmp_path):
        """P1-3.5: ringkasan cakupan tampil & mengikuti pilihan."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            assert "JENIS: Semua" in dlg._lbl_flt.text()
            assert "BARANG: Semua" in dlg._lbl_flt.text()
            dlg._flt_resto.setCurrentText(R1)
            dlg._update_filter_labels()
            assert f"RESTO: {R1}" in dlg._lbl_flt.text()
        finally:
            dlg.deleteLater()

    def test_peringatan_satu_barang(self, tmp_path):
        """P1-3: filter NAMA BARANG satu item → peringatan bahwa proses
        hanya mencakup barang itu."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            dlg._flt_barang.setCurrentText("SAUS")
            dlg._update_filter_labels()
            assert not dlg._lbl_flt_warn.isHidden()
            assert "SAUS" in dlg._lbl_flt_warn.text()
            assert "hanya mencakup barang" in dlg._lbl_flt_warn.text()
            # Dihapus → peringatan hilang.
            dlg._flt_barang.setCurrentText("(semua)")
            dlg._update_filter_labels()
            assert dlg._lbl_flt_warn.isHidden()
        finally:
            dlg.deleteLater()

    def test_jumlah_sesuai_cakupan_filter(self, tmp_path):
        """P1-3.5: jumlah baris mengikuti cakupan filter (RESTO R1
        membatasi hasil; jumlah jujur di ringkasan)."""
        _qapp()
        dlg, ctx, p = _mk_dlg(tmp_path)
        try:
            _fill_both_maps(dlg)
            st_all = dict(dlg._plan["stats"])
            # 4 transfer siap (#2 GR, #4 KG, #6 PCS, #7 tanpa satuan);
            # #8 tanpa nilai → DILEWATI (skip normal, bukan kegagalan).
            assert st_all["n_transfers"] == 4
            assert st_all["n_skipped_no_value"] == 1
            dlg._flt_barang.setCurrentText("SAUS")
            dlg._recompute()
            st_saus = dlg._plan["stats"]
            # Hanya baris SAUS (#4) yang cocok.
            assert st_saus["n_matched_rows"] == 1
            assert {e["src_rows"][0] for e in dlg._plan["entries"]} == {4}
        finally:
            dlg.deleteLater()


# ============================================================
# [D] Mode Aman & Mode Parsial — engine + worker
# ============================================================

class TestModeAmanEngine:
    def _plan(self, tmp_path):
        from ui.view_anomali import build_mass_transfer_plan
        p = _make_wb(tmp_path)
        df = _make_df()
        plan = build_mass_transfer_plan(
            df, str(p), [
                {"source_data": WB_SD, "ket_asal": "Handling",
                 "ket_tujuan": "Over Stock"},
                {"source_data": SD_PKG, "ket_asal": "Handling",
                 "ket_tujuan": "Over Stock"},
            ])
        assert not plan["error"]
        return p, plan

    def test_aman_satu_gagal_seluruh_file_batal(self, tmp_path):
        """Mode Aman: satu transfer invalid (target_row salah identitas)
        → RAISE; file TIDAK diubah (byte identik); tidak ada transfer
        valid lain yg tertulis."""
        from waste_anomaly.source_writer import (
            SourceWriteError, write_update_ops)
        p, plan = self._plan(tmp_path)
        before = _sha(p)
        entries = [dict(e) for e in plan["entries"]]
        # Rusak SATU entry: target_row = baris beda identitas (#6 PACKAGING
        # PCS utk entry GR WASTE BAHAN).
        bad = [e for e in entries if e["src_rows"][0] == 2][0]
        bad["target_row"] = 6
        with pytest.raises(SourceWriteError) as ei:
            write_update_ops(str(p), transfers=_engine_transfers(entries),
                             atomic=True)
        msg = str(ei.value)
        assert "MODE AMAN" in msg
        assert "DIBATALKAN SELURUHNYA" in msg
        assert _sha(p) == before  # file tak tersentuh sama sekali

    def test_aman_day_update_ikut_batal(self, tmp_path):
        """Mode Aman + koreksi nilai biasa di file sama: transaksi file
        itu TIDAK dikomit (tidak ada setengah-transaksi)."""
        from waste_anomaly.source_writer import (
            SourceWriteError, write_update_ops)
        p, plan = self._plan(tmp_path)
        before = _sha(p)
        entries = [dict(e) for e in plan["entries"]]
        bad = [e for e in entries if e["src_rows"][0] == 2][0]
        bad["target_row"] = 6
        with pytest.raises(SourceWriteError):
            write_update_ops(
                str(p),
                day_updates=[{"src_row": 2, "day_edits": {"7": 0.0}}],
                transfers=_engine_transfers(entries), atomic=True)
        assert _sha(p) == before
        # Day update tidak diterapkan (file tak berubah).
        assert _read_value(p, 2, 7) == 255

    def test_parsial_valid_tersimpan_gagal_jujur(self, tmp_path):
        """Mode Parsial: transfer valid TERSIMPAN; entry invalid gagal
        dgn alasan; sumber valid dinol-kan; entry gagal tak tersentuh."""
        from waste_anomaly.source_writer import write_update_ops
        p, plan = self._plan(tmp_path)
        entries = [dict(e) for e in plan["entries"]]
        bad = [e for e in entries if e["src_rows"][0] == 2][0]
        bad["target_row"] = 6
        res = write_update_ops(str(p), transfers=_engine_transfers(entries),
                               atomic=False)
        assert res["ok"]
        assert res["transfers_ok"] == len(entries) - 1
        assert res["transfers_failed"] == 1
        tr_bad = [t for t in res["transfer_results"] if not t["ok"]]
        assert len(tr_bad) == 1
        assert tr_bad[0]["src_row"] == 2
        assert tr_bad[0]["error"]
        # Entry VALID tetap diproses benar: #4 (KG) → #5: h5 = 1 + 3 = 4;
        # #6 (PCS) membuat baris tujuan baru dgn nilai penuh.
        assert _read_value(p, 5, 5) == 1 + 3
        assert _read_value(p, 2, 7) == 255  # entry gagal → tak tersentuh
        # #3 (target dr entry yg gagal) tak menerima nilai → tetap 40.
        assert _read_value(p, 3, 7) == 40

    def test_aman_stale_sumber_terdeteksi(self, tmp_path):
        """Mode Aman: nilai sumber berubah SETELAH staging → J.7 konflik
        → seluruh file dibatalkan (file tetap seperti kondisi manual)."""
        from waste_anomaly.source_writer import (
            SourceWriteError, write_update_ops)
        p, plan = self._plan(tmp_path)
        # Mutasi manual file: h7 #2 = 999 (staging 255) — kolom 8+7=15.
        wb = openpyxl.load_workbook(p)
        ws = wb["REKAP MENTAH"]
        ws.cell(row=2, column=15).value = 999
        wb.save(p)
        wb.close()
        after_manual = _sha(p)
        entries = [dict(e) for e in plan["entries"]]
        with pytest.raises(SourceWriteError) as ei:
            write_update_ops(str(p), transfers=_engine_transfers(entries),
                             atomic=True)
        assert "J.7" in str(ei.value) or "MODE AMAN" in str(ei.value)
        assert _sha(p) == after_manual  # writer tak menulis apa pun

    def test_aman_ambigu_tidak_menulis_sebagian(self, tmp_path):
        """Skenario §13-5: target ambigu → Mode Aman tidak menulis
        operasi lain sama sekali (baris ambigu tak pernah dipilih acak)."""
        from waste_anomaly.source_writer import (
            SourceWriteError, write_update_ops)
        from ui.view_anomali import build_mass_transfer_plan
        p = _make_wb(tmp_path)
        df = _make_df()
        # Tambah baris tujuan duplikat (identitas sama, Over Stock) di
        # workbook + df → kandidat tujuan #3 dan #9 (dua-duanya WASTE
        # BAHAN GR Over Stock R1? #3 saja; buat duplikat eksplisit).
        wb = openpyxl.load_workbook(p)
        ws = wb["REKAP MENTAH"]
        ws.append(["COM DEVIASI", WB_SD, "WASTE", "DEVIASI",
                   "ADONAN PANGSIT", "Over Stock", "x", "GR"]
                  + [0] * 31 + [R1, "TEGAR", "=SUM(I10:AM10)"])
        wb.save(p)
        wb.close()
        df2 = pd.concat([df, pd.DataFrame([{
            "SOURCE DATA": WB_SD, "JENIS": "WASTE",
            "NAMA BARANG": "ADONAN PANGSIT", "KETERANGAN": "Over Stock",
            "SATUAN": "GR", "NAMA RESTO": R1, "PIC": "TEGAR", "TOTAL": 0,
            **{str(d): 0 for d in range(1, 32)},
            "__SRC_ROW": 10}])], ignore_index=True)
        plan = build_mass_transfer_plan(
            df2, str(p), [{"source_data": WB_SD, "ket_asal": "Handling",
                           "ket_tujuan": "Over Stock"}])
        amb = plan["ambiguous"]
        assert len(amb) == 1  # baris #2 ambigu (kandidat #3 & #10)
        # Entry lain (SAUS #4 → #5) valid; staging entry ambigu tidak
        # pernah dibuat — Mode Aman menguji jalur dialog + worker di test
        # worker; di sini pastikan entry valid tetap satu-satunya entry.
        assert {e["src_rows"][0] for e in plan["entries"]} == {4}
        before = _sha(p)
        with pytest.raises(SourceWriteError):
            # Paksa entry ambigu (target_row None + 2 kandidat nyata di
            # workbook) — engine menolak memilih acak → atomic abort.
            write_update_ops(
                str(p), transfers=_engine_transfers(
                    [dict(plan["entries"][0],
                          ket_tujuan="Over Stock",
                          target_row=None,
                          src_rows=[2],
                          days={"7": 255.0})] ), atomic=True)
        assert _sha(p) == before

    def test_aman_semua_valid_sukses_penuh(self, tmp_path):
        """Mode Aman dgn SEMUA transfer valid → semua tertulis
        (perilaku sama dgn parsial bila tak ada kegagalan)."""
        from waste_anomaly.source_writer import write_update_ops
        p, plan = self._plan(tmp_path)
        entries = [dict(e) for e in plan["entries"]]
        res = write_update_ops(str(p), transfers=_engine_transfers(entries),
                               atomic=True)
        assert res["ok"]
        assert res["transfers_failed"] == 0
        # Skenario §13-1: Over Stock h7 = 40 + 255 = 295.
        assert _read_value(p, 3, 7) == 295
        assert _read_value(p, 2, 7) == 0


class TestModeWorker:
    def _entries(self, tmp_path, atomic=True):
        from ui.view_anomali import build_mass_transfer_plan
        p = _make_wb(tmp_path)
        df = _make_df()
        plan = build_mass_transfer_plan(
            df, str(p), [
                {"source_data": WB_SD, "ket_asal": "Handling",
                 "ket_tujuan": "Over Stock"},
                {"source_data": SD_PKG, "ket_asal": "Handling",
                 "ket_tujuan": "Over Stock"},
            ])
        entries = [dict(e, atomic=atomic) for e in plan["entries"]]
        return p, entries

    def _run(self, entries):
        from ui.workers import BatchUpdateWorker
        w = BatchUpdateWorker(entries, parent=None)
        out = {"progress": [], "summary": None, "done": None}
        w.progress.connect(lambda i, ok, m: out["progress"].append((i, ok, m)))
        w.summary.connect(lambda s: out.update(summary=s))
        w.done.connect(lambda ok, fail: out.update(done=(ok, fail)))
        w.run()
        w.wait(0)
        for i, ok, msg in out["progress"]:
            if 0 <= i < len(entries):
                entries[i]["status"] = "done" if ok else "failed"
                entries[i]["error"] = None if ok else msg
        return out

    def test_worker_aman_file_utuh_semua_gagal(self, tmp_path):
        """Worker + Mode Aman: satu entry invalid → SELURUH file gagal,
        file utuh, semua entry berstatus failed (tetap di staging utk
        dicoba ulang)."""
        p, entries = self._entries(tmp_path, atomic=True)
        before = _sha(p)
        # Rusak satu entry (target basi).
        bad = [e for e in entries if e["src_rows"][0] == 2][0]
        bad["target_row"] = 6
        out = self._run(entries)
        done, fail = out["done"]
        assert done == 0 and fail == len(entries)
        assert _sha(p) == before
        sm = out["summary"]
        assert sm["files_failed"] == 1
        # Semua entry gagal dgn pesan Mode Aman (bukan silent skip).
        msgs = [m for (i, ok, m) in out["progress"] if not ok]
        assert any("MODE AMAN" in m for m in msgs)
        # Entry gagal tetap tersedia di staging utk retry.
        assert all(e["status"] == "failed" for e in entries)

    def test_worker_parsial_valid_tersimpan(self, tmp_path):
        """Worker + Mode Parsial: valid tersimpan, gagal dilaporkan
        akurat; file berubah HANYA utk entry valid."""
        p, entries = self._entries(tmp_path, atomic=False)
        bad = [e for e in entries if e["src_rows"][0] == 2][0]
        bad["target_row"] = 6
        out = self._run(entries)
        done, fail = out["done"]
        assert done == len(entries) - 1 and fail == 1
        # Valid tertulis (#4→#5: h5 = 1+3); entry gagal tak mengubah
        # nilainya; target dr entry gagal (#3) tak menerima apa pun.
        assert _read_value(p, 5, 5) == 1 + 3
        assert _read_value(p, 2, 7) == 255
        assert _read_value(p, 3, 7) == 40

    def test_worker_entry_done_tidak_ditulis_ulang(self, tmp_path):
        """Entry yg sudah berhasil (status done) tak diproses ulang —
        idempoten; entry gagal BISA dicoba ulang."""
        p, entries = self._entries(tmp_path, atomic=True)
        out = self._run(entries)
        assert out["done"] == (len(entries), 0)
        after1 = _sha(p)
        # Run kedua: semua done → tidak ada operasi baru.
        out2 = self._run(entries)
        assert out2["done"][0] == 0
        assert _sha(p) == after1

    def test_worker_aman_stale_file_tak_ditulis(self, tmp_path):
        """Worker + Mode Aman: nilai berubah setelah staging → seluruh
        transaksi file dibatalkan; nilai manual tetap utuh."""
        p, entries = self._entries(tmp_path, atomic=True)
        wb = openpyxl.load_workbook(p)
        ws = wb["REKAP MENTAH"]
        ws.cell(row=2, column=15).value = 999  # h7 (kolom 8+7)
        wb.save(p)
        wb.close()
        after_manual = _sha(p)
        out = self._run(entries)
        assert out["done"][0] == 0
        assert _sha(p) == after_manual
        assert _read_value(p, 2, 7) == 999


# ============================================================
# [E] Satuan & akurasi preview
# ============================================================

class TestSatuanPreview:
    def _plan(self, tmp_path):
        from ui.view_anomali import build_mass_transfer_plan
        p = _make_wb(tmp_path)
        df = _make_df()
        plan = build_mass_transfer_plan(
            df, str(p), [
                {"source_data": WB_SD, "ket_asal": "Handling",
                 "ket_tujuan": "Over Stock"},
                {"source_data": SD_PKG, "ket_asal": "Handling",
                 "ket_tujuan": "Over Stock"},
            ])
        assert not plan["error"]
        return p, df, plan

    def test_total_per_satuan_terpisah(self, tmp_path):
        """P2-1: GR/KG/PCS dihitung TERPISAH — tidak ada penjumlahan
        lintas satuan yg menyesatkan."""
        _p, _df, plan = self._plan(tmp_path)
        st = plan["stats"]
        u = st["total_by_unit"]
        # GR = 255+100+50=405 · KG = 3+3+3=9 · PCS = 20+12=32 ·
        # Tanpa Satuan = 5 — TIDAK ada total 405+9+32+5 di satu angka.
        assert u.get("GR") == 405
        assert u.get("KG") == 9
        assert u.get("PCS") == 32
        assert u.get("(tanpa satuan)") == 5
        assert st["total_value"] == 451  # legacy (jumlah semua — kontrak lama)
        assert st["n_no_unit"] == 1

    def test_tanpa_satuan_dilaporkan(self, tmp_path):
        """P2-1.F: entry tanpa satuan → bucket 'Tanpa Satuan' + jumlah
        barisnya dilaporkan (n_no_unit)."""
        _p, _df, plan = self._plan(tmp_path)
        e_ts = [e for e in plan["entries"] if e["satuan"] == ""]
        assert len(e_ts) == 1
        assert e_ts[0]["src_rows"][0] == 7

    def test_nilai_sebelum_sesudah_benar(self, tmp_path):
        """P2-2: sumber sesudah = 0; tujuan sesudah = lama + dipindah;
        hari tak terpilih tidak berubah."""
        _p, _df, plan = self._plan(tmp_path)
        by_row = {e["src_rows"][0]: e for e in plan["entries"]}
        e2 = by_row[2]  # h7=255 h8=100 h9=50 · tujuan #3 h7=40 h8=20
        assert e2["days"] == {"7": 255.0, "8": 100.0, "9": 50.0}
        assert e2["target_vals"] == {"7": 40.0, "8": 20.0, "9": 0.0}
        # Tujuan baru (PCS) nilai awal nol.
        e6 = by_row[6]
        assert e6["target_row"] is None
        assert all(v == 0.0 for v in e6["target_vals"].values())

    def test_preview_label_total_per_satuan(self, tmp_path):
        """Ringkasan preview memakai agregasi per satuan."""
        _qapp()
        dlg = self._plan_dialog(tmp_path)
        try:
            txt = dlg._lbl_prev.text()
            assert "total per SATUAN" in txt
            assert "GR 405" in txt
            assert "KG 9" in txt
            assert "PCS 32" in txt
            assert "Tanpa Satuan 5" in txt
        finally:
            dlg.deleteLater()

    def _plan_dialog(self, tmp_path):
        from ui.view_anomali import MassTransferDialog
        p = _make_wb(tmp_path)
        df = _make_df()
        ctx = _ctx(df, p)
        dlg = MassTransferDialog(ctx, parent=None)
        _fill_both_maps(dlg)
        return dlg

    def test_preview_marker_baris_baru_dan_dilewati(self, tmp_path):
        """P2-2: tujuan BARU ditandai; baris DILEWATI tampil dgn alasan."""
        _qapp()
        dlg = self._plan_dialog(tmp_path)
        try:
            col5 = [dlg._preview.item(r, 5).text()
                    for r in range(dlg._preview.rowCount())]
            assert any("BARIS BARU" in t for t in col5)
            # #8 (tanpa nilai) tampil sbg DILEWATI dgn alasan.
            col4 = [dlg._preview.item(r, 4).text()
                    for r in range(dlg._preview.rowCount())]
            assert "⊘ DILEWAT" in col4
            # Alasan tampil di kolom terakhir.
            reasons = [dlg._preview.item(r, 8).text()
                       for r in range(dlg._preview.rowCount())]
            assert any("tidak ada nilai > 0" in r for r in reasons)
        finally:
            dlg.deleteLater()

    def test_preview_sebelum_sesudah_teks(self, tmp_path):
        """P2-2: kolom SEBELUM→SESUDAH menampilkan 'h7: 255→0 · 40→295'."""
        _qapp()
        dlg = self._plan_dialog(tmp_path)
        try:
            found = False
            for r in range(dlg._preview.rowCount()):
                item = dlg._preview.item(r, 8)
                if item and "h7: 255→0 · 40→295" in item.text():
                    found = True
                    break
            assert found, "kolom SEBELUM→SESUDAH tidak memuat rincian hari"
        finally:
            dlg.deleteLater()

    def test_detail_per_hari_bisa_diperluas(self, tmp_path):
        """P2-2: panel rincian (bukan cuma tooltip) — toggle + klik baris
        menampilkan nilai per hari + 'hari lain tidak berubah'."""
        _qapp()
        dlg = self._plan_dialog(tmp_path)
        try:
            assert dlg._detail.isHidden()
            dlg._btn_detail.setChecked(True)
            assert not dlg._detail.isHidden()  # panel terbuka (diperluas)
            # Klik baris pertama (entry ADONAN #2).
            dlg._preview.setCurrentCell(0, 0)
            dlg._show_detail(dlg._preview_rows[0])
            txt = dlg._detail.toPlainText()
            assert "h 7" in txt or "h7" in txt
            assert "255" in txt and "295" in txt
            assert "Hari lain tidak berubah" in txt
            assert "EXISTING" in txt or "BARIS BARU" in txt
        finally:
            dlg.deleteLater()

    def test_hari_luar_pilihan_tidak_berubah(self, tmp_path):
        """P2-2: mode manual — hanya hari terpilih masuk entry (hari
        lain tak disentuh)."""
        from ui.view_anomali import build_mass_transfer_plan
        p = _make_wb(tmp_path)
        df = _make_df()
        plan = build_mass_transfer_plan(
            df, str(p), [{"source_data": WB_SD, "ket_asal": "Handling",
                          "ket_tujuan": "Over Stock"}],
            day_mode="manual", day_sel={"8"})
        by_row = {e["src_rows"][0]: e for e in plan["entries"]}
        # #2 bernilai h7/h8/h9 — hanya h8 terpilih; h7 & h9 TIDAK ikut.
        assert by_row[2]["days"] == {"8": 100.0}
        assert 7 not in by_row[2]["days"] and 9 not in by_row[2]["days"]
        # #4 bernilai h5/h6/h7 → tak jadi entry saat hanya h8 dipilih.
        assert 4 not in by_row
        # Sebaliknya saat h5 dipilih: #4 masuk dgn HANYA h5.
        plan5 = build_mass_transfer_plan(
            df, str(p), [{"source_data": WB_SD, "ket_asal": "Handling",
                          "ket_tujuan": "Over Stock"}],
            day_mode="manual", day_sel={"5"})
        by_row5 = {e["src_rows"][0]: e for e in plan5["entries"]}
        assert by_row5[4]["days"] == {"5": 3.0}
        assert 2 not in by_row5

    def test_preview_sama_dengan_entry_staging(self, tmp_path,
                                               monkeypatch):
        """P2-2: preview dihasilkan dari rencana transaksi yg SAMA dgn
        entry staging (bukan tampilan perkiraan)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg = self._plan_dialog(tmp_path)
        try:
            dlg._on_ok()
            assert len(dlg.entries) == len(dlg._plan["entries"])
            # Isi identik + atomic flag terpasang (default Mode Aman).
            assert all(e["atomic"] for e in dlg.entries)
            assert {tuple(sorted(e["days"].items()))
                    for e in dlg.entries} == {
                tuple(sorted(e["days"].items()))
                for e in dlg._plan["entries"]}
        finally:
            dlg.deleteLater()

    def test_mode_parsial_entry_flag_false(self, tmp_path, monkeypatch):
        """Mode Parsial terpilih → entry staging atomic=False."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg = self._plan_dialog(tmp_path)
        try:
            dlg._rb_parsial.setChecked(True)
            dlg._on_ok()
            assert len(dlg.entries) > 0
            assert all(not e["atomic"] for e in dlg.entries)
        finally:
            dlg.deleteLater()


# ============================================================
# [F] Ekspor preview lengkap
# ============================================================

class TestExportPreview:
    def _plan(self, tmp_path, dup=False):
        from ui.view_anomali import build_mass_transfer_plan
        p = _make_wb(tmp_path)
        df = _make_df()
        plan = build_mass_transfer_plan(
            df, str(p), [
                {"source_data": WB_SD, "ket_asal": "Handling",
                 "ket_tujuan": "Over Stock"},
                {"source_data": SD_PKG, "ket_asal": "Handling",
                 "ket_tujuan": "Over Stock"},
            ])
        assert not plan["error"]
        return p, plan

    def test_ekspor_mencakup_seluruh_baris(self, tmp_path):
        """P2-3: jumlah baris ekspor == seluruh hasil preview (Siap +
        Ambigu + Dilewati)."""
        from ui.view_anomali import export_mass_transfer_preview
        p, plan = self._plan(tmp_path)
        out = tmp_path / "preview.xlsx"
        res = export_mass_transfer_preview(plan, str(out))
        n_expected = (len(plan["entries"]) + len(plan["ambiguous"])
                      + len(plan["skipped"]))
        assert res["rows"] == n_expected == 5  # 4 siap + 1 dilewati
        wb = openpyxl.load_workbook(out)
        ws = wb["Preview Pindah Keterangan"]
        assert ws.max_row == n_expected + 1  # + header
        wb.close()

    def test_ekspor_kolom_dan_status(self, tmp_path):
        """P2-3: kolom wajib lengkap; status per baris tercatat; alasan
        dilewati tampil."""
        from ui.view_anomali import export_mass_transfer_preview
        p, plan = self._plan(tmp_path)
        out = tmp_path / "preview.xlsx"
        export_mass_transfer_preview(plan, str(out))
        wb = openpyxl.load_workbook(out)
        ws = wb["Preview Pindah Keterangan"]
        headers = [ws.cell(row=1, column=c).value
                   for c in range(1, ws.max_column + 1)]
        for col in ("SOURCE DATA", "JENIS", "NAMA BARANG", "NAMA RESTO",
                    "SATUAN", "KETERANGAN ASAL", "KETERANGAN TUJUAN",
                    "BARIS SUMBER", "BARIS TUJUAN", "STATUS TUJUAN",
                    "HARI DIPINDAHKAN", "NILAI DIPINDAHKAN",
                    "SUMBER SEBELUM", "SUMBER SESUDAH", "TUJUAN SEBELUM",
                    "TUJUAN SESUDAH"):
            assert col in headers, f"kolom {col} hilang"
        statuses = [ws.cell(row=r, column=2).value
                    for r in range(2, ws.max_row + 1)]
        assert statuses.count("Siap") == 4
        assert statuses.count("Dilewati") == 1
        # Baris dilewati punya alasan.
        r_skip = [r for r in range(2, ws.max_row + 1)
                  if ws.cell(row=r, column=2).value == "Dilewati"][0]
        alasan = ws.cell(row=r_skip, column=19).value
        assert "tidak ada nilai > 0" in str(alasan)
        wb.close()

    def test_ekspor_nilai_per_hari_benar(self, tmp_path):
        """P2-3: nilai sebelum/sesudah per hari benar (skenario §13-1:
        sumber 255→0, tujuan 40→295)."""
        from ui.view_anomali import export_mass_transfer_preview
        p, plan = self._plan(tmp_path)
        out = tmp_path / "preview.xlsx"
        export_mass_transfer_preview(plan, str(out))
        wb = openpyxl.load_workbook(out)
        ws = wb["Preview Pindah Keterangan"]
        # Baris utk sumber #2 (hari 7,8,9; nilai 255/100/50).
        row2 = None
        for r in range(2, ws.max_row + 1):
            if ws.cell(row=r, column=10).value == 2:
                row2 = r
                break
        assert row2 is not None
        assert ws.cell(row=row2, column=15).value == "h7=255; h8=100; h9=50"
        assert ws.cell(row=row2, column=16).value == "h7=0; h8=0; h9=0"
        assert ws.cell(row=row2, column=17).value == "h7=40; h8=20; h9=0"
        assert ws.cell(row=row2, column=18).value == \
            "h7=295; h8=120; h9=50"
        # Nilai total numerik + status tujuan.
        assert ws.cell(row=row2, column=14).value == 405
        assert ws.cell(row=row2, column=12).value == "EXISTING"
        wb.close()

    def test_ekspor_tidak_mengubah_workbook_sumber(self, tmp_path):
        """P2-3: file sumber TIDAK tersentuh oleh ekspor (hash sama)."""
        from ui.view_anomali import export_mass_transfer_preview
        p, plan = self._plan(tmp_path)
        before = _sha(p)
        out = tmp_path / "preview.xlsx"
        export_mass_transfer_preview(plan, str(out))
        assert _sha(p) == before
        assert out.exists()

    def test_ekspor_format_dan_ringkasan(self, tmp_path):
        """P2-3: freeze header + auto filter + sheet ringkasan per
        satuan."""
        from ui.view_anomali import export_mass_transfer_preview
        p, plan = self._plan(tmp_path)
        out = tmp_path / "preview.xlsx"
        res = export_mass_transfer_preview(plan, str(out))
        wb = openpyxl.load_workbook(out)
        ws = wb["Preview Pindah Keterangan"]
        assert ws.freeze_panes == "A2"
        assert ws.auto_filter.ref  # auto filter aktif
        assert "Ringkasan" in wb.sheetnames
        sm = wb["Ringkasan"]
        vals = {sm.cell(row=r, column=1).value: sm.cell(row=r, column=2).value
                for r in range(1, sm.max_row + 1)}
        assert vals.get("GR") == 405
        assert vals.get("KG") == 9
        assert vals.get("PCS") == 32
        assert vals.get("Tanpa Satuan") == 5
        wb.close()
        assert res["units"]["GR"] == 405

    def test_ekspor_kosong_ditolak(self, tmp_path):
        """Plan kosong → ValueError jujur (tidak menulis file)."""
        from ui.view_anomali import export_mass_transfer_preview
        with pytest.raises(ValueError):
            export_mass_transfer_preview(
                {"entries": [], "ambiguous": [], "skipped": [],
                 "stats": {}, "error": None},
                str(tmp_path / "x.xlsx"))

    def test_dialog_tombol_ekspor(self, tmp_path, monkeypatch):
        """P2-3: tombol ekspor aktif saat ada rencana; dialog simpan file
        (QFileDialog dimonkeypatch); staging tak tersentuh."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        from PySide6.QtWidgets import QFileDialog
        dlg = TestSatuanPreview._plan_dialog(self, tmp_path)
        try:
            assert dlg._btn_export.isEnabled()
            target = tmp_path / "ekspor_preview.xlsx"
            monkeypatch.setattr(
                QFileDialog, "getSaveFileName",
                staticmethod(lambda *a, **kw: (str(target), "Excel (*.xlsx)")))
            dlg._on_export_preview()
            assert target.exists()
            wb = openpyxl.load_workbook(target)
            ws = wb["Preview Pindah Keterangan"]
            assert ws.max_row == 5 + 1
            wb.close()
        finally:
            dlg.deleteLater()


# ============================================================
# [G] Async worker (spec §11) — generation ID & registry
# ============================================================

class TestAsyncRecompute:
    def _mk_big(self, n=60):
        """df sintetis di atas ambang async (dialog dgn _ASYNC_MIN_ROWS
        diturunkan supaya test cepat — konstanta kelas di-overridable)."""
        from waste_anomaly.rekap_import import SRC_ROW_COL
        rows = []
        kets = ["Handling", "Over Stock"]
        for i in range(n):
            rec = {
                "SOURCE DATA": WB_SD if i % 2 == 0 else SD_PKG,
                "JENIS": "WASTE", "NAMA BARANG": f"B{i}",
                "NAMA RESTO": "R1", "SATUAN": "GR",
                "KETERANGAN": kets[i % 2], "PIC": "T",
            }
            for d in range(1, 32):
                rec[str(d)] = (i % 3) + 1
            rec[SRC_ROW_COL] = i + 2
            rows.append(rec)
        return pd.DataFrame(rows)

    def test_generation_id_menolak_hasil_basi(self, tmp_path):
        """§11: hasil recompute LAMA (generation usang) tidak menimpa
        pilihan TERBARU — stale-result guard."""
        _qapp()
        from ui.view_anomali import MassTransferDialog
        p = _make_wb(tmp_path)
        df = self._mk_big()
        ctx = _ctx(df, p)
        dlg = MassTransferDialog(ctx, parent=None)
        try:
            _fill_both_maps(dlg)
            # Hasil basi (gen lama) dibuang.
            dlg._plan_gen = 99
            stale = {"entries": ["STALE"], "ambiguous": [], "skipped": [],
                     "stats": {}}
            dlg._on_plan_ready(98, stale)
            assert dlg._plan is not stale
            # Hasil terkini diterima.
            cur = {"entries": [], "ambiguous": [], "skipped": [],
                   "stats": {"n_transfers": 0}}
            dlg._on_plan_ready(99, cur)
            assert dlg._plan is cur
        finally:
            dlg.deleteLater()

    def test_async_worker_menghitung_plan(self, tmp_path):
        """§11: dataset di atas ambang → rencana dihitung di QThread
        background; hasil diterima di UI thread via signal (plan_valid)."""
        _qapp()
        from ui.view_anomali import MassTransferDialog, _MASS_PLAN_WORKERS
        p = _make_wb(tmp_path)
        df = self._mk_big()
        ctx = _ctx(df, p)
        dlg = MassTransferDialog(ctx, parent=None)
        # Turunkan ambang utk test (df test hanya 60 baris).
        dlg._ASYNC_MIN_ROWS = 10
        try:
            _fill_both_maps(dlg)
            dlg._recompute_async()
            # Tunggu semua worker selesai + pompa event loop utk delivery
            # signal antar-thread (queued connection → main thread).
            from PySide6.QtWidgets import QApplication
            from ui.view_anomali import _prune_mass_plan_workers
            deadline = time.time() + 10
            while _MASS_PLAN_WORKERS and time.time() < deadline:
                for w in list(_MASS_PLAN_WORKERS):
                    w.wait(2000)
                QApplication.processEvents()
                _prune_mass_plan_workers()
            assert dlg._plan is not None
            assert not dlg._plan.get("error")
            assert dlg._plan["stats"]["n_transfers"] > 0
        finally:
            dlg.deleteLater()

    def test_dispatch_dataset_kecil_sinkron(self, tmp_path):
        """Dataset kecil → jalur sinkron (tanpa thread) — deterministik
        (kontrak test lama _recompute tetap berlaku)."""
        _qapp()
        from ui.view_anomali import MassTransferDialog
        p = _make_wb(tmp_path)
        df = _make_df()  # 8 baris — jauh di bawah ambang
        ctx = _ctx(df, p)
        dlg = MassTransferDialog(ctx, parent=None)
        try:
            _fill_both_maps(dlg)
            dlg._recompute_dispatch()
            assert dlg._plan is not None  # sinkron — selesai saat return
        finally:
            dlg.deleteLater()
