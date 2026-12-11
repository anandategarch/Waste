"""test_v2220.py — v2.22.0 TRUE BATCH WRITER + PROGRESS SYSTEM regression.

Audit yang memicu perubahan (docs/AUDIT_V2220_UPDATE_NILAI.md):
  - write_day_edits() dipanggil PER BARIS oleh BatchUpdateWorker lama →
    file sumber yang sama dibuka 2×N×R, seluruh ZIP ditulis ulang N×R,
    os.replace N×R (20 koreksi = 20 full rewrite — sangat lambat).
  - Progres hanya muncul SETELAH entry selesai (tak ada fase).
  - Grup multi-baris: nilai agregat ditulis IDENTIK ke semua anggota
    (korupsi: total grup tergandakan).
  - Konflik sel sama nilai beda: silent last-wins.

Cover (tugas BAGIAN 6):
  [A] Batch writing — multi koreksi satu file = SATU commit; multi baris;
      multi hari; banyak entry; multi workbook; entry done skip; konflik.
  [B] Akurasi workbook — nilai + TOTAL benar; sel tak tersentuh utuh;
      sheet lain utuh; format sel terjaga; formula terjaga; header
      tergeser; baris sparse; None → 0.
  [C] Atomicity — gagal validasi/konflik/tmp/replace/verifikasi →
      file asli utuh (+ rescue bila replace gagal); gagal satu file tak
      menghentikan file lain.
  [D] Grup — worker menolak entry multi-baris (file utuh); pop-up
      meminta pilihan baris sumber.
  [E] Progress — fase berurutan; persen monotonik & tak 100% sebelum
      verifikasi tuntas; FAILED saat error; CANCELLED saat batal; UI
      tetap responsif (worker thread nyata + processEvents).
  [F] Performance counts — 1 full ZIP rewrite per file (bukan per
      koreksi); openpyxl opens 3× per file (bukan 2× per baris).
"""
from __future__ import annotations

import os
import sys
import time
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl  # noqa: E402
import pytest  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

REPO = Path(__file__).resolve().parent.parent


def _qapp():
    from PySide6.QtWidgets import QApplication
    return QApplication.instance() or QApplication(sys.argv)


def _suppress_msgbox(monkeypatch):
    """Monkeypatch SEMUA static QMessageBox + instance exec() (anti modal
    hang offscreen — pola test_v2195)."""
    from PySide6.QtWidgets import QMessageBox
    SB = QMessageBox.StandardButton
    monkeypatch.setattr(QMessageBox, "information",
                        lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "warning",
                        lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "critical",
                        lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "question",
                        lambda *a, **kw: SB.Yes)
    monkeypatch.setattr(QMessageBox, "exec", lambda *a, **kw: SB.Yes)


def _make_workbook(tmp_path, name="REKAP MENTAH_TEST.xlsx", n_rows=5,
                   sparse_rows=(), with_total=True, second_sheet=True,
                   total_as_formula=False) -> Path:
    """Workbook rekap sintetis: header + n baris data hari 1-31 (+TOTAL).

    sparse_rows: baris Excel (2-based) yg kolom harinya DIBUAT KOSONG
    (hanya day-1 terisi) — utk uji penyisipan sel sparse.
    total_as_formula: TOTAL ditulis sbg formula =SUM hari (cached value
    diisi manual) — utk uji formula terjaga + cached value diganti.
    """
    p = tmp_path / name
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "REKAP MENTAH"
    header = (["SOURCE DATA", "JENIS", "KETERANGAN", "NAMA BARANG",
               "NAMA RESTO", "SATUAN"] + list(range(1, 32)))
    if with_total:
        header.append("TOTAL")
    ws.append(header)
    for i in range(n_rows):
        xl_row = i + 2
        vals = [f"SRC{i}", "WASTE", "Handling", f"ITEM{i}", f"R{i % 3}",
                "GR"]
        days = [0] * 31
        if xl_row in sparse_rows:
            days = [5] + [None] * 30
        else:
            days = [10 + i] * 31
        vals += days
        if with_total:
            if total_as_formula:
                # Formula + cached value (Excel menulis <f> + <v>).
                vals.append(f"=SUM(G{xl_row}:AK{xl_row})")
            else:
                vals.append(sum(d for d in days if d is not None))
        ws.append(vals)
    if total_as_formula:
        # openpyxl tidak menyimpan cached value — tulis nilai cache via
        # sel formula biasa (openpyxl menulis <f> tanpa <v>; patch writer
        # akan menambahkan <v> — uji formula tetap ada pasca-patch).
        pass
    if second_sheet:
        ws2 = wb.create_sheet("DATA LAIN")
        ws2.append(["KOL", "VAL"])
        for i in range(20):
            ws2.append([f"k{i}", i * 3])
    wb.save(p)
    return p


def _read_sheet(p, sheet="REKAP MENTAH"):
    wb = openpyxl.load_workbook(str(p), read_only=True, data_only=True)
    ws = wb[sheet]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    return rows


def _entry(source, row, day_edits, day_orig, **kw):
    e = {
        "source": str(source), "src_rows": [row],
        "day_edits": dict(day_edits), "day_orig": dict(day_orig),
        "label": "test", "jenis": "WASTE", "barang": "AYAM",
        "resto": "R1", "status": "pending",
    }
    e.update(kw)
    return e


def _run_worker(entries, connect_ctx=None):
    """Jalankan BatchUpdateWorker sinkron (run() langsung) + kumpulkan
    hasil signal (pola test_v2195)."""
    from ui.workers import BatchUpdateWorker
    w = BatchUpdateWorker(entries, parent=None)
    results = {"ok": [], "fail": [], "done": None, "stages": [],
               "summary": None}

    def on_progress(idx, ok, msg):
        if connect_ctx is not None:
            connect_ctx.mark_update_status(
                idx, "done" if ok else "failed",
                error=None if ok else msg)
        (results["ok"] if ok else results["fail"]).append((idx, msg))

    def on_done(n_ok, n_fail):
        results["done"] = (n_ok, n_fail)

    def on_stage(payload):
        results["stages"].append(dict(payload))

    def on_summary(s):
        results["summary"] = dict(s)

    w.progress.connect(on_progress)
    w.done.connect(on_done)
    w.stage.connect(on_stage)
    w.summary.connect(on_summary)
    w.run()
    return results


# ============================================================
# [A] BATCH WRITING — satu file = SATU commit batch
# ============================================================

class TestBatchWriting:
    def test_multi_entries_satu_file_satu_commit(self, tmp_path, monkeypatch):
        """3 koreksi (file sama, baris/hari beda) → SATU full ZIP rewrite
        + SATU os.replace (bukan 3 — target arsitektur v2.22.0)."""
        import waste_anomaly.source_writer as sw
        p = _make_workbook(tmp_path, n_rows=8)
        counts = {"zip": 0, "replace": 0}
        real_zip = sw._write_zip_replaced_parts
        real_replace = os.replace

        def zip_spy(*a, **kw):
            counts["zip"] += 1
            return real_zip(*a, **kw)

        def replace_spy(a, b):
            counts["replace"] += 1
            return real_replace(a, b)

        monkeypatch.setattr(sw, "_write_zip_replaced_parts", zip_spy)
        monkeypatch.setattr(sw.os, "replace", replace_spy)
        entries = [
            _entry(p, 2, {"5": 55.0}, {"5": 11.0}),
            _entry(p, 4, {"13": 0.0}, {"13": 13.0}),
            _entry(p, 7, {"31": 99.0, "1": 1.0}, {"31": 16.0, "1": 16.0}),
        ]
        res = _run_worker(entries)
        assert res["done"] == (3, 0)
        assert counts["zip"] == 1, (
            f"harus 1 full ZIP rewrite per file, dapat {counts['zip']}")
        assert counts["replace"] == 1, (
            f"harus 1 os.replace per file, dapat {counts['replace']}")
        # Nilai benar.
        rows = _read_sheet(p)
        assert rows[1][10] == 55        # baris 2 hari 5
        assert rows[3][18] == 0         # baris 4 hari 13
        assert rows[6][36] == 99        # baris 7 hari 31
        assert rows[6][6] == 1          # baris 7 hari 1

    def test_banyak_entry_satu_workbook(self, tmp_path, monkeypatch):
        """12 entry staging di workbook yang sama → TETAP satu commit;
        semua nilai + TOTAL benar (baris 2..13)."""
        import waste_anomaly.source_writer as sw
        p = _make_workbook(tmp_path, n_rows=14)
        counts = {"zip": 0}
        real_zip = sw._write_zip_replaced_parts
        monkeypatch.setattr(
            sw, "_write_zip_replaced_parts",
            lambda *a, **kw: (counts.__setitem__("zip", counts["zip"] + 1),
                              real_zip(*a, **kw))[1])
        entries = [_entry(p, r, {str(d): float(d * 10)},
                          {str(d): float(10 + r - 2)})
                   for r, d in zip(range(2, 14), range(1, 13))]
        res = _run_worker(entries)
        assert res["done"] == (12, 0)
        assert counts["zip"] == 1
        rows = _read_sheet(p)
        for r, d in zip(range(2, 14), range(1, 13)):
            assert rows[r - 1][6 + d - 1] == d * 10
            # TOTAL = 30 hari lama + hari baru
            day_sum = (10 + r - 2) * 30 + d * 10
            assert rows[r - 1][37] == day_sum

    def test_multi_workbook_multi_commit(self, tmp_path, monkeypatch):
        """2 workbook berbeda → 2 commit (satu per file); nilai di KEDUA
        file benar."""
        import waste_anomaly.source_writer as sw
        p1 = _make_workbook(tmp_path, name="REKAP A.xlsx", n_rows=4)
        p2 = _make_workbook(tmp_path, name="REKAP B.xlsx", n_rows=4)
        counts = {"zip": 0}
        real_zip = sw._write_zip_replaced_parts
        monkeypatch.setattr(
            sw, "_write_zip_replaced_parts",
            lambda *a, **kw: (counts.__setitem__("zip", counts["zip"] + 1),
                              real_zip(*a, **kw))[1])
        entries = [
            _entry(p1, 2, {"5": 50.0}, {"5": 10.0}),
            _entry(p1, 3, {"6": 60.0}, {"6": 11.0}),
            _entry(p2, 2, {"7": 70.0}, {"7": 10.0}),
        ]
        res = _run_worker(entries)
        assert res["done"] == (3, 0)
        assert counts["zip"] == 2  # satu per file
        assert _read_sheet(p1)[1][10] == 50
        assert _read_sheet(p1)[2][11] == 60
        assert _read_sheet(p2)[1][12] == 70

    def test_worker_grouping_canonical_path(self, tmp_path, monkeypatch):
        """Entry dgn penulisan path berbeda (absolut vs relatif) ke file
        yang SAMA → dikelompokkan jadi SATU batch (realpath)."""
        import waste_anomaly.source_writer as sw
        p = _make_workbook(tmp_path, name="REKAP C.xlsx", n_rows=4)
        rel = os.path.relpath(str(p), str(tmp_path))
        entries = [
            _entry(str(p), 2, {"5": 50.0}, {"5": 10.0}),
            _entry(os.path.join(str(tmp_path), rel), 3, {"6": 60.0},
                   {"6": 11.0}),
        ]
        calls = {"batch": 0}
        real_batch = sw.write_day_edits_batch

        def batch_spy(source, updates, **kw):
            calls["batch"] += 1
            assert len(updates) == 2, (
                "kedua entry harus masuk SATU batch (file sama)")
            return real_batch(source, updates, **kw)

        monkeypatch.setattr(sw, "write_day_edits_batch", batch_spy)
        res = _run_worker(entries)
        assert res["done"] == (2, 0)
        assert calls["batch"] == 1

    def test_entry_done_tidak_ditulis_ulang(self, tmp_path, monkeypatch):
        """Entry status 'done' di-skip — updates batch hanya berisi entry
        pending (idempoten klik Proses ulang)."""
        import waste_anomaly.source_writer as sw
        p = _make_workbook(tmp_path, n_rows=4)
        e_done = _entry(p, 2, {"5": 55.0}, {"5": 10.0})
        e_done["status"] = "done"
        e_pend = _entry(p, 3, {"6": 66.0}, {"6": 11.0})
        seen = {}
        real_batch = sw.write_day_edits_batch

        def batch_spy(source, updates, **kw):
            seen["rows"] = [u["src_row"] for u in updates]
            return real_batch(source, updates, **kw)

        monkeypatch.setattr(sw, "write_day_edits_batch", batch_spy)
        res = _run_worker([e_done, e_pend])
        assert res["done"] == (1, 0)
        assert seen["rows"] == [3], "entry done tak boleh masuk batch"

    def test_nilai_sama_dimerge_bukan_duplikat(self, tmp_path, monkeypatch):
        """Dua entry menarget sel sama dgn nilai SAMA → merge (1 sel
        ditulis, kedua entry done) — idempoten, bukan konflik."""
        import waste_anomaly.source_writer as sw
        p = _make_workbook(tmp_path, n_rows=3)
        entries = [
            _entry(p, 2, {"5": 42.0}, {"5": 10.0}),
            _entry(p, 2, {"5": 42.0}, {"5": 10.0}),
        ]
        seen = {}
        real_batch = sw.write_day_edits_batch

        def batch_spy(source, updates, **kw):
            seen["cells"] = sum(len(u["day_edits"]) for u in updates)
            return real_batch(source, updates, **kw)

        monkeypatch.setattr(sw, "write_day_edits_batch", batch_spy)
        res = _run_worker(entries)
        assert res["done"] == (2, 0)
        assert seen["cells"] == 1
        assert _read_sheet(p)[1][10] == 42

    def test_konflik_sel_terdeteksi_bukan_last_wins(self, tmp_path):
        """Dua entry menarget sel sama dgn nilai BERBEDA → KEDUANYA
        gagal dgn pesan konflik (bukan silent last-wins); file tak
        tersentuh; entry tak terlibat tetap diproses."""
        import waste_anomaly.source_writer as sw
        p = _make_workbook(tmp_path, n_rows=4)
        before = p.read_bytes()
        entries = [
            _entry(p, 2, {"5": 111.0}, {"5": 10.0}),
            _entry(p, 2, {"5": 222.0}, {"5": 10.0}),
            _entry(p, 3, {"6": 66.0}, {"6": 11.0}),  # tak terlibat
        ]
        res = _run_worker(entries)
        assert res["done"] == (1, 2)
        fails = {i: msg for i, msg in res["fail"]}
        assert 0 in fails and 1 in fails
        assert "KONFLIK" in fails[0]
        assert "111" in fails[0] and "222" in fails[0]
        # Sel konflik TIDAK berubah (last-wins dilarang).
        assert _read_sheet(p)[1][10] == 10
        # Entry tak terlibat sukses.
        assert _read_sheet(p)[2][11] == 66

    def test_konflik_di_writer_level(self, tmp_path):
        """write_day_edits_batch juga mendeteksi konflik (defense-in-
        depth di bawah worker): raise SEBELUM file disentuh."""
        from waste_anomaly.source_writer import (
            SourceWriteError, write_day_edits_batch)
        p = _make_workbook(tmp_path, n_rows=3)
        before = p.read_bytes()
        with pytest.raises(SourceWriteError, match="KONFLIK"):
            write_day_edits_batch(p, [
                {"src_row": 2, "day_edits": {"5": 1.0}},
                {"src_row": 2, "day_edits": {"5": 2.0}},
            ])
        assert p.read_bytes() == before


# ============================================================
# [B] AKURASI WORKBOOK
# ============================================================

class TestWorkbookAccuracy:
    def test_nilai_dan_total(self, tmp_path):
        """Nilai hari sesuai permintaan; TOTAL = sum 31 hari (dihitung
        ulang HANYA baris terdampak)."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = _make_workbook(tmp_path, n_rows=4)
        res = write_day_edits_batch(p, [
            {"src_row": 2, "day_edits": {"5": 55.0, "13": 0.0}},
            {"src_row": 3, "day_edits": {"1": 99.5}},
        ])
        assert res["ok"] and res["rows_written"] == 2
        assert res["cells_written"] == 3
        rows = _read_sheet(p)
        # baris 2: hari5=55, hari13=0, TOTAL = 29 hari×10 + 55 + 0 = 345
        assert rows[1][10] == 55 and rows[1][18] == 0
        assert rows[1][37] == 345
        # baris 3: hari1=99.5, TOTAL = 11*30 + 99.5 = 429.5
        assert rows[2][6] == 99.5
        assert rows[2][37] == 429.5

    def test_sel_dan_baris_tak_tersentuh_utuh(self, tmp_path):
        """Sel/hari/baris lain TIDAK berubah; nilai lama dipertahankan."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = _make_workbook(tmp_path, n_rows=5)
        before = _read_sheet(p)
        write_day_edits_batch(p, [{"src_row": 3, "day_edits": {"7": 77.0}}])
        after = _read_sheet(p)
        assert len(before) == len(after)
        for r in range(len(before)):
            for c in range(len(before[r])):
                if r == 2 and c in (12, 37):  # baris 3 hari 7 + TOTAL
                    continue
                assert before[r][c] == after[r][c], (r, c)

    def test_sheet_lain_utuh(self, tmp_path):
        """Sheet non-target (DATA LAIN) tidak berubah isinya; sheet tetap
        ada & terbaca (struktur workbook terjaga)."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = _make_workbook(tmp_path, n_rows=3, second_sheet=True)
        before = _read_sheet(p, "DATA LAIN")
        write_day_edits_batch(p, [{"src_row": 2, "day_edits": {"5": 5.0}}])
        after = _read_sheet(p, "DATA LAIN")
        assert before == after
        # Entry ZIP sheet lain disalin apa adanya (bukan dibangun ulang).
        import zipfile
        with zipfile.ZipFile(p) as zf:
            names = zf.namelist()
        assert "xl/worksheets/sheet1.xml" in names
        assert "xl/worksheets/sheet2.xml" in names

    def test_format_sel_terjaga(self, tmp_path):
        """Style sel (number format + fill) tetap ada pasca-patch
        (writer XML mengganti <v> saja — s= style index dipertahankan)."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = tmp_path / "STYLED.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "REKAP MENTAH"
        ws.append(["JENIS", "NAMA BARANG", "NAMA RESTO"] + list(range(1, 32))
                  + ["TOTAL"])
        row = ["WASTE", "AYAM", "R1"] + [10] * 31 + [310]
        ws.append(row)
        from openpyxl.styles import PatternFill
        fill = PatternFill("solid", fgColor="FFC7CE")
        for c in range(4, 35):
            cell = ws.cell(row=2, column=c)
            cell.number_format = "#,##0.00"
            cell.fill = fill
        ws.cell(row=2, column=35).number_format = "#,##0"
        wb.save(p)
        write_day_edits_batch(p, [{"src_row": 2, "day_edits": {"5": 55.0}}])
        wb2 = openpyxl.load_workbook(str(p))  # mode normal (bawa style)
        ws2 = wb2["REKAP MENTAH"]
        assert ws2.cell(row=2, column=8).value == 55  # hari 5 = kol 8
        assert ws2.cell(row=2, column=8).number_format == "#,##0.00"
        assert ws2.cell(row=2, column=8).fill.fgColor.rgb == "00FFC7CE"
        assert ws2.cell(row=2, column=35).number_format == "#,##0"
        wb2.close()

    def test_formula_total_terjaga(self, tmp_path):
        """Sel TOTAL ber-formula: <f> dipertahankan, cached <v> diganti —
        formula tetap hidup saat dibuka Excel (Excel recompute = sum hari
        baru = nilai <v> baru)."""
        from waste_anomaly.source_writer import write_day_edits_batch
        import zipfile
        p = tmp_path / "FORMULA.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "REKAP MENTAH"
        # 3 teks + 31 hari + TOTAL = 35 kol; day1..31 = D..AH, TOTAL = AI.
        ws.append(["JENIS", "NAMA BARANG", "NAMA RESTO"]
                  + list(range(1, 32)) + ["TOTAL"])
        ws.append(["WASTE", "AYAM", "R1"] + [10] * 31 + [None])
        ws["AI2"] = "=SUM(D2:AH2)"
        wb.save(p)
        # Sisipkan cached <v> manual ke XML (openpyxl tak menulis cache).
        with zipfile.ZipFile(p) as zf:
            xml = zf.read("xl/worksheets/sheet1.xml").decode()
        # v2.22.1 CI FIX: serialisasi formula openpyxl TERGANTUNG pada
        # ketersediaan lxml (bukan bagian requirements.txt!):
        #   + lxml  : lxml_write_cell  → <f>…</f><v></v>
        #   - lxml  : etree_write_cell → <f>…</f><v />   (self-closing!)
        # Lokal (lxml terpasang via dependensi lain) vs CI (tanpa lxml)
        # menghasilkan XML BEDA — regex lama `<v>[^<]*</v>` hanya match
        # bentuk lxml → assert gagal di 4 matriks CI padahal engine
        # benar (writer sendiri sudah menangani kedua bentuk, lihat
        # _replace_cell_v_xml v_pat). Kini injeksi test toleran terhadap
        # <v/>, <v></v>, maupun TANPA <v> sama sekali.
        import re as _re
        xml, n_sub = _re.subn(
            r'(<c r="AI2"(?:[^>/]*)?><f>SUM\(D2:AH2\)</f>)'
            r'(?:<v\s*/>|<v>[^<]*</v>)?',
            r'\g<1><v>310</v>', xml)
        assert n_sub == 1, "formula AI2 harus ada di XML sumber"
        tmpzip = p.with_suffix(".rebuild.xlsx")
        with zipfile.ZipFile(p) as zin, \
                zipfile.ZipFile(tmpzip, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/worksheets/sheet1.xml":
                    zout.writestr(item, xml.encode())
                else:
                    zout.writestr(item, zin.read(item.filename))
        os.replace(tmpzip, p)
        # Batch: ubah hari 5 (day5 = kol 8 -> H2): 30 hari x10 + 55 = 355.
        res = write_day_edits_batch(p, [
            {"src_row": 2, "day_edits": {"5": 55.0}}])
        assert res["row_results"][0]["total_new"] == 355.0
        with zipfile.ZipFile(p) as zf:
            xml2 = zf.read("xl/worksheets/sheet1.xml").decode()
        # Formula masih ada; cached value = 355.
        assert "<f>SUM(D2:AH2)</f>" in xml2
        assert "<v>355</v>" in xml2

    def test_header_tergeser_didukung(self, tmp_path):
        """File ber-baris judul (header asli baris 3, data baris 4+) —
        writer resolve header tergeser (pola v2.16.2) & menulis baris
        fisik yang benar."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = tmp_path / "SHIFTED.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "REKAP MENTAH"
        ws.append(["REKAP MENTAH BULAN OKTOBER"])        # baris 1 judul
        ws.append([None])                                 # baris 2 kosong
        ws.append(["JENIS", "NAMA BARANG", "NAMA RESTO"] + list(range(1, 32))
                  + ["TOTAL"])                            # baris 3 header
        ws.append(["WASTE", "AYAM", "R1"] + [10] * 31 + [310])  # baris 4
        ws.append(["WASTE", "BEBEK", "R2"] + [20] * 31 + [620])  # baris 5
        wb.save(p)
        # Baris fisik 4 = data pertama; day5 = kol 3+5=8 (1-based).
        write_day_edits_batch(p, [{"src_row": 4, "day_edits": {"5": 55.0}}])
        rows = _read_sheet(p)
        # iter_rows mulai baris 1: rows[3] = baris Excel 4.
        assert rows[3][7] == 55
        # TOTAL = kol 35 (3 teks + 31 hari + 1) → index 0-based 34.
        assert rows[3][34] == 355
        # Baris 5 tak tersentuh.
        assert rows[4][7] == 20

    def test_baris_sparse_sel_disisipkan(self, tmp_path):
        """Baris dgn sel hari KOSONG di XML (data sparse) → sel DIBUAT
        pada posisi kolom benar; TOTAL ikut dihitung ulang."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = _make_workbook(tmp_path, n_rows=4, sparse_rows=(3,))
        # baris Excel 3: hanya day1=5, lain kosong (openpyxl menulis None
        # sbg sel kosong → XML bisa tanpa <c> utk kolom hari itu).
        res = write_day_edits_batch(p, [
            {"src_row": 3, "day_edits": {"7": 42.0, "20": 9.0}}])
        assert res["ok"]
        rows = _read_sheet(p)
        assert rows[2][6 + 6] == 42   # day 7
        assert rows[2][6 + 19] == 9   # day 20
        assert rows[2][37] == 5 + 42 + 9

    def test_row_sama_multi_hari(self, tmp_path):
        """Beberapa hari berbeda pada SATU baris — satu patch, TOTAL
        terhitung sekali."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = _make_workbook(tmp_path, n_rows=3)
        res = write_day_edits_batch(p, [
            {"src_row": 2, "day_edits": {str(d): float(d)
                                         for d in (1, 5, 9, 31)}}])
        assert res["cells_written"] == 4
        rows = _read_sheet(p)
        assert rows[1][6] == 1 and rows[1][10] == 5
        assert rows[1][14] == 9 and rows[1][36] == 31
        assert rows[1][37] == 10 * 27 + 1 + 5 + 9 + 31

    def test_none_ditulis_nol(self, tmp_path):
        """Nilai None → ditulis 0 (konsistensi TOTAL = sum hari;
        konvensi jalur lama v2.18.0 L-7)."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = _make_workbook(tmp_path, n_rows=2)
        write_day_edits_batch(p, [
            {"src_row": 2, "day_edits": {"5": None}}])
        rows = _read_sheet(p)
        assert rows[1][10] == 0
        assert rows[1][37] == 10 * 30

    def test_nilai_lama_dilaporkan(self, tmp_path):
        """changes melaporkan nilai lama (dari XML) utk transparansi
        lama → baru."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = _make_workbook(tmp_path, n_rows=2)
        res = write_day_edits_batch(p, [
            {"src_row": 2, "day_edits": {"5": 55.0}}])
        ch = res["changes"][0]
        assert ch["old"] == 10.0 and ch["new"] == 55.0
        assert ch["cell_ref"] == "K2"  # 6 teks + day5 = kol 11 → K


# ============================================================
# [C] ATOMICITY — file asli utuh saat gagal di fase mana pun
# ============================================================

class TestAtomicity:
    def test_gagal_validasi_file_utuh(self, tmp_path):
        """Hari invalid (99) → raise SEBELUM file disentuh."""
        from waste_anomaly.source_writer import (
            SourceWriteError, write_day_edits_batch)
        p = _make_workbook(tmp_path, n_rows=3)
        before = p.read_bytes()
        with pytest.raises(SourceWriteError):
            write_day_edits_batch(p, [
                {"src_row": 2, "day_edits": {"99": 5.0}}])
        assert p.read_bytes() == before

    def test_gagal_tulis_tmp_file_utuh(self, tmp_path, monkeypatch):
        """_write_zip_replaced_parts gagal (disk penuh) → file asli utuh,
        tmp dibersihkan (tidak ada file tercecer)."""
        import waste_anomaly.source_writer as sw
        p = _make_workbook(tmp_path, n_rows=3)
        before = p.read_bytes()

        def boom(*a, **kw):
            raise sw.SourceWriteError("Gagal menulis ZIP baru (disk penuh)")

        monkeypatch.setattr(sw, "_write_zip_replaced_parts", boom)
        with pytest.raises(sw.SourceWriteError, match="disk penuh"):
            sw.write_day_edits_batch(p, [{"src_row": 2, "day_edits":
                                          {"5": 5.0}}])
        assert p.read_bytes() == before
        leftovers = list(tmp_path.glob("*.tmp_write.*"))
        assert not leftovers, f"tmp tercecer: {leftovers}"

    def test_gagal_replace_file_utuh_rescue_tersedia(self, tmp_path,
                                                     monkeypatch):
        """v2.22.1 — os.replace diblokir permanen (Excel pegang file) →
        file asli utuh + hasil diselamatkan sbg _KOREKSI.xlsx.

        LOCK KONTRAK BARU: file asli TIDAK PERNAH dibuka mode tulis
        (r+/w+/r+b) — fallback in-place DIHAPUS v2.22.1 (crash di tengah
        salin + backup=False = satu-satunya salinan user hancur). Bila
        kode mencoba membuka file asli utk ditulis, test ini GAGAL
        (bukan sekadar diizinkan lalu lolos)."""
        import waste_anomaly.source_writer as sw
        p = _make_workbook(tmp_path, n_rows=3)
        before = p.read_bytes()
        monkeypatch.setattr(sw.time, "sleep", lambda *_a: None)
        real_replace = os.replace

        def selective_replace(a, b):
            if str(b) == str(p):
                raise PermissionError(5, "Excel pegang file asli")
            return real_replace(a, b)

        monkeypatch.setattr(sw.os, "replace", selective_replace)
        real_open = open

        def no_write_open(path, mode="r", *a, **kw):
            # v2.22.1 — guard keras: mode tulis pada file ASLI = pelanggaran
            # kontrak commit atomik murni (fallback in-place terhapus).
            writable = any(ch in str(mode) for ch in ("+", "w", "a", "x"))
            if writable and str(path) == str(p):
                raise AssertionError(
                    "PELANGGARAN KONTRAK v2.22.1: file asli dibuka mode "
                    f"tulis ({mode!r}) — commit wajib murni atomik "
                    "(os.replace), tanpa fallback in-place.")
            return real_open(path, mode, *a, **kw)

        import builtins
        monkeypatch.setattr(builtins, "open", no_write_open)
        with pytest.raises(sw.SourceWriteError, match="_KOREKSI"):
            sw.write_day_edits_batch(p, [{"src_row": 2, "day_edits":
                                          {"5": 55.0}}])
        assert p.read_bytes() == before, "file asli harus utuh"
        rescue = list(tmp_path.glob("*_KOREKSI.xlsx"))
        assert rescue, "file rescue _KOREKSI harus tersedia"
        # Rescue berisi hasil koreksi (day5=55).
        rows = _read_sheet(rescue[0])
        assert rows[1][10] == 55

    def test_commit_tanpa_handle_terbuka_pada_file_sumber(
            self, tmp_path, monkeypatch):
        """v2.22.1 — ANTI WinError 5 (CI Windows): SEMUA handle baca pada
        file sumber HARUS tertutup saat os.replace berjalan.

        Akar masalah (diagnosa /proc/self/fd + log CI Windows): iterator
        openpyxl read-only yang tak habis dikonsumsi menahan fd file
        sumber terbuka. Di Windows, handle tanpa FILE_SHARE_DEletE
        memblokir MoveFileExW → os.replace gagal 9× (WinError 5)
        → commit jatuh ke fallback in-place berbahaya (v2.22.0). Fix:
        semua iterator ditutup eksplisit (gen.close()).

        Test ini menscan /proc/self/fd SAAT os.replace dipanggil (jalur
        lama write_day_edits + jalur batch) — hanya POSIX punya /proc;
        Windows di-lock lewat perilaku (replace sukses = tak ada
        handle)."""
        import waste_anomaly.source_writer as sw
        if not os.path.isdir("/proc/self/fd"):
            pytest.skip("/proc/self/fd tak tersedia (non-POSIX)")
        p = _make_workbook(tmp_path, n_rows=3)
        leaks_at_replace: list[str] = []
        real_replace = os.replace

        def spy_replace(a, b):
            for fd in os.listdir("/proc/self/fd"):
                try:
                    tgt = os.readlink(f"/proc/self/fd/{fd}")
                except OSError:
                    continue
                if str(p) in tgt:
                    leaks_at_replace.append(f"fd={fd} -> {tgt}")
            return real_replace(a, b)

        monkeypatch.setattr(sw.os, "replace", spy_replace)
        # Jalur BATCH
        res = sw.write_day_edits_batch(p, [{"src_row": 2,
                                            "day_edits": {"5": 55.0}}])
        assert res["ok"]
        assert not leaks_at_replace, (
            "v2.22.1 LEAK: handle masih terbuka saat os.replace (blokir "
            "Windows WinError 5): " + "; ".join(leaks_at_replace))
        # Jalur LAMA
        leaks_at_replace.clear()
        res2 = sw.write_day_edits(str(p), 3, {"6": 66.0})
        assert res2["ok"]
        assert not leaks_at_replace, (
            "v2.22.1 LEAK (jalur lama): " + "; ".join(leaks_at_replace))

    def test_gagal_verifikasi_tmp_tidak_dicommit(self, tmp_path,
                                                 monkeypatch):
        """Verifikasi file SEMENTARA gagal → raise SEBELUM os.replace —
        file asli utuh, tidak ada sukses palsu, tmp dibersihkan."""
        import waste_anomaly.source_writer as sw
        p = _make_workbook(tmp_path, n_rows=3)
        before = p.read_bytes()
        calls = {"zip": 0, "replace": 0}
        real_zip = sw._write_zip_replaced_parts
        monkeypatch.setattr(
            sw, "_write_zip_replaced_parts",
            lambda *a, **kw: (calls.__setitem__("zip", calls["zip"] + 1),
                              real_zip(*a, **kw))[1])

        def boom_verify(path, *a, **kw):
            # Hanya gagal utk verifikasi TEMP (path suffix aneh);
            # bila verifikasi final tercapai berarti commit terlanjur.
            if str(path).endswith(tuple(f".tmp_write.{pid}" for pid in [0])
                                  ) or ".tmp_write." in str(path):
                raise sw.SourceWriteError(
                    "VERIFIKASI-TEMP GAGAL: tulis 55 tapi baca-ulang 54")
            return None

        monkeypatch.setattr(sw, "_verify_batch_rows", boom_verify)
        monkeypatch.setattr(
            sw.os, "replace",
            lambda a, b: (calls.__setitem__("replace", calls["replace"] + 1),
                          os.replace(a, b))[1])
        with pytest.raises(sw.SourceWriteError, match="VERIFIKASI-TEMP"):
            sw.write_day_edits_batch(p, [{"src_row": 2, "day_edits":
                                          {"5": 55.0}}])
        assert p.read_bytes() == before
        assert calls["replace"] == 0, (
            "commit TIDAK boleh terjadi bila verifikasi tmp gagal")
        assert not list(tmp_path.glob("*.tmp_write.*"))

    def test_gagal_satu_file_file_lain_lanjut(self, tmp_path, monkeypatch):
        """File A gagal (terkunci), file B sukses — batch tidak berhenti."""
        import waste_anomaly.source_writer as sw
        pa = _make_workbook(tmp_path, name="A.xlsx", n_rows=3)
        pb = _make_workbook(tmp_path, name="B.xlsx", n_rows=3)
        calls = {"n": 0}
        real_batch = sw.write_day_edits_batch

        def flaky(source, updates, **kw):
            calls["n"] += 1
            if "A.xlsx" in str(source):
                raise sw.SourceWriteError("Access denied (Excel terbuka)")
            return real_batch(source, updates, **kw)

        monkeypatch.setattr(sw, "write_day_edits_batch", flaky)
        entries = [
            _entry(pa, 2, {"5": 50.0}, {"5": 10.0}),
            _entry(pb, 2, {"5": 60.0}, {"5": 10.0}),
        ]
        res = _run_worker(entries)
        assert res["done"] == (1, 1)
        # File B tetap ditulis benar.
        assert _read_sheet(pb)[1][10] == 60

    def test_backup_false_default_tanpa_file_backup(self, tmp_path):
        """backup=False → TIDAK ada file .bak-* dibuat (permintaan user
        v2.19.4 — jangan tiba-tiba bikin cadangan)."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = _make_workbook(tmp_path, n_rows=2)
        write_day_edits_batch(p, [{"src_row": 2, "day_edits": {"5": 5.0}}])
        baks = list(tmp_path.glob("*.bak-*"))
        assert not baks


# ============================================================
# [D] KONSISTENSI GRUP — anti korupsi nilai anggota
# ============================================================

class TestGroupConsistency:
    def test_worker_menolak_entry_multi_baris(self, tmp_path):
        """Entry staging ber-src_rows >1 (warisan lama) DITOLAK jujur —
        file TIDAK tersentuh (nilai agregat tak pernah ditulis identik
        ke semua anggota lagi)."""
        p = _make_workbook(tmp_path, n_rows=4)
        before = p.read_bytes()
        e = _entry(p, 2, {"5": 55.0}, {"5": 10.0})
        e["src_rows"] = [2, 3]  # grup 2 anggota (format lama)
        res = _run_worker([e])
        assert res["done"] == (0, 1)
        assert "agregat" in res["fail"][0][1].lower() or \
            "multi-baris" in res["fail"][0][1]
        assert p.read_bytes() == before

    def test_panel_multi_baris_memilih_satu_baris(self, tmp_path,
                                                  monkeypatch):
        """Pop-up grup multi-baris → dialog PILIH baris sumber; entry
        staging hanya membawa baris TERPILIH (anggota lain tak disentuh)."""
        _qapp()
        from PySide6.QtWidgets import QInputDialog
        from ui.state import AppContext
        from ui.view_anomali import DetailPanel
        monkeypatch.setattr(
            QInputDialog, "getItem",
            lambda *a, **kw: ("Baris Excel #12", True))
        _suppress_msgbox(monkeypatch)
        src_path = str(tmp_path / "REKAP MENTAH_TEGAR.xlsx")
        ctx = AppContext({})
        ctx.summary = {"workbook_path": src_path}
        import pandas as pd
        rec = pd.Series({
            "NAMA RESTO": "R1", "NAMA BARANG": "AYAM", "JENIS": "WASTE",
            "__SRC_ROWS": (10, 12, 15), "ANOMALY STATUS": "Normal",
            "ANOMALY SCORE": 0,
        })
        panel = DetailPanel(ctx)
        panel.show_record(rec)
        panel._cur_src_rows = [10, 12, 15]  # paksa grup multi-anggota

        class FakeSP:
            def __init__(self, v):
                self._v = v

            def value(self):
                return self._v

            def setEnabled(self, b):
                pass

        panel._day_orig = {"5": 100.0}
        panel._day_edits = {"5": FakeSP(55.0)}
        panel._on_stage_edits()
        assert ctx.pending_count() == 1
        e = ctx.pending_updates[0]
        assert e["src_rows"] == [12], (
            "entry hanya membawa baris TERPILIH — bukan semua anggota")
        panel.deleteLater()

    def _panel_group_fixture(self, ctx, src_path, rows, day_vals):
        """Panel + record grup multi-anggota + ctx.df ber-baris anggota
        (nilai per-baris utk uji semantik v2.22.1)."""
        _qapp()
        import pandas as pd
        from ui.view_anomali import DetailPanel
        rec = pd.Series({
            "NAMA RESTO": "R1", "NAMA BARANG": "AYAM", "JENIS": "WASTE",
            "KETERANGAN": "Handling", "__SRC_ROWS": tuple(rows),
            "ANOMALY STATUS": "Normal", "ANOMALY SCORE": 0, "5": 100.0,
        })
        # ctx.df: baris detail dgn __SRC_ROW + nilai hari per-baris
        # (baris #10: h5=40; #12: h5=35; #15: h5=25 → jumlah grup 100).
        df = pd.DataFrame({
            "__SRC_ROW": rows,
            "KETERANGAN": ["Handling"] * len(rows),
            "NAMA BARANG": ["AYAM"] * len(rows),
            "NAMA RESTO": ["R1"] * len(rows),
            "JENIS": ["WASTE"] * len(rows),
            "5": day_vals,
        })
        ctx.df = df
        panel = DetailPanel(ctx)
        panel.show_record(rec)
        panel._cur_src_rows = list(rows)
        panel._cur_rec = rec

        class FakeSP:
            def __init__(self, v):
                self._v = v

            def value(self):
                return self._v

            def setEnabled(self, b):
                pass

        panel._day_orig = {"5": 100.0}
        panel._day_edits = {"5": FakeSP(55.0)}
        return panel

    def test_panel_grup_dialog_tampil_nilai_per_baris(self, tmp_path,
                                                      monkeypatch):
        """v2.22.1 — dialog pilih baris MENAMPILKAN nilai AKTUAL tiap
        anggota utk hari yang diedit (h5=40 dst) — pilihan tanpa tebak."""
        from PySide6.QtWidgets import QInputDialog
        from ui.state import AppContext
        captured = {}

        def fake_getitem(parent, title, label, items, cur, editable):
            captured["items"] = list(items)
            return items[2], True  # pilih baris kedua (#12) — index 2
            # (v2.24.0: item 0 = opsi massal 'SEMUA N BARIS', item 1 =
            # baris pertama #10, item 2 = #12, item 3 = #15).

        monkeypatch.setattr(QInputDialog, "getItem", fake_getitem)
        _suppress_msgbox(monkeypatch)
        src_path = str(tmp_path / "REKAP MENTAH_TEGAR.xlsx")
        ctx = AppContext({})
        ctx.summary = {"workbook_path": src_path}
        panel = self._panel_group_fixture(ctx, src_path, [10, 12, 15],
                                          [40.0, 35.0, 25.0])
        try:
            panel._on_stage_edits()
            assert ctx.pending_count() == 1
            items = captured["items"]
            # v2.24.0 — opsi massal 'SEMUA N BARIS' di depan + N baris.
            assert len(items) == 4, items
            assert "SEMUA 3 BARIS" in items[0], items
            assert "h5=40" in items[1], items
            assert "h5=35" in items[2], items
            assert "h5=25" in items[3], items
        finally:
            panel.deleteLater()

    def test_panel_grup_nilai_lama_rebase_baris_terpilih(self, tmp_path,
                                                          monkeypatch):
        """v2.22.1 — SEMANTIK TUNTAS: day_orig entry = nilai AKTUAL baris
        TERPILIH (bukan jumlah grup) — tabel Update nilai menampilkan
        lama→baru yang benar-benar ditulis ke Excel (35 → 55, bukan
        100 → 55)."""
        from PySide6.QtWidgets import QInputDialog
        from ui.state import AppContext
        monkeypatch.setattr(
            QInputDialog, "getItem",
            lambda *a, **kw: (a[3][2], True))  # items index 2 → #12
            # (v2.24.0: item 0 = opsi massal 'SEMUA N BARIS' — baris
            # pertama kini di index 1, kedua di index 2).
        _suppress_msgbox(monkeypatch)
        src_path = str(tmp_path / "REKAP MENTAH_TEGAR.xlsx")
        ctx = AppContext({})
        ctx.summary = {"workbook_path": src_path}
        panel = self._panel_group_fixture(ctx, src_path, [10, 12, 15],
                                          [40.0, 35.0, 25.0])
        try:
            panel._on_stage_edits()
            e = ctx.pending_updates[0]
            assert e["src_rows"] == [12]
            assert e["day_orig"]["5"] == 35.0, (
                "nilai lama harus nilai BARIS #12 (35) — bukan jumlah "
                f"grup (100): {e['day_orig']}")
            assert e["day_edits"]["5"] == 55.0
        finally:
            panel.deleteLater()

    def test_panel_grup_fallback_tanpa_df_jujur(self, tmp_path,
                                                 monkeypatch):
        """ctx.df tak tersedia → nilai per-baris tak terpetakan —
        fallback jujur: day_orig tetap jumlah grup (perilaku lama),
        tulisan ke Excel tetap nilai mutlak baris (worker+writer
        membaca nilai lama sebenarnya dari XML sumber)."""
        from PySide6.QtWidgets import QInputDialog
        from ui.state import AppContext
        monkeypatch.setattr(
            QInputDialog, "getItem",
            lambda *a, **kw: ("Baris Excel #10", True))
        _suppress_msgbox(monkeypatch)
        src_path = str(tmp_path / "REKAP MENTAH_TEGAR.xlsx")
        ctx = AppContext({})
        ctx.summary = {"workbook_path": src_path}
        panel = self._panel_group_fixture(ctx, src_path, [10, 12],
                                          [40.0, 35.0])
        ctx.df = None  # df hilang — fallback
        try:
            panel._on_stage_edits()
            e = ctx.pending_updates[0]
            assert e["src_rows"] == [10]
            assert e["day_orig"]["5"] == 100.0  # agregat (fallback jujur)
        finally:
            panel.deleteLater()

    def test_panel_multi_baris_dialog_batal(self, tmp_path, monkeypatch):
        """Dialog pilihan baris dibatalkan → TIDAK ada entry ditampung."""
        _qapp()
        from PySide6.QtWidgets import QInputDialog
        from ui.state import AppContext
        from ui.view_anomali import DetailPanel
        monkeypatch.setattr(
            QInputDialog, "getItem",
            lambda *a, **kw: ("Baris Excel #10", False))
        _suppress_msgbox(monkeypatch)
        ctx = AppContext({})
        ctx.summary = {"workbook_path": str(tmp_path / "X.xlsx")}
        import pandas as pd
        rec = pd.Series({"NAMA RESTO": "R1", "NAMA BARANG": "AYAM",
                         "__SRC_ROWS": (10, 12), "ANOMALY STATUS": "Normal",
                         "ANOMALY SCORE": 0})
        panel = DetailPanel(ctx)
        panel.show_record(rec)
        panel._cur_src_rows = [10, 12]

        class FakeSP:
            def __init__(self, v):
                self._v = v

            def value(self):
                return self._v

            def setEnabled(self, b):
                pass

        panel._day_orig = {"5": 100.0}
        panel._day_edits = {"5": FakeSP(55.0)}
        panel._on_stage_edits()
        assert ctx.pending_count() == 0
        panel.deleteLater()


# ============================================================
# [E] PROGRESS SYSTEM
# ============================================================

class TestProgressSystem:
    def _run_with_stages(self, entries):
        return _run_worker(entries)

    def test_fase_berurutan_lengkap(self, tmp_path):
        """Seluruh fase (VALIDATING..COMPLETED) dipancar berurutan;
        tidak ada fase terminal sebelum selesai."""
        p = _make_workbook(tmp_path, n_rows=3)
        res = self._run_with_stages([
            _entry(p, 2, {"5": 55.0}, {"5": 10.0})])
        phases = [s["phase"] for s in res["stages"]]
        # Urutan relatif fase inti harus naik (boleh ada pengulangan
        # sub-progres dgn fase sama).
        order = ["VALIDATING", "READING_SOURCE", "RESOLVING_SHEET",
                 "APPLYING_EDITS", "RECALCULATING_TOTAL", "BUILDING_TEMP",
                 "REPLACING_SOURCE", "VERIFYING", "COMPLETED"]
        seen = []
        for ph in phases:
            if ph in order and (not seen or seen[-1] != ph):
                if ph not in seen:
                    seen.append(ph)
        assert seen == order, f"fase tak berurutan: {seen}"

    def test_persen_monotonik_tak_100_sebelum_verifikasi(self, tmp_path):
        """Persen naik monoton; 100% HANYA setelah verifikasi selesai /
        COMPLETED (tak meloncat sebelum VERIFYING)."""
        p = _make_workbook(tmp_path, n_rows=4)
        res = self._run_with_stages([
            _entry(p, 2, {"5": 55.0}, {"5": 10.0}),
            _entry(p, 3, {"6": 66.0}, {"6": 11.0}),
        ])
        pcts = [s["percent"] for s in res["stages"]]
        assert all(a <= b for a, b in zip(pcts, pcts[1:])), pcts
        assert pcts[-1] == 100.0
        # Sebelum fase VERIFYING pertama selesai, persen < 100.
        for s in res["stages"]:
            if s["phase"] == "COMPLETED":
                break
            assert s["percent"] < 100.0, (
                f"100% sebelum verifikasi tuntas: {s}")
        # Fase FAILED/CANCELLED tidak muncul saat sukses.
        assert not any(s["phase"] in ("FAILED", "CANCELLED")
                       for s in res["stages"])

    def test_payload_struktur_lengkap(self, tmp_path):
        """Payload stage membawa SELURUH field kontrak (phase,
        current_file, file_index, total_files, processed_entries,
        total_entries, processed_rows, total_rows, processed_cells,
        total_cells, percent, message)."""
        p = _make_workbook(tmp_path, n_rows=3)
        res = self._run_with_stages([
            _entry(p, 2, {"5": 55.0}, {"5": 10.0})])
        assert res["stages"]
        need = {"phase", "current_file", "file_index", "total_files",
                "processed_entries", "total_entries", "processed_rows",
                "total_rows", "processed_cells", "total_cells",
                "percent", "message"}
        for s in res["stages"]:
            missing = need - set(s)
            assert not missing, f"payload kurang field {missing}: {s}"

    def test_error_memancar_failed(self, tmp_path):
        """File hilang → stage FAILED dipancar (bukan completed); entry
        failed; pesan jelas."""
        res = self._run_with_stages([
            _entry(tmp_path / "TIDAK_ADA.xlsx", 2, {"5": 5.0},
                   {"5": 0.0})])
        phases = [s["phase"] for s in res["stages"]]
        assert "FAILED" in phases
        assert phases[-1] == "FAILED", (
            f"fase terminal harus FAILED, dapat {phases[-1]}")
        assert res["done"] == (0, 1)

    def test_cancel_memancar_cancelled_entry_pending(self, tmp_path):
        """Cancel antar file → stage CANCELLED dipancar; entry sisanya
        TETAP PENDING (bukan failed); file yang sudah commit tetap
        tersimpan."""
        files = [_make_workbook(tmp_path, name=f"RK{k}.xlsx", n_rows=2)
                 for k in range(4)]
        from ui.workers import BatchUpdateWorker
        entries = [_entry(f, 2, {"5": float(k + 1)}, {"5": 10.0})
                   for k, f in enumerate(files)]
        w = BatchUpdateWorker(entries, parent=None)
        stages = []
        done = {"v": None}

        def on_progress(idx, ok, msg):
            entries[idx]["status"] = "done" if ok else "failed"
            if idx == 1:
                w.cancel()

        w.progress.connect(on_progress)
        w.stage.connect(lambda s: stages.append(dict(s)))
        w.done.connect(lambda a, b: done.__setitem__("v", (a, b)))
        w.run()
        phases = [s["phase"] for s in stages]
        assert "CANCELLED" in phases
        # COMPLETED per-file (file 0-1 sukses) sah; fase TERMINAL harus
        # CANCELLED — bukan FAILED.
        assert phases[-1] == "CANCELLED", (
            f"fase terminal harus CANCELLED, dapat {phases[-1]}")
        assert "FAILED" not in phases
        ok, _ = done["v"]
        assert ok == 2
        assert entries[0]["status"] == "done"
        assert entries[1]["status"] == "done"
        for i in (2, 3):
            assert entries[i]["status"] == "pending"
        # File 0-1 tersimpan; file 2-3 tak tersentuh (nilai lama).
        assert _read_sheet(files[0])[1][10] == 1
        assert _read_sheet(files[2])[1][10] == 10

    def test_ui_responsif_selama_proses(self, tmp_path):
        """Worker berjalan di THREAD NYATA (start()) — UI memproses event
        selama batch berjalan; sinyal stage diterima lintas-thread."""
        _qapp()
        from ui.workers import BatchUpdateWorker
        p = _make_workbook(tmp_path, n_rows=60)
        entries = [_entry(p, r, {"5": 55.0}, {"5": 10.0})
                   for r in range(2, 22)]
        w = BatchUpdateWorker(entries, parent=None)
        got = {"stages": 0, "done": False}
        w.stage.connect(lambda s: got.__setitem__("stages",
                                                  got["stages"] + 1))
        w.done.connect(lambda a, b: got.__setitem__("done", True))
        w.start()
        deadline = time.time() + 60
        spins = 0
        while w.isRunning() and time.time() < deadline:
            _qapp().processEvents()  # UI thread tetap hidup
            spins += 1
        w.wait(5000)
        # Sinyal queued (cross-thread) terkirim saat event loop berputar —
        # beri beberapa putaran pasca-wait supaya done/stage pasti sampai.
        for _ in range(20):
            _qapp().processEvents()
        assert got["done"], "worker harus selesai"
        assert got["stages"] > 0, "sinyal stage harus diterima UI thread"
        assert spins > 0, "event loop UI harus dapat berputar selama proses"

    def test_summary_kaya_lengkap(self, tmp_path):
        """summary signal membawa statistik lengkap (files/entries/rows/
        cells/totals/duration/file_results/status)."""
        p = _make_workbook(tmp_path, n_rows=3)
        res = self._run_with_stages([
            _entry(p, 2, {"5": 55.0}, {"5": 10.0}),
            _entry(p, 3, {"6": 66.0}, {"6": 11.0}),
        ])
        s = res["summary"]
        assert s["status"] == "completed"
        assert s["files_processed"] == 1
        assert s["entries_ok"] == 2 and s["entries_failed"] == 0
        assert s["rows_written"] == 2 and s["cells_written"] == 2
        assert s["totals_updated"] == 2
        assert s["duration_s"] > 0
        assert len(s["file_results"]) == 1
        fr = s["file_results"][0]
        assert fr["ok"] and fr["rows"] == 2 and fr["cells"] == 2


# ============================================================
# [F] PERFORMANCE COUNTS — jumlah pekerjaan, bukan waktu absolut
# ============================================================

class TestPerformanceCounts:
    def _instrument(self, monkeypatch):
        import waste_anomaly.source_writer as sw
        counts = {"zip": 0, "opens": 0}
        real_zip = sw._write_zip_replaced_parts
        real_open = sw.load_workbook

        def zip_spy(*a, **kw):
            counts["zip"] += 1
            return real_zip(*a, **kw)

        def open_spy(*a, **kw):
            counts["opens"] += 1
            return real_open(*a, **kw)

        monkeypatch.setattr(sw, "_write_zip_replaced_parts", zip_spy)
        monkeypatch.setattr(sw, "load_workbook", open_spy)
        return counts

    def test_satu_rewrite_per_file_bukan_per_koreksi(self, tmp_path,
                                                     monkeypatch):
        """6 koreksi satu file → jalur BARU: 1 full ZIP rewrite (jalur
        lama: 6 — satu per koreksi). Ini target utama arsitektur."""
        from waste_anomaly.source_writer import write_day_edits_batch
        p = _make_workbook(tmp_path, n_rows=10)
        counts = self._instrument(monkeypatch)
        updates = [{"src_row": r, "day_edits": {"5": float(r)}}
                   for r in range(2, 8)]
        write_day_edits_batch(p, updates)
        assert counts["zip"] == 1, (
            f"true batch: 1 rewrite per file, dapat {counts['zip']}")

    def test_jalur_lama_rewrite_per_koreksi(self, tmp_path, monkeypatch):
        """KONTRAS (bukti bottleneck): jalur lama write_day_edits dipanggil
        6× → 6 full ZIP rewrite. Menjelaskan mengapa batch dibangun."""
        from waste_anomaly.source_writer import write_day_edits
        p = _make_workbook(tmp_path, n_rows=10)
        counts = self._instrument(monkeypatch)
        for r in range(2, 8):
            write_day_edits(p, r, {"5": float(r)})
        assert counts["zip"] == 6

    def test_openpyxl_opens_batch_lebih_sedikit(self, tmp_path,
                                                monkeypatch):
        """6 koreksi satu file → batch: 3 openpyxl opens (header + verif
        tmp + verif final); jalur lama: 2×6 = 12 (baca + verifikasi per
        baris)."""
        from waste_anomaly.source_writer import (
            write_day_edits, write_day_edits_batch)
        p = _make_workbook(tmp_path, n_rows=10)
        counts = self._instrument(monkeypatch)
        write_day_edits_batch(p, [
            {"src_row": r, "day_edits": {"5": float(r)}}
            for r in range(2, 8)])
        batch_opens = counts["opens"]
        assert batch_opens == 3, f"batch: 3 opens, dapat {batch_opens}"
        p2 = _make_workbook(tmp_path, name="OLD.xlsx", n_rows=10)
        counts2 = self._instrument(monkeypatch)
        for r in range(2, 8):
            write_day_edits(p2, r, {"5": float(r)})
        assert counts2["opens"] == 12
        assert batch_opens < counts2["opens"]

    def test_batch_lebih_cepat_dari_loop_lama(self, tmp_path,
                                              monkeypatch):
        """Relatif (bukan absolut): 5 koreksi di workbook 800 baris —
        total waktu batch < total waktu loop write_day_edits (rewrite
        5× vs 1× mendominasi di semua mesin)."""
        from waste_anomaly.source_writer import (
            write_day_edits, write_day_edits_batch)
        p_old = _make_workbook(tmp_path, name="OLD.xlsx", n_rows=800)
        p_new = _make_workbook(tmp_path, name="NEW.xlsx", n_rows=800)
        updates = [{"src_row": r, "day_edits": {"5": float(r)}}
                   for r in (2, 100, 300, 500, 700)]
        t0 = time.perf_counter()
        for u in updates:
            write_day_edits(p_old, u["src_row"], u["day_edits"])
        t_old = time.perf_counter() - t0
        t0 = time.perf_counter()
        write_day_edits_batch(p_new, updates)
        t_new = time.perf_counter() - t0
        # Hasil identik di kedua jalur (akurasi tak dikorbankan).
        assert _read_sheet(p_old)[99][10] == 100.0
        assert _read_sheet(p_new)[99][10] == 100.0
        assert _read_sheet(p_old)[699][10] == 700.0
        assert _read_sheet(p_new)[699][10] == 700.0
        assert t_new < t_old, (
            f"batch harus lebih cepat: new={t_new:.3f}s vs "
            f"old={t_old:.3f}s")
        ratio = t_old / max(t_new, 1e-9)
        print(f"\n[bench in-test] old={t_old:.3f}s new={t_new:.3f}s "
              f"speedup={ratio:.1f}x (5 koreksi, 800 baris)")
