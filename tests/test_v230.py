"""test_v230.py — v2.23.0 PINDAH KETERANGAN (transfer nilai antar kategori).

Fitur: selain koreksi nilai hari 1-31, aplikasi bisa MEMINDAHKAN nilai
dari satu KETERANGAN ke KETERANGAN lain (bukan ganti teks): nilai hari
terpilih baris asal → 0, nilai tujuan = lama + dipindah (JANGAN
menimpa — spec C.2), baris tujuan baru dibuat bila belum ada (clone
identitas + KETERANGAN tujuan), TOTAL dihitung ulang semua baris
terdampak, ditulis dalam SATU transaksi per file + verifikasi penuh.

Cover (spec K — TEST 1-17 wajib + validasi J + worker E2E + UI):
  [A] TEST 1-9   — skenario transfer inti (inline-string & shared-strings).
  [B] TEST 10/16/17 — integritas: sharedStrings/inline/style/formula/XML,
                   JENIS tak pernah berubah, hari tak terpilih identik.
  [C] TEST 11/14/15 — campuran update+transfer SATU transaksi; 1 ZIP
                   rewrite per file; entry done tak diproses ulang.
  [D] TEST 12    — atomicity: gagal tengah proses → file asli utuh.
  [E] TEST 13 + J — nilai berubah sejak staging (konflik J.7/J.8),
                   J.1-J.4, J.9 (jumlah konsisten), J.10 (konflik dua
                   tujuan), konflik transfer vs update.
  [F] Worker E2E — status per entry, fase progres 11 tahap, payload.
  [G] Dialog/UI — helper murni df, TransferKetDialog entry, tombol
                   pop-up, tabel staging.
  [H] DATA-REAL — salinan sementara workbook aktual (ADONAN PANGSIT
                   row3→row2; skip otomatis bila file tak ada).
"""
from __future__ import annotations

import os
import sys
import time
import zipfile
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl  # noqa: E402
import pytest  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

REPO = Path(__file__).resolve().parent.parent
REAL_WB = REPO / "REKAP MENTAH_01-07 OKTOBER 2026_TEGAR.xlsx"


def _qapp():
    from PySide6.QtWidgets import QApplication
    return QApplication.instance() or QApplication(sys.argv)


def _suppress_msgbox(monkeypatch):
    """Monkeypatch SEMUA static QMessageBox + instance exec() (anti modal
    hang offscreen — pola test_v2195/v2220)."""
    from PySide6.QtWidgets import QMessageBox
    SB = QMessageBox.StandardButton
    monkeypatch.setattr(QMessageBox, "information", lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "warning", lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "critical", lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **kw: SB.Yes)
    monkeypatch.setattr(QMessageBox, "exec", lambda *a, **kw: SB.Yes)


# ============================================================
# FIXTURES — workbook sintetis (dua konvensi penyimpanan teks)
# ============================================================

_DAY_COLS = list(range(1, 32))  # kolom 9..39
_TOTAL_COL = 42
_KET_COL = 6


def _make_wb(tmp_path, name="REKAP MENTAH_TR.xlsx") -> Path:
    """Workbook sintetis openpyxl (teks INLINE — konvensi openpyxl baru).

    Baris (identitas ADONAN PANGSIT mirip workbook aktual):
      #2 Over Stock    1041.BDGUKU — semua hari 0
      #3 Handling      1041.BDGUKU — hari 1-7: 135,195,210,255,180,165,255
      #4 Kualitas Int. 1041.BDGUKU — semua 0
      #5 Alat/ Mesin   1041.BDGUKU — semua 0
      #6 Handling      1042.X      — hari 1-2: 60,60 (resto BEDA)
      #7 Over Stock    1042.X      — semua 0 (resto BEDA)
      #8 Handling      1041.BDGUKU — JENIS 'TRIAL' beda, hari 5: 50
      #9 Over Stock    1041.BDGUKU — JENIS 'TRIAL' beda, semua 0
     #10 Handling      1041.BDGUKU — SATUAN 'PCS' beda, hari 7: 70
     #11 Over Stock    1041.BDGUKU — SATUAN 'PCS' beda, semua 0
    """
    p = tmp_path / name
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "REKAP MENTAH"
    ws.append(["KATEGORI", "SOURCE DATA", "JENIS", "STATUS", "NAMA BARANG",
               "KETERANGAN", "PENYEBAB", "SATUAN"] + _DAY_COLS
              + ["NAMA RESTO", "PIC", "TOTAL"])

    def row(ket, days, resto="1041.BDGUKU", jenis="WASTE", satuan="GR",
            barang="ADONAN PANGSIT (V.20)",
            src="WASTE BAHAN dan PACKAGING"):
        vals = ["COM DEVIASI", src, jenis, "DEVIASI", barang, ket,
                f"{barang} Karena {ket}", satuan]
        vals += list(days) + [resto, "TEGAR", None]
        ws.append(vals)
        r = ws.max_row
        ws.cell(row=r, column=_TOTAL_COL).value = f"=SUM(I{r}:AM{r})"

    H = [135, 195, 210, 255, 180, 165, 255] + [0] * 24
    row("Over Stock", [0] * 31)
    row("Handling", H)
    row("Kualitas Internal", [0] * 31)
    row("Alat/ Mesin", [0] * 31)
    row("Handling", [60, 60] + [0] * 29, resto="1042.X")
    row("Over Stock", [0] * 31, resto="1042.X")
    row("Handling", [0, 0, 0, 0, 50] + [0] * 26, jenis="TRIAL")
    row("Over Stock", [0] * 31, jenis="TRIAL")
    row("Handling", [0] * 6 + [70] + [0] * 24, satuan="PCS")
    row("Over Stock", [0] * 31, satuan="PCS")
    ws2 = wb.create_sheet("DATA LAIN")
    ws2.append(["KOL", "VAL"])
    for i in range(5):
        ws2.append([f"k{i}", i * 3])
    wb.save(p)
    return p


def _make_sst_wb(tmp_path, name="REKAP MENTAH_SST.xlsx",
                 dup_targets=False) -> Path:
    """Workbook sintetis RAW-XML — konvensi file aktual: sharedStrings
    (t="s"), TOTAL shared-formula per blok + calcChain + [Content_Types].

    dup_targets=True → tambah baris Over Stock KEDUA identitas sama
    (baris #7 & #12) utk uji kandidat tujuan >1 (spec D.8)."""
    from openpyxl.utils import get_column_letter
    kets = ["KATEGORI", "SOURCE DATA", "JENIS", "STATUS", "NAMA BARANG",
            "KETERANGAN", "PENYEBAB", "SATUAN", "NAMA RESTO", "PIC",
            "TOTAL", "Over Stock", "Handling", "Kualitas Internal",
            "COM DEVIASI", "WASTE BAHAN dan PACKAGING", "WASTE", "DEVIASI",
            "ADONAN PANGSIT (V.20)", "ADONAN Karena", "GR", "1041.BDGUKU",
            "TEGAR", "Kualitas Eksternal", "SUSUT KITCHEN", "Alat/ Mesin",
            "1042.X"]
    IDX = {k: i for i, k in enumerate(kets)}

    def s(letter, r, txt):
        return f'<c r="{letter}{r}" t="s"><v>{IDX[txt]}</v></c>'

    rows = [("Over Stock", [0] * 31, "1041.BDGUKU"),
            ("Handling", [135, 195, 210, 255, 180, 165, 255] + [0] * 24,
             "1041.BDGUKU"),
            ("Kualitas Internal", [0] * 31, "1041.BDGUKU"),
            ("Alat/ Mesin", [0] * 31, "1041.BDGUKU"),
            ("Handling", [60, 60] + [0] * 29, "1042.X"),
            ("Over Stock", [0] * 31, "1042.X")]
    if dup_targets:
        # 2 baris Over Stock identitas SAMA (kandidat ambigu utk D.8).
        rows.append(("Handling", [0] * 4 + [80] + [0] * 26, "1041.BDGUKU"))
        rows.append(("Over Stock", [0] * 31, "1041.BDGUKU"))
        rows.append(("Over Stock", [0] * 31, "1041.BDGUKU"))
    n_data = len(rows)
    n_last = n_data + 1

    hdr = ['<row r="1" spans="1:42">']
    for ci, nm in enumerate(["KATEGORI", "SOURCE DATA", "JENIS", "STATUS",
                             "NAMA BARANG", "KETERANGAN", "PENYEBAB",
                             "SATUAN"], start=1):
        hdr.append(s(get_column_letter(ci), 1, nm))
    for i in range(31):
        hdr.append(f'<c r="{get_column_letter(9 + i)}1"><v>{i + 1}</v></c>')
    hdr.append(s("AN", 1, "NAMA RESTO"))
    hdr.append(s("AO", 1, "PIC"))
    hdr.append(s("AP", 1, "TOTAL"))
    hdr.append("</row>")
    body = ["".join(hdr)]
    n_refs = 11  # header t="s"
    for i, (ket, days, resto) in enumerate(rows):
        r = i + 2
        cells = [s("A", r, "COM DEVIASI"),
                 s("B", r, "WASTE BAHAN dan PACKAGING"),
                 s("C", r, "WASTE"), s("D", r, "DEVIASI"),
                 s("E", r, "ADONAN PANGSIT (V.20)"), s("F", r, ket),
                 s("G", r, "ADONAN Karena"), s("H", r, "GR")]
        for di, d in enumerate(days):
            cells.append(
                f'<c r="{get_column_letter(9 + di)}{r}"><v>{d}</v></c>')
        cells.append(s("AN", r, resto))
        cells.append(s("AO", r, "TEGAR"))
        tot = sum(days)
        # Shared formula TOTAL: master di r=2 (blok AP2:AP{n_last}) +
        # slave <f t="shared" si="0"/> — meniru struktur file aktual.
        if r == 2:
            cells.append(
                f'<c r="AP{r}"><f t="shared" ref="AP2:AP{n_last}" si="0">'
                f'SUM(I{r}:O{r})</f><v>{tot}</v></c>')
        else:
            cells.append(
                f'<c r="AP{r}"><f t="shared" si="0"/><v>{tot}</v></c>')
        body.append(f'<row r="{r}" spans="1:42">{"".join(cells)}</row>')
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml'
        '/2006/main">'
        f'<dimension ref="A1:AP{n_last}"/>'
        '<sheetData>' + "".join(body) + '</sheetData>'
        '<pageMargins/></worksheet>')
    n_refs += n_data * 10  # t="s" per baris data (10 sel teks)
    sst_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006'
        f'/main" count="{n_refs}" uniqueCount="{len(kets)}">'
        + "".join(f"<si><t>{k}</t></si>" for k in kets) + "</sst>")
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/'
        'content-types">'
        '<Default Extension="rels" ContentType="application/vnd.'
        'openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/'
        'vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType='
        '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
        'worksheet+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType='
        '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
        'sharedStrings+xml"/>'
        '<Override PartName="/xl/calcChain.xml" ContentType='
        '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
        'calcChain+xml"/></Types>')
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/'
        '2006/main" xmlns:r="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships">'
        '<sheets><sheet name="REKAP MENTAH" sheetId="1" r:id="rId1"/>'
        "</sheets></workbook>")
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/'
        '2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships/worksheet" Target='
        '"worksheets/sheet1.xml"/></Relationships>')
    calc = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/'
        '2006/main"><c r="AP2" i="3"/><c r="AP3" i="3" l="1"/></calcChain>')

    p = tmp_path / name
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct_xml)
        z.writestr("_rels/.rels", rels.replace(
            "worksheets/sheet1.xml", "xl/workbook.xml"))
        z.writestr("xl/workbook.xml", wb_xml)
        z.writestr("xl/_rels/workbook.xml.rels", rels)
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        z.writestr("xl/sharedStrings.xml", sst_xml)
        z.writestr("xl/calcChain.xml", calc)
    return p


def _read_row(p, row, sheet="REKAP MENTAH", data_only=True):
    wb = openpyxl.load_workbook(str(p), read_only=True,
                                data_only=data_only)
    try:
        ws = wb[sheet]
        it = ws.iter_rows(min_row=row, max_row=row, values_only=True)
        vals = next(it)
        it.close()
        return list(vals)
    finally:
        wb.close()


def _read_formula(p, row, col=_TOTAL_COL):
    wb = openpyxl.load_workbook(str(p))
    try:
        return wb["REKAP MENTAH"].cell(row=row, column=col).value
    finally:
        wb.close()


def _transfer(src_row=3, ket_asal="Handling", ket_tujuan="Over Stock",
              days=None, **kw):
    if days is None:
        days = {"7": 255.0}
    t = {"src_row": src_row, "ket_asal": ket_asal,
         "ket_tujuan": ket_tujuan, "days": dict(days), "entry_ref": 0}
    t.update(kw)
    return t


def _update(src_row, day_edits, **kw):
    u = {"src_row": src_row, "day_edits": dict(day_edits)}
    u.update(kw)
    return u


def _run_transfer(p, transfers, **kw):
    from waste_anomaly.source_writer import write_update_ops
    return write_update_ops(p, transfers=transfers, **kw)


def _entry_update(source, row, day_edits, day_orig, **kw):
    e = {"source": str(source), "src_rows": [row],
         "day_edits": dict(day_edits), "day_orig": dict(day_orig),
         "label": "test", "jenis": "WASTE", "barang": "AYAM",
         "resto": "R1", "status": "pending"}
    e.update(kw)
    return e


def _entry_transfer(source, src_row=3, ket_asal="Handling",
                    ket_tujuan="Over Stock", days=None, **kw):
    if days is None:
        days = {"7": 255.0}
    e = {"source": str(source), "src_rows": [src_row], "op": "transfer",
         "ket_asal": ket_asal, "ket_tujuan": ket_tujuan,
         "days": dict(days), "label": "test", "jenis": "WASTE",
         "barang": "ADONAN PANGSIT (V.20)", "resto": "1041.BDGUKU",
         "keterangan": ket_asal, "status": "pending"}
    e.update(kw)
    return e


def _run_worker(entries):
    """Jalankan BatchUpdateWorker sinkron (run() langsung) + kumpulkan
    hasil signal (pola test_v2220)."""
    from ui.workers import BatchUpdateWorker
    w = BatchUpdateWorker(entries, parent=None)
    out = {"progress": [], "stages": [], "summary": None, "done": None}
    w.progress.connect(lambda i, ok, m: out["progress"].append((i, ok, m)))
    w.stage.connect(lambda d: out["stages"].append(d))
    w.done.connect(lambda ok, fail: out.update(done=(ok, fail)))
    w.summary.connect(lambda s: out.update(summary=s))
    w.run()
    w.wait(0)
    # Mirror UpdateView._on_progress: tandai status entry dari event
    # progress (idx, ok, msg) — worker tak memutasi ctx langsung.
    for i, ok, msg in out["progress"]:
        if 0 <= i < len(entries):
            entries[i]["status"] = "done" if ok else "failed"
            entries[i]["error"] = None if ok else msg
    return out


# ============================================================
# [A] TEST 1-9 — SKENARIO INTI (spec C/K)
# ============================================================

class TestCoreScenarios:
    def test_1_transfer_ke_tujuan_kosong(self, tmp_path):
        """TEST 1: Handling 255 → Over Stock 0. Hasil: Handling 0,
        Over Stock 255 (nilai penuh berpindah — JENIS tetap)."""
        p = _make_wb(tmp_path)
        res = _run_transfer(p, [_transfer()])
        assert res["ok"] and res["verified"]
        tr = res["transfer_results"][0]
        assert tr["ok"] and tr["target_row"] == 2 and not tr["new_row"]
        r2, r3 = _read_row(p, 2), _read_row(p, 3)
        assert r2[14] == 255 and r3[14] == 0          # hari 7 (kol 15)
        assert r2[5] == "Over Stock" and r3[5] == "Handling"
        assert r2[2] == "WASTE" and r3[2] == "WASTE"  # JENIS tetap

    def test_2_transfer_ke_tujuan_bernilai(self, tmp_path):
        """TEST 2: Handling 255 → Over Stock 40. Hasil: Handling 0,
        Over Stock 295 (= 40 + 255 — DILARANG menimpa 40)."""
        p = _make_wb(tmp_path)
        # beri nilai awal 40 di baris Over Stock hari 7 via update murni.
        from waste_anomaly.source_writer import write_day_edits_batch
        write_day_edits_batch(p, [{"src_row": 2,
                                   "day_edits": {"7": 40.0}}])
        res = _run_transfer(p, [_transfer(days={"7": 255.0},
                                          target_vals={"7": 40.0})])
        assert res["ok"]
        r2, r3 = _read_row(p, 2), _read_row(p, 3)
        assert r2[14] == 295 and r3[14] == 0
        assert res["transfer_results"][0]["target_after"] == {"7": 295.0}

    def test_3_baris_tujuan_baru_dibuat(self, tmp_path):
        """TEST 3: baris Over Stock tak ada (kategori lain) → sistem
        MEMBUAT baris baru: identitas clone, KETERANGAN tujuan, hanya
        hari terpilih terisi, hari lain 0, TOTAL formula + nilai."""
        p = _make_wb(tmp_path)
        res = _run_transfer(p, [_transfer(ket_tujuan="Kualitas Eksternal",
                                          days={"5": 180.0, "6": 165.0})])
        assert res["ok"] and res["rows_created"] == 1
        tr = res["transfer_results"][0]
        assert tr["new_row"] and tr["target_row"] == 12  # 11 baris + 1
        r12 = _read_row(p, 12)
        r3 = _read_row(p, 3)
        assert r12[5] == "Kualitas Eksternal"
        assert r12[4] == "ADONAN PANGSIT (V.20)"    # NAMA BARANG clone
        assert r12[39] == "1041.BDGUKU"             # NAMA RESTO clone
        assert r12[1] == "WASTE BAHAN dan PACKAGING"  # SOURCE DATA clone
        assert r12[2] == "WASTE" and r12[7] == "GR"  # JENIS & SATUAN clone
        assert r12[40] == "TEGAR"                    # PIC clone
        assert r12[12] == 180 and r12[13] == 165     # hari 5 & 6
        assert r12[14] == 0                          # hari 7 = 0
        # hari LAIN (selain 5 & 6) = 0 semua.
        assert all(v == 0 for i, v in enumerate(r12[8:39])
                   if i not in (4, 5))
        assert r3[12] == 0 and r3[13] == 0           # sumber dinol-kan
        # TOTAL baris baru: formula =SUM(hari 1..31) + cached value.
        assert _read_formula(p, 12) == "=SUM(I12:AM12)"

    def test_4_multi_hari_hanya_terpilih_berubah(self, tmp_path):
        """TEST 4: pindah hari 5 & 7 saja — hari 9 dst TIDAK berubah di
        kedua baris (spec C.3)."""
        p = _make_wb(tmp_path)
        # hari 9 diberi nilai dulu (Handling 50; Over Stock 20).
        from waste_anomaly.source_writer import write_day_edits_batch
        write_day_edits_batch(p, [
            {"src_row": 3, "day_edits": {"9": 50.0}},
            {"src_row": 2, "day_edits": {"9": 20.0}}])
        res = _run_transfer(p, [_transfer(days={"5": 180.0, "7": 255.0})])
        assert res["ok"]
        r2, r3 = _read_row(p, 2), _read_row(p, 3)
        assert r3[12] == 0 and r3[14] == 0           # h5, h7 → 0
        assert r2[12] == 180 and r2[14] == 255       # tujuan menerima
        assert r3[16] == 50 and r2[16] == 20         # h9 TETAP (kol 17)
        # hari tak tersentuh lain juga tetap.
        assert r3[8] == 135 and r2[8] == 0           # h1

    def test_5_resto_beda_tidak_silang(self, tmp_path):
        """TEST 5: barang sama tapi resto beda → TIDAK ada pemindahan
        silang (Over Stock 1042.X tak tersentuh; baris baru utk resto
        asal dibuat bila perlu)."""
        p = _make_wb(tmp_path)
        res = _run_transfer(p, [_transfer(src_row=6,
                                          ket_tujuan="Kualitas Eksternal",
                                          days={"1": 60.0})])
        assert res["ok"]
        # Baris 7 (Over Stock resto 1042.X) TIDAK menerima nilai.
        r7 = _read_row(p, 7)
        assert r7[8] == 0 and r7[5] == "Over Stock"
        assert r7[39] == "1042.X"
        # Baris baru dibuat utk identitas 1042.X (bukan menulis ke 1041).
        tr = res["transfer_results"][0]
        assert tr["new_row"]
        r12 = _read_row(p, tr["target_row"])
        assert r12[39] == "1042.X" and r12[8] == 60

    def test_6_jenis_beda_tidak_silang(self, tmp_path):
        """TEST 6: barang & resto sama tapi JENIS beda → tidak terjadi
        pemindahan silang (baris JENIS WASTE tak menerima nilai TRIAL)."""
        p = _make_wb(tmp_path)
        # Transfer dari baris 8 (Handling JENIS TRIAL) → Over Stock:
        # kandidat = hanya baris 9 (Over Stock JENIS TRIAL), BUKAN baris 2.
        res = _run_transfer(p, [_transfer(src_row=8, days={"5": 50.0})])
        assert res["ok"]
        tr = res["transfer_results"][0]
        assert tr["target_row"] == 9  # bukan #2 (JENIS beda)
        r2, r9 = _read_row(p, 2), _read_row(p, 9)
        assert r2[12] == 0            # Over Stock WASTE tak tersentuh
        assert r9[12] == 50           # Over Stock TRIAL menerima
        assert r9[2] == "TRIAL"       # JENIS tujuan tetap TRIAL

    def test_7_satuan_beda_tidak_gabung(self, tmp_path):
        """TEST 7: satuan beda → tidak terjadi penggabungan nilai salah
        (target = baris satuan SAMA; baris satuan beda tak tersentuh)."""
        p = _make_wb(tmp_path)
        # Transfer dari baris 10 (Handling SATUAN PCS) → Over Stock:
        # kandidat = baris 11 (PCS), bukan baris 2 (GR).
        res = _run_transfer(p, [_transfer(src_row=10, days={"7": 70.0})])
        assert res["ok"]
        tr = res["transfer_results"][0]
        assert tr["target_row"] == 11
        r2, r11 = _read_row(p, 2), _read_row(p, 11)
        assert r2[14] == 0 and r11[14] == 70
        assert r11[7] == "PCS"

    def test_8_tujuan_lebih_dari_satu_kandidat(self, tmp_path):
        """TEST 8: >1 baris tujuan cocok → operasi DITOLAK dgn daftar
        nomor baris; dgn preferensi eksplisit → baris preferensi dipakai
        (spec D.8 — tak boleh acak / menggabung diam-diam)."""
        p = _make_sst_wb(tmp_path, dup_targets=True)
        # Baris 2, 9, 10 = Over Stock identitas 1041 sama (3 kandidat
        # ambigu — baris 8 = Handling h5=80 sbg sumber).
        res = _run_transfer(p, [_transfer(src_row=8, days={"5": 80.0})])
        # Transaksi tak menulis apa pun (semua transfer gagal resolusi)
        # — per-entry error tetap dilaporkan jujur.
        assert res["wrote"] is False
        tr = res["transfer_results"][0]
        assert tr["ok"] is False
        for want_row in ("#2", "#9", "#10"):
            assert want_row in tr["error"], tr["error"]
        assert "pilih SATU baris" in tr["error"]
        # Dengan preferensi eksplisit → baris itu dipakai.
        res2 = _run_transfer(p, [_transfer(src_row=8, days={"5": 80.0},
                                           target_row=9)])
        assert res2["ok"]
        tr2 = res2["transfer_results"][0]
        assert tr2["ok"] and tr2["target_row"] == 9
        assert _read_row(p, 9)[12] == 80
        assert _read_row(p, 2)[12] == 0   # kandidat lain tak tersentuh
        assert _read_row(p, 10)[12] == 0

    def test_9_total_sumber_dan_tujuan(self, tmp_path):
        """TEST 9: TOTAL sumber & tujuan dihitung ulang benar (formula
        dipertahankan; cached value diperbarui — mekanisme v2.22.0)."""
        p = _make_wb(tmp_path)
        res = _run_transfer(p, [_transfer(days={"5": 180.0, "7": 255.0})])
        assert res["ok"]
        r2, r3 = _read_row(p, 2), _read_row(p, 3)
        # TOTAL kolom 42 (data_only → cached value).
        assert r2[41] == 180 + 255
        assert r3[41] == (135 + 195 + 210 + 255 + 180 + 165 + 255
                          - 180 - 255)
        # Formula TOTAL tetap (baris existing — style & formula terjaga).
        assert "SUM(I2:AM2)" in str(_read_formula(p, 2))
        assert "SUM(I3:AM3)" in str(_read_formula(p, 3))


# ============================================================
# [B] TEST 10/16/17 — INTEGRITAS WORKBOOK
# ============================================================

class TestIntegrity:
    def _assert_all_parts_valid(self, p):
        """Semua part XML parse-valid + workbook terbuka openpyxl."""
        from xml.etree import ElementTree as ET
        with zipfile.ZipFile(p) as z:
            for n in z.namelist():
                if n.endswith(".xml") or n.endswith(".rels"):
                    ET.fromstring(z.read(n))
        wb = openpyxl.load_workbook(str(p), read_only=True)
        try:
            assert "REKAP MENTAH" in wb.sheetnames
        finally:
            wb.close()

    def test_10_shared_strings_inline_style_formula_utuh(self, tmp_path):
        """TEST 10: perubahan KETERANGAN (baris baru) tak merusak shared
        strings (count/uniqueCount akurat + entri valid), inline string,
        style, formula, struktur XML, sheet lain."""
        p = _make_wb(tmp_path)
        n_before = len(zipfile.ZipFile(p).namelist())
        res = _run_transfer(p, [_transfer(ket_tujuan="Kualitas Eksternal",
                                          days={"1": 135.0})])
        assert res["ok"] and res["rows_created"] == 1
        # 1) inline-string workbook: semua part valid + openpyxl buka.
        self._assert_all_parts_valid(p)
        # 2) sheet lain utuh.
        wb = openpyxl.load_workbook(str(p), read_only=True)
        try:
            ws2 = wb["DATA LAIN"]
            it = ws2.iter_rows(values_only=True)
            rows2 = list(it)
            it.close()
            assert rows2[0] == ("KOL", "VAL") and len(rows2) == 6
        finally:
            wb.close()
        # 3) style terjaga (workbook openpyxl tanpa style eksplisit —
        #    cek via sst workbook: baris baru clone style sel sumber).
        (tmp_path / "sub").mkdir(exist_ok=True)
        ps = _make_sst_wb(tmp_path / "sub")
        before_bytes = ps.read_bytes()
        res2 = _run_transfer(ps, [_transfer(
            ket_tujuan="SUSUT KITCHEN", days={"2": 195.0})])
        assert res2["ok"] and res2["rows_created"] == 1
        # 4) sharedStrings: entri baru ditambahkan + count/uniqueCount.
        with zipfile.ZipFile(ps) as z:
            assert "xl/calcChain.xml" not in z.namelist()  # di-drop
            sst = z.read("xl/sharedStrings.xml").decode("utf-8")
            assert "SUSUT KITCHEN" in sst
            import re as _re
            m = _re.search(r'count="(\d+)" uniqueCount="(\d+)"', sst)
            assert m
            assert int(m.group(2)) == 27  # 26 asli + 1 baru
            assert int(m.group(1)) == 11 + 6 * 10 + 10  # 71 refs asli + 10 baru
            ct = z.read("[Content_Types].xml").decode("utf-8")
            assert "calcChain" not in ct  # Override ikut dibuang
        self._assert_all_parts_valid(ps)
        # 5) formula shared blok lama TIDAK tersentuh (baris 2-3 utuh).
        with zipfile.ZipFile(ps) as z:
            xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert '<f t="shared" ref="AP2:AP7" si="0">SUM(I2:O2)</f>' in xml
        # 6) XML parse-valid utk sheet yg diubah.
        from xml.etree import ElementTree as ET
        ET.fromstring(xml)
        del before_bytes

    def test_16_jenis_tidak_pernah_berubah(self, tmp_path):
        """TEST 16: JENIS TIDAK PERNAH berubah saat KETERANGAN
        dipindah (sumber, tujuan existing, baris baru — SUSUT/TRIAL
        adalah nilai JENIS sah; dua kolom tak tertukar)."""
        p = _make_wb(tmp_path)
        j2, j3 = _read_row(p, 2)[2], _read_row(p, 3)[2]
        res = _run_transfer(p, [
            _transfer(ket_tujuan="Over Stock", days={"7": 255.0}),
            _transfer(src_row=10, ket_tujuan="Kualitas Eksternal",
                      days={"7": 70.0})])
        assert res["ok"]
        assert _read_row(p, 2)[2] == j2 == "WASTE"
        assert _read_row(p, 3)[2] == j3 == "WASTE"
        assert _read_row(p, 10)[2] == "WASTE"      # sumber satuan beda
        r12 = _read_row(p, 12)
        assert r12[2] == "WASTE"                    # baris baru clone
        # KETERANGAN baris baru = tujuan; JENIS tetap kolom C (bukan
        # ketertukaran kolom: r12[5] = tujuan, r12[2] = JENIS).
        assert r12[5] == "Kualitas Eksternal"

    def test_17_hari_tak_terpilih_identik(self, tmp_path):
        """TEST 17: SELURUH hari tak terpilih identik di kedua baris
        (bandingkan 31 hari sebelum vs sesudah — hanya hari terpilih
        berubah)."""
        p = _make_wb(tmp_path)
        before_src = _read_row(p, 3)[8:39]
        before_tgt = _read_row(p, 2)[8:39]
        res = _run_transfer(p, [_transfer(days={"7": 255.0})])
        assert res["ok"]
        after_src = _read_row(p, 3)[8:39]
        after_tgt = _read_row(p, 2)[8:39]
        for i in range(31):
            if i == 6:  # hari 7 berubah
                assert after_src[i] == 0 and after_tgt[i] == 255
                continue
            assert after_src[i] == before_src[i], f"hari {i + 1} sumber"
            assert after_tgt[i] == before_tgt[i], f"hari {i + 1} tujuan"


# ============================================================
# [C] TEST 11/14/15 — CAMPURAN, SATU TRANSAKSI, IDEMPOTEN
# ============================================================

class TestBatchAndMixed:
    def test_11_transfer_plus_update_satu_transaksi(self, tmp_path):
        """TEST 11: transfer + update nilai biasa dalam SATU transaksi
        (SATU commit atomik; keduanya terverifikasi)."""
        import waste_anomaly.source_writer as sw
        p = _make_wb(tmp_path)
        commits = []
        real = sw._commit_replacement

        def spy(tmp, src, **kw):
            commits.append((tmp, src))
            return real(tmp, src, **kw)

        import builtins
        orig_replace = os.replace

        def replace_spy(a, b):
            commits.append("replace")
            return orig_replace(a, b)
        from unittest.mock import patch
        with patch.object(sw, "_commit_replacement", spy):
            from waste_anomaly.source_writer import write_update_ops
            res = write_update_ops(
                p, day_updates=[_update(4, {"5": 99.0})],
                transfers=[_transfer(days={"7": 255.0})])
        assert res["ok"]
        # SATU commit (satu os.replace via satu _commit_replacement).
        assert len([c for c in commits if c != "replace"]) == 1
        # Kedua operasi terverifikasi.
        assert _read_row(p, 2)[14] == 255
        assert _read_row(p, 4)[12] == 99
        assert _read_row(p, 3)[14] == 0

    def test_14_multi_transfer_satu_zip_rewrite(self, tmp_path,
                                                monkeypatch):
        """TEST 14: beberapa transfer workbook sama → hanya SATU full
        ZIP rewrite per file (bukan per transfer)."""
        import waste_anomaly.source_writer as sw
        p = _make_wb(tmp_path)
        counts = {"zip": 0}
        real_zip = sw._write_zip_replaced_parts

        def zip_spy(*a, **kw):
            counts["zip"] += 1
            return real_zip(*a, **kw)

        monkeypatch.setattr(sw, "_write_zip_replaced_parts", zip_spy)
        res = _run_transfer(p, [
            _transfer(days={"5": 180.0}),
            _transfer(src_row=6, ket_tujuan="Kualitas Eksternal",
                      days={"1": 60.0}, entry_ref=1),
            _transfer(src_row=10, ket_tujuan="Kualitas Eksternal",
                      days={"7": 70.0}, entry_ref=2),
        ])
        assert res["ok"]
        assert all(t["ok"] for t in res["transfer_results"])
        assert counts["zip"] == 1  # SATU full ZIP rewrite
        # Semua terverifikasi.
        assert _read_row(p, 2)[12] == 180
        assert _read_row(p, 6)[8] == 0

    def test_15_operasi_done_tidak_diproses_dua_kali(self, tmp_path):
        """TEST 15: operasi berstatus 'done' tidak diproses ulang
        (worker skip; file tidak berubah oleh run kedua)."""
        p = _make_wb(tmp_path)
        entries = [_entry_transfer(p)]
        out1 = _run_worker(entries)
        assert out1["done"] == (1, 0)
        after1 = p.read_bytes()
        # Run kedua: entry sudah 'done' → tak diproses, file utuh.
        out2 = _run_worker(entries)
        assert out2["done"] == (0, 0)
        assert p.read_bytes() == after1
        # update entry done juga skip (kontrak v2.22.0 tetap).
        e2 = _entry_update(p, 4, {"5": 5.0}, {"5": 0.0})
        e2["status"] = "done"
        out3 = _run_worker([e2])
        assert out3["done"] == (0, 0)
        assert p.read_bytes() == after1


# ============================================================
# [D] TEST 12 — ATOMICITY (gagal tengah proses → file utuh)
# ============================================================

class TestAtomicity:
    def test_12a_gagal_tulis_tmp_file_utuh(self, tmp_path, monkeypatch):
        """Gagal menyusun ZIP (disk penuh simulasi) → file asli utuh,
        tak ada tmp tercecer."""
        import waste_anomaly.source_writer as sw
        p = _make_wb(tmp_path)
        before = p.read_bytes()

        def boom(*a, **kw):
            raise sw.SourceWriteError("Gagal menulis ZIP baru (disk penuh)")

        monkeypatch.setattr(sw, "_write_zip_replaced_parts", boom)
        with pytest.raises(sw.SourceWriteError, match="disk penuh"):
            _run_transfer(p, [_transfer()])
        assert p.read_bytes() == before
        assert not list(tmp_path.glob("*.tmp_write.*"))

    def test_12b_gagal_verifikasi_tmp_file_utuh(self, tmp_path,
                                                monkeypatch):
        """Verifikasi file sementara GAGAL → tmp dibuang, file asli
        utuh (tak pernah di-commit)."""
        import waste_anomaly.source_writer as sw
        p = _make_wb(tmp_path)
        before = p.read_bytes()

        def boom(*a, **kw):
            raise sw.SourceWriteError("VERIFIKASI-TEMP GAGAL: simulasi")

        monkeypatch.setattr(sw, "_verify_batch_rows", boom)
        with pytest.raises(sw.SourceWriteError, match="simulasi"):
            _run_transfer(p, [_transfer()])
        assert p.read_bytes() == before
        assert not list(tmp_path.glob("*.tmp_write.*"))

    def test_12c_cancel_sebelum_commit_file_utuh(self, tmp_path):
        """Pembatalan di checkpoint aman (sebelum commit) → file asli
        utuh, SourceWriteCancelled."""
        from waste_anomaly.source_writer import SourceWriteCancelled
        p = _make_wb(tmp_path)
        before = p.read_bytes()
        with pytest.raises(SourceWriteCancelled):
            _run_transfer(p, [_transfer()], cancel_check=lambda: True)
        assert p.read_bytes() == before

    def test_12d_semua_transfer_invalid_file_utuh(self, tmp_path):
        """Semua entry invalid (mis. kategori sama) → tak ada penulisan
        sama sekali (wrote=False) — file byte-identik."""
        p = _make_wb(tmp_path)
        before = p.read_bytes()
        res = _run_transfer(p, [_transfer(ket_tujuan="Handling")])
        assert res["wrote"] is False
        tr = res["transfer_results"][0]
        assert tr["ok"] is False and "sama" in tr["error"]
        assert p.read_bytes() == before


# ============================================================
# [E] TEST 13 + VALIDASI J — STALE & KONFLIK
# ============================================================

class TestStaleAndConflicts:
    def test_13_nilai_sumber_berubah_sejak_staging(self, tmp_path):
        """TEST 13: nilai sumber berubah sejak staging → konflik
        terdeteksi (J.7), transfer ditolak, file TIDAK berubah."""
        p = _make_wb(tmp_path)
        before = p.read_bytes()
        # staging mengira nilai 255; file kini 260 (user ubah via jalur
        # update nilai terpisah).
        from waste_anomaly.source_writer import write_day_edits_batch
        write_day_edits_batch(p, [{"src_row": 3, "day_edits": {"7": 260.0}}])
        changed = p.read_bytes()
        res = _run_transfer(p, [_transfer(days={"7": 255.0})])
        tr = res["transfer_results"][0]
        assert tr["ok"] is False and "berubah" in tr["error"]
        assert "255" in tr["error"] and "260" in tr["error"]
        assert p.read_bytes() == changed  # utuh (tak ditulis)
        del before

    def test_j8_nilai_tujuan_berubah_sejak_staging(self, tmp_path):
        """J.8: nilai tujuan berubah sejak staging → konflik terdeteksi
        (preview staging 40, file 55) — minta validasi ulang."""
        p = _make_wb(tmp_path)
        from waste_anomaly.source_writer import write_day_edits_batch
        write_day_edits_batch(p, [{"src_row": 2, "day_edits": {"7": 55.0}}])
        res = _run_transfer(p, [_transfer(days={"7": 255.0},
                                          target_vals={"7": 40.0})])
        tr = res["transfer_results"][0]
        assert tr["ok"] is False and "TUJUAN" in tr["error"]
        assert _read_row(p, 2)[14] == 55  # tak tertimpa

    def test_j9_dua_transfer_sel_tujuan_sama_dijumlah(self, tmp_path):
        """J.9: dua transfer mengarah ke sel tujuan sama → penjumlahan
        KONSISTEN dalam satu transaksi (bukan last-write-wins)."""
        p = _make_wb(tmp_path)
        # dua baris sumber beda (resto 1041 & 1042) tak bisa ke target
        # sama (identitas beda) — pakai dua transfer dari baris 3 (hari
        # beda) + baris 6→1042 target... utk sel tujuan SAMA butuh
        # identitas sama: baris 3 hari 5 & 7 → dua entry transfer beda
        # hari ke Over Stock + transfer baris 10 hari 7 → PCS beda.
        # Skenario murni: 3 → Over Stock h7 (255) dan 3 h5 (180).
        res = _run_transfer(p, [
            _transfer(days={"7": 255.0}),
            _transfer(src_row=3, days={"5": 180.0}, entry_ref=1),
        ])
        assert res["ok"]
        r2 = _read_row(p, 2)
        assert r2[12] == 180 and r2[14] == 255  # dua hari masuk target sama
        assert r2[41] == 435                    # TOTAL = 180+255

    def test_j10_dua_tujuan_konflik(self, tmp_path):
        """J.10: dua operasi memindahkan sel sumber sama dgn tujuan
        berbeda → KONFLIK (keduanya gagal), bukan last-write-wins."""
        p = _make_wb(tmp_path)
        before = p.read_bytes()
        res = _run_transfer(p, [
            _transfer(days={"7": 255.0}, ket_tujuan="Over Stock"),
            _transfer(days={"7": 255.0}, ket_tujuan="Kualitas Internal",
                      entry_ref=1),
        ])
        assert res["wrote"] is False
        results = {t["entry_ref"]: t for t in res["transfer_results"]}
        assert not results[0]["ok"] and not results[1]["ok"]
        assert "dua tujuan" in results[0]["error"]
        assert p.read_bytes() == before

    def test_j_duplikat_identik_digabung(self, tmp_path):
        """Transfer duplikat identik (sel sama, tujuan sama) → digabung
        (idempoten — nilai TIDAK digandakan)."""
        p = _make_wb(tmp_path)
        res = _run_transfer(p, [
            _transfer(days={"7": 255.0}),
            _transfer(days={"7": 255.0}, entry_ref=1),
        ])
        assert res["ok"]
        results = {t["entry_ref"]: t for t in res["transfer_results"]}
        assert results[0]["ok"]
        assert results[1]["ok"] and results[1].get("noop")
        assert _read_row(p, 2)[14] == 255  # sekali saja — bukan 510

    def test_j_konflik_transfer_vs_update(self, tmp_path):
        """Transfer + koreksi nilai ABSOLUT pada sel sumber sama →
        transfer gagal jujur; koreksi nilai tetap diproses."""
        p = _make_wb(tmp_path)
        from waste_anomaly.source_writer import write_update_ops
        res = write_update_ops(
            p, day_updates=[_update(3, {"7": 111.0})],
            transfers=[_transfer(days={"7": 255.0})])
        assert res["ok"]
        tr = res["transfer_results"][0]
        assert tr["ok"] is False and "KONFLIK" in tr["error"]
        assert _read_row(p, 3)[14] == 111  # update diproses
        assert _read_row(p, 2)[14] == 0    # transfer tak jalan

    def test_j_konflik_target_vs_update(self, tmp_path):
        """Transfer menambah ke sel tujuan yg dikoreksi nilai absolut →
        transfer gagal (tak ada last-write-wins); update jalan."""
        p = _make_wb(tmp_path)
        from waste_anomaly.source_writer import write_update_ops
        res = write_update_ops(
            p, day_updates=[_update(2, {"7": 33.0})],
            transfers=[_transfer(days={"7": 255.0})])
        assert res["ok"]
        tr = res["transfer_results"][0]
        assert tr["ok"] is False and "KONFLIK" in tr["error"]
        assert _read_row(p, 2)[14] == 33

    def test_j1_sampai_j4_validasi_input(self, tmp_path):
        """J.1 kategori sama; J.2 hari di luar 1-31; J.3 nilai
        negatif/non-numerik; J.4 nilai 0 = no-op jujur (bukan error /
        perubahan palsu)."""
        p = _make_wb(tmp_path)
        before = p.read_bytes()
        res = _run_transfer(p, [
            _transfer(ket_tujuan="handling"),           # J.1 (casefold)
            _transfer(days={"32": 5.0}, entry_ref=1),   # J.2
            _transfer(days={"7": -5.0}, entry_ref=2),   # J.3
            _transfer(days={"7": 0.0}, entry_ref=3),    # J.4 no-op
        ])
        assert res["wrote"] is False
        r = {t["entry_ref"]: t for t in res["transfer_results"]}
        assert not r[0]["ok"] and "sama" in r[0]["error"]
        assert not r[1]["ok"] and "1..31" in r[1]["error"]
        assert not r[2]["ok"] and "numerik" in r[2]["error"] or \
            not r[2]["ok"] and "negat" in r[2]["error"]
        assert r[3]["ok"] and r[3]["noop"]
        assert p.read_bytes() == before


# ============================================================
# [F] WORKER E2E — status entry, fase 11, payload
# ============================================================

class TestWorkerE2E:
    def test_worker_transfer_end_to_end(self, tmp_path):
        """Worker: entry transfer staging → file ditulis → status
        'done' + summary transfers_ok; re-run pipeline refresh data."""
        p = _make_wb(tmp_path)
        entries = [_entry_transfer(p, days={"7": 255.0})]
        out = _run_worker(entries)
        assert out["done"] == (1, 0)
        assert entries[0]["status"] == "done"
        assert out["summary"]["transfers_ok"] == 1
        assert out["summary"]["rows_created"] == 0
        assert _read_row(p, 2)[14] == 255
        assert _read_row(p, 3)[14] == 0

    def test_worker_transfer_stale_gagal_jujur(self, tmp_path):
        """Worker: transfer dgn nilai sumber berubah → entry 'failed'
        dgn pesan konflik (file tak berubah oleh entry itu)."""
        p = _make_wb(tmp_path)
        from waste_anomaly.source_writer import write_day_edits_batch
        write_day_edits_batch(p, [{"src_row": 3, "day_edits": {"7": 260.0}}])
        after_change = p.read_bytes()
        entries = [_entry_transfer(p, days={"7": 255.0})]
        out = _run_worker(entries)
        assert out["done"] == (0, 1)
        assert entries[0]["status"] == "failed"
        assert "berubah" in (entries[0]["error"] or "")
        assert p.read_bytes() == after_change

    def test_worker_campuran_update_dan_transfer(self, tmp_path):
        """Worker: file sama berisi update + transfer → SATU transaksi
        (write_update_ops dipanggil sekali); keduanya done."""
        p = _make_wb(tmp_path)
        entries = [
            _entry_transfer(p, days={"7": 255.0}),
            _entry_update(p, 4, {"5": 42.0}, {"5": 0.0}),
        ]
        out = _run_worker(entries)
        assert out["done"] == (2, 0)
        assert all(e["status"] == "done" for e in entries)
        assert _read_row(p, 2)[14] == 255
        assert _read_row(p, 4)[12] == 42
        assert out["summary"]["transfers_ok"] == 1

    def test_worker_fase_transfer_11_tahap(self, tmp_path):
        """Batch ber-transfer memancar 11 fase (VALIDATING..COMPLETED
        termasuk RESOLVING_SOURCE_ROWS/TARGET_ROWS) — batch nilai murni
        tetap 9 fase (kontrak v2.22.0)."""
        p = _make_wb(tmp_path)
        out = _run_worker([_entry_transfer(p, days={"5": 180.0})])
        phases = [s["phase"] for s in out["stages"]]
        for want in ("RESOLVING_SOURCE_ROWS", "RESOLVING_TARGET_ROWS"):
            assert want in phases, f"{want} hilang: {set(phases)}"
        # urutan relatif naik.
        order = ["VALIDATING", "READING_SOURCE", "RESOLVING_SHEET",
                 "RESOLVING_SOURCE_ROWS", "RESOLVING_TARGET_ROWS",
                 "APPLYING_EDITS", "RECALCULATING_TOTAL", "BUILDING_TEMP",
                 "REPLACING_SOURCE", "VERIFYING", "COMPLETED"]
        seen = []
        for ph in phases:
            if ph in order and ph not in seen:
                seen.append(ph)
        assert seen == order, f"fase tak berurutan: {seen}"
        # batch nilai murni: 9 fase (tanpa fase transfer).
        p2 = _make_wb(tmp_path, name="PURE.xlsx")
        out2 = _run_worker([_entry_update(p2, 4, {"5": 5.0}, {"5": 0.0})])
        phases2 = [s["phase"] for s in out2["stages"]]
        assert "RESOLVING_SOURCE_ROWS" not in phases2
        assert "RESOLVING_TARGET_ROWS" not in phases2

    def test_worker_persen_monotonik(self, tmp_path):
        """Persen naik monotonik & 100% hanya di COMPLETED (batch
        transfer)."""
        p = _make_wb(tmp_path)
        out = _run_worker([_entry_transfer(p, days={"7": 255.0})])
        pcts = [s["percent"] for s in out["stages"]]
        assert all(a <= b for a, b in zip(pcts, pcts[1:]))
        assert pcts[-1] == 100.0
        for s in out["stages"]:
            if s["phase"] == "COMPLETED":
                break
            assert s["percent"] < 100.0

    def test_worker_multi_transfer_satu_file_satu_transaksi(self, tmp_path,
                                                            monkeypatch):
        """Worker: 3 transfer 1 file → write_update_ops DIPANGGIL SEKALI
        (satu transaksi; anti regression arsitektur v2.22.0)."""
        import waste_anomaly.source_writer as sw
        from ui import workers as wk
        p = _make_wb(tmp_path)
        calls = {"n": 0}
        real = sw.write_update_ops

        def spy(*a, **kw):
            calls["n"] += 1
            return real(*a, **kw)

        monkeypatch.setattr(sw, "write_update_ops", spy)
        # worker mengimpor di dlm run() → patch attr modul terlihat.
        entries = [
            _entry_transfer(p, days={"5": 180.0}),
            _entry_transfer(p, src_row=6, ket_tujuan="Kualitas Eksternal",
                            days={"1": 60.0}),
            _entry_transfer(p, src_row=10, ket_tujuan="Kualitas Eksternal",
                            days={"7": 70.0}),
        ]
        out = _run_worker(entries)
        assert out["done"] == (3, 0)
        assert calls["n"] == 1
        del wk

    def test_worker_dua_transfer_kategori_hilang_satu_baris(self, tmp_path):
        """Dua transfer ke kategori yg BELUM ada (identitas sama) → SATU
        baris baru BERSAMA (nilai diakumulasi — bukan dua baris kembar
        identitas; regression: duplikasi baris baru + counter ganda)."""
        p = _make_wb(tmp_path)
        entries = [
            _entry_transfer(p, ket_tujuan="KATEGORI X",
                            days={"6": 165.0}),
            _entry_transfer(p, ket_tujuan="KATEGORI X",
                            days={"7": 255.0}),
        ]
        out = _run_worker(entries)
        assert out["done"] == (2, 0)
        assert out["summary"]["rows_created"] == 1
        r12 = _read_row(p, 12)
        assert r12[5] == "KATEGORI X"
        assert r12[13] == 165 and r12[14] == 255
        assert r12[41] == 420  # TOTAL = 165 + 255 (cached)
        wb = openpyxl.load_workbook(str(p), read_only=True)
        try:
            assert wb["REKAP MENTAH"].max_row == 12  # cuma 1 baris baru
        finally:
            wb.close()

    def test_worker_entry_transfer_invalid_gagal_jujur(self, tmp_path):
        """Worker: entry transfer struktur invalid (hari 32) → failed
        dgn pesan jelas; entry lain di file sama tetap diproses."""
        p = _make_wb(tmp_path)
        entries = [
            _entry_transfer(p, days={"32": 5.0}),
            _entry_transfer(p, src_row=3, days={"5": 180.0}),
        ]
        out = _run_worker(entries)
        assert out["done"] == (1, 1)
        assert entries[0]["status"] == "failed"
        assert entries[1]["status"] == "done"
        assert _read_row(p, 2)[12] == 180


# ============================================================
# [G] DIALOG / UI
# ============================================================

def _make_ctx_df():
    """df mentah sintetis (kolom + __SRC_ROW) utk helper & dialog."""
    import pandas as pd
    rows = []
    def add(row_no, ket, days, resto="1041.BDGUKU", jenis="WASTE",
            satuan="GR", barang="ADONAN PANGSIT (V.20)",
            src="WASTE BAHAN dan PACKAGING"):
        rec = {"KATEGORI": "COM DEVIASI", "SOURCE DATA": src, "JENIS": jenis,
               "STATUS": "DEVIASI", "NAMA BARANG": barang, "KETERANGAN": ket,
               "PENYEBAB": "x", "SATUAN": satuan,
               "NAMA RESTO": resto, "PIC": "TEGAR", "TOTAL": sum(days)}
        for d in range(1, 32):
            rec[str(d)] = days[d - 1] if d <= len(days) else 0
        rec["__SRC_ROW"] = row_no
        rows.append(rec)
    add(2, "Over Stock", [0] * 31)
    add(3, "Handling", [135, 195, 210, 255, 180, 165, 255] + [0] * 24)
    add(4, "Kualitas Internal", [0] * 31)
    add(6, "Handling", [60, 60] + [0] * 29, resto="1042.X")
    add(8, "Handling", [0, 0, 0, 0, 50] + [0] * 26, jenis="TRIAL")
    add(9, "Over Stock", [40, 0, 0, 0, 0, 0, 0] + [0] * 24, jenis="TRIAL")
    return pd.DataFrame(rows)


class TestDialogHelpers:
    def test_tr_candidates_identitas(self):
        """Helper murni: kandidat tujuan = identitas sama + KETERANGAN
        tujuan (resto/JENIS/satuan beda tak cocok)."""
        from ui.view_anomali import (_tr_candidates, _tr_identity,
                                     _tr_df_row)
        df = _make_ctx_df()
        idn = _tr_identity(_tr_df_row(df, 3))
        assert _tr_candidates(df, idn, "over stock") == [2]
        assert _tr_candidates(df, idn, "kualitas internal") == [4]
        assert _tr_candidates(df, idn, "kualitas eksternal") == []
        # JENIS beda → kandidat Over Stock TRIAL (baris 9) tak cocok.
        idn8 = _tr_identity(_tr_df_row(df, 8))
        assert _tr_candidates(df, idn8, "over stock") == [9]

    def test_tr_ket_options_exclude_asal(self):
        from ui.view_anomali import _tr_ket_options
        df = _make_ctx_df()
        opts = _tr_ket_options(df, "handling")
        assert "Handling" not in opts
        assert "Over Stock" in opts and "Kualitas Internal" in opts
        # urut frekuensi turun: Over Stock(3) dulu.
        assert opts[0] == "Over Stock"


class TestTransferDialog:
    def _ctx_with_df(self):
        from ui.state import AppContext
        ctx = AppContext({})
        ctx.df = _make_ctx_df()
        ctx.summary = {"workbook_path": "/tmp/REKAP MENTAH_X.xlsx"}
        return ctx

    def _rec(self, df):
        return df.iloc[1]  # baris Handling #3

    def test_dialog_entry_dibangun(self, tmp_path, monkeypatch):
        """Dialog: pilih tujuan + hari → entry op='transfer' lengkap
        (nilai penuh, target_row, target_vals preview, label)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        from ui.view_anomali import TransferKetDialog
        ctx = self._ctx_with_df()
        df = ctx.df
        dlg = TransferKetDialog(ctx, self._rec(df), [3],
                                "/tmp/REKAP MENTAH_X.xlsx")
        try:
            assert not getattr(dlg, "_cannot_proceed", False)
            # identitas baris sumber tampil.
            assert dlg._lbl_barang.text() == "ADONAN PANGSIT (V.20)"
            assert dlg._lbl_jenis.text() == "WASTE"
            assert dlg._ket_asal == "Handling"
            # pilih tujuan Over Stock → target row 2 ditemukan.
            ti = dlg._tgt_combo.findText("Over Stock")
            assert ti >= 0
            dlg._tgt_combo.setCurrentIndex(ti)
            assert dlg._tgt_row == 2
            assert "#2" in dlg._tgt_info.text()
            # hari: hanya nilai > 0 (7 hari pertama Handling).
            assert sorted(dlg._day_checks, key=int) == \
                [str(d) for d in range(1, 8)]
            # centang hari 7 → preview.
            dlg._day_checks["7"].setChecked(True)
            assert dlg._preview.rowCount() == 1
            assert dlg._btn_ok.isEnabled()
            # target_vals preview = 0 (Over Stock kosong).
            dlg._on_ok()
            entry = dlg.entry
            assert entry["op"] == "transfer"
            assert entry["src_rows"] == [3]
            assert entry["ket_asal"] == "Handling"
            assert entry["ket_tujuan"] == "Over Stock"
            assert entry["days"] == {"7": 255.0}
            assert entry["target_row"] == 2
            assert entry["target_vals"] == {"7": 0.0}
            assert entry["keterangan"] == "Handling"
        finally:
            dlg.deleteLater()

    def test_dialog_target_kosong_baris_baru(self, monkeypatch):
        """Dialog: tujuan tak ada → info 'BARIS TUJUAN BARU', entry
        target_row None."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        from ui.view_anomali import TransferKetDialog
        ctx = self._ctx_with_df()
        df = ctx.df
        dlg = TransferKetDialog(ctx, self._rec(df), [3],
                                "/tmp/REKAP MENTAH_X.xlsx")
        try:
            # 'Kualitas Eksternal' tak ada di df → tak ada opsi combo;
            # pakai kategori yg ada tapi tanpa baris cocok: buat df tanpa
            # baris 4 → langsung uji via kategori 'Kualitas Internal'
            # dgn identitas resto 1042.X (tak ada barisnya).
            dlg._identity["NAMA RESTO"] = "1042.X"
            ti = dlg._tgt_combo.findText("Over Stock")
            dlg._tgt_combo.setCurrentIndex(ti)
            # identitas diganti manual → kandidat 0 → baris baru.
            dlg._on_tgt_changed()
            assert "BARIS TUJUAN BARU" in dlg._tgt_info.text()
            assert dlg._tgt_row is None
        finally:
            dlg.deleteLater()

    def test_dialog_multi_kandidat_pilih_eksplisit(self, monkeypatch):
        """Dialog: >1 kandidat → combo baris tujuan muncul (pilih
        eksplisit — spec D.8)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        from ui.view_anomali import TransferKetDialog
        ctx = self._ctx_with_df()
        df = ctx.df.copy()
        # duplikat baris Over Stock identitas sama.
        dup = df.iloc[0].copy()
        dup["__SRC_ROW"] = 99
        df = df._append(dup, ignore_index=True)
        ctx.df = df
        dlg = TransferKetDialog(ctx, self._rec(df), [3],
                                "/tmp/REKAP MENTAH_X.xlsx")
        try:
            ti = dlg._tgt_combo.findText("Over Stock")
            dlg._tgt_combo.setCurrentIndex(ti)
            dlg._on_tgt_changed()
            assert dlg._tgt_row_combo is not None
            assert dlg._tgt_row_combo.count() == 2
            assert "2 baris cocok" in dlg._tgt_info.text()
            dlg._tgt_row_combo.setCurrentIndex(1)
            assert dlg._tgt_row == 99
        finally:
            dlg.deleteLater()

    def test_dialog_tanpa_mapping_tidak_proses(self, monkeypatch):
        """df tanpa __SRC_ROW → dialog jujur menolak (tidak crash)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        from ui.state import AppContext
        from ui.view_anomali import TransferKetDialog
        ctx = AppContext({})
        ctx.df = None
        dlg = TransferKetDialog(ctx, None, [3], "/tmp/x.xlsx")
        try:
            assert getattr(dlg, "_cannot_proceed", True)
        finally:
            dlg.deleteLater()


class TestDetailPanelTransferButton:
    def test_tombol_transfer_ada_dan_aktif(self, tmp_path, monkeypatch):
        """Pop-up detail: tombol '⇄ Pindah Keterangan' tampil & aktif saat
        mapping baris + path sumber tersedia; nonaktif utk file temp."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        from ui.state import AppContext
        from ui.view_anomali import DetailPanel
        ctx = AppContext({})
        ctx.df = _make_ctx_df()
        ctx.summary = {"workbook_path": str(tmp_path / "A.xlsx")}
        panel = DetailPanel(ctx)
        try:
            rec = ctx.df.iloc[1].copy()
            rec["__SRC_ROWS"] = (3,)
            panel.show_record(rec)
            btn = getattr(panel, "_transfer_btn", None)
            assert btn is not None
            assert btn.isEnabled()
            assert "Pindah Keterangan" in btn.text()
            # File temp folder-flow → tombol nonaktif.
            ctx.summary = {"workbook_path":
                           str(tmp_path / "rekap_folder_abc123.xlsx")}
            rec2 = ctx.df.iloc[1].copy()
            rec2["__SRC_ROWS"] = (3,)
            panel.show_record(rec2)
            assert not panel._transfer_btn.isEnabled()
        finally:
            panel.deleteLater()

    def test_handler_transfer_menampung_entry(self, tmp_path, monkeypatch):
        """Handler _on_transfer_ket → dialog OK (mock) → entry
        op='transfer' masuk staging (BELUM tulis Excel)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        from ui.state import AppContext
        from ui.view_anomali import DetailPanel
        ctx = AppContext({})
        ctx.df = _make_ctx_df()
        p = tmp_path / "A.xlsx"
        ctx.summary = {"workbook_path": str(p)}
        panel = DetailPanel(ctx)
        try:
            rec = ctx.df.iloc[1].copy()
            rec["__SRC_ROWS"] = (3,)
            panel.show_record(rec)
            # Mock dialog: langsung accept dgn entry buatan.
            from ui.view_anomali import TransferKetDialog

            class FakeDlg:
                entry = {"op": "transfer", "source": str(p),
                         "src_rows": [3], "ket_asal": "Handling",
                         "ket_tujuan": "Over Stock",
                         "days": {"7": 255.0}, "target_row": 2,
                         "target_vals": {"7": 0.0}, "label": "t",
                         "jenis": "WASTE", "barang": "B", "resto": "R",
                         "keterangan": "Handling"}

                def exec(self):
                    return 1

                def deleteLater(self):
                    pass

            monkeypatch.setattr(
                "ui.view_anomali.TransferKetDialog",
                lambda *a, **kw: FakeDlg())
            panel._on_transfer_ket()
            assert ctx.pending_count() == 1
            e = ctx.pending_updates[0]
            assert e["op"] == "transfer" and e["status"] == "pending"
            assert e["days"] == {"7": 255.0}
            # BELUM ditulis: file tak ada pun tak diutak-atik.
            assert not p.exists() or p.read_bytes() == b""
        finally:
            panel.deleteLater()


class TestUpdateViewStaging:
    def test_checklist_dinamis_8_vs_10(self, monkeypatch):
        """Checklist: staging nilai murni → 8 tahap; ada transfer →
        10 tahap (resolve_src/resolve_tgt)."""
        _qapp()
        from ui.state import AppContext
        from ui.view_update import UpdateView
        ctx = AppContext({})
        view = UpdateView(ctx)
        try:
            assert len(view._stage_labels) == 8
            assert "resolve_src" not in view._stage_labels
            ctx.add_update(_entry_transfer("/tmp/x.xlsx"))
            _qapp().processEvents()
            assert len(view._stage_labels) == 10
            assert "resolve_src" in view._stage_labels
            assert "resolve_tgt" in view._stage_labels
        finally:
            view.deleteLater()

    def test_on_stage_fase_transfer_dicentang(self, monkeypatch):
        """_on_stage dgn fase RESOLVING_TARGET_ROWS menandai tahap
        'resolve_src' completed + 'resolve_tgt' running."""
        _qapp()
        from ui.state import AppContext
        from ui.view_update import UpdateView
        ctx = AppContext({})
        view = UpdateView(ctx)
        try:
            ctx.add_update(_entry_transfer("/tmp/x.xlsx"))
            _qapp().processEvents()
            view._on_stage({"phase": "RESOLVING_TARGET_ROWS", "message": "m",
                            "percent": 30.0})
            assert view._stage_labels["resolve_src"].text().startswith("✓")
            assert view._stage_labels["resolve_tgt"].text().startswith("▶")
        finally:
            view.deleteLater()


# ============================================================
# [H] DATA-REAL — salinan sementara workbook aktual (skip bila tak ada)
# ============================================================

pytestmark_real = pytest.mark.skipif(
    not REAL_WB.exists(), reason="workbook aktual tak ada (data-real)")


@pytest.mark.skipif(not REAL_WB.exists(),
                    reason="workbook aktual tak ada (data-real)")
class TestRealWorkbook:
    """Salinan SEMENTARA workbook aktual (file asli repo TIDAK diubah —
    spec K/L: 'Jangan mengubah workbook asli hanya untuk testing')."""

    def _copy(self, tmp_path):
        p = tmp_path / "REKAP MENTAH_REAL.xlsx"
        shutil_copy = __import__("shutil").copy2
        shutil_copy(REAL_WB, p)
        return p

    def test_real_adonan_pangsit_row3_ke_row2(self, tmp_path):
        """Kasus spec C: ADONAN PANGSIT (V.20) · 1041.BDGUKU ·
        Handling h7=255 → Over Stock (baris #2, nilai 0).
        Hasil: Handling h7=0, Over Stock h7=255, TOTAL benar, JENIS
        tetap WASTE, hari lain tetap."""
        p = self._copy(tmp_path)
        res = _run_transfer(p, [_transfer(src_row=3, ket_asal="Handling",
                                          ket_tujuan="Over Stock",
                                          days={"7": 255.0})])
        assert res["ok"] and res["verified"]
        tr = res["transfer_results"][0]
        assert tr["target_row"] == 2 and tr["ok"]
        r2, r3 = _read_row(p, 2), _read_row(p, 3)
        assert r2[14] == 255 and r3[14] == 0
        assert r2[41] == 255 and r3[41] == 1140  # TOTAL cached
        assert list(r3[8:14]) == [135, 195, 210, 255, 180, 165]
        assert r2[2] == "WASTE" and r3[2] == "WASTE"
        # JENIS cell XML tak tersentuh (shared string index sama).
        import re as _re
        import zipfile as _zf
        xml = _zf.ZipFile(p).read("xl/worksheets/sheet1.xml").decode()
        assert _re.search(r'<c r="C2" t="s"><v>12</v></c>', xml)
        assert _re.search(r'<c r="C3" t="s"><v>12</v></c>', xml)

    def test_real_satu_transaksi_multi_transfer(self, tmp_path,
                                                monkeypatch):
        """TEST 14 (real): 2 transfer workbook aktual → SATU full ZIP
        rewrite (spy) + pivot parts byte-identical."""
        import waste_anomaly.source_writer as sw
        p = self._copy(tmp_path)
        import hashlib
        z_orig = zipfile.ZipFile(REAL_WB)
        hashes = {n: hashlib.md5(z_orig.read(n)).hexdigest()
                  for n in z_orig.namelist()
                  if n.startswith("xl/pivot")
                  or n == "xl/worksheets/sheet2.xml"}
        z_orig.close()
        counts = {"zip": 0}
        real = sw._write_zip_replaced_parts

        def spy(*a, **kw):
            counts["zip"] += 1
            return real(*a, **kw)

        monkeypatch.setattr(sw, "_write_zip_replaced_parts", spy)
        res = _run_transfer(p, [
            _transfer(src_row=3, days={"7": 255.0}),
            _transfer(src_row=3, days={"6": 165.0}, entry_ref=1),
        ])
        assert res["ok"] and counts["zip"] == 1
        z_new = zipfile.ZipFile(p)
        for n, h in hashes.items():
            assert hashlib.md5(z_new.read(n)).hexdigest() == h, \
                f"{n} berubah!"
        z_new.close()
        r2 = _read_row(p, 2)
        assert r2[13] == 165 and r2[14] == 255

    def test_real_baris_baru_dibuat(self, tmp_path):
        """Baris baru di workbook aktual: transfer ke kategori tanpa
        baris cocok → baris baru #54722 dibuat (identitas clone, formula
        reguler, calcChain di-drop, dimension naik)."""
        import re as _re
        p = self._copy(tmp_path)
        res = _run_transfer(p, [_transfer(
            src_row=3, ket_tujuan="KATEGORI BARU TEST",
            days={"7": 255.0})])
        assert res["ok"] and res["rows_created"] == 1
        tr = res["transfer_results"][0]
        assert tr["target_row"] == 54722
        r_new = _read_row(p, 54722)
        assert r_new[5] == "KATEGORI BARU TEST"
        assert r_new[4] == "ADONAN PANGSIT (V.20)"
        assert r_new[39] == "1041.BDGUKU"
        assert r_new[2] == "WASTE" and r_new[7] == "GR"
        assert r_new[1] == "WASTE BAHAN dan PACKAGING"
        assert r_new[14] == 255 and r_new[41] == 255
        with zipfile.ZipFile(p) as z:
            assert "xl/calcChain.xml" not in z.namelist()
            xml = z.read("xl/worksheets/sheet1.xml").decode()
            sst = z.read("xl/sharedStrings.xml").decode()
        assert _re.search(r'<c r="AP54722"><f>SUM\(I54722:AM54722\)</f>'
                          r"<v>255</v></c>", xml)
        assert _re.search(r'<dimension ref="A1:AP54722"/>', xml)
        assert "KATEGORI BARU TEST" in sst
        assert _read_row(p, 3)[14] == 0


# ============================================================
# VERSI & README — sinkronisasi v2.23.0
# ============================================================

class TestVersionSyncV230:
    def test_versi_230_sinkron(self):
        """APP_VERSION == __version__ == config.json == 2.23.0 (pola pin
        per versi — literal pin v2.22.2 dipindah ke sini)."""
        import json
        from ui.shared import APP_VERSION
        from waste_anomaly import __version__
        cfg = json.loads(
            (REPO / "waste_anomaly" / "config.json").read_text(
                encoding="utf-8"))
        assert APP_VERSION == __version__ == cfg.get("version") == "2.23.1"

    def test_readme_v230(self):
        """README sinkron: banner v2.23.0 + fitur Pindah Keterangan
        terdokumentasi + changelog entry."""
        readme = (REPO / "README.md").read_text(encoding="utf-8")
        assert "v2.23.0" in readme
        assert "Pindah Keterangan" in readme
        # changelog: entry terbaru menyebut transfer antar KETERANGAN.
        assert "transfer nilai" in readme or "TRANSFER" in readme
