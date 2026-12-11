"""test_v231.py — v2.23.1 DEEP AUDIT: regression CI + 10 perbaikan audit.

Latar: push v2.23.0 (dba52f9) MERAH di 4 matriks CI (28 test gagal di
test_v230) padahal lokal hijau. Akar: serialisasi openpyxl BERGANTUNG pada
ketersediaan lxml (BUKAN dependensi requirements.txt):

  + lxml  : lxml_write_cell  → sel formula: <f>…</f><v></v>
  - lxml  : etree_write_cell → sel formula: <f>…</f><v />  (self-closing,
           DGN SPASI) + <dimension ref="A1:AP11" /> (juga ber-spasi)

Regex engine lama `<v(?:/>|…)>` & `<dimension …"/>` TAK match bentuk
ber-spasi → cabang "tambah <v>" → DUA anak <v> = XML invalid → verifikasi
baca-ulang None; dimension tak diperbarui → baris baru tak terlihat
read_only. Lokal hijau karena lxml terpasang (dependensi lain); CI merah.

Cover (deterministik — raw-XML, TIDAK bergantung lxml):
  [A] <v /> ber-spasi: TOTAL di-replace (bukan ditambah) — 1 anak <v>.
  [B] <dimension … /> ber-spasi diperbarui saat baris baru dibuat.
  [C] Baris sumber SPARSE (sel hari absen) → baris baru tetap lengkap
      31 sel hari (audit #1 — dulu "GAGAL … baris tak terbaca/korup").
  [D] Preferensi baris tujuan BASI → gagal jujur (audit #2 — dulu
      retarget diam-diam ke satu-satunya kandidat lain).
  [E] Hari transfer di luar header → pesan ramah per-entry (audit #5 —
      dulu KeyError mentah).
  [F] Relationship calcChain ikut dibuang dari workbook.xml.rels
      (audit #3 — dulu rels menggantung = risiko dialog repair Excel).
  [G] <dimension ref="A1"/> degenerate: header mapping tetap jalan via
      batas eksplisit (audit #4).
  [H] _xml_unescape: &apos; &quot; + entitas numerik desimal/heksa
      (audit #6).
  [I] _rebuild_shared_strings_xml: tag <sst> tanpa atribut count — teks
      user dalam <si> TIDAK tersentuh; <si/> ikut dihitung (audit #9).
  [J] Worker: file ok=False jujur saat engine early-return semua-invalid
      (audit #10) + grid tahap tak di-rebuild saat worker jalan (audit
      #7) + konfirmasi tak menghitung ganda (audit #10b).
  [K] Konvensi teks: workbook tanpa sharedStrings + baris baru —
      KETERANGAN tujuan ditulis inline ( konsisten konvensi file).
"""
from __future__ import annotations

import os
import sys
import zipfile
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl  # noqa: E402
import pytest  # noqa: E402
import re  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from waste_anomaly.source_writer import (  # noqa: E402
    SourceWriteError,
    _rebuild_shared_strings_xml,
    _xml_unescape,
    write_update_ops,
)

REPO = Path(__file__).resolve().parent.parent


def _qapp():
    from PySide6.QtWidgets import QApplication
    return QApplication.instance() or QApplication(sys.argv)


# ============================================================
# FIXTURES — raw-XML deterministik (konvensi "openpyxl TANPA lxml":
# self-closing ber-spasi: <v /> & <dimension ... /> )
# ============================================================

_KETS = ["KATEGORI", "SOURCE DATA", "JENIS", "STATUS", "NAMA BARANG",
         "KETERANGAN", "PENYEBAB", "SATUAN", "NAMA RESTO", "PIC", "TOTAL",
         "Over Stock", "Handling", "Kualitas Internal", "Alat/ Mesin",
         "COM DEVIASI", "WASTE BAHAN dan PACKAGING", "WASTE", "DEVIASI",
         "ADONAN PANGSIT (V.20)", "ADONAN Karena", "GR", "1041.BDGUKU",
         "TEGAR", "1042.X"]
_IDX = {k: i for i, k in enumerate(_KETS)}


def _s(letter: str, r: int, txt: str) -> str:
    return f'<c r="{letter}{r}" t="s"><v>{_IDX[txt]}</v></c>'


def _n(letter: str, r: int, val) -> str:
    return f'<c r="{letter}{r}" t="n"><v>{val}</v></c>'


def _make_v231_wb(tmp_path, name="REKAP MENTAH_V231.xlsx",
                  sparse_rows: tuple[int, ...] = (),
                  day_header_cols: tuple[int, ...] | None = None,
                  sst: bool = True) -> Path:
    """Workbook raw-XML konvensi 'etree_write_cell' (no-lxml):
    <v /> ber-spasi utk formula, <dimension ... /> ber-spasi, t="n"
    eksplisit utk numerik. Meniru struktur file aktual (sharedStrings +
    shared formula TOTAL + calcChain + [Content_Types] + rels workbook).

    sparse_rows: baris Excel (2-based) yg sel harinya DIBUANG
    (hanya day-1 & day-7 terisi) — uji audit #1.
    day_header_cols: subset kolom hari di header (uji audit #5) —
    default 31 penuh.
    """
    from openpyxl.utils import get_column_letter
    p = tmp_path / name
    cols = day_header_cols if day_header_cols is not None else tuple(
        range(31))
    rows = [("Over Stock", [0] * 31, "1041.BDGUKU"),
            ("Handling", [135, 195, 210, 255, 180, 165, 255] + [0] * 24,
             "1041.BDGUKU"),
            ("Kualitas Internal", [0] * 31, "1041.BDGUKU"),
            ("Alat/ Mesin", [0] * 31, "1041.BDGUKU"),
            ("Handling", [60, 60] + [0] * 29, "1042.X")]
    n_last = len(rows) + 1
    hdr = ['<row r="1" spans="1:42">']
    for ci, nm in enumerate(["KATEGORI", "SOURCE DATA", "JENIS", "STATUS",
                             "NAMA BARANG", "KETERANGAN", "PENYEBAB",
                             "SATUAN"], start=1):
        hdr.append(_s(get_column_letter(ci), 1, nm))
    for i in cols:
        hdr.append(f'<c r="{get_column_letter(9 + i)}1" t="n">'
                   f'<v>{i + 1}</v></c>')
    hdr.append(_s("AN", 1, "NAMA RESTO"))
    hdr.append(_s("AO", 1, "PIC"))
    hdr.append(_s("AP", 1, "TOTAL"))
    hdr.append("</row>")
    body = ["".join(hdr)]
    for i, (ket, days, resto) in enumerate(rows):
        r = i + 2
        cells = [_s("A", r, "COM DEVIASI"),
                 _s("B", r, "WASTE BAHAN dan PACKAGING"),
                 _s("C", r, "WASTE"), _s("D", r, "DEVIASI"),
                 _s("E", r, "ADONAN PANGSIT (V.20)"), _s("F", r, ket),
                 _s("G", r, "ADONAN Karena"), _s("H", r, "GR")]
        if r in sparse_rows:
            for di in (0, 6):  # hanya hari 1 & 7
                cells.append(_n(get_column_letter(9 + di), r, days[di]))
        else:
            for di, d in enumerate(days):
                cells.append(_n(get_column_letter(9 + di), r, d))
        cells.append(_s("AN", r, resto))
        cells.append(_s("AO", r, "TEGAR"))
        tot = sum(days)
        if r == 2:
            cells.append(
                f'<c r="AP{r}"><f t="shared" ref="AP2:AP{n_last}" si="0">'
                f'SUM(I{r}:AM{r})</f><v /></c>')
        else:
            cells.append(
                f'<c r="AP{r}"><f t="shared" si="0"/><v>{tot}</v></c>')
        body.append(f'<row r="{r}" spans="1:42">{"".join(cells)}</row>')
    # v2.23.1 — konvensi ber-spasi (etree_write_cell / tool lain):
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml'
        '/2006/main">'
        f'<dimension ref="A1:AP{n_last}" />'
        '<sheetData>' + "".join(body) + '</sheetData>'
        '<pageMargins/></worksheet>')
    if not sst:
        sheet_xml = sheet_xml.replace(' t="s"><v>', ' EMPTY>')
    n_refs = 11 + len(rows) * 10
    sst_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006'
        f'/main" count="{n_refs}" uniqueCount="{len(_KETS)}">'
        + "".join(f"<si><t>{k}</t></si>" for k in _KETS) + "</sst>")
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
        '"worksheets/sheet1.xml"/>'
        '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships/calcChain" Target='
        '"calcChain.xml"/></Relationships>')
    calc = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/'
        '2006/main"><c r="AP2" i="3"/><c r="AP3" i="3" l="1"/></calcChain>')
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct_xml)
        z.writestr("_rels/.rels", rels.replace(
            "worksheets/sheet1.xml", "xl/workbook.xml").replace(
            'Id="rId9" Type="http://schemas.openxmlformats.org/officeDoc'
            'ument/2006/relationships/calcChain" Target="calcChain.xml"',
            'Id="rId9" Type="http://schemas.openxmlformats.org/officeDoc'
            'ument/2006/relationships/officeDocument" Target="officeDocu'
            'ment.xml"'))
        z.writestr("xl/workbook.xml", wb_xml)
        # rels workbook: rId1 → sheet; rId9 → calcChain (uji audit #3).
        z.writestr("xl/_rels/workbook.xml.rels", rels)
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        z.writestr("xl/sharedStrings.xml", sst_xml)
        z.writestr("xl/calcChain.xml", calc)
    return p


def _transfer(src_row=3, ket_asal="Handling", ket_tujuan="Over Stock",
              days=None, **kw):
    if days is None:
        days = {"7": 255.0}
    t = {"src_row": src_row, "ket_asal": ket_asal,
         "ket_tujuan": ket_tujuan, "days": dict(days), "entry_ref": 0}
    t.update(kw)
    return t


def _read_row(p, row, data_only=True):
    wb = openpyxl.load_workbook(str(p), read_only=True, data_only=True
                                if data_only else False)
    try:
        ws = wb["REKAP MENTAH"]
        it = ws.iter_rows(min_row=row, max_row=row, min_col=1, max_col=42,
                          values_only=True)
        vals = next(it)
        it.close()
        return list(vals)
    finally:
        wb.close()


def _sheet_xml(p) -> str:
    with zipfile.ZipFile(p) as z:
        return z.read("xl/worksheets/sheet1.xml").decode()


# ============================================================
# [A] <v /> ber-spasi — TOTAL di-REPLACE (bukan ditambah ganda)
# ============================================================

class TestVSparseForm:
    def test_a_v_selfclosing_spasi_total_terganti_bukan_ganda(self,
                                                              tmp_path):
        """Sel formula `<v />` (spasi — openpyxl tanpa lxml) di-REPLACE:
        pasca-transfer TOTAL ber-1 anak <v> dgn nilai benar (dulu: <v />
        lama dibiarkan + <v> baru ditambah = XML invalid → verifikasi
        None → 28 test CI merah)."""
        p = _make_v231_wb(tmp_path)
        res = write_update_ops(p, transfers=[_transfer()])
        assert res["ok"] and res["verified"]
        xml = _sheet_xml(p)
        m = re.search(r'<c r="AP2"[^>]*>(.*?)</c>', xml, re.DOTALL)
        assert m, "sel TOTAL AP2 harus ada"
        inner = m.group(1)
        # PERSIS satu anak <v> — bentuk apapun.
        n_v = len(re.findall(r"<v\b[^>]*>", inner))
        assert n_v == 1, f"TOTAL AP2 harus 1 anak <v>, dapat {n_v}: {inner}"
        assert "<v>255</v>" in inner
        assert "<f" in inner  # formula tetap hidup
        r2 = _read_row(p, 2)
        assert r2[41] == 255  # TOTAL baris 2 (kol AP)

    def test_b_dimension_ber_spasi_diperbarui_baris_baru(self, tmp_path):
        """`<dimension ref="A1:AP5" />` (spasi) diperbarui saat baris
        baru dibuat — openpyxl read_only (max_row dari dimension) HARUS
        melihat baris baru (dulu: tak diperbarui → 'baris tak terbaca')."""
        p = _make_v231_wb(tmp_path)
        res = write_update_ops(
            p, transfers=[_transfer(ket_tujuan="Kualitas Eksternal",
                                    days={"5": 180.0, "7": 255.0})])
        assert res["ok"] and res["verified"]
        assert res["rows_created"] == 1
        xml = _sheet_xml(p)
        m = re.search(r'<dimension ref="([^"]+)"\s*/>', xml)
        assert m, "dimension (bentuk ber-spasi) harus ada"
        assert m.group(1) == "A1:AP7", m.group(1)
        # read_only melihat baris 6 (bounds eksplisit utk dimension
        # apa-adanya).
        r7 = _read_row(p, 7)
        assert r7[5] == "Kualitas Eksternal"
        assert r7[12] == 180 and r7[14] == 255  # hari 5 & 7
        assert r7[41] == 435  # TOTAL

    def test_c_baris_sparse_sumber_baris_baru_lengkap(self, tmp_path):
        """AUDIT #1: baris sumber SPARSE (sel hari absen — ekspor
        non-Excel) → baris TUJUAN BARU tetap punya SEMUA 31 sel hari
        (absen = 0) + verifikasi lolos (dulu: gagal 'baris tak terbaca /
        korup' + transaksi file batal)."""
        p = _make_v231_wb(tmp_path, sparse_rows=(3,))
        res = write_update_ops(
            p, transfers=[_transfer(ket_tujuan="Kualitas Eksternal",
                                    days={"7": 255.0})])
        assert res["ok"] and res["verified"], res.get("transfer_results")
        r7 = _read_row(p, 7)
        # 31 sel hari semua numerik (tidak ada None).
        day_vals = r7[8:39]
        assert all(v is not None for v in day_vals), day_vals
        assert sum(day_vals) == 255
        assert r7[41] == 255

    def test_c2_baris_sparse_sumber_nol_kan_yang_ada(self, tmp_path):
        """Baris sumber sparse pasca-transfer: sel hari yg ADA dinol-kan,
        sel yg absen tetap absen (bukan error)."""
        p = _make_v231_wb(tmp_path, sparse_rows=(3,))
        res = write_update_ops(p, transfers=[_transfer()])
        assert res["ok"]
        r3 = _read_row(p, 3)
        assert r3[8] == 135  # hari 1 tak dipindah — nilai tetap
        assert r3[14] == 0   # hari 7 (satu-satunya yg dipindah) → 0
        assert r3[41] == 135  # TOTAL sumber = sisa hari yg ada


# ============================================================
# [D] preferensi baris tujuan basi → gagal jujur (audit #2)
# ============================================================

class TestStalePref:
    def test_d_pref_basi_satu_kandidat_gagal_jujur(self, tmp_path):
        """Preferensi eksplisit #7 (1042.X — tak cocok identitas resto)
        dgn SATU kandidat lain (#2): entry GAGAL dgn pesan 'tak lagi
        cocok' — bukan retarget diam-diam (spec D)."""
        p = _make_v231_wb(tmp_path)
        res = write_update_ops(
            p, transfers=[_transfer(target_row=7)])
        assert res["transfer_results"][0]["ok"] is False
        err = res["transfer_results"][0]["error"]
        assert "tak lagi cocok" in err
        assert "#7" in err
        # File TIDAK berubah (semua entry gagal → early return jujur).
        assert res["wrote"] is False
        r2 = _read_row(p, 2)
        assert r2[14] == 0  # belum ada nilai dipindah

    def test_d2_pref_basi_tanpa_kandidat_gagal_jujur(self, tmp_path):
        """Pref basi + kandidat KOSONG (kategori tujuan tak dikenal) →
        gagal jujur (dulu: jatuh ke cabang 'baris baru' — pilihan user
        diabaikan diam-diam)."""
        p = _make_v231_wb(tmp_path)
        res = write_update_ops(
            p, transfers=[_transfer(ket_tujuan="Kategori Tak Dikenal",
                                    target_row=4)])
        tr = res["transfer_results"][0]
        assert tr["ok"] is False
        assert "tak lagi cocok" in tr["error"]
        assert "tak ada" in tr["error"]
        assert res["wrote"] is False

    def test_d3_pref_valid_tetap_dipakai(self, tmp_path):
        """S Kontrol: preferensi cocok kandidat → tetap dipakai (regresi
        semantik spec D.8 — test_8 v2.23.0)."""
        p = _make_v231_wb(tmp_path)
        res = write_update_ops(p, transfers=[_transfer(target_row=2)])
        assert res["transfer_results"][0]["ok"] is True
        assert res["transfer_results"][0]["target_row"] == 2


# ============================================================
# [E] hari transfer di luar header → pesan ramah (audit #5)
# ============================================================

class TestDayValidation:
    def test_e_hari_di_luar_header_pesan_ramah(self, tmp_path):
        """Header hanya kolom hari 1..15 → transfer hari '17' gagal
        per-entry dgn pesan ramah (dulu: KeyError mentah 'I?')."""
        p = _make_v231_wb(tmp_path, day_header_cols=tuple(range(15)))
        res = write_update_ops(
            p, transfers=[_transfer(days={"7": 255.0, "17": 40.0})])
        assert res["wrote"] is False
        tr = res["transfer_results"][0]
        assert tr["ok"] is False
        assert "17" in tr["error"]
        assert "header" in tr["error"]
        assert "KeyError" not in tr["error"]

    def test_e2_hari_valid_tetap_lolos(self, tmp_path):
        """S Kontrol: header terpotong tapi hari transfer ada di header →
        transfer sukses (validasi tak menolak yg sah)."""
        p = _make_v231_wb(tmp_path, day_header_cols=tuple(range(15)))
        res = write_update_ops(p, transfers=[_transfer(days={"7": 255.0})])
        assert res["ok"] and res["verified"]
        r2 = _read_row(p, 2)
        assert r2[14] == 255


# ============================================================
# [F] calcChain Relationship ikut dibuang (audit #3)
# ============================================================

class TestCalcChainRels:
    def test_f_relationship_calcchain_dibuang(self, tmp_path):
        """Baris baru → part calcChain + Override + RELATIONSHIP rId9
        (Target=calcChain.xml) di xl/_rels/workbook.xml.rels semuanya
        hilang (dulu: rels menggantung = risiko dialog 'repair' Excel)."""
        p = _make_v231_wb(tmp_path)
        res = write_update_ops(
            p, transfers=[_transfer(ket_tujuan="Kualitas Eksternal")])
        assert res["ok"] and res["rows_created"] == 1
        with zipfile.ZipFile(p) as z:
            names = z.namelist()
            assert "xl/calcChain.xml" not in names
            ct = z.read("[Content_Types].xml").decode()
            rels = z.read("xl/_rels/workbook.xml.rels").decode()
        assert "calcChain" not in ct
        assert "calcChain" not in rels
        assert 'Id="rId1"' in rels  # rels sheet tetap utuh

    def test_f2_tanpa_baris_baru_calcchain_tetap_ada(self, tmp_path):
        """S Kontrol: transfer ke baris EXISTING — calcChain & rels tak
        disentuh (drop hanya saat baris formula baru dibuat)."""
        p = _make_v231_wb(tmp_path)
        res = write_update_ops(p, transfers=[_transfer()])
        assert res["ok"] and res["rows_created"] == 0
        with zipfile.ZipFile(p) as z:
            assert "xl/calcChain.xml" in z.namelist()
            rels = z.read("xl/_rels/workbook.xml.rels").decode()
        assert 'Target="calcChain.xml"' in rels


# ============================================================
# [G] dimension degenerate "A1" — header tetap terbaca (audit #4)
# ============================================================

class TestDegenerateDimension:
    def test_g_dimension_a1_header_tetap_jalan(self, tmp_path):
        """<dimension ref="A1"/> + data nyata: mapping kolom header tetap
        lengkap via batas eksplisit (dulu: cuma 1 sel terbaca → semua
        transfer gagal 'kolom identitas tak ada')."""
        p = _make_v231_wb(tmp_path)
        xml = _sheet_xml(p).replace(
            '<dimension ref="A1:AP5" />', '<dimension ref="A1"/>')
        with zipfile.ZipFile(p) as zin, \
                zipfile.ZipFile(str(p) + ".tmp", "w",
                                zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/worksheets/sheet1.xml":
                    zout.writestr(item, xml.encode())
                else:
                    zout.writestr(item, zin.read(item.filename))
        os.replace(str(p) + ".tmp", p)
        res = write_update_ops(p, transfers=[_transfer()])
        assert res["ok"] and res["verified"]
        r2 = _read_row(p, 2)
        assert r2[14] == 255


# ============================================================
# [H] _xml_unescape — entitas lengkap (audit #6)
# ============================================================

class TestUnescape:
    def test_h_apostrof_kutip_numerik(self):
        assert _xml_unescape(
            "User&apos;s &quot;Error&quot;") == 'User\'s "Error"'
        assert _xml_unescape("&#65;&#66;") == "AB"
        assert _xml_unescape("&#x41;&#x42;") == "AB"
        assert _xml_unescape("a &amp; b &lt;c&gt;") == "a & b <c>"
        assert _xml_unescape("&#10;") == "\n"

    def test_h2_entitas_invalid_tak_crash(self):
        assert _xml_unescape("&#999999999999;") == "&#999999999999;"
        assert _xml_unescape("&#xD800;") == "&#xD800;"


# ============================================================
# [I] _rebuild_shared_strings_xml — tag sst tanpa count (audit #9)
# ============================================================

class TestSstRebuild:
    def test_i_teks_user_tak_tersentuh_tanpa_count_attr(self):
        """Sst TANPA atribut count + teks user 'count=\"71\"' dalam <si>:
        rebuild hanya menulis atribut di TAG <sst> — teks user utuh
        (dulu: regex count= pertama mengenai TEKS user → berubah)."""
        ss = ["Alpha", 'Beta count="71"', "Gamma"]
        xml = ('<sst xmlns="…" uniqueCount="3">'
               '<si><t>Alpha</t></si>'
               '<si><t>Beta count="71"</t></si>'
               '<si><t>Gamma</t></si></sst>')
        out = _rebuild_shared_strings_xml(xml, ss + ["Baru"], 2)
        assert 'Beta count="71"' in out  # teks user utuh
        assert 'count="5"' in out        # 3 (default n_orig_si) + 2 refs
        assert 'uniqueCount="4"' in out
        assert out.count("<si>") == 4

    def test_i2_si_selfclosing_dihitung(self):
        """<si/> self-closing ikut dihitung sbg <si> asli — entry baru
        append SETELAHNYA (dulu: terhitung kurang → <si> terakhir
        terduplikasi)."""
        ss = ["Alpha", "", "Gamma"]
        xml = ('<sst xmlns="…" count="3" uniqueCount="3">'
               '<si><t>Alpha</t></si><si/><si><t>Gamma</t></si></sst>')
        out = _rebuild_shared_strings_xml(xml, ss + ["Baru"], 1)
        assert out.count("Alpha") == 1
        assert out.count("Gamma") == 1
        assert "Baru" in out
        assert out.count("<si>") + out.count("<si/>") == 4
        assert 'count="4"' in out

    def test_i3_count_di_tag_tetap_presisi(self):
        ss = ["A"]
        xml = '<sst xmlns="…" count="10" uniqueCount="1"><si><t>A</t></si></sst>'
        out = _rebuild_shared_strings_xml(xml, ss + ["B"], 3)
        assert 'count="13"' in out
        assert 'uniqueCount="2"' in out


# ============================================================
# [J] Worker + UI — audit #7 / #10 / #10b
# ============================================================

def _entry_transfer(source, src_row=3, ket_asal="Handling",
                    ket_tujuan="Over Stock", days=None, **kw):
    if days is None:
        days = {"7": 255.0}
    e = {"source": str(source), "src_rows": [src_row], "op": "transfer",
         "ket_asal": ket_asal, "ket_tujuan": ket_tujuan,
         "days": dict(days), "label": "t", "jenis": "WASTE",
         "barang": "ADONAN PANGSIT (V.20)", "resto": "1041.BDGUKU",
         "keterangan": ket_asal, "status": "pending"}
    e.update(kw)
    return e


def _run_worker(entries):
    from ui.workers import BatchUpdateWorker
    w = BatchUpdateWorker(entries, parent=None)
    out = {"progress": [], "stages": [], "summary": None, "done": None}
    w.progress.connect(lambda i, ok, m: out["progress"].append((i, ok, m)))
    w.stage.connect(lambda d: out["stages"].append(d))
    w.done.connect(lambda ok, fail: out.update(done=(ok, fail)))
    w.summary.connect(lambda s: out.update(summary=s))
    w.run()
    w.wait(0)
    for i, ok, msg in out["progress"]:
        if 0 <= i < len(entries):
            entries[i]["status"] = "done" if ok else "failed"
            entries[i]["error"] = None if ok else msg
    return out


class TestWorkerHonestFileOk:
    def test_j_file_ok_false_early_return(self, tmp_path):
        """Semua entry file gagal validasi input (hari di luar header)
        → engine early-return ok=False TANPA raise → ringkasan worker
        jujur: files_failed=1, files_processed=0, status='failed'
        (dulu: file ok=True → '0 file bermasalah' = sukses palsu)."""
        p = _make_v231_wb(tmp_path, day_header_cols=tuple(range(15)))
        entries = [_entry_transfer(p, days={"17": 40.0})]
        out = _run_worker(entries)
        s = out["summary"]
        assert out["done"] == (0, 1)
        assert s["status"] == "failed"
        assert s["files_failed"] == 1
        assert s["files_processed"] == 0
        assert s["entries_failed"] == 1

    def test_j2_file_ok_true_sukses_normal(self, tmp_path):
        """S Kontrol: transfer sah → file ok=True + files_processed=1
        (perbaikan tak merusak jalur sukses)."""
        p = _make_v231_wb(tmp_path)
        entries = [_entry_transfer(p)]
        out = _run_worker(entries)
        s = out["summary"]
        assert out["done"] == (1, 0)
        assert s["status"] == "completed"
        assert s["files_failed"] == 0
        assert s["files_processed"] == 1
        assert s["transfers_ok"] == 1


class TestStageGridNotResetMidRun:
    def test_j3_grid_tak_di_rebuild_saat_worker_jalan(self, monkeypatch):
        """AUDIT #7: updates_changed (mark_update_status per-entry di
        tengah batch) TIDAK me-rebuild grid tahap — tanda ✓/▶ terkumpul
        tetap (dulu: grid di-rebuild per perubahan status → semua kembali
        '• pending' + tanda gagal hilang — regresi v2.22.0→v2.23.0)."""
        _qapp()
        from ui.state import AppContext
        from ui.view_update import UpdateView
        ctx = AppContext({})
        view = UpdateView(ctx)
        try:
            ctx.add_update(_entry_transfer("/tmp/x.xlsx"))
            _qapp().processEvents()
            # Simulasi worker jalan: view._worker bukan None.
            from ui.workers import BatchUpdateWorker
            view._worker = BatchUpdateWorker([], parent=None)
            try:
                # Tandai tahap seolah berjalan…
                view._set_stage("resolve_tgt", "running")
                view._set_stage("resolve_src", "completed")
                assert view._stage_labels["resolve_tgt"].text().startswith("▶")
                # …lalu mark_update_status (updates_changed → refresh).
                ctx.mark_update_status(0, "done")
                _qapp().processEvents()
                # Tanda TETAP (grid tak di-rebuild).
                assert view._stage_labels["resolve_src"].text().startswith("✓")
                assert view._stage_labels["resolve_tgt"].text().startswith("▶")
            finally:
                view._worker.deleteLater()
                view._worker = None
            # Setelah worker selesai (_worker=None) → refresh rebuild lagi.
            view.refresh()
            assert view._stage_labels["resolve_tgt"].text().startswith("•")
        finally:
            view.deleteLater()


class TestConfirmNoDoubleCount:
    def test_j4_konfirmasi_tak_hitung_ganda(self, monkeypatch):
        """AUDIT #10b: pending_unprocessed_count() = pending + failed;
        teks konfirmasi TIDAK menambah failed lagi (dulu: 3 pending +
        2 failed ditampilkan 5+2=7 'operasi')."""
        _qapp()
        from ui.state import AppContext
        from ui.view_update import UpdateView
        ctx = AppContext({})
        view = UpdateView(ctx)
        try:
            for i in range(3):
                e = _entry_transfer(f"/tmp/a{i}.xlsx")
                ctx.add_update(e)
            for i in range(2):
                ctx.add_update(_entry_transfer(f"/tmp/b{i}.xlsx"))
            _qapp().processEvents()
            ctx.mark_update_status(3, "failed", error="x")
            ctx.mark_update_status(4, "failed", error="x")
            _qapp().processEvents()
            assert ctx.pending_unprocessed_count() == 5
            # Hitungan tombol proses = 5 (bukan 7).
            captured = {}
            import ui.view_update as vu

            class _Box:
                class Icon:
                    Question = 1

                class StandardButton:
                    Yes = 1
                    No = 0

                def __init__(self, *a, **k):
                    pass

                def setIcon(self, *a):
                    pass

                def setWindowTitle(self, *a):
                    pass

                def setText(self, txt):
                    captured["text"] = txt

                def setStandardButtons(self, *a):
                    pass

                def setDefaultButton(self, *a):
                    pass

                def exec(self):
                    return 0  # No — jangan mulai worker sungguhan

                def deleteLater(self):
                    pass

            monkeypatch.setattr(vu, "QMessageBox", _Box)
            view._on_process()
            _qapp().processEvents()
            txt = captured.get("text", "")
            m = re.search(r"menulis (\d+) operasi", txt)
            assert m, txt
            assert int(m.group(1)) == 5, txt
        finally:
            view.deleteLater()


# ============================================================
# [V] Pin versi — kontrak sinkron semua situs (pola test_v230)
# ============================================================

class TestVersiV231:
    def test_v_versi_231_sinkron_semua_situs(self):
        """APP_VERSION == __version__ == config.json == 2.23.1 (pin
        dinaikkan bersama perbaikan — kontrak manifest)."""
        from ui.shared import APP_VERSION
        from waste_anomaly import __version__
        from waste_anomaly.source_writer import load_config
        cfg = load_config()
        assert APP_VERSION == __version__ == cfg.get("version") == "2.24.1"
