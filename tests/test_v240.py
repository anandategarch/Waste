"""test_v240.py — v2.24.0 UPDATE NILAI MASSAL & PINDAH KETERANGAN MASSAL.

Fitur (permintaan user):
  [A] Dua opsi pemilihan baris utk grup multi-baris: "Pilih Baris
      Tertentu" (cara lama) dan "Semua Baris yang Cocok" (semua baris
      diproses dgn nilai koreksi PER BARIS — agregat grup TIDAK pernah
      disebar ke seluruh baris).
  [B] Pindah Keterangan MASSAL berdasarkan SOURCE DATA: pilih beberapa
      SOURCE DATA (nilai sebenarnya workbook), pemetaan KETERANGAN asal →
      tujuan (bisa beda per SOURCE DATA / sama utk semua), filter
      opsional (JENIS/BARANG/RESTO/KET asal), hari (semua bernilai > 0
      / manual), preview ringkasan + tabel → SEMUA entry ditampung
      sekaligus ke ctx.pending_updates → ditulis lewat "Proses semua"
      (satu transaksi per file — engine v2.23.0).

Cover (spec G — TEST 1-14 wajib + pendukung):
  [1]  Pemilihan satu baris tetap bekerja (jalur lama).
  [2]  Semua baris diproses dgn nilai individual (AllRowsStageDialog).
  [3]  WASTE BAHAN tidak pernah bercampur dgn PACKAGING.
  [4]  SOURCE DATA tidak berubah setelah transfer.
  [5]  Pemetaan KETERANGAN berbeda per SOURCE DATA bekerja.
  [6]  Tujuan existing menerima penambahan nilai dgn benar.
  [7]  Tujuan belum ada → baris baru.
  [8]  Beberapa transfer ke tujuan sama tidak menggandakan nilai.
  [9]  Tujuan ambigu tidak dipilih acak (dilewati + dilaporkan).
  [10] Pilih semua hari hanya memindahkan hari bernilai (auto/manual).
  [11] Konflik data & data stale tetap terdeteksi (J.7 via worker).
  [12] Pembatalan batch tidak merusak file.
  [13] Proses beberapa SOURCE DATA dlm satu workbook = SATU transaksi.
  [14] Fitur Update nilai lama tanpa regresi (worker jalur klasik).
  [+D] Dialog UI: MassTransferDialog, TransferKetDialog mode SEMUA,
       add_updates_many (satu broadcast).
"""
from __future__ import annotations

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
    """Monkeypatch SEMUA static QMessageBox + instance exec() (anti modal
    hang offscreen — pola test_v2220/test_v230)."""
    from PySide6.QtWidgets import QMessageBox
    SB = QMessageBox.StandardButton
    monkeypatch.setattr(QMessageBox, "information", lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "warning", lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "critical", lambda *a, **kw: SB.Ok)
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **kw: SB.Yes)
    monkeypatch.setattr(QMessageBox, "exec", lambda *a, **kw: SB.Yes)


# ============================================================
# FIXTURES — workbook sintetis multi-SOURCE-DATA
# ============================================================

_DAY_COLS = list(range(1, 32))   # kolom 9..39
_TOTAL_COL = 42
_SD_COL = 2
_KET_COL = 6

WB_SD = "WASTE BAHAN"
SD_PKG = "PACKAGING"
RESTO1 = "R1"
RESTO2 = "R2"


def _make_wb_sd(tmp_path, dup_over_stock=False,
                name="REKAP MENTAH_SD.xlsx") -> Path:
    """Workbook sintetis multi SOURCE DATA (teks inline — openpyxl).

    Baris (identitas = NAMA BARANG × NAMA RESTO × JENIS × SATUAN ×
    SOURCE DATA; barang tetap AYAM FILET utk semua baris):
      #2  WASTE BAHAN / Handling   / R1 — h1=100, h3=30
      #3  WASTE BAHAN / Over Stock / R1 — semua 0 (target existing)
      #4  PACKAGING    / Handling   / R1 — h2=50, h5=20
      #5  PACKAGING    / Over Stock / R1 — h2=10 (target ber-nilai)
      #6  PACKAGING    / Cancel Nota/ R1 — semua 0 (tujuan pemetaan beda)
      #7  WASTE BAHAN / Handling   / R1 — h4=40 (duplikat identitas dgn
          #2 → dua baris sumber, SATU tujuan #3 = uji akumulasi J.9)
      #8  WASTE BAHAN / Handling   / R2 — h1=7 (resto beda)
      #9  WASTE BAHAN / Over Stock / R2 — semua 0 (target R2)
      #10 (dup_over_stock) WASTE BAHAN / Over Stock / R1 duplikat →
          kandidat tujuan >1 (AMBIGU — spec D.8).
    """
    p = tmp_path / name
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "REKAP MENTAH"
    ws.append(["KATEGORI", "SOURCE DATA", "JENIS", "STATUS", "NAMA BARANG",
               "KETERANGAN", "PENYEBAB", "SATUAN"] + _DAY_COLS
              + ["NAMA RESTO", "PIC", "TOTAL"])

    def row(src, ket, days, resto=RESTO1, jenis="WASTE", satuan="GR",
            barang="AYAM FILET"):
        vals = ["COM DEVIASI", src, jenis, "DEVIASI", barang, ket,
                f"{barang} Karena {ket}", satuan]
        vals += list(days) + [resto, "TEGAR", None]
        ws.append(vals)
        r = ws.max_row
        ws.cell(row=r, column=_TOTAL_COL).value = f"=SUM(I{r}:AM{r})"

    row(WB_SD, "Handling", [100, 0, 30] + [0] * 28)          # #2
    row(WB_SD, "Over Stock", [0] * 31)                        # #3
    row(SD_PKG, "Handling", [0, 50, 0, 0, 20] + [0] * 26)     # #4
    row(SD_PKG, "Over Stock", [0, 10] + [0] * 29)             # #5
    row(SD_PKG, "Cancel Nota", [0] * 31)                       # #6
    row(WB_SD, "Handling", [0, 0, 0, 40] + [0] * 27)          # #7
    row(WB_SD, "Handling", [7] + [0] * 30, resto=RESTO2)      # #8
    row(WB_SD, "Over Stock", [0] * 31, resto=RESTO2)           # #9
    if dup_over_stock:
        row(WB_SD, "Over Stock", [0] * 31)                     # #10 dup
    wb.save(p)
    return p


def _make_ctx_df(dup_over_stock=False) -> pd.DataFrame:
    """ctx.df sintetis sinkron dgn _make_wb_sd (untuk plan/dialog)."""
    from waste_anomaly.rekap_import import SRC_ROW_COL
    rows = []

    def add(row_no, src, ket, days, resto=RESTO1, jenis="WASTE",
            satuan="GR", barang="AYAM FILET"):
        rec = {
            "KATEGORI": "COM DEVIASI", "SOURCE DATA": src, "JENIS": jenis,
            "STATUS": "DEVIASI", "NAMA BARANG": barang, "KETERANGAN": ket,
            "PENYEBAB": "x", "SATUAN": satuan, "NAMA RESTO": resto,
            "PIC": "TEGAR", "TOTAL": sum(days),
        }
        for d in range(1, 32):
            rec[str(d)] = days[d - 1] if d <= len(days) else 0
        rec[SRC_ROW_COL] = row_no
        rows.append(rec)

    add(2, WB_SD, "Handling", [100, 0, 30])
    add(3, WB_SD, "Over Stock", [0] * 31)
    add(4, SD_PKG, "Handling", [0, 50, 0, 0, 20])
    add(5, SD_PKG, "Over Stock", [0, 10])
    add(6, SD_PKG, "Cancel Nota", [0] * 31)
    add(7, WB_SD, "Handling", [0, 0, 0, 40])
    add(8, WB_SD, "Handling", [7], resto=RESTO2)
    add(9, WB_SD, "Over Stock", [0] * 31, resto=RESTO2)
    if dup_over_stock:
        add(10, WB_SD, "Over Stock", [0] * 31)
    return pd.DataFrame(rows)


def _read_row(p: Path, r: int) -> dict:
    """Baca satu baris workbook {kolom_idx: nilai} via openpyxl."""
    wb = openpyxl.load_workbook(p, data_only=False)
    ws = wb["REKAP MENTAH"]
    out = {}
    for c in range(1, 43):
        out[c] = ws.cell(row=r, column=c).value
    wb.close()
    return out


def _read_value(p: Path, r: int, day: int):
    """Nilai hari `day` (kolom 8+day) baris r (data_only)."""
    wb = openpyxl.load_workbook(p, data_only=True)
    ws = wb["REKAP MENTAH"]
    v = ws.cell(row=r, column=8 + day).value
    wb.close()
    return v


def _mappings(*triples) -> list[dict]:
    return [{"source_data": sd, "ket_asal": a, "ket_tujuan": t}
            for sd, a, t in triples]


_MAP_BOTH_OVER = _mappings(
    (WB_SD, "Handling", "Over Stock"),
    (SD_PKG, "Handling", "Over Stock"),
)


def _run_worker(entries):
    """Jalankan BatchUpdateWorker sinkron + kumpulkan hasil signal."""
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


def _ctx(df, src_path):
    from ui.state import AppContext
    ctx = AppContext({})
    ctx.df = df
    ctx.summary = {"workbook_path": str(src_path)}
    return ctx


def _engine_transfers(entries: list[dict]) -> list[dict]:
    """Konversi entry staging plan → dict transfer ENGINE (kontrak
    write_update_ops: src_row tunggal + entry_ref — persis konversi yg
    dilakukan BatchUpdateWorker)."""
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
# [B/C] PURE BUILDER — build_mass_transfer_plan
# ============================================================

class TestMassPlan:
    def test_3_waste_bahan_tidak_campur_packaging(self):
        """TEST 3: transfer WASTE BAHAN hanya ke baris WASTE BAHAN —
        kandidat PACKAGING (identitas sama kecuali SD) tak pernah
        dipasangkan (SD bagian identitas)."""
        from ui.view_anomali import build_mass_transfer_plan
        df = _make_ctx_df()
        plan = build_mass_transfer_plan(df, "/tmp/x.xlsx", _MAP_BOTH_OVER)
        assert not plan["error"]
        # #2 (WB Handling R1) → target HARUS #3 (WB Over Stock R1),
        # BUKAN #5 (PACKAGING Over Stock R1).
        by_src = {e["src_rows"][0]: e for e in plan["entries"]}
        assert by_src[2]["target_row"] == 3
        # #4 (PKG Handling R1) → #5 (PKG Over Stock R1), bukan #3.
        assert by_src[4]["target_row"] == 5
        # #8 (WB R2) → #9 (WB R2) — resto beda tak campur.
        assert by_src[8]["target_row"] == 9
        # Tiap entry membawa identitas SD sumber = SD mapping-nya.
        assert all(e["source_data"] in (WB_SD, SD_PKG)
                   for e in plan["entries"])

    def test_5_pemetaan_beda_per_source_data(self):
        """TEST 5: WASTE BAHAN: Handling → Over Stock; PACKAGING:
        Handling → Cancel Nota (pemetaan BERBEDA per SD)."""
        from ui.view_anomali import build_mass_transfer_plan
        df = _make_ctx_df()
        plan = build_mass_transfer_plan(df, "/tmp/x.xlsx", _mappings(
            (WB_SD, "Handling", "Over Stock"),
            (SD_PKG, "Handling", "Cancel Nota"),
        ))
        assert not plan["error"]
        by_src = {e["src_rows"][0]: e for e in plan["entries"]}
        # WB tetap ke Over Stock (#3); PACKAGING ke Cancel Nota (#6).
        assert by_src[2]["ket_tujuan"] == "Over Stock"
        assert by_src[2]["target_row"] == 3
        assert by_src[4]["ket_tujuan"] == "Cancel Nota"
        assert by_src[4]["target_row"] == 6
        # Pemetaan tidak pernah mengubah SOURCE DATA entry.
        assert by_src[4]["source_data"] == SD_PKG

    def test_9_ambigu_tidak_dipilih_acak(self):
        """TEST 9: >1 kandidat tujuan (Over Stock WB R1 = #3 & #10) →
        transfer DILEWATI + dilaporkan — tidak pernah dipilih acak /
        digabung diam-diam (spec D.8)."""
        from ui.view_anomali import build_mass_transfer_plan
        df = _make_ctx_df(dup_over_stock=True)
        plan = build_mass_transfer_plan(df, "/tmp/x.xlsx", _MAP_BOTH_OVER)
        amb = plan["ambiguous"]
        assert len(amb) == 2, amb  # #2 & #7 (kandidat #3+#10)
        assert {a["src_row"] for a in amb} == {2, 7}
        assert all(set(a["candidates"]) == {3, 10} for a in amb)
        # Entry tak berisi baris ambigu sama sekali.
        srcs = {e["src_rows"][0] for e in plan["entries"]}
        assert 2 not in srcs and 7 not in srcs
        # PACKAGING tak terpengaruh (kandidat tunggal #5).
        assert 4 in srcs
        assert plan["stats"]["n_ambiguous"] == 2

    def test_10_semua_hari_hanya_yang_bernilai(self):
        """TEST 10: mode 'auto' hanya memindahkan hari bernilai > 0 PER
        BARIS (baris dgn 0 di hari itu tak ikut); mode 'manual' hanya
        hari terpilih."""
        from ui.view_anomali import build_mass_transfer_plan
        df = _make_ctx_df()
        plan = build_mass_transfer_plan(df, "/tmp/x.xlsx", _MAP_BOTH_OVER,
                                        day_mode="auto")
        by_src = {e["src_rows"][0]: e for e in plan["entries"]}
        # #2: h1=100, h3=30 → hanya 2 hari (bukan 31).
        assert by_src[2]["days"] == {"1": 100.0, "3": 30.0}
        # #4: h2=50, h5=20.
        assert by_src[4]["days"] == {"2": 50.0, "5": 20.0}
        # #7: hanya h4=40.
        assert by_src[7]["days"] == {"4": 40.0}
        # Statistik hari & total nilai jujur.
        st = plan["stats"]
        assert st["n_days"] == 6  # 2 + 2 + 1 + 1
        assert st["total_value"] == 100 + 30 + 40 + 7 + 50 + 20
        # Mode manual: hanya hari terpilih dgn nilai > 0.
        plan_m = build_mass_transfer_plan(
            df, "/tmp/x.xlsx", _MAP_BOTH_OVER, day_mode="manual",
            day_sel={"1", "2", "9"})
        by_src_m = {e["src_rows"][0]: e for e in plan_m["entries"]}
        assert by_src_m[2]["days"] == {"1": 100.0}  # h3 tak terpilih
        assert by_src_m[4]["days"] == {"2": 50.0}
        # #7 tak bernilai di hari terpilih (h4 tak dicentang) → tak
        # jadi entry — hari 9 juga 0 semua baris.
        assert 7 not in by_src_m
        assert by_src_m[8]["days"] == {"1": 7.0}

    def test_filter_opsional_mempersempit(self):
        """Filter JENIS/BARANG/RESTO/KET asal mempersempit baris sumber
        (kosong = semua — spec B.3)."""
        from ui.view_anomali import build_mass_transfer_plan
        df = _make_ctx_df()
        plan = build_mass_transfer_plan(
            df, "/tmp/x.xlsx", _MAP_BOTH_OVER,
            filters={"resto": RESTO1})
        srcs = {e["src_rows"][0] for e in plan["entries"]}
        assert 8 not in srcs  # R2 terkecuali
        assert srcs == {2, 4, 7}
        # Filter NAMA BARANG spesifik.
        plan_b = build_mass_transfer_plan(
            df, "/tmp/x.xlsx", _MAP_BOTH_OVER,
            filters={"barang": "AYAM FILET"})
        assert {e["src_rows"][0] for e in plan_b["entries"]} == {2, 4, 7, 8}
        # Filter jenis tak cocok → 0 baris.
        plan_j = build_mass_transfer_plan(
            df, "/tmp/x.xlsx", _MAP_BOTH_OVER,
            filters={"jenis": "SUSUT"})
        assert plan_j["entries"] == []
        assert plan_j["stats"]["n_matched_rows"] == 0

    def test_baris_tanpa_nilai_dilewati_jujur(self):
        """Baris asal tanpa nilai > 0 (semua 0) tak jadi transfer."""
        from ui.view_anomali import build_mass_transfer_plan
        df = _make_ctx_df()
        plan = build_mass_transfer_plan(df, "/tmp/x.xlsx", _mappings(
            (SD_PKG, "Cancel Nota", "Over Stock"),
        ))
        assert plan["entries"] == []  # #6 semua 0
        assert plan["stats"]["n_skipped_no_value"] == 1

    def test_error_df_tak_lengkap(self):
        """df tanpa kolom wajib → error jujur (bukan crash)."""
        from ui.view_anomali import build_mass_transfer_plan
        plan = build_mass_transfer_plan(None, "/tmp/x.xlsx", _MAP_BOTH_OVER)
        assert plan["error"]
        assert plan["entries"] == []
        plan2 = build_mass_transfer_plan(
            pd.DataFrame({"SOURCE DATA": [1]}), "/tmp/x", _MAP_BOTH_OVER)
        assert plan2["error"]

    def test_mapping_invalid_ditolak(self):
        """Mapping asal == tujuan (J.1) / field kosong → tak diproses."""
        from ui.view_anomali import build_mass_transfer_plan
        df = _make_ctx_df()
        plan = build_mass_transfer_plan(df, "/tmp/x.xlsx", _mappings(
            (WB_SD, "Handling", "Handling"),
        ))
        assert plan["error"]  # tak ada mapping valid
        plan2 = build_mass_transfer_plan(df, "/tmp/x", [])
        assert plan2["error"]


# ============================================================
# [A/B] ENGINE — nilai per baris + akumulasi + integritas SD
# ============================================================

class TestEngineMassal:
    def _plan_entries(self, tmp_path, mappings, dup=False):
        from ui.view_anomali import build_mass_transfer_plan
        p = _make_wb_sd(tmp_path, dup_over_stock=dup)
        df = _make_ctx_df(dup_over_stock=dup)
        plan = build_mass_transfer_plan(df, str(p), mappings)
        assert not plan["error"], plan["error"]
        return p, plan

    def test_6_dan_8_akumulasi_tujuan_existing(self, tmp_path):
        """TEST 6+8: tujuan existing DITAMBAH (bukan ditimpa); dua
        baris sumber → SATU tujuan yang sama diakumulasi TANPA
        menggandakan (J.9)."""
        from waste_anomaly.source_writer import write_update_ops
        p, plan = self._plan_entries(tmp_path, _MAP_BOTH_OVER)
        res = write_update_ops(str(p), transfers=_engine_transfers(
            plan["entries"]))
        assert res["ok"], res
        # #3 (WB Over Stock R1): h1 = 0+100, h3 = 0+30, h4 = 0+40 —
        # penambahan dari DUA sumber (#2 & #7) terakumulasi benar.
        assert _read_value(p, 3, 1) == 100
        assert _read_value(p, 3, 3) == 30
        assert _read_value(p, 3, 4) == 40
        # #5 (PKG Over Stock R1): h2 = 10 + 50 (DITAMBAH — bukan timpa
        # 10→50), h5 = 0 + 20.
        assert _read_value(p, 5, 2) == 60
        assert _read_value(p, 5, 5) == 20
        # Sumber dinol-kan.
        assert _read_value(p, 2, 1) == 0
        assert _read_value(p, 2, 3) == 0
        assert _read_value(p, 7, 4) == 0
        assert _read_value(p, 4, 2) == 0
        assert _read_value(p, 4, 5) == 0

    def test_4_source_data_tidak_berubah(self, tmp_path):
        """TEST 4: kolom SOURCE DATA (B) & KETERANGAN (F) baris SUMBER
        tak berubah; identitas semua baris utuh."""
        from waste_anomaly.source_writer import write_update_ops
        p, plan = self._plan_entries(tmp_path, _MAP_BOTH_OVER)
        before_sd = {r: _read_row(p, r)[_SD_COL] for r in range(2, 10)}
        res = write_update_ops(str(p), transfers=_engine_transfers(
            plan["entries"]))
        assert res["ok"]
        for r in range(2, 10):
            assert _read_row(p, r)[_SD_COL] == before_sd[r]
        # Sumber tetap 'Handling', tujuan tetap 'Over Stock' (teks).
        assert _read_row(p, 2)[_KET_COL] == "Handling"
        assert _read_row(p, 3)[_KET_COL] == "Over Stock"

    def test_7_tujuan_baru_dibuat(self, tmp_path):
        """TEST 7: kategori tujuan tanpa baris cocok → BARIS TUJUAN
        BARU (identitas + SD sumber, hanya hari terpilih terisi)."""
        from waste_anomaly.source_writer import write_update_ops
        p, plan = self._plan_entries(tmp_path, _mappings(
            (SD_PKG, "Handling", "Kualitas Internal"),
        ))
        # 'Kualitas Internal' tak ada di workbook → baris tujuan baru.
        e = plan["entries"][0]
        assert e["target_row"] is None
        assert e["ket_tujuan"] == "Kualitas Internal"
        res = write_update_ops(str(p), transfers=_engine_transfers(
            plan["entries"]))
        assert res["ok"]
        assert res["rows_created"] == 1
        new_r = 10  # append di akhir sheetData (9 baris data + 1)
        row = _read_row(p, new_r)
        # Identitas & SD clone dari baris sumber (#4 = PACKAGING).
        assert row[_SD_COL] == SD_PKG
        assert row[_KET_COL] == "Kualitas Internal"
        assert row[40] == RESTO1  # NAMA RESTO
        # Hari terpilih terisi, lain 0; TOTAL = jumlah hari.
        assert _read_value(p, new_r, 2) == 50
        assert _read_value(p, new_r, 5) == 20
        wb = openpyxl.load_workbook(p, data_only=True)
        assert wb["REKAP MENTAH"].cell(row=new_r,
                                      column=_TOTAL_COL).value == 70
        wb.close()
        # Sumber dinol.
        assert _read_value(p, 4, 2) == 0

    def test_engine_ambigu_gagal_jujur(self, tmp_path):
        """Entry dgn target_row salah identitas (kandidat nyata beda) →
        GAGAL jujur saat ditulis — pilihan tak pernah diganti diam-diam
        (spec D.8)."""
        from waste_anomaly.source_writer import write_update_ops
        p, plan = self._plan_entries(tmp_path, _MAP_BOTH_OVER)
        # Entry #2 (WB Handling R1, target sebenarnya #3) dipaksa
        # target_row #5 (PACKAGING — beda identitas).
        e = [x for x in plan["entries"] if x["src_rows"][0] == 2][0]
        bad = dict(e)
        bad["target_row"] = 5
        res = write_update_ops(str(p), transfers=_engine_transfers([bad]))
        tr = res["transfer_results"][0]
        assert not tr["ok"]
        assert ("tak lagi cocok" in tr["error"]
                or "identitas" in tr["error"]), tr["error"]


# ============================================================
# [D] WORKER E2E — satu transaksi, stale, cancel, legacy
# ============================================================

class TestWorkerMassal:
    def _plan(self, tmp_path, mappings=_MAP_BOTH_OVER, dup=False):
        from ui.view_anomali import build_mass_transfer_plan
        p = _make_wb_sd(tmp_path, dup_over_stock=dup)
        df = _make_ctx_df(dup_over_stock=dup)
        plan = build_mass_transfer_plan(df, str(p), mappings)
        assert not plan["error"], plan["error"]
        return p, [dict(e) for e in plan["entries"]]

    def test_13_multi_source_data_satu_transaksi(self, tmp_path,
                                                 monkeypatch):
        """TEST 13: transfer dari BEBERAPA SOURCE DATA dlm satu
        workbook → SATU transaksi (1× full ZIP rewrite)."""
        import waste_anomaly.source_writer as sw
        p, entries = self._plan(tmp_path)
        counts = {"zip": 0}
        real_zip = sw._write_zip_replaced_parts

        def zip_spy(*a, **kw):
            counts["zip"] += 1
            return real_zip(*a, **kw)

        monkeypatch.setattr(sw, "_write_zip_replaced_parts", zip_spy)
        out = _run_worker(entries)
        assert out["done"] == (4, 0), out["progress"]
        assert counts["zip"] == 1  # SATU full ZIP rewrite utk 2 SD
        # Hasil final terverifikasi (nilai + integritas SD).
        assert _read_value(p, 3, 1) == 100
        assert _read_value(p, 3, 4) == 40
        assert _read_value(p, 5, 2) == 60
        assert _read_value(p, 8, 1) == 0
        assert _read_value(p, 9, 1) == 7
        assert _read_row(p, 2)[_SD_COL] == WB_SD
        assert _read_row(p, 5)[_SD_COL] == SD_PKG
        sm = out["summary"]
        assert sm["files_processed"] == 1
        assert sm["transfers_ok"] == 4

    def test_11_data_stale_terdeteksi(self, tmp_path):
        """TEST 11: nilai sumber berubah SETELAH staging (plan dihitung)
        → entry gagal jujur dgn konflik J.7; entry lain tetap benar."""
        p, entries = self._plan(tmp_path)
        # Mutasi file: h1 #2 = 999 (staging 100).
        wb = openpyxl.load_workbook(p)
        ws = wb["REKAP MENTAH"]
        ws.cell(row=2, column=9).value = 999
        wb.save(p)
        wb.close()
        out = _run_worker(entries)
        idx2 = next(i for i, e in enumerate(entries)
                    if e["src_rows"][0] == 2)
        fails = {i for (i, ok, _m) in out["progress"] if not ok}
        assert idx2 in fails
        msg = next(m for (i, ok, m) in out["progress"]
                   if not ok and i == idx2)
        assert "J.7" in msg, msg
        # File tak rusak — nilai mutasi tetap (entry gagal tak ditulis)
        # + baris lain terproses.
        assert _read_value(p, 2, 1) == 999  # gagal → tak tersentuh
        assert _read_value(p, 3, 4) == 40  # #7 tetap diproses
        assert out["done"][0] == 3

    def test_12_pembatalan_batch_file_utuh(self, tmp_path):
        """TEST 12: pembatalan batch massal SEBELUM tulis → file utuh,
        entry tetap pending (bisa diproses ulang)."""
        from ui.workers import BatchUpdateWorker
        p, entries = self._plan(tmp_path)
        before = p.read_bytes()
        w = BatchUpdateWorker(entries, parent=None)
        w.cancel()
        w.run()
        w.wait(0)
        assert p.read_bytes() == before
        # Entry tak berubah status (tetap pending — kontrak cancel).
        assert all(e.get("status") != "done" for e in entries)
        # Bisa diproses ulang penuh.
        out = _run_worker(entries)
        assert out["done"] == (4, 0)
        assert p.read_bytes() != before

    def test_14_update_nilai_lama_tanpa_regresi(self, tmp_path):
        """TEST 14: entry Update nilai klasik (kontrak v2.19.5) tetap
        diproses benar oleh worker — tanpa regresi."""
        p, _entries = self._plan(tmp_path)
        e = {
            "source": str(p), "src_rows": [4],
            "day_edits": {"2": 99.0}, "day_orig": {"2": 50.0},
            "label": "Handling · AYAM FILET · R1", "jenis": "WASTE",
            "barang": "AYAM FILET", "resto": RESTO1,
            "keterangan": "Handling",
        }
        out = _run_worker([e])
        assert out["done"] == (1, 0)
        assert _read_value(p, 4, 2) == 99
        wb = openpyxl.load_workbook(p, data_only=True)
        assert wb["REKAP MENTAH"].cell(row=4,
                                      column=_TOTAL_COL).value == 99 + 20
        wb.close()


# ============================================================
# [A] UI — dua opsi pemilihan baris (grup multi-baris)
# ============================================================

class TestDuaOpsiPemilihanBaris:
    def test_1_pemilihan_satu_baris_tetap_bekerja(self, tmp_path,
                                                   monkeypatch):
        """TEST 1: opsi 1 (Pilih Baris Tertentu — cara lama): entry
        staging hanya membawa SATU baris terpilih."""
        _qapp()
        from PySide6.QtWidgets import QInputDialog
        from ui.state import AppContext
        from ui.view_anomali import DetailPanel
        monkeypatch.setattr(
            QInputDialog, "getItem",
            lambda *a, **kw: ("Baris Excel #12", True))
        _suppress_msgbox(monkeypatch)
        ctx = AppContext({})
        ctx.summary = {"workbook_path": str(tmp_path / "A.xlsx")}
        rec = pd.Series({
            "NAMA RESTO": "R1", "NAMA BARANG": "AYAM", "JENIS": "WASTE",
            "KETERANGAN": "Handling", "__SRC_ROWS": (10, 12, 15),
            "ANOMALY STATUS": "Normal", "ANOMALY SCORE": 0, "5": 100.0,
        })
        panel = DetailPanel(ctx)
        panel.show_record(rec)
        panel._cur_src_rows = [10, 12, 15]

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
        assert e["src_rows"] == [12]
        panel.deleteLater()

    def test_2_semua_baris_nilai_individual(self, tmp_path):
        """TEST 2: opsi 2 (Semua Baris yang Cocok): AllRowsStageDialog
        menghasilkan SATU entry PER BARIS dgn nilai PER BARIS —
        agregat grup (100) TIDAK pernah ditulis ke semua baris."""
        _qapp()
        from ui.state import AppContext
        from ui.view_anomali import AllRowsStageDialog
        ctx = AppContext({})
        src = str(tmp_path / "A.xlsx")
        member_vals = {10: {"5": 40.0}, 12: {"5": 35.0}, 15: {"5": 25.0}}
        dlg = AllRowsStageDialog(
            ctx, src, [10, 12, 15], member_vals, ["5"],
            jenis="WASTE", barang="AYAM", resto="R1",
            keterangan="Handling")
        try:
            # Tabel menampilkan nilai aktual per baris.
            assert dlg._spins[10]["5"].value() == 40.0
            assert dlg._spins[12]["5"].value() == 35.0
            assert dlg._lbl_count.text().startswith("3 dari 3")
            # Koreksi per baris: #10 → 55 (dari 40), #12 → 0 (dari 35),
            # #15 tak diubah (25 → tak jadi entry).
            dlg._spins[10]["5"].setValue(55.0)
            dlg._spins[12]["5"].setValue(0.0)
            entries = dlg._build_entries()
            assert len(entries) == 2
            by_row = {e["src_rows"][0]: e for e in entries}
            assert by_row[10]["day_edits"] == {"5": 55.0}
            assert by_row[10]["day_orig"] == {"5": 40.0}
            assert by_row[12]["day_edits"] == {"5": 0.0}
            assert by_row[12]["day_orig"] == {"5": 35.0}
            # 15 tak berubah → tak ada entry (nilai aktual tetap 25).
            assert 15 not in by_row
            # Satu baris di-uncheck → tak ikut meski berubah.
            dlg._checks[10].setChecked(False)
            entries2 = dlg._build_entries()
            assert {e["src_rows"][0] for e in entries2} == {12}
        finally:
            dlg.deleteLater()

    def test_2b_handler_semua_baris_ke_staging(self, tmp_path,
                                                monkeypatch):
        """Handler _stage_all_rows_group → entry massal masuk staging
        via add_updates_many (SATU broadcast)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        from PySide6.QtWidgets import QDialog
        from ui.state import AppContext
        from ui import view_anomali as va
        ctx = AppContext({})
        src = str(tmp_path / "A.xlsx")
        broadcasts = {"staged": 0, "changed": 0}
        ctx.update_staged.connect(lambda: broadcasts.__setitem__(
            "staged", broadcasts["staged"] + 1))
        ctx.updates_changed.connect(lambda: broadcasts.__setitem__(
            "changed", broadcasts["changed"] + 1))
        entries_stub = [{
            "source": src, "src_rows": [10], "day_edits": {"5": 55.0},
            "day_orig": {"5": 40.0}, "label": "x", "jenis": "WASTE",
            "barang": "AYAM", "resto": "R1", "keterangan": "Handling",
        }]

        class FakeDlg(QDialog):
            def __init__(self, *a, **kw):
                super().__init__()
                self.entries = list(entries_stub)

            def exec(self):
                return QDialog.DialogCode.Accepted

        monkeypatch.setattr(va, "AllRowsStageDialog", FakeDlg)
        from ui.view_anomali import DetailPanel
        panel = DetailPanel(ctx)
        panel._ctx = ctx
        panel._stage_all_rows_group(
            src, None, [10, 12], {10: {"5": 40.0}, 12: {"5": 35.0}},
            ["5"], "WASTE", "AYAM", "R1", "Handling")
        assert ctx.pending_count() == 1
        assert ctx.pending_updates[0]["src_rows"] == [10]
        # SATU broadcast utk seluruh batch (bukan per entry).
        assert broadcasts["staged"] == 1
        assert broadcasts["changed"] == 1
        panel.deleteLater()

    def test_semua_opsi_muncul_di_pilihan(self, tmp_path, monkeypatch):
        """Opsi massal muncul sebagai item PERTAMA pilihan baris."""
        _qapp()
        from PySide6.QtWidgets import QInputDialog
        from ui.state import AppContext
        from ui.view_anomali import DetailPanel
        captured = {}

        def fake_getitem(parent, title, label, items, cur, editable):
            captured["items"] = list(items)
            return items[1], True  # tetap pilih satu baris (cara lama)

        monkeypatch.setattr(QInputDialog, "getItem", fake_getitem)
        _suppress_msgbox(monkeypatch)
        ctx = AppContext({})
        ctx.summary = {"workbook_path": str(tmp_path / "A.xlsx")}
        rec = pd.Series({
            "NAMA RESTO": "R1", "NAMA BARANG": "AYAM", "JENIS": "WASTE",
            "KETERANGAN": "Handling", "__SRC_ROWS": (10, 12),
            "ANOMALY STATUS": "Normal", "ANOMALY SCORE": 0, "5": 100.0,
        })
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
        assert captured["items"][0].startswith("▸ SEMUA 2 BARIS")
        assert ctx.pending_count() == 1  # pilih baris → staging jalan
        panel.deleteLater()


# ============================================================
# [B] UI — MassTransferDialog & TransferKetDialog SEMUA
# ============================================================

class TestMassTransferDialog:
    def _mk(self, tmp_path, dup=False):
        from ui.state import AppContext
        from ui.view_anomali import MassTransferDialog
        p = _make_wb_sd(tmp_path, dup_over_stock=dup)
        df = _make_ctx_df(dup_over_stock=dup)
        ctx = _ctx(df, p)
        dlg = MassTransferDialog(ctx, parent=None)
        return dlg, ctx, p

    @staticmethod
    def _set_map(dlg, row, asal, tujuan):
        """Set combo pemetaan baris `row` tabel (asal default bisa
        alfabetis utk SD dgn frekuensi seri — set eksplisit utk uji)."""
        dlg._map_table.cellWidget(row, 1).setCurrentText(asal)
        dlg._map_table.cellWidget(row, 2).setCurrentText(tujuan)

    def _select_both_sd(self, dlg):
        dlg._set_all_sd(True)  # row 0 = WASTE BAHAN, row 1 = PACKAGING
        self._set_map(dlg, 0, "Handling", "Over Stock")
        self._set_map(dlg, 1, "Handling", "Over Stock")
        dlg._recompute()

    def test_dialog_membangun_entries(self, tmp_path):
        """Dialog: pilih 2 SD + pemetaan (combo tabel) + auto hari →
        preview + entries = plan (4 transfer, nilai aktual per baris)."""
        _qapp()
        dlg, ctx, p = self._mk(tmp_path)
        try:
            assert not dlg._cannot_proceed
            # Daftar SD = nilai workbook nyata dgn jumlah baris.
            texts = [dlg._sd_list.item(i).text()
                     for i in range(dlg._sd_list.count())]
            assert any(t.startswith("WASTE BAHAN") for t in texts)
            assert any(t.startswith("PACKAGING") for t in texts)
            # Centang kedua SD → tabel pemetaan dibangun. v2.25.0
            # (P1-2): combo asal/tujuan MULAI dari PLACEHOLDER — TIDAK
            # ada asal terpilih otomatis (default 'kategori tersering'
            # dibuang: user tak sadari SOURCE DATA sudah termapping).
            dlg._set_all_sd(True)
            assert dlg._map_table.rowCount() == 2
            from ui.view_anomali import _PH_KET_ASAL as _PH_A, \
                _PH_DATA
            asal0 = dlg._map_table.cellWidget(0, 1)
            tujuan0 = dlg._map_table.cellWidget(0, 2)
            assert asal0.currentText() == _PH_A
            assert asal0.currentData() == _PH_DATA
            assert tujuan0.currentData() == _PH_DATA
            # Tombol Tampung nonaktif selama pemetaan belum lengkap.
            assert not dlg._btn_ok.isEnabled()
            # Set pemetaan eksplisit utk kedua SD.
            self._set_map(dlg, 0, "Handling", "Over Stock")
            self._set_map(dlg, 1, "Handling", "Over Stock")
            # Recompute manual (debounce timer tak jalan sinkron).
            dlg._recompute()
            assert dlg._plan is not None
            assert len(dlg._plan["entries"]) == 4
            assert dlg._btn_ok.isEnabled()
            # Preview summary memuat angka cakupan.
            txt = dlg._lbl_prev.text()
            assert "transfer siap" in txt
            assert "247" in txt  # total nilai 100+30+40+7+50+20
            # Ambigu = 0 di dataset ini.
            assert "AMBIGU" not in txt
        finally:
            dlg.deleteLater()

    def test_dialog_ambigu_dilewati(self, tmp_path):
        """Dialog: dataset dgn kandidat ganda → preview menandai
        ambigu & tombol OK hanya membawa entry valid."""
        _qapp()
        dlg, ctx, p = self._mk(tmp_path, dup=True)
        try:
            self._select_both_sd(dlg)
            assert len(dlg._plan["entries"]) == 2  # #4 & #8 saja
            assert dlg._plan["stats"]["n_ambiguous"] == 2
            assert "AMBIGU" in dlg._lbl_prev.text()
            # Baris ambigu muncul di tabel preview dgn penanda DILEWAT.
            col5 = [dlg._preview.item(r, 4).text()
                    for r in range(dlg._preview.rowCount())]
            assert col5.count("⚠ DILEWAT") == 2
        finally:
            dlg.deleteLater()

    def test_dialog_sama_pemetaan_semua_sd(self, tmp_path):
        """Opsi 'pemetaan sama utk semua SD' menerapkan satu (asal →
        tujuan) ke seluruh SD terpilih.

        v2.25.0 (P1-2 — kontrak berubah, alasan terdokumentasi): combo
        sama-mapping MULAI dari PLACEHOLDER — default asal otomatis
        ('kategori tersering') DIHAPUS. Pemetaan dipilih EKSPLISIT."""
        _qapp()
        dlg, ctx, p = self._mk(tmp_path)
        try:
            dlg._set_all_sd(True)
            dlg._cb_same.setChecked(True)
            from ui.view_anomali import _PH_KET_ASAL as _PH_A
            # v2.25.0: TIDAK ada default asal terpilih otomatis.
            assert dlg._same_asal.currentText() == _PH_A
            # Pilih pemetaan EKSPLISIT: Handling → Over Stock.
            dlg._same_asal.setCurrentText("Handling")
            dlg._same_tujuan.setCurrentText("Over Stock")
            # Semua baris tabel memakai pemetaan sama.
            for i in range(dlg._map_table.rowCount()):
                assert dlg._map_table.cellWidget(
                    i, 1).currentText() == "Handling"
                assert dlg._map_table.cellWidget(
                    i, 2).currentText() == "Over Stock"
            dlg._recompute()
            assert len(dlg._plan["entries"]) == 4
        finally:
            dlg.deleteLater()

    def test_dialog_ok_ke_entries(self, tmp_path, monkeypatch):
        """OK (konfirmasi Yes) → entries = plan; dibatalkan → kosong."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, ctx, p = self._mk(tmp_path)
        try:
            self._select_both_sd(dlg)
            dlg._on_ok()
            assert len(dlg.entries) == 4
            assert all(e["op"] == "transfer" for e in dlg.entries)
            assert {e["src_rows"][0] for e in dlg.entries} == {2, 4, 7, 8}
        finally:
            dlg.deleteLater()

    def test_dialog_filter_barang_memo(self, tmp_path):
        """Dialog: filter NAMA BARANG (combo + completer) membatasi
        hasil recompute."""
        _qapp()
        dlg, ctx, p = self._mk(tmp_path)
        try:
            self._select_both_sd(dlg)
            dlg._flt_barang.setCurrentText("TIDAK ADA")  # teks bebas
            dlg._recompute()
            assert dlg._plan["entries"] == []
            dlg._flt_barang.setCurrentText("AYAM FILET")
            dlg._recompute()
            assert len(dlg._plan["entries"]) == 4
        finally:
            dlg.deleteLater()

    def test_dialog_mode_manual_hari(self, tmp_path):
        """Dialog: mode manual hari — hanya hari tercentang (button
        Pilih Semua Hari mengaktifkan manual + semua hari)."""
        _qapp()
        dlg, ctx, p = self._mk(tmp_path)
        try:
            self._select_both_sd(dlg)
            # Manual: hanya h1 → entry #2 (h1=100) & #8 (h1=7).
            dlg._rb_manual.setChecked(True)
            dlg._day_checks["1"].setChecked(True)
            dlg._recompute()
            srcs = {e["src_rows"][0] for e in dlg._plan["entries"]}
            assert srcs == {2, 8}
            assert all(list(e["days"]) == ["1"] for e in dlg._plan["entries"])
            # Pilih Semua Hari → semua hari bernilai masuk lagi.
            dlg._set_all_days(True)
            dlg._recompute()
            assert len(dlg._plan["entries"]) == 4
        finally:
            dlg.deleteLater()

    def test_dialog_tanpa_data_jujur(self):
        """ctx tanpa df → dialog jujur menolak (tidak crash)."""
        _qapp()
        from ui.state import AppContext
        from ui.view_anomali import MassTransferDialog
        ctx = AppContext({})
        dlg = MassTransferDialog(ctx, parent=None)
        try:
            assert dlg._cannot_proceed
        finally:
            dlg.deleteLater()


class TestTransferKetDialogSemua:
    def _mk(self, dup=False):
        from ui.state import AppContext
        from ui.view_anomali import TransferKetDialog
        df = _make_ctx_df(dup_over_stock=dup)
        ctx = _ctx(df, "/tmp/REKAP MENTAH_SD.xlsx")
        # Grup multi-baris: KETERANGAN × barang × resto sama — #2 (WASTE)
        # & #7 (WASTE) Handling R1... kedua baris JENIS sama pula di df
        # sintetis ini; tambahkan variasi via baris #8 (R2)? grup R1 saja.
        rec = df.iloc[0]  # #2
        dlg = TransferKetDialog(ctx, rec, [2, 7],
                                "/tmp/REKAP MENTAH_SD.xlsx")
        return dlg, ctx, df

    def test_mode_semua_membangun_entry_per_baris(self, monkeypatch):
        """Mode SEMUA baris grup: SATU entry per baris, nilai & baris
        tujuan per baris (tidak pernah campur antar baris)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, ctx, df = self._mk()
        try:
            # Item pertama = SEMUA (default) — mode aktif.
            assert dlg._src_combo.itemText(0).startswith("▸ SEMUA")
            assert dlg._all_mode
            # Pilih tujuan Over Stock.
            ti = dlg._tgt_combo.findText("Over Stock")
            dlg._tgt_combo.setCurrentIndex(ti)
            # Union hari bernilai semua anggota: #2 (h1,h3) + #7 (h4).
            assert sorted(dlg._day_checks, key=int) == ["1", "3", "4"]
            # Centang semua hari → preview per baris × hari.
            dlg._day_checks["1"].setChecked(True)
            dlg._day_checks["3"].setChecked(True)
            dlg._day_checks["4"].setChecked(True)
            dlg._refresh_preview()
            assert dlg._preview.rowCount() == 3
            # OK → entry per baris (target sama #3 utk keduanya).
            dlg._on_ok()
            assert len(dlg.entries) == 2
            by_row = {e["src_rows"][0]: e for e in dlg.entries}
            assert by_row[2]["days"] == {"1": 100.0, "3": 30.0}
            assert by_row[7]["days"] == {"4": 40.0}
            assert by_row[2]["target_row"] == 3
            assert by_row[7]["target_row"] == 3  # akumulasi J.9 nanti
            assert dlg.skipped_ambiguous == 0
            # Kontrak lama tetap: entry tunggal = entry pertama.
            assert dlg.entry is dlg.entries[0]
        finally:
            dlg.deleteLater()

    def test_mode_semua_ambigu_dilewati(self, monkeypatch):
        """Mode SEMUA + salah satu baris tujuan ambigu → baris itu
        DILEWATI + dilaporkan (tidak dipilih acak)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, ctx, df = self._mk(dup=True)
        try:
            ti = dlg._tgt_combo.findText("Over Stock")
            dlg._tgt_combo.setCurrentIndex(ti)
            for d in ("1", "3", "4"):
                dlg._day_checks[d].setChecked(True)
            dlg._on_ok()
            # #2 & #7 → Over Stock R1 kini punya kandidat #3+#10 →
            # keduanya ambigu → hanya baris non-ambigu yg masuk? Grup
            # ini hanya berisi #2 & #7 → tidak ada entry.
            assert dlg.entries == []
            assert dlg.skipped_ambiguous == 2
        finally:
            dlg.deleteLater()

    def test_mode_satu_baris_tetap_bekerja(self, monkeypatch):
        """Pilih baris SPESIFIK (#7) di combo → jalur tunggal lama
        (entry tunggal, identitas baris itu)."""
        _qapp()
        _suppress_msgbox(monkeypatch)
        dlg, ctx, df = self._mk()
        try:
            # Pilih item baris #7 (index 2: SEMUA, #2, #7).
            dlg._src_combo.setCurrentIndex(2)
            assert not dlg._all_mode
            assert dlg._src_row == 7
            ti = dlg._tgt_combo.findText("Over Stock")
            dlg._tgt_combo.setCurrentIndex(ti)
            assert dlg._tgt_row == 3
            dlg._day_checks["4"].setChecked(True)
            dlg._on_ok()
            assert len(dlg.entries) == 1
            e = dlg.entries[0]
            assert e["src_rows"] == [7]
            assert e["days"] == {"4": 40.0}
            assert e["target_row"] == 3
        finally:
            dlg.deleteLater()


class TestStateBatchApi:
    def test_add_updates_many_satu_broadcast(self):
        """add_updates_many: N entry, SATU update_staged + SATU
        updates_changed (anti spam signal / rebuild tabel N×)."""
        _qapp()
        from ui.state import AppContext
        ctx = AppContext({})
        counts = {"staged": 0, "changed": 0}
        ctx.update_staged.connect(lambda: counts.__setitem__(
            "staged", counts["staged"] + 1))
        ctx.updates_changed.connect(lambda: counts.__setitem__(
            "changed", counts["changed"] + 1))
        n = ctx.add_updates_many([{"source": "a", "src_rows": [2],
                                   "day_edits": {"5": 1.0}} for _ in
                                  range(50)])
        assert n == 50
        assert ctx.pending_count() == 50
        assert counts["staged"] == 1
        assert counts["changed"] == 1

    def test_add_updates_many_noop_dan_default(self):
        """Batch kosong = no-op tanpa broadcast; entry mendapat
        default status/added_at (kontrak add_update)."""
        _qapp()
        from ui.state import AppContext
        ctx = AppContext({})
        counts = {"changed": 0}
        ctx.updates_changed.connect(lambda: counts.__setitem__(
            "changed", counts["changed"] + 1))
        assert ctx.add_updates_many([]) == 0
        assert ctx.add_updates_many([None, "x"]) == 0  # buang non-dict
        assert counts["changed"] == 0
        n = ctx.add_updates_many([{"source": "a", "src_rows": [2],
                                   "day_edits": {"5": 1.0}}])
        assert n == 1
        e = ctx.pending_updates[0]
        assert e["status"] == "pending"
        assert e["error"] is None
        assert e["added_at"]


class TestHelpers:
    def test_ket_options_for_sd(self):
        """Asal per SD = KETERANGAN yg benar2 muncul di SD itu saja."""
        from ui.view_anomali import _tr_ket_options_for_sd
        df = _make_ctx_df()
        opts_wb = _tr_ket_options_for_sd(df, "waste bahan")
        assert "Handling" in opts_wb and "Over Stock" in opts_wb
        assert "Cancel Nota" not in opts_wb  # khusus PACKAGING
        opts_pkg = _tr_ket_options_for_sd(df, "packaging")
        assert "Cancel Nota" in opts_pkg

    def test_unique_values(self):
        from ui.view_anomali import _tr_unique_values
        df = _make_ctx_df()
        sds = _tr_unique_values(df, "SOURCE DATA")
        assert set(sds) == {WB_SD, SD_PKG}
        # limit memotong.
        assert len(_tr_unique_values(df, "SOURCE DATA", limit=1)) == 1

    def test_versi_240_sinkron(self):
        """Versi 2.24.0 sinkron semua situs (konvensi repo)."""
        import json
        from ui.shared import APP_VERSION
        from waste_anomaly import __version__
        cfg = json.loads((REPO / "waste_anomaly" / "config.json").read_text(
            encoding="utf-8"))
        assert APP_VERSION == __version__ == cfg.get("version") == "2.25.1"
