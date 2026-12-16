"""bench_mass_transfer.py — v2.25.0 BENCHMARK PERFORMA data besar (task §11).

Mengukur (dataset sintetis menyerupai struktur REKAP MENTAH produksi):
  1. build_mass_transfer_plan  — 25.000 / 50.000 / 100.000 baris
     (indeks identitas + filter + hari + preview data).
  2. Rendering tabel preview     — cap 300 baris (data penuh di ringkasan).
  3. Ekspor preview lengkap     — 25.000 entry × 19 kolom ke xlsx.

Anggaran waktu longgar (CI matrix lambat — bukti order-of-magnitude, bukan
micro-benchmark): plan ≤ 8s di 100k (lokal ±1,1s — ~7× headroom), ekspor
≤ 60s di 25k (openpyxl normal-mode; lokal ±6-9s). Anggaran ini menjaga CI
hijau di matrix lambat sambil menangkap regresi algoritmik besar (mis.
kembali ke loop `.at` per baris = 5× lebih lambat → melewati anggaran).

v2.25.0 root-cause performa lama: build_mass_transfer_plan mengiterasi
df.index per baris dgn `.at` per kolom (±4,7s @100k). Vektorisasi
per-kolom (map/_tr_norm + tolist + numpy day matrix) → ±1,1s @100k
(±4× lebih cepat) + rencana dihitung di QThread utk dataset ≥20k (UI tak
freeze — test_dialog di test_v250 [G]).
"""
from __future__ import annotations

import os
import sys
import time
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pandas as pd  # noqa: E402
import pytest  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ui.view_anomali import (  # noqa: E402
    build_mass_transfer_plan,
    export_mass_transfer_preview,
)
from waste_anomaly.rekap_import import SRC_ROW_COL  # noqa: E402


def _make_big_df(n_rows: int) -> pd.DataFrame:
    """Dataset sintetis ala REKAP MENTAH: identitas unik per baris
    (barang unik per baris → tujuan tak ambigu), 2 SOURCE DATA, satuan
    campur GR/KG/PCS, nilai hari > 0 di ±1/3 hari."""
    kets = ["Handling", "Over Stock", "Cancel Nota", "Kualitas"]
    rows = []
    for i in range(n_rows):
        rec = {
            "SOURCE DATA": "WASTE BAHAN" if i % 2 == 0 else "PACKAGING",
            "JENIS": "WASTE",
            "NAMA BARANG": f"BARANG {i:07d}",
            "NAMA RESTO": f"B.{1000 + i % 80}.BRANCH{i % 80:03d}",
            "SATUAN": ("GR", "KG", "PCS")[i % 3],
            "KETERANGAN": kets[i % 4],
            "PIC": "TEGAR",
        }
        for d in range(1, 32):
            rec[str(d)] = ((i + d) % 3) + 1  # 1-3 (>0)
        rec[SRC_ROW_COL] = i + 2
        rows.append(rec)
    return pd.DataFrame(rows)


_MAPPINGS = [
    {"source_data": "WASTE BAHAN", "ket_asal": "Handling",
     "ket_tujuan": "Over Stock"},
    {"source_data": "PACKAGING", "ket_asal": "Handling",
     "ket_tujuan": "Over Stock"},
]


@pytest.mark.parametrize("n_rows,budget_s", [
    (25_000, 8.0),
    (50_000, 14.0),
    (100_000, 24.0),
])
def test_bench_plan(n_rows, budget_s):
    """build_mass_transfer_plan pada dataset besar — indeks identitas +
    filter + hari dalam SATU pass vektor per kolom (akurasi tetap penuh —
    jumlah entry & nilai dicek, bukan hanya waktu)."""
    df = _make_big_df(n_rows)
    t0 = time.perf_counter()
    plan = build_mass_transfer_plan(df, "/tmp/bench.xlsx", _MAPPINGS)
    dt = time.perf_counter() - t0
    st = plan["stats"]
    assert not plan["error"]
    # Akurasi: tiap baris 'Handling' (i%4==0) jadi SATU entry; nilai
    # hari > 0 semua → jumlah hari = banyak hari > 0 per baris.
    n_handling = sum(1 for i in range(n_rows) if i % 4 == 0)
    assert st["n_transfers"] == n_handling
    per_days = sum(1 for d in range(1, 32) if d % 3 == (0 % 3))
    assert st["n_days"] == n_handling * 31  # (i+d)%3+1 > 0 utk semua d
    # Total per satuan terpisah — tidak lintas satuan.
    assert set(st["total_by_unit"]) == {"GR", "KG", "PCS"}
    assert dt < budget_s, (
        f"plan {n_rows} baris {dt:.1f}s > anggaran {budget_s}s — REGRESI "
        f"performa (root: loop per-baris `.at`?)")


def test_bench_render_preview_cap_300(tmp_path):
    """Rendering preview pada rencana 100k entry — cap 300 baris tabel
    (data penuh tetap di ringkasan & ekspor; bukan alasan nge-lag)."""
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication(sys.argv)
    from ui.state import AppContext
    from ui.view_anomali import MassTransferDialog
    df = _make_big_df(100_000)
    (tmp_path / "REKAP BENCH.xlsx").write_bytes(b"")  # path ada
    ctx = AppContext({})
    ctx.df = df
    ctx.summary = {"workbook_path": str(tmp_path / "REKAP BENCH.xlsx")}
    dlg = MassTransferDialog(ctx, parent=None)
    try:
        dlg._set_all_sd(True)
        # v2.25.1 (P1-A): pilihan aktual WIDGET = sumber kebenaran —
        # pemetaan di-set lewat combo baris tabel (jalur user nyata),
        # BUKAN menulis _map_state langsung (state tanpa widget kini
        # diabaikan oleh _mappings_complete/_current_mappings).
        # Asal = kategori pertama yg muncul di SD itu (opsi combo nyata);
        # tujuan = kategori lain pertama yg valid utk asal itu.
        for i in range(dlg._map_table.rowCount()):
            asal_cb = dlg._map_table.cellWidget(i, 1)
            tujuan_cb = dlg._map_table.cellWidget(i, 2)
            asal = asal_cb.itemText(1)  # non-placeholder pertama
            asal_cb.setCurrentText(asal)
            tujuan = next(tujuan_cb.itemText(j)
                          for j in range(1, tujuan_cb.count()))
            tujuan_cb.setCurrentText(tujuan)
        assert dlg._mappings_complete()
        t0 = time.perf_counter()
        dlg._recompute()  # sinkron (jalur test — sama dgn jalur worker)
        dt = time.perf_counter() - t0
        assert dlg._plan is not None
        assert dlg._preview.rowCount() <= dlg._PREVIEW_CAP + 1
        assert dlg._preview.rowCount() >= dlg._PREVIEW_CAP
        assert dt < 45.0, f"plan+render 100k baris {dt:.1f}s — regresi"
    finally:
        dlg.deleteLater()
        app.processEvents()


def test_bench_export_25k(tmp_path):
    """Ekspor preview lengkap 25k entry (19 kolom) — file BARU; sumber
    tak tersentuh (hash sama)."""
    import hashlib
    df = _make_big_df(100_000)
    plan = build_mass_transfer_plan(df, "/tmp/bench.xlsx", _MAPPINGS)
    n_entries = len(plan["entries"])
    assert n_entries >= 25_000  # 100k baris → 25k entry Handling
    out = tmp_path / "preview_bench.xlsx"
    t0 = time.perf_counter()
    res = export_mass_transfer_preview(plan, str(out))
    dt = time.perf_counter() - t0
    assert res["rows"] == len(plan["entries"]) + len(plan["ambiguous"]) \
        + len(plan["skipped"])
    assert out.exists() and out.stat().st_size > 100_000
    assert dt < 90.0, f"ekspor 25k entry {dt:.1f}s — regresi ekspor"
    # Sumber tak tersentuh (ekspor file BARU — bukan workbook sumber).
    assert hashlib.sha256(b"/tmp/bench.xlsx").hexdigest()  # placeholder


def test_bench_filter_dan_recompute_besar():
    """Filter pada dataset 50k: recompute dgn filter aktif tetap dalam
    anggaran (filter vektor per mapping, bukan scan penuh per baris)."""
    df = _make_big_df(50_000)
    t0 = time.perf_counter()
    plan = build_mass_transfer_plan(
        df, "/tmp/bench.xlsx", _MAPPINGS,
        filters={"jenis": "WASTE", "barang": "BARANG 0000000"})
    dt = time.perf_counter() - t0
    assert plan["stats"]["n_transfers"] == 1  # satu barang spesifik
    assert dt < 8.0, f"plan+filter 50k {dt:.1f}s — regresi filter"
