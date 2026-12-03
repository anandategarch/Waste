"""bench_update_nilai.py — benchmark JALUR LAMA vs TRUE BATCH (v2.22.0/v2.22.1).

Bukan file test pytest (nama tanpa prefix `test_`) — dijalankan manual:
    python tests/bench_update_nilai.py            # full: 50.000 baris
    python tests/bench_update_nilai.py --quick    # smoke: 5.000 baris

Karakteristik workbook sintetis (realistis REKAP MENTAH — lihat
docs/AUDIT_V2220_UPDATE_NILAI.md):
  - ±50.000 baris data (6 kolom teks + hari 1-31 + TOTAL = 38 kolom)
  - header struktur REKAP MENTAH (NAMA RESTO/JENIS/KETERANGAN/…)
  - sheet kedua (DATA LAIN — ±20rb baris) utk menguji penyalinan entry
    ZIP yang tidak berubah
  - N koreksi tersebar (baris acak, hari acak) pada file yang sama

Yang diukur (instrumen monkeypatch-style di level modul):
  - total execution time (wall clock)
  - jumlah PEMBUKAAN workbook openpyxl (load_workbook)
  - jumlah FULL ZIP REWRITE (_write_zip_replaced_sheet)
  - jumlah COMMIT os.replace (dst == src)
  - jumlah OPERASI VERIFIKASI baca-ulang (_verify_batch_rows batch /
    verify inline write_day_edits lama dihitung dari open+2 opens)
  - peak RSS (resource.getrusage — indikatif, bila tersedia)

Tidak ada target waktu absolut (anti flaky antar mesin) — yang
diassert: jumlah full rewrite batch == 1 (satu commit per file) dan
kecepatan relatif batch < loop lama.
"""
from __future__ import annotations

import argparse
import os
import random
import resource
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import openpyxl  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

import waste_anomaly.source_writer as sw  # noqa: E402


def _peak_rss_mb() -> float:
    try:
        return resource.getrusage(
            resource.RUSAGE_SELF).ru_maxrss / 1024.0
    except Exception:  # noqa: BLE001 — non-POSIX
        return -1.0


def build_workbook(path: Path, n_rows: int, second_sheet_rows: int = 20000
                   ) -> Path:
    t0 = time.perf_counter()
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("REKAP MENTAH")
    header = (["SOURCE DATA", "JENIS", "KETERANGAN", "NAMA BARANG",
               "NAMA RESTO", "SATUAN"] + list(range(1, 32)) + ["TOTAL"])
    ws.append(header)
    rnd = random.Random(42)
    for i in range(n_rows):
        days = [rnd.randint(0, 30) for _ in range(31)]
        ws.append([f"SRC{i % 50}", "WASTE", "Handling",
                   f"ITEM{i % 400}", f"R{i % 25}", "GR"]
                  + days + [sum(days)])
    if second_sheet_rows:
        ws2 = wb.create_sheet("DATA LAIN")
        ws2.append(["KOL", "VAL", "TXT"])
        for i in range(second_sheet_rows):
            ws2.append([f"k{i}", i * 3 % 997, f"teks-{i % 100}"])
    wb.save(path)
    print(f"  workbook sintetis: {n_rows:,} baris rekap + "
          f"{second_sheet_rows:,} baris sheet-2 → {path.name} "
          f"({path.stat().st_size / 1e6:.1f} MB, "
          f"{time.perf_counter() - t0:.1f}s)")
    return path


def make_corrections(n_rows: int, n_corr: int, seed: int = 7):
    """N koreksi (baris acak 2..n_rows+1, hari acak 1..31, nilai acak)."""
    rnd = random.Random(seed)
    corr = []
    for _ in range(n_corr):
        row = rnd.randint(2, n_rows + 1)
        day = rnd.randint(1, 31)
        corr.append({"src_row": row, "day_edits": {str(day): float(
            rnd.randint(0, 500))}})
    return corr


class Instrument:
    """Hitung operasi berat via patching modul sw (dibongkar manual)."""

    def __init__(self):
        self.counts = {"opens": 0, "zip": 0, "replace": 0, "verify": 0}
        self._real = {}

    def __enter__(self):
        self._real = {
            "load_workbook": sw.load_workbook,
            "zip": sw._write_zip_replaced_sheet,
            "replace": os.replace,
            "verify": getattr(sw, "_verify_batch_rows", None),
        }
        counts = self.counts

        def open_spy(*a, **kw):
            counts["opens"] += 1
            return self._real["load_workbook"](*a, **kw)

        def zip_spy(*a, **kw):
            counts["zip"] += 1
            return self._real["zip"](*a, **kw)

        def replace_spy(a, b):
            if str(a) != str(b):
                counts["replace"] += 1  # commit (dst==src); rescue skip
            return self._real["replace"](a, b)

        sw.load_workbook = open_spy
        sw._write_zip_replaced_sheet = zip_spy
        sw.os.replace = replace_spy  # patch os.replace DI MODUL sw
        if self._real["verify"] is not None:
            def verify_spy(*a, **kw):
                counts["verify"] += 1
                return self._real["verify"](*a, **kw)
            sw._verify_batch_rows = verify_spy
        return self

    def __exit__(self, *exc):
        sw.load_workbook = self._real["load_workbook"]
        sw._write_zip_replaced_sheet = self._real["zip"]
        sw.os.replace = self._real["replace"]
        if self._real["verify"] is not None:
            sw._verify_batch_rows = self._real["verify"]
        return False


def run_old(path: Path, corrections):
    """JALUR LAMA (v2.19.5 BatchUpdateWorker): write_day_edits PER
    KOREKSI (loop — persis seperti run() lama)."""
    print(f"\n[JALUR LAMA] {len(corrections)} koreksi × write_day_edits() "
          f"(loop per koreksi)…")
    t0 = time.perf_counter()
    rss0 = _peak_rss_mb()
    with Instrument() as ins:
        for c in corrections:
            sw.write_day_edits(path, c["src_row"], c["day_edits"],
                               logger=None, backup=False)
    dt = time.perf_counter() - t0
    rss = _peak_rss_mb()
    print(f"  selesai: {dt:.1f}s | opens={ins.counts['opens']} "
          f"zip-rewrite={ins.counts['zip']} commit={ins.counts['replace']}")
    return {"time": dt, "counts": dict(ins.counts),
            "rss_delta": max(0.0, rss - rss0)}


def run_new(path: Path, corrections):
    """JALUR BARU (v2.22.0): SATU write_day_edits_batch per file."""
    print(f"\n[JALUR BARU] {len(corrections)} koreksi × "
          f"write_day_edits_batch() (SATU transaksi)…")
    t0 = time.perf_counter()
    rss0 = _peak_rss_mb()
    with Instrument() as ins:
        res = sw.write_day_edits_batch(path, corrections, logger=None,
                                       backup=False)
    dt = time.perf_counter() - t0
    rss = _peak_rss_mb()
    print(f"  selesai: {dt:.1f}s | opens={ins.counts['opens']} "
          f"zip-rewrite={ins.counts['zip']} commit={ins.counts['replace']} "
          f"verify-pass={ins.counts['verify']}")
    assert res["ok"] and res["verified"], "batch harus sukses & terverifikasi"
    return {"time": dt, "counts": dict(ins.counts),
            "rss_delta": max(0.0, rss - rss0)}


def verify_identical(path_a: Path, path_b: Path, corrections):
    """Bukti akurasi: nilai hasil KEDUA jalur identik di sel target."""
    wb_a = openpyxl.load_workbook(str(path_a), read_only=True,
                                  data_only=True)
    wb_b = openpyxl.load_workbook(str(path_b), read_only=True,
                                  data_only=True)
    ws_a, ws_b = wb_a["REKAP MENTAH"], wb_b["REKAP MENTAH"]
    rows_a = {i: r for i, r in enumerate(
        ws_a.iter_rows(values_only=True), start=1)}
    rows_b = {i: r for i, r in enumerate(
        ws_b.iter_rows(values_only=True), start=1)}
    wb_a.close()
    wb_b.close()
    n_checked = 0
    for c in corrections:
        row = c["src_row"]
        for day, want in c["day_edits"].items():
            # 0-based tuple index: 6 kol teks lalu hari-1 → idx = 5 + hari.
            col = 5 + int(day)
            assert rows_a[row][col] == rows_b[row][col] == float(want), (
                f"baris {row} hari {day}: old={rows_a[row][col]} "
                f"new={rows_b[row][col]} want={want}")
            n_checked += 1
        # TOTAL baris itu juga harus sama (sum hari 1-31).
        assert abs(rows_a[row][37] - rows_b[row][37]) < 1e-6, (
            f"TOTAL baris {row} beda antar jalur")
    print(f"\n[AKURASI] {n_checked} sel + TOTAL baris terkait: nilai "
          f"jalur lama == jalur baru (identik).")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--rows", type=int, default=50_000,
                    help="jumlah baris rekap (default 50.000)")
    ap.add_argument("--corr", type=int, default=15,
                    help="jumlah koreksi (default 15)")
    ap.add_argument("--quick", action="store_true",
                    help="smoke: 5.000 baris, 6 koreksi")
    args = ap.parse_args()
    n_rows = 5_000 if args.quick else args.rows
    n_corr = 6 if args.quick else args.corr

    import tempfile
    tmp = Path(tempfile.mkdtemp(prefix="bench_v2220_"))
    print(f"=== BENCHMARK UPDATE NILAI v2.22.1 (rows={n_rows:,}, "
          f"corr={n_corr}) ===")
    p_old = build_workbook(tmp / "REKAP MENTAH_OLD.xlsx", n_rows)
    p_new = build_workbook(tmp / "REKAP MENTAH_NEW.xlsx", n_rows)
    corrections = make_corrections(n_rows, n_corr)

    old = run_old(p_old, corrections)
    new = run_new(p_new, corrections)
    verify_identical(p_old, p_new, corrections)

    speedup = old["time"] / max(new["time"], 1e-9)
    print("\n=== HASIL BENCHMARK ===")
    print(f"{'metrik':38s} {'JALUR LAMA':>14s} {'JALUR BARU':>14s}")
    print("-" * 70)
    print(f"{'total execution time (s)':38s} {old['time']:>14.1f} "
          f"{new['time']:>14.1f}")
    print(f"{'pembukaan workbook openpyxl':38s} "
          f"{old['counts']['opens']:>14d} "
          f"{new['counts']['opens']:>14d}")
    print(f"{'full ZIP rewrite':38s} {old['counts']['zip']:>14d} "
          f"{new['counts']['zip']:>14d}")
    print(f"{'commit os.replace':38s} {old['counts']['replace']:>14d} "
          f"{new['counts']['replace']:>14d}")
    print(f"{'operasi verifikasi batch':38s} "
          f"{'—':>14s} {new['counts']['verify']:>14d}")
    print(f"{'peak RSS delta (MB, indikatif)':38s} "
          f"{old['rss_delta']:>14.1f} {new['rss_delta']:>14.1f}")
    print("-" * 70)
    print(f"speedup: {speedup:.1f}×  "
          f"(rewrite {old['counts']['zip']} → {new['counts']['zip']})")

    # KONTRAK ARSITEKTUR (bukan waktu absolut): satu file = satu commit.
    assert new["counts"]["zip"] == 1, (
        f"batch harus 1 full rewrite, dapat {new['counts']['zip']}")
    assert new["counts"]["replace"] == 1, (
        f"batch harus 1 commit, dapat {new['counts']['replace']}")
    assert new["counts"]["opens"] <= 3, (
        f"batch maks 3 openpyxl opens (header+verify tmp+verify final), "
        f"dapat {new['counts']['opens']}")
    assert old["counts"]["zip"] == n_corr, (
        f"jalur lama harus {n_corr} rewrite (per koreksi), dapat "
        f"{old['counts']['zip']}")
    assert new["time"] < old["time"], "batch harus lebih cepat"
    print("\nKONTRAK ARSITEKTUR: PASS (1 rewrite + 1 commit per file "
          "per batch; akurasi identik jalur lama).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
