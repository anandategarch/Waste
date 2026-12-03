"""
pipeline.py — orchestrator 14 stage M code replica.

Penggunaan dasar:
    from waste_anomaly.pipeline import run_pipeline

    summary = run_pipeline(
        workbook_path="data/rekap.xlsx",
        key_akhir=31,
        output_path="output/Waste_Anomaly_Report.xlsx",  # optional — lihat catatan di bawah
        progress_callback=lambda msg, pct: print(f"[{pct:.0f}%] {msg}"),
    )
    df = summary["df"]  # hasil in-memory (tidak ada file Excel yang ditulis)

v2.15.0 — SEKALI JALAN: workbook_path boleh file REKAP MENTAH MENTAH
(semua JENIS + baris BOM + header kadang tergeser). Dua langkah olahan
rekap_import dipanggil otomatis di fase LOAD: ensure_rekap_header()
(perbaiki header tergeser) + inject_bom_from_raw_rows() (kolom inline
TOTAL BOM dari baris JENIS=="BOM" sebelum stage_01 memfilternya) —
hasil identik jalur 2-langkah lama (olah → export → pipeline), tanpa
file antara. File DATA_WASTE standar tak tersentuh (kedua helper
no-op identitas).
"""

from __future__ import annotations

import os
from datetime import datetime
from pathlib import Path

import pandas as pd

from . import stages
from .day_focus import annotate_day_evidence
from .loader import load_bom, load_database_satuan, load_rekap_mentah
from .rekap_import import (
    ensure_rekap_header,
    inject_bom_from_raw_rows,
    normalize_rekap_values,
)
from .schema import SchemaValidationError, validate_rekap_schema
from .utils import clamp, load_config


# ============================================================
# v2.13.12 (gel-3 D15) — SATU SUMBER KEBENARAN jumlah & urutan stage.
# ============================================================
# UI dulunya hardcode "14 stage" (hint Parameter + placeholder log
# view_pipeline) — basi sejak v2.9.0 menambah Stage 15 (bukti hari
# tersangka) & v2.13.0 menambah Stage 15b (profil baris): 18 nyata.
# Urutan = urutan EKSEKUSI _run_pipeline (stage_01..14 + 12.5/12.6 +
# annotate_day_evidence + annotate_profile). Label = label LOG engine
# (EN — penerjemahan ke Bahasa Indonesia dilakukan DI BATAS UI oleh
# view_pipeline._log_id, gel-3 D18; engine tetap EN).
PIPELINE_STAGES: list[str] = [
    "Stage 1 — Source & cleanup",
    "Stage 2 — Per-row daily statistics",
    "Stage 3 — Reason summary",
    "Stage 4 — Group totals",
    "Stage 5 — BOM join",
    "Stage 6 — Peer summary",
    "Stage 7 — Top 3 summary",
    "Stage 8 — Merge",
    "Stage 9 — DATABASE_SATUAN join",
    "Stage 10 — Helper / STATUS / % to BOM",
    "Stage 11 — 12 sinyal anomali",
    "Stage 12 — Expand",
    "Stage 12.5 — Waste Fingerprint + Sistematik Flag",
    "Stage 12.6 — Quadrant Classification",
    "Stage 13 — Cleanup temporary",
    "Stage 14 — Final column order",
    "Stage 15 — Bukti hari tersangka",
    "Stage 15b — Profil baris + kelebihan",
]
PIPELINE_N_STAGES: int = len(PIPELINE_STAGES)


class PipelineCancelledError(RuntimeError):
    """Run dibatalkan user via cancel_check — bukan error sistem.

    v2.4.0 (F9): pipeline kini punya hook pembatalan ANTAR STAGE. UI cukup
    pass ``cancel_check=lambda: event.is_set()``; pipeline mengeceknya
    sebelum setiap stage dan raise exception ini. Summary kembali dengan
    ``cancelled=True`` (success=False) — UI menampilkan pesan ramah.
    ``log`` membawa isi log sampai titik pembatalan.
    """

    def __init__(self, msg: str, log: str = ""):
        super().__init__(msg)
        self.log = log


def run_pipeline(
    workbook_path: str | os.PathLike,
    key_akhir: int | None = None,
    output_path: str | os.PathLike | None = None,
    config_path: str | os.PathLike | None = None,
    progress_callback=None,
    cancel_check=None,
) -> dict:
    """
    Jalankan pipeline lengkap. Return summary dict (untuk UI display).

    Args:
        workbook_path: Path ke workbook Excel sumber.
        key_akhir: Hari terakhir periode (1..31). Default dari config (31).
        output_path: accepted for backward-compat; in-memory result only —
            use exporter.export_to_excel separately if needed. Sejak v2.2 pipeline
            tidak menulis file Excel; folder output hanya dibuat bila param ini
            diberikan secara eksplisit.
        config_path: Path ke config.json custom (optional).
        progress_callback: callable(msg: str, pct: float) untuk update UI.
            pct SELALU numeric; baris log tanpa persentase (mis. dari loader)
            mengirim ulang nilai pct terakhir (monotonic, tidak reset ke 0).
        cancel_check: callable() -> bool, opsional (F9 v2.4.0). Dicek ANTAR
            STAGE — return True → pipeline berhenti, summary ``cancelled=True``.
            UI memakai ini supaya tombol "⏹ Batalkan Run" benar-benar efektif
            (dulu flag hanya dicek SETELAH pipeline selesai — pembatalan palsu).

    Returns:
        dict summary. Kunci penting: ``success`` (bool), ``df`` (DataFrame
        hasil), ``log`` (str). Bila dibatalkan: ``success=False`` +
        ``cancelled=True`` + ``error`` (pesan ramah). Bila skema input tidak
        valid: ``success=False`` + ``error`` (kolom wajib yang hilang + saran).
    """
    try:
        return _run_pipeline(
            workbook_path,
            key_akhir=key_akhir,
            output_path=output_path,
            config_path=config_path,
            progress_callback=progress_callback,
            cancel_check=cancel_check,
        )
    except PipelineCancelledError as exc:
        return {
            "success": False,
            "cancelled": True,
            "error": str(exc),
            "log": exc.log,
        }


def _run_pipeline(
    workbook_path: str | os.PathLike,
    key_akhir: int | None = None,
    output_path: str | os.PathLike | None = None,
    config_path: str | os.PathLike | None = None,
    progress_callback=None,
    cancel_check=None,
) -> dict:
    config = load_config(config_path)
    if key_akhir is None:
        key_akhir = config.get("default_key_akhir", 31)
    key_akhir = clamp(int(key_akhir), 1, 31)

    # output_path diterima demi backward-compat API (v2.2+ hasil dikembalikan
    # in-memory — tidak ada penulisan file dari pipeline).
    output_path_provided = output_path is not None
    if output_path is None:
        output_path = Path("output") / config.get("output", {}).get(
            "default_filename", "Waste_Anomaly_Report.xlsx"
        )
    output_path = Path(output_path)

    log_lines: list[str] = []

    # Callback contract: progress_callback(msg, pct) — pct selalu numeric.
    # Baris log tanpa persentase (mis. logger dari loader) re-send pct terakhir
    # supaya progress bar UI tidak reset/mundur.
    last_pct = 0.0

    def _log(msg: str, pct: float | None = None):
        nonlocal last_pct
        ts = datetime.now().strftime("%H:%M:%S")
        line = f"[{ts}] {msg}"
        log_lines.append(line)
        if progress_callback:
            if pct is None:
                pct = last_pct
            else:
                last_pct = pct
            progress_callback(msg, pct)

    def _gate(stage_label: str, pct: float):
        """Log awal stage + cek cancel (F9 v2.4.0). Raise PipelineCancelledError
        bila user meminta pembatalan — efektif ANTAR STAGE, bukan setelah selesai.
        v2.13.13 (gel-4 B14): baris log stage kini membawa persen KUMULATIF
        "(N%)" — callback (msg, pct) dulu MEMBUANG pct dari log run (audit
        B14: baris log tak menunjukkan progres; UI menerjemahkan label via
        _log_id prefix-match — ekor " (N%)" ikut diteruskan apa adanya)."""
        _log(f"{stage_label} ... ({pct:.0f}%)", pct)
        if cancel_check is not None and cancel_check():
            raise PipelineCancelledError(
                f"Run dibatalkan oleh user sebelum {stage_label}",
                log="\n".join(log_lines),
            )

    def _cancel_gate(where: str) -> None:
        """v2.13.13 (gel-4 D22) — cek cancel ANTAR-FILE fase LOAD (3 file:
        DATA_WASTE/BOM/DATABASE_SATUAN) tanpa menulis baris stage palsu
        (beda dgn _gate). Dulu fase LOAD TANPA gate: tombol ⏹ Batalkan tak
        berefek sampai Stage 1 (terasa lama di file besar — loader =
        openpyxl penuh; audit D22)."""
        if cancel_check is not None and cancel_check():
            raise PipelineCancelledError(
                f"Run dibatalkan oleh user saat memuat file ({where})",
                log="\n".join(log_lines),
            )

    _log(f"=== Waste Anomaly Pipeline START ===", 0)
    _log(f"Workbook: {workbook_path}", 1)
    _log(f"Key Akhir: {key_akhir} (hanya hari 1..{key_akhir} dipakai)", 2)
    # v2.13.15 (gel-6 D21): baris Output JUJUR — dulu saat caller TIDAK
    # memberi output_path (jalur UI), placeholder Path("output")/default
    # ikut dicetak: "Output: output/Waste_Anomaly_Report.xlsx (in-memory
    # result — file tidak ditulis otomatis)" — path yang TIDAK pernah
    # ditulis; user mencari file yang tak ada (audit D21: "baris Output
    # membingungkan"). Kini tanpa param → "—" (tidak ada tujuan file);
    # dgn param → path eksplisit itu (folder tetap dibuat, hasil tetap
    # in-memory — pipeline tidak menulis file Excel sejak v2.2).
    _out_shown = str(output_path) if output_path_provided else "—"
    _log(f"Output: {_out_shown} (in-memory result — file tidak ditulis otomatis)", 3)

    # Hindari side-effect: folder output hanya dibuat bila caller eksplisit
    # memberikan output_path (pipeline sendiri tidak menulis file apa pun).
    if output_path_provided:
        try:
            output_path.parent.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            _log(f"WARNING: gagal membuat folder output '{output_path.parent}': {exc}")

    # ---- LOAD ----
    _log("Loading DATA_WASTE ...", 5)
    df_rekap = load_rekap_mentah(workbook_path, config, logger=_log)
    _cancel_gate("DATA_WASTE")  # v2.13.13 (gel-4 D22): gate antar-file

    # v2.15.0 — SEKALI JALAN (1/3): perbaiki header TERGESER pada sheet
    # rekap mentah (baris judul di atas header — pola fn_rekap_mentah
    # stock-monitoring). No-op identitas untuk sheet ber-header normal
    # (file standar DATA_WASTE tak tersentuh); header tak terdeteksi →
    # passthrough, validate_rekap_schema di bawah memberi pesan jujur.
    df_rekap = ensure_rekap_header(df_rekap, logger=_log)

    # v2.15.0 — SEKALI JALAN (2/3): normalisasi nilai identity sheet
    # MENTAH (JENIS 'waste '→'WASTE'; 'GR '→'GR' dst. — mirror
    # pembersihan convert_rekap_mentah v2.14.0) supaya hasil analisa
    # file mentah == hasil file olahan 2-langkah. Trigger jujur: hanya
    # sheet ber-JENIS non-waste (BOM/SO/stok) / tak-kanonik; file
    # standar W/S/T bersih → passthrough identitas (golden aman).
    df_rekap = normalize_rekap_values(df_rekap, logger=_log)

    # v2.19.8 — W-1 (audit): auto-detect key_akhir vs rentang data aktual.
    # File rekap "01-07 NOVEMBER" cuma berisi data hari 1-9, tapi key_akhir
    # default 31 → S11 (last-day share) mati (hari 31 kosong), SISTEMATIK
    # threshold ceil(31/2)=16 tak tercapai (max daysActive=9), S1 (MAX/AVG)
    # inflated 4× (AVG dibagi 31 bukan 7). Deteksi + warning ramah (bukan
    # auto-override — user mungkin sengaja key_akhir=31 utk bulan penuh).
    try:
        day_cols_present = [str(d) for d in range(1, key_akhir + 1)
                            if str(d) in df_rekap.columns]
        last_day_with_data = 0
        for d_col in day_cols_present:
            col = pd.to_numeric(df_rekap[d_col], errors="coerce")
            if (col.fillna(0) != 0).any():
                last_day_with_data = max(last_day_with_data, int(d_col))
        if last_day_with_data > 0 and key_akhir > last_day_with_data:
            _log(
                f"WARNING key_akhir: key_akhir={key_akhir} dipakai, tapi data "
                f"hanya sampai hari {last_day_with_data}. Sinyal S11 (last-day "
                f"share) & SISTEMATIK threshold akan bias; S1 (MAX/AVG) "
                f"inflated (AVG ÷{key_akhir} bukan ÷{last_day_with_data}). "
                f"Pertimbangkan key_akhir={last_day_with_data} utk akurasi "
                f"penuh (tab Pipeline → ubah Key Akhir → Mulai ulang).",
                2)
            # v2.22.0 — bug laten (ruff F821, pre-existing): append ke
            # `schema_warnings` yg baru didefinisikan 10 baris di bawah →
            # NameError tertelan except → baris skip-log palsu. Warning
            # SUDAH ter-log via _log di atas — append mati dihapus.
    except Exception as exc:  # noqa: BLE001 — deteksi tak boleh crash pipeline
        _log(f"[key_akhir-detect] skip ({exc})", 2)

    # ---- VALIDASI SKEMA (F8 v2.4.0) ----
    # Anti degradasi senyap: header lowercase/missing dulunya diproses
    # 'sukses' dengan analisa setengah mati. Sekarang gagal keras + pesan jelas.
    try:
        schema_warnings = validate_rekap_schema(df_rekap, key_akhir, logger=_log)
    except SchemaValidationError as exc:
        _log(f"ERROR skema input: {exc}", 100)
        return {
            "success": False,
            "error": str(exc),
            "key_akhir": key_akhir,
            "log": "\n".join(log_lines),
        }
    for w in schema_warnings:
        _log(w)

    _log("Loading BOM ...", 8)
    df_bom = load_bom(workbook_path, config, logger=_log)
    _cancel_gate("BOM")  # v2.13.13 (gel-4 D22): gate antar-file

    _log("Loading DATABASE_SATUAN ...", 10)
    df_satuan = load_database_satuan(workbook_path, config, logger=_log)
    _cancel_gate("DATABASE_SATUAN")  # v2.13.13 (gel-4 D22): gate antar-file

    # v2.15.0 — SEKALI JALAN (3/3): injeksi kolom inline "TOTAL BOM"
    # dari baris JENIS=="BOM" sheet mentah — SEBELUM stage_01
    # memfilter baris non-waste keluar. Tanpa ini, pipeline pada file
    # REKAP MENTAH mentah kehilangan BOM (kolom TOTAL BOM tak ada & sheet
    # BOM terpisah tak ada di file rekap) → sinyal S6/S7 + Rill % to BOM
    # mati. No-op idempotent: TOTAL BOM sudah ada (file standar / hasil
    # olahan / re-run output) atau tanpa baris BOM → passthrough.
    df_rekap = inject_bom_from_raw_rows(df_rekap, logger=_log,
                                         key_akhir=key_akhir)

    # ---- STAGE 1: SOURCE & CLEANUP ----
    _gate("Stage 1 — Source & cleanup", 15)
    df = stages.stage_01_source(df_rekap, key_akhir, config)
    _log(f"  → {len(df)} baris setelah filter JENIS", 16)

    if df.empty:
        _log("ERROR: Tidak ada baris tersisa setelah filter JENIS (SUSUT/TRIAL/WASTE)", 100)
        return {
            "success": False,
            "error": "Tidak ada baris tersisa setelah filter JENIS",
            "log": "\n".join(log_lines),
        }

    # ---- STAGE 2: PER-ROW STATS ----
    _gate("Stage 2 — Per-row daily statistics", 20)
    df = stages.stage_02_stats(df, key_akhir, config)
    _log(f"  → {len(df)} baris valid (TOTAL not null)", 25)

    if df.empty:
        # M16: input dengan kolom hari 1-31 kosong/non-numeric menghasilkan 0 baris
        # setelah filter TOTAL.notna() — kembalikan pesan ramah, jangan crash di
        # stage 3+. (Guard serupa juga ada di stages.stage_10 — keduanya aman.)
        _log("ERROR: Tidak ada baris valid setelah filter TOTAL — cek kolom hari 1-31 dan JENIS", 100)
        return {
            "success": False,
            "error": "Tidak ada baris valid setelah filter TOTAL — cek kolom hari 1-31 dan JENIS",
            "key_akhir": key_akhir,
            "log": "\n".join(log_lines),
        }

    # ---- STAGE 3: REASON SUMMARY ----
    _gate("Stage 3 — Reason summary", 30)
    df = stages.stage_03_reason(df, key_akhir, config)

    if df.empty:
        _log("ERROR: Tidak ada baris tersisa setelah Stage 3 (reason summary)", 100)
        return {
            "success": False,
            "error": "Tidak ada baris tersisa setelah Stage 3 (reason summary)",
            "key_akhir": key_akhir,
            "log": "\n".join(log_lines),
        }

    # ---- STAGE 4: GROUP TOTALS ----
    _gate("Stage 4 — Group totals", 35)
    df = stages.stage_04_group(df, key_akhir, config)

    # ---- STAGE 5: BOM JOIN ----
    _gate("Stage 5 — BOM join", 40)
    df = stages.stage_05_bom(df, key_akhir, config, bom_df=df_bom)

    # ---- STAGE 6: PEER SUMMARY ----
    _gate("Stage 6 — Peer summary", 50)
    df = stages.stage_06_peer(df, key_akhir, config)

    # ---- STAGE 7: TOP 3 SUMMARY ----
    _gate("Stage 7 — Top 3 summary", 55)
    df = stages.stage_07_top(df, key_akhir, config)

    # ---- STAGE 8: MERGE (no-op) ----
    df = stages.stage_08_merge(df, key_akhir, config)

    # ---- STAGE 9: DATABASE_SATUAN JOIN ----
    _gate("Stage 9 — DATABASE_SATUAN join", 60)
    df = stages.stage_09_satuan(df, key_akhir, config, satuan_df=df_satuan)

    # ---- STAGE 10: HELPER / STATUS / % TO BOM ----
    _gate("Stage 10 — Helper / STATUS / % to BOM", 65)
    df = stages.stage_10_helper(df, key_akhir, config)

    # ---- STAGE 11: ANOMALY ANALYSIS ----
    _gate("Stage 11 — 12 sinyal anomali", 70)
    df = stages.stage_11_analysis(df, key_akhir, config)

    # ---- STAGE 12: EXPAND (no-op) ----
    df = stages.stage_12_expand(df, key_akhir, config)

    # ---- STAGE 12.5: WASTE FINGERPRINT + SISTEMATIK FLAG (NEW v2.3.0) ----
    _gate("Stage 12.5 — Waste Fingerprint + Sistematik Flag", 75)
    df = stages.stage_12_5_fingerprint(df, key_akhir, config)

    # ---- STAGE 12.6: QUADRANT CLASSIFICATION (NEW v2.3.0) ----
    _gate("Stage 12.6 — Quadrant Classification", 78)
    df = stages.stage_12_6_quadrant(df, key_akhir, config)

    # ---- STAGE 13: CLEANUP ----
    _gate("Stage 13 — Cleanup temporary", 81)
    df = stages.stage_13_cleanup(df, key_akhir, config)

    # ---- STAGE 14: FINAL ORDER ----
    _gate("Stage 14 — Final column order", 84)
    df = stages.stage_14_final(df, key_akhir, config)

    # ---- STAGE 15: BUKTI HARI TERSANGKA (v2.9.0) ----
    # Bukti pembuktian v2.8.3 jadi kolom permanen: lokalizasi anomali ke
    # hari 1-31 (rasio peer x hari + share + pola 10x + single-day).
    _gate("Stage 15 — Bukti hari tersangka", 86)
    df = annotate_day_evidence(df, key_akhir, config)
    _n_bukti = int((df["BUKTI HARI"] == "YES").sum()) if "BUKTI HARI" in df.columns else 0
    _log(f"  → {_n_bukti} baris anomali bisa dilokalisasi ke hari tersangka", 87)

    # ---- STAGE 15b: PROFIL BARIS + KELEBIHAN (v2.13.0) ----
    # Lensa "pola waktu + uang": Tiap Hari / Kadang / Sekali Ini +
    # kelebihan vs tipikal cabang lain (peer aktif). Murni additive.
    _gate("Stage 15b — Profil baris + kelebihan", 87)
    from .profile import annotate_profile  # local import: modul murni
    df = annotate_profile(df, key_akhir, config)

    # ---- BUILD SUMMARY (NO Excel export — display directly in UI) ----
    _log("Build summary statistics ...", 88)
    summary = _build_summary(df, key_akhir, log_lines, config=config)

    _log("=== Pipeline DONE ===", 100)

    summary.update({
        "success": True,
        "df": df,  # return DataFrame langsung untuk display di UI (no Excel file)
        "rows_processed": len(df),
        "log": "\n".join(log_lines),
        # v2.13.1: path input — dipakai drill sumber baris di tab Anomali
        # (buka file/sheet asal; dulu juga tab Scorecard, dihapus v2.18.5).
        # Additive; key tak dipakai modul lain.
        "workbook_path": str(workbook_path),
    })
    return summary


def _build_summary(df, key_akhir, log_lines, config: dict | None = None):
    """Build summary dict in-memory (no Excel export).

    v2.3.1 menambahkan field: ``key_akhir`` yang dipakai, ``config_load_error``
    (pass-through dari load_config bila ada) dan ``timestamp`` (ISO, diambil
    saat run selesai). UI membaca dict ini; key tambahan tidak mengganggu.
    """
    total_rows = len(df)
    status_col = "ANOMALY STATUS"
    if status_col in df.columns:
        prioritas_count = int((df[status_col] == "Prioritas Tinggi").sum())
        potensi_count = int((df[status_col] == "Potensi Anomali").sum())
        review_count = int((df[status_col] == "Perlu Review").sum())
        normal_count = int((df[status_col] == "Normal").sum())
        anomali_count = prioritas_count + potensi_count
    else:
        prioritas_count = potensi_count = review_count = normal_count = anomali_count = 0
    cabang_count = int(df["NAMA RESTO"].nunique()) if "NAMA RESTO" in df.columns else 0
    item_count = int(df["NAMA BARANG"].nunique()) if "NAMA BARANG" in df.columns else 0
    return {
        "total_rows": total_rows,
        "anomali_count": anomali_count,
        "prioritas_count": prioritas_count,
        "potensi_count": potensi_count,
        "review_count": review_count,
        "normal_count": normal_count,
        "cabang_count": cabang_count,
        "item_count": item_count,
        "key_akhir": key_akhir,
        "config_load_error": (config or {}).get("config_load_error"),
        "timestamp": datetime.now().isoformat(),
        # v2.9.0: baris anomali yang bisa dilokalisasi ke hari tersangka
        # (tab "Hari Mencurigakan"; dihitung Stage 15 day_focus).
        "day_evidence_count": (
            int((df["BUKTI HARI"] == "YES").sum())
            if "BUKTI HARI" in df.columns else 0),
    }
