"""test_v2232.py — v2.23.2 UI CLEANUP: caption meta bergaya "AI slop" dicabut.

Permintaan user (v2.23.2): kalimat bergaya AI-slop dihapus dari UI:
- "[KPI terfilter: 26.329 dari 26.329 baris]" — KpiStrip.lbl_context
  (label + setText + parameter full_len update_from ikut dicabut).
- "Satuan — GR: 9.886.195,6 (96,3%) • … (agregat lintas satuan,
  indikatif)" — KpiStrip.lbl_units + metode _unit_note (V26-H4).
- "Hari Mencurigakan — potensi salah angka per tanggal (1–31)" — judul
  kartu tabel tab Hari cukup "Hari Mencurigakan" (nama tab).
- Bantuan (F1): bullet "Jawaban untuk: … tanggal berapa (1–31)?" —
  meta-frasa, buatatan fungsional tetap.
- Keluarga pola yang sama "X dari Y baris" di label hitungan:
  * tab Anomali: "N grup item×cabang tampil (dari M baris data)" →
    "N grup item×cabang tampil".
  * tab Hari: "N baris tampil • K dari M anomali punya bukti hari" →
    "N baris tampil" (jumlah bukti hari sudah ada di kartu KPI
    "ADA BUKTI HARI" — tak perlu duplikat).

Yang BUKAN slop dan tetap utuh: pesan 0-baris kontekstual, suffix ambang
skor (penjelas fungsional kenapa tabel mengecil), tooltip, subjudul
fungsional ("Banding Periode — bulan berjalan vs bulan-bulan
sebelumnya"), dan label hitungan polos.

Headless: QT_QPA_PLATFORM=offscreen diset SEBELUM import PySide6
(pola tests/test_ui_structure.py).
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

# Harus diset sebelum PySide6 di-import (dilakukan lazy di dalam test).
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pandas as pd

from ui.shared import fmt_id

REPO = Path(__file__).resolve().parent.parent
UI = REPO / "ui"


def _qapp():
    """QApplication offscreen tunggal per proses (pola test_ui_structure)."""
    from PySide6.QtWidgets import QApplication
    return QApplication.instance() or QApplication(sys.argv)


def _src(rel: str) -> str:
    return (REPO / rel).read_text(encoding="utf-8")


# ============================================================
# [A] KpiStrip — label caption meta hilang, API update_from 1-arg
# ============================================================

class TestKpiStripBersih:

    def test_label_dan_metode_caption_hilang(self):
        _qapp()
        from ui.widgets import KpiStrip
        strip = KpiStrip()
        assert not hasattr(strip, "lbl_units"), (
            "lbl_units (caption 'Satuan — … (agregat lintas satuan, "
            "indikatif)') harus hilang")
        assert not hasattr(strip, "lbl_context"), (
            "lbl_context (caption '[KPI terfilter: X dari Y baris]') "
            "harus hilang")
        assert not hasattr(strip, "_unit_note")

    def test_update_from_arg_tunggal(self):
        _qapp()
        from ui.widgets import KpiStrip
        strip = KpiStrip()
        df = pd.DataFrame({
            "SATUAN": ["GR", "KG"],
            "TOTAL": [3000.0, 500.0],
            "NAMA BARANG": ["a", "b"],
            "NAMA RESTO": ["r1", "r2"],
            "ANOMALY STATUS": ["Prioritas Tinggi", "Normal"],
        })
        strip.update_from(df)  # tanpa full_len — arg lama dihapus
        assert strip.kpi_total._value.text() == fmt_id(2)
        assert strip.kpi_prioritas._value.text() == fmt_id(1)
        assert strip.kpi_waste._value.text() == fmt_id(3500.0, 1)
        assert strip.kpi_cabang._value.text() == fmt_id(2)

    def test_pemanggil_update_from_dua_arg_ditolak(self):
        """full_len dicabut — panggilan lama 2-arg harus TypeError jelas
        (bukan diam-diam diabaikan)."""
        _qapp()
        from ui.widgets import KpiStrip
        strip = KpiStrip()
        try:
            strip.update_from(pd.DataFrame({"TOTAL": [1.0]}), 999)
        except TypeError:
            return
        raise AssertionError("update_from(df, full_len) harus TypeError")


# ============================================================
# [B] String slop tak ada lagi di sumber UI
# ============================================================

class TestSlopHilangDariSumber:

    def test_widgets_py_bebas_slop_kpi(self):
        src = _src("ui/widgets.py")
        assert "KPI terfilter" not in src
        assert "agregat lintas satuan" not in src
        assert "indikatif" not in src
        assert "_unit_note" not in src

    def test_view_hari_judul_tanpa_subjudul_meta(self):
        src = _src("ui/view_hari.py")
        assert "potensi salah angka per tanggal" not in src
        # judul kartu kini polos = nama tab
        assert 'icon_header("Hari Mencurigakan"' in src
        # label hitungan: pola "K dari M anomali punya bukti hari" dicabut
        # (duplikat kartu KPI ADA BUKTI HARI); hitungan polos tetap.
        assert "anomali punya bukti hari" not in src
        assert "baris tampil" in src

    def test_view_anomali_label_hitungan_tanpa_kurung_meta(self):
        src = _src("ui/view_anomali.py")
        # "(dari M baris data)" — pola meta "X dari Y baris" dicabut
        assert "baris data)" not in src
        assert "grup item×cabang tampil" in src
        # KPI tanpa konteks full_len
        assert "update_from(filtered, full)" not in src

    def test_bantuan_tanpa_frasa_jawaban_untuk(self):
        src = _src("ui/app.py")
        assert "Jawaban untuk" not in src
        # buatatan fungsional tab Hari tetap ada
        assert "Bukti hari" in src


# ============================================================
# [C] Versi 2.23.2 sinkron semua situs
# ============================================================

class TestVersi2232:

    def test_versi_sinkron(self):
        import json
        from ui.shared import APP_VERSION
        from waste_anomaly import __version__
        cfg = json.loads(
            (REPO / "waste_anomaly" / "config.json").read_text(
                encoding="utf-8"))
        assert APP_VERSION == __version__ == cfg.get("version") == "2.24.0"

    def test_readme_punya_versi(self):
        src = _src("README.md")
        assert "v2.24.0" in src
