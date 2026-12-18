"""view_anomali.py — view utama (default): perburuan anomali (v2.6.0).

Landing pertama aplikasi: tabel anomali TER-RANKING (skor turun) + KPI
terfilter. Semua teks word-wrap; tabel tanpa cap baris; kolom auto-width
+ wrap.

v2.8.1: panel detail inline DIGANTI pop-up — klik baris tabel membuka
jendela pop-up non-modal berisi 12 sinyal + peer + uang + tombol
drill-down. Tabel kini memenuhi SELURUH tinggi view (tanpa splitter).
Kolom "% to BOM" (waste dibanding penjualan kuantiti) ditambahkan ke
tabel per-ranking; kolom rasio ditampilkan sebagai persen.

v2.13.5 (permintaan user "hilangkan yang klik 2x"): klik-2× baris TIDAK
LAGI memasang filter cabang+item — perilaku itu justru sumber keluhan
"klik 1× pop-up kadang tidak muncul dan malah ketrigger klik 2× yang
langsung filter" (klik-2× → set_filter → render ulang → pop-up di-hide
di awal _refresh_table_impl). Jalur drill fokus kini HANYA tombol
eksplisit di pop-up detail (niat user jelas, tak pernah tak disengaja).
Pop-up kini juga muncul ulang saat baris YANG SAMA diklik lagi (tutup
pop-up → klik baris sama dulu: currentRowChanged tak memicu — sinyal
QTableView.clicked kini ikut dihubungkan + guard idempoten di
DetailDialog.show_record supaya klik-baris-berganti tidak membangun
ulang panel dua kali).

v2.13.9 (permintaan user "pop up hanya tampilkan yang penting-penting
aja, jangan semua — aku jadi bingung"): DetailPanel didesain ulang —
RINGKASAN (±7 angka kunci berlabel awam) + chip sinyal TERPICU SAJA +
alasan + peta hari + tombol tindak lanjut; daftar ±25 kolom lengkap
kini di balik tombol "▸ Tampilkan semua kolom data" (default sembunyi,
per-baris). Guard funnel v2.12.5 diperluas ke TEKAN TUNGGAL replay
(mousePressEvent — lihat widgets.py: bug "klik filter muncul pop-up").

v2.13.10 (gel-1 deep audit): footer AKSI STICKY di DetailPanel —
tombol tindak lanjut/drill/pembuka kolom lengkap pindah DI LUAR
QScrollArea (audit V1: CTA dulunya di bawah lipatan gulir pop-up);
hook _reset_view_controls + reset combo kategori PERUBAHAN di
_on_clear_filters/refresh (audit A1/A2 — "Hapus SEMUA filter" kini
benar-benar SEMUA, dataset baru tak mewarisi kategori run lama).

v2.18.7 (3 permintaan user):
- "kasih kolom tambahan itu jenis nya waste, susut atau trial" —
  kolom JENIS kini SELALU tampil (keluar dari narrow_hide; pola tab
  Hari Mencurigakan v2.12.3). "kolom anomali score hapus aja" —
  ANOMALY SCORE keluar dari TABLE_COLS (skor tetap menjadi dasar
  RANKING tabel + filter "Skor ≥" + tampil di pop-up detail).
- "aku bisa pilih tampilkan yang sudah masuk follow up atau tampilkan
  semua" — combo "Tampilkan:" (Semua / ✓ Sudah masuk Follow Up):
  filter LOKAL view (pola combo Kategori PERUBAHAN — KPI & tab lain
  tak tersentuh). Saat aktif, lepas centang ✓ = baris langsung
  hilang dari tabel (hook mixin _followup_filter_active →
  _on_followup_changed me-render ulang, bukan segarkan ✓ in-place).

v2.20.0 (3 permintaan user):
- "kolom % to bom bisa gak diberi warna semacam heat map ... absolute
  dulu ... tampilkan nilai asli" — heatmap background '% to BOM' dari
  |nilai| (skala p99 kolom, ramp hijau→kuning→oranye→merah; teks tetap
  nilai asli bertanda — model.set_heat_column).
- "tambahkan cuman analisa rangking waste ya" (kode Power Query user
  'TambahRangkingFast') — kolom baru RANGKING WASTE paling kanan tabel
  (kanan PROFIL; PROFIL dirapatkan _WIDTH_CAPS): label grup Top 3 Total
  & Top 3 % BOM per item lintas cabang (ui/grouping.py 6b + sumber label
  tunggal waste_anomaly.signals.ranking_waste_label).
- "tambah fitur juga aku bisa hide dan unhide kolom di tab anomali" —
  tombol '⇔ Kolom': menu centangan per kolom + 'Tampilkan semua kolom'
  (jalur visible_cols — persisten lintas auto-fit; data tetap di model).
"""
from __future__ import annotations

import weakref
from collections import OrderedDict
from pathlib import Path

import pandas as pd
from PySide6.QtCore import (
    QEvent,
    QObject,
    QPoint,
    QThread,
    Qt,
    QTimer,
    Signal,
)
from PySide6.QtGui import QAction, QColor
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QCompleter,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from waste_anomaly.followup import (
    CHECK_COL,
    FP_COL,
    fingerprint_series,
)
from waste_anomaly.period_history import CHANGE_CATEGORIES, change_vs_history
from waste_anomaly.profile import annotate_profile_vs_history
from waste_anomaly.rekap_import import SRC_ROW_COL
from waste_anomaly.signals import SIGNAL_PARTS
# v2.16.2: SourceWriteError & write_day_edits tidak lagi di-import di sini
# (SaveEditsWorker import sendiri secara lazy di run(); UI tak panggil langsung).
from .workers import SaveEditsWorker

from .followup_table import (
    FPS_LIST_COL,
    FollowupTableMixin,
    HF_COLS as _HF_COLS,
)
from .grouping import (
    FPS_COL as _GRP_FPS_COL,
    GROUP_KEYS,
    LASTMONTH_COMBINED_COL,
    SEP_COL,
    SEP_KEYS,
    SELISIH_COL,
    SRC_GAB_COL,
    SRC_ROWS_COL as _GRP_SRC_ROWS_COL,
    group_anomali_display,
    insert_group_separators,
)
from .models import (
    COLUMN_TOOLTIPS,
    DELTA_PCT_COLS,
    PCT_COLS,
    RATIO_X_COLS,
    fmt_cell,
    fmt_delta_pct,
    fmt_pct,
    fmt_ratio_x,
)
from .shared import _apply_filters, baseline_label, fmt_id
from .state import AppContext
from .widgets import (
    Card,
    DataTable,
    KpiStrip,
    SortControl,
    StatusChip,
    WLabel,
    busy_feedback,
    status_chip_for,
)

# Kolom tabel anomali — LAYOUT SAMPEL USER v2.19.0 ("SAMPEL TAMPILAN
# BARU.xlsx"): SATU BARIS per (KETERANGAN × NAMA BARANG × NAMA RESTO) —
# semua alasan & SOURCE DATA digabung (kolom SOURCE DATA GABUNGAN),
# urutan 11 kolom persis sampel:
#   KETERANGAN · NAMA BARANG · NAMA RESTO · SOURCE DATA GABUNGAN · [TOTAL] ·
#   [% to BOM] · TOTAL BULAN LALU & % Selisih · Selisih Bulan Lalu ·
#   PERUBAHAN · ANOMALY STATUS · PROFIL
# v2.20.1 (permintaan user: "kolom jenis diganti jadi kolom KETERANGAN
# AJA") — kolom pertama BUKAN lagi JENIS (WASTE/SUSUT/TRIAL) melainkan
# KETERANGAN (alasan pencatatan: Alat/Mesin, Cancel Nota, Handling,
# Kualitas, Kualitas Eksternal, Kualitas Internal, Over Stock, SUSUT,
# TRIAL). SUSUT/TRIAL muncul di KETERANGAN via fallback (grouping.py:
# KETERANGAN kosong → JENIS) sebab catatan SUSUT/TRIAL tak punya
# sub-alasan — jenisnya itulah keterangannya. JENIS tetap di df model
# (dibawa baris representatif grup; dipakai pop-up detail) — hanya
# disembunyikan dari tabel Anomali (visible_cols = TABLE_COLS).
# v2.21.0 (permintaan user: "grouping pakai keterangan terus nama barang
# ... misal keterangan Alat/Mesin = 1 group dan di group lagi per nama
# barang") — kunci GRUP diganti (JENIS, BARANG, RESTO) → (KETERANGAN,
# BARANG, RESTO): urutan tabel per klaster alasan, di dalamnya per
# barang, di dalamnya per cabang; pemisah antar (KETERANGAN, BARANG).
# [TOTAL]/[% to BOM] = ALIAS judul (nama kanonik df tetap TOTAL/% to BOM
# — kontrak test_v280 index+1 utuh). 'TOTAL BULAN LALU & % Selisih' =
# kolom NUMERIK berisi total bulan lalu; teks sel "1.969,1 (-30%)"
# digabung formatter model (fmt_lastmonth_combined) dari companion
# PERUBAHAN % — sort numerik tetap benar. Kolom banding muncul hanya bila
# pembanding bulan lalu tersedia (pola v2.10.2 — kolom ditambahkan
# ADDITIF oleh change_vs_history + agregasi grup).
# v2.6.1→v2.18.7 riwayat: 10→7 kolom, +"% to BOM", skor dihapus dari
# tabel (tetap dasar ranking/sort/filter), JENIS selalu tampil.
TABLE_COLS = [
    "KETERANGAN", "NAMA BARANG", "NAMA RESTO", SRC_GAB_COL,
    "TOTAL", "% to BOM",
    LASTMONTH_COMBINED_COL, SELISIH_COL, "PERUBAHAN",
    "ANOMALY STATUS", "PROFIL",
    # v2.20.0 — RANGKING WASTE paling kanan (permintaan user: kolom baru
    # "disebelah kanan sendiri aja atau kanan nya profil"; PROFIL dirapatkan
    # via _WIDTH_CAPS supaya muat). Nilai = label grup dari kode Power
    # Query user 'TambahRangkingFast' (Top 3 Total & Top 3 % BOM per item
    # lintas cabang — ui/grouping.py section 6b).
    "RANGKING WASTE",
]
# v2.20.0 — batas lebar kolom tampilan (PROFIL dirapatkan — permintaan
# user "kolom profil rapatkan aja"): nilai PROFIL pendek ('Tiap Hari',
# 'Kadang', 'Sekali Ini', '— Baru') tak butuh kolom lebar; ruangnya
# diserahkan ke RANGKING WASTE di kanannya.
_WIDTH_CAPS = {"PROFIL": 150}
# Alias judul tampilan sampel user ([TOTAL] / [% to BOM]) — dipasang di
# _refresh_table_impl via model.set_header_map (data/sort/record tetap
# nama kanonik; alias WAJIB ikut visible_cols supaya kolom tak tersembunyi
# — set_dataframe mencocokkan nama JUDUL, lihat view_followup v2.12.3).
_TABLE_ALIASES = {"TOTAL": "[TOTAL]", "% to BOM": "[% to BOM]"}
# v2.12.3: funnel filter di header tabel (permintaan user "daripada aku
# harus pakai slicer"). Kolom → kunci filter ctx — STATE TETAP SATU di
# ctx.active_filters.
# v2.12.4: funnel di SEMUA kolom (permintaan user "harusnya semua kolom
# punya filter"): 5 kolom mapping tetap GLOBAL (sinkron antar tab Anomali/
# Hari + KPI ikut terfilter); kolom lain = filter LOKAL tampilan view ini
# (mask isin per kolom — KPI/daftar Follow Up tak tersentuh).
# v2.13.8 (gel-C): _HF_COLS kini tinggal di followup_table.HF_COLS (satu
# sumber — dulu modul ini + view_hari mengimpor kembali; isi SAMA persis).


# 12 sinyal — label ringkas utk chip + fragmen teks ANOMALY REASONS
# (sumber tunggal fragmen: SIGNAL_PARTS di waste_anomaly/signals.py).
# v2.7.0 (lanjutan V26-C1): kolom _s1.._s12 DI-DROP pipeline sebelum df
# sampai UI, jadi status terpicu chip dibaca dari fragmen di teks
# ANOMALY REASONS; nilai _s* hanya fallback bila kolom ada (fixture
# test sintetis) — sebelum fix ini 12 chip SELALU abu-abu di data riil.
# v2.9.0 (permintaan user "permudah istilah"): label tanpa jargon;
# penjelasan lengkap tiap sinyal ada di _CHIP_TIPS (tooltip chip).
_CHIP_LABELS = {
    "_s1": "S1 · Lonjakan vs rata-rata",
    "_s2": "S2 · Lonjakan vs hari aktif",
    "_s3": "S3 · Lonjakan vs nilai tengah",
    "_s4": "S4 · Terpusat di satu hari",
    "_s5": "S5 · Jauh di atas hari kedua",
    "_s6": "S6 · Puncak vs BOM",
    "_s7": "S7 · Total vs BOM",
    "_s8": "S8 · Puncak vs cabang lain",
    "_s9": "S9 · Total vs cabang lain",
    "_s10": "S10 · Waste hanya 1 hari",
    "_s11": "S11 · Menumpuk di hari terakhir",
    "_s12": "S12 · Pola 10× (salah ketik?)",
}

# v2.9.0 — tooltip chip sinyal: penjelasan Bahasa awam + angka threshold
# + apa yang biasanya diperiksa. Hover chip = langsung paham.
_CHIP_TIPS = {
    "_s1": ("Nilai waste di satu hari ≥ 3× rata-rata harian item yang sama.\n"
             "Sering karena salah ketik angka (mis. 7 → 70) — cek tanggal "
             "di HARI TERSANGKA."),
    "_s2": ("Nilai terbesar ≥ 2,5× rata-rata HARI YANG ADA WASTENYA saja.\n"
             "Lebih adil dari S1: hari kosong tidak menarik rata-rata turun."),
    "_s3": ("Nilai terbesar ≥ 3× nilai tengah (median) hari aktif.\n"
             "Nilai tengah tahan terhadap 1 hari ekstrem — lonjakan besar "
             "di sini lebih kuat mencurigakan."),
    "_s4": ("≥ 50% waste sebulan terjadi di SATU hari (≥ 70% = skor penuh).\n"
             "Waste terpusat satu tanggal — cek apa kejadian nyata."),
    "_s5": ("Nilai terbesar ≥ 3× nilai terbesar kedua.\n"
             "Puncaknya menjulang sendirian — bukan pola harian biasa."),
    "_s6": ("Nilai terbesar SEHARI ≥ 25% penjualan SEMBULAN (≥ 50% = skor penuh).\n"
             "BOM = qty penjualan (bukan waste)."),
    "_s7": ("Total waste sebulan ≥ 50% penjualan (≥ 100% = skor penuh).\n"
             "BOM = qty penjualan (bukan waste)."),
    "_s8": ("Nilai terbesar ≥ 2× nilai tengah cabang lain, item sama "
             "(≥ 3× = skor penuh). Butuh ≥ 3 cabang pembanding."),
    "_s9": ("Total sebulan ≥ 3× nilai tengah total cabang lain (item sama).\n"
             "Butuh ≥ 3 cabang pembanding."),
    "_s10": ("Waste baris ini hanya terjadi 1 hari sebulan + nilainya besar\n"
              "(≥ 10% penjualan atau ≥ 2× cabang lain)."),
    "_s11": ("≥ 70% waste sebulan menumpuk di HARI TERAKHIR periode.\n"
              "Pola tumpukan akhir bulan — cek input hari terakhir."),
    "_s12": ("Nilai ≈ 10× / 100× / 1000× nilai tengah sendiri — pola khas "
              "salah ketik digit tambahan (7 → 70 → 700).\n"
              "Tab Hari Mencurigakan menunjukkan tanggalnya."),
}
SIGNALS: list[tuple[str, str, str]] = [
    (col, _CHIP_LABELS[col], frag) for col, frag in SIGNAL_PARTS
]

# Metrik konteks yang ditampilkan di detail pop-up (bila kolomnya ada)
DETAIL_COLS = [
    "ANOMALY SCORE", "ANOMALY STATUS", "NAMA RESTO", "NAMA BARANG",
    "JENIS", "KETERANGAN", "SOURCE DATA", "TOTAL", "MAX", "AVG",
    "HARI MAX", "SATUAN", "TOTAL BOM", "% to BOM", "PEER COUNT",
    "PEER MEDIAN TOTAL", "PEER MEDIAN MAX", "TOTAL / PEER MEDIAN",
    "MAX / PEER MEDIAN MAX", "MAX / BOM", "TOTAL / BOM", "MAX SHARE",
    # v2.10.2: bukti perubahan vs bulan lalu (tampil bila pembanding ada)
    "BULAN LALU", "PERUBAHAN %", "PERUBAHAN",
    "LAST DAY SHARE", "KATEGORI ANOMALI", "RANGKING WASTE",
    # v2.13.0: profil pola waktu + kelebihan vs tipikal cabang lain
    "PROFIL", "KELEBIHAN", "PEER MEDIAN (AKTIF)", "PEER AKTIF",
]

# Baris (label, kolom sumber, formatter, kolom tooltip) RINGKASAN pop-up
# v2.13.9 — permintaan user: "data pada bagian pop up hanya tampilkan yang
# penting penting aja jangan semua ditampilkan aku jadi bingung". Pop-up
# lama menampilkan ±25 baris metrik SEKALIGUS — kini hanya ±7 angka kunci
# yang menjawab pertanyaan investigasi (apa/siapa/kapan/seberapa besar/
# dibanding siapa), label Bahasa awam; sisanya di balik tombol
# "Tampilkan semua kolom data".
_SUMMARY_SPECS: list[tuple[str, tuple[str, ...], object]] = [
    ("Jenis & alasan catatan", ("JENIS", "KETERANGAN"), "_join"),
    ("Total waste sebulan", ("TOTAL",), "_num0"),
    ("Puncak sehari", ("MAX",), "_peak"),
    ("vs penjualan (BOM)", ("% to BOM",), "_pct"),
    # v2.13.15 (gel-6 A18): label SPESIFIK "(sebulan)" — pop-up ini
    # memuat DUA median pembanding beda definisi: rasio ini dihitung vs
    # PEER MEDIAN TOTAL (median TOTAL sebulan cabang lain) sementara
    # daftar lengkap menampilkan PEER MEDIAN MAX (median puncak PER
    # HARI cabang lain); label generik "vs cabang lain (median)"
    # membuat keduanya dibaca sebagai angka sama (audit A18).
    ("vs median cabang lain (sebulan)", ("TOTAL / PEER MEDIAN",), "_ratio"),
    ("vs bulan lalu", ("PERUBAHAN %",), "_delta"),
    ("Peringkat waste cabang", ("RANGKING WASTE",), "_raw"),
]


def _norm_ket(v) -> str:
    """Normalisasi ringan nilai keterangan utk perbandingan (v2.21.1):
    NaN/None → '', lainnya str + strip."""
    if v is None:
        return ""
    if isinstance(v, float) and v != v:
        return ""
    return str(v).strip()


def _keterangan_is_fallback(rec) -> bool:
    """v2.21.1 — True bila KETERANGAN record = nilai FALLBACK grup.

    Fallback (grouping.py v2.21.0): baris ber-keterangan kosong membawa
    keterangan efektif = JENIS ('SUSUT'/'TRIAL'). Grup seperti ini punya
    KETERANGAN == JENIS representatifnya — nilai yg TAK pernah ada di
    kolom KETERANGAN baris mentah → filter global dgn nilai itu (mis.
    tombol 'Fokus alasan ini') memmatch 0 baris mentah (tab Hari/KPI
    kosong) — tombol/funnel harus menjauhinya."""
    if rec is None:
        return False
    k = _norm_ket(rec.get("KETERANGAN"))
    j = _norm_ket(rec.get("JENIS"))
    return bool(k) and k == j


def _keterangan_group_mask(shown: "pd.DataFrame", vals) -> "object":
    """v2.21.1 — mask baris grup utk filter GLOBAL 'keterangan'
    (fungsi murni — dipakai _grp_global_mask; fallback-aware).

    - Nilai grup dicocokkan LANGSUNG: sejak v2.21.0 KETERANGAN = kunci
      grup → nilainya TUNGGAL per grup (bukan join 'A | B' era v2.20.x
      — split '|' kini mati & dibuang).
    - Pilihan '(kosong)' funnel (nilai NaN/'' pada vals) mencocokkan
      klaster FALLBACK: grup ber-KETERANGAN == JENIS representatifnya
      (baris ber-keterangan kosong → keterangan efektif = JENIS:
      SUSUT/TRIAL). Tanpa ini, tab Anomali 0 baris saat user
      memfilter '(kosong)' di tab Hari (grup tak pernah NaN
      pasca-fallback → 'nan' tak pernah cocok).
    Return None bila kolom keterangan tak ada (df eksotis)."""
    if shown is None or len(shown) == 0 or "KETERANGAN" not in shown.columns:
        return None
    vals = list(vals or [])
    want_empty = any(_norm_ket(v) == "" for v in vals)
    vs = {_norm_ket(v) for v in vals}
    vs.discard("")
    ket = shown["KETERANGAN"].map(_norm_ket)
    m = ket.isin(vs)
    if want_empty and "JENIS" in shown.columns:
        jen = shown["JENIS"].map(_norm_ket)
        m = m | ((ket != "") & (ket == jen))
    return m


def _rec_val(rec: pd.Series, col: str):
    """Nilai kolom baris; None bila hilang/NaN (pd.isna None-safe)."""
    v = rec.get(col)
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass  # nilai eksotis — biarkan formatter mengurus
    return v


def _summary_rows(rec: pd.Series) -> list[tuple[str, str, str]]:
    """Bangun baris ringkasan penting: (label, nilai, tooltip gabungan).

    Baris dengan nilai kosong DILEWATI — pop-up tetap ramping di data
    tanpa pembanding (Hari tab / fixture sintetis)."""
    out: list[tuple[str, str, str]] = []

    def tip(cols: tuple[str, ...]) -> str:
        return "\n\n".join(COLUMN_TOOLTIPS[c] for c in cols
                           if c in COLUMN_TOOLTIPS)

    for label, cols, how in _SUMMARY_SPECS:
        shown = ""
        if how == "_join":
            parts = [str(_rec_val(rec, c)).strip()
                     for c in cols if _rec_val(rec, c) is not None]
            parts = [p for p in parts if p and p not in ("nan", "None")]
            # v2.21.1 — grup fallback: KETERANGAN = JENIS → 'SUSUT ·
            # SUSUT' redundan → dedup nilai kembar.
            if len(parts) == 2 and parts[0] == parts[1]:
                parts = parts[:1]
            shown = " · ".join(parts)
        elif how == "_num0":
            v = _rec_val(rec, cols[0])
            if v is not None:
                shown = fmt_cell(v, 0)
                sat = _rec_val(rec, "SATUAN")
                if sat is not None and str(sat).strip():
                    shown += f" {str(sat).strip()}"
        elif how == "_peak":
            v = _rec_val(rec, cols[0])
            if v is not None:
                shown = fmt_cell(v, 0)
                for src in ("HARI TERSANGKA", "HARI MAX"):
                    h = _rec_val(rec, src)
                    if h is not None:
                        try:
                            shown += f" di tanggal {int(float(h))}"
                            break
                        except (TypeError, ValueError):
                            pass
        elif how == "_pct":
            v = _rec_val(rec, cols[0])
            if v is not None:
                shown = fmt_pct(v)
        elif how == "_ratio":
            v = _rec_val(rec, cols[0])
            if v is not None:
                shown = fmt_ratio_x(v)
                n = _rec_val(rec, "PEER COUNT")
                if n is not None:
                    try:
                        shown += (f" (median sebulan "
                                  f"{fmt_id(int(float(n)))} cabang)")
                    except (TypeError, ValueError):
                        pass
        elif how == "_delta":
            v = _rec_val(rec, cols[0])
            if v is not None:
                shown = fmt_delta_pct(v)
                old = _rec_val(rec, "BULAN LALU")
                if old is not None and fmt_cell(old, 0):
                    shown += f" — bulan lalu {fmt_cell(old, 0)}"
        else:  # _raw
            v = _rec_val(rec, cols[0])
            if v is not None:
                shown = fmt_cell(v)
        if shown:
            out.append((label, shown, tip(cols)))
    return out


class _NoWheelFilter(QObject):
    """v2.16.1 — blok event wheel di QDoubleSpinBox (permintaan user:
    "jangan pakai scroll dong buat ubah kuantiti nya khawatiri tidak
    sengaja scroll pakai ketik manual aja atau klik atas bawah").

    Event wheel DICONSUME (return True) → spinbox tak berubah saat scroll.
    User tetap bisa: ketik angka manual, klik panah atas/bawah spinbox.
    Filter dipasang per-spinbox via installEventFilter.
    """

    def eventFilter(self, obj, event):
        if event.type() == QEvent.Type.Wheel:
            return True  # consume — abaikan scroll
        return False


# v2.17.3 — deteksi workbook = file sementara folder-flow (rekap_folder_*).
# Edit nilai HANYA utk file asli (mode "Pilih REKAP MENTAH" / format TEGAR).
# File folder-flow = temp gabungan — edit akan tulis ke temp (bukan asli),
# jadi tombol Simpan di-DISABLE + pesan jujur arahkan ke mode Pilih File.
_FOLDER_TEMP_PREFIX = "rekap_folder_"


def _workbook_is_folder_temp(src_path: str | None) -> bool:
    """True bila workbook_path = file sementara folder-flow (rekap_folder_*).

    load_rekap_folder menulis temp dgn tempfile.mkstemp(prefix=
    "rekap_folder_") → nama file selalu diawali "rekap_folder_". Deteksi
    nama file = cara andal (tanpa thread flag lewat ctx/summary).
    """
    if not src_path:
        return False
    return Path(src_path).name.startswith(_FOLDER_TEMP_PREFIX)


class DetailPanel(Card):
    """Panel detail satu baris anomali: identitas + sinyal + drill-down.

    v2.8.1: panel ini tinggal DI DALAM DetailDialog (pop-up) — bukan lagi
    bagian splitter di bawah tabel.
    v2.13.9: isi RINGKAS (permintaan user): ringkasan angka kunci →
    sinyal terpicu saja → alasan → peta hari → tindak lanjut → tombol
    pembuka daftar kolom lengkap (default tersembunyi).
    v2.13.10 (gel-1 V1): susunan dua zona — KONTEN GULIR (ringkasan →
    sinyal → alasan → peta hari → kolom lengkap) + FOOTER AKSI STICKY
    di luar QScrollArea (judul seksi tindak lanjut + ☑ Masuk Follow Up
    + drill fokus + pembuka kolom lengkap) — CTA utama selalu terlihat
    tanpa menggulir.
    v2.16.0: peta hari kini EDITABLE (QDoubleSpinBox). Signal day_edited
    dipancarkan setelah koreksi tersimpan ke file Excel — view pemilik
    (AnomaliView) mendengarkan & me-refresh model tabel utk baris ini.
    """

    # v2.16.0: (src_row, day_edits, total_new) — dipancar SETELAH tulis
    # Excel sukses + ctx.df diupdate. View pemilik update model df +
    # emit dataChanged utk re-render sel baris ini.
    day_edited = Signal(int, dict, object)

    # Prompt default — dipakai __init__ DAN clear() (V26-L12)
    # v2.13.9: teks mengikuti desain ringkas (ringkasan + sinyal terpicu
    # + peta hari; kolom lengkap di balik tombol).
    # v2.13.12 (gel-3 A13): frasa era panel-inline "menampilkan detailnya
    # di sini" dibuang (panel poped-out sejak v2.8.1 — "di sini" menipu:
    # detailnya bukan di panel ini melainkan di pop-up) → deskripsi jujur
    # isi pop-up + footer aksi yang selalu terlihat (gel-1 V1).
    _PROMPT = ("Klik-ganda baris di tabel (atau tekan Enter) untuk membuka "
               "pop-up detail: ringkasan angka kunci, sinyal terpicu, peta "
               "nilai per hari, dan tombol tindak lanjut (drill fokus + "
               "masuk Follow Up) di footer yang selalu terlihat.")

    def __init__(self, ctx: AppContext, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._ctx = ctx
        # v2.13.5: tombol follow-up di pop-up (sinkron dgn state ctx —
        # toggle dari mana pun memperbarui teksnya tanpa rebuild).
        self._fu_btn: QPushButton | None = None
        self._cur_fp: str | None = None
        self._cur_fps: list[str] | None = None  # v2.19.0: plural (grup)
        # v2.13.9: wadah + tombol kolom-lengkap (diisi show_record).
        self._full_box: QWidget | None = None
        self._more_btn: QPushButton | None = None
        # v2.13.12 (gel-3 A11): jumlah kolom lengkap DISIMPAN supaya teks
        # tombol mempertahankan '(N)' sepanjang siklus buka/tutup (dulu
        # angka hilang setelah siklus pertama — toggle kedua menulis teks
        # tanpa angka, user tak tahu lagi berapa kolom yang disembunyikan).
        self._n_full: int = 0
        # v2.16.0 — fitur "edit dari pop-up": spinbox editable hari 1-31.
        # self._day_edits = {nama_hari_str: QDoubleSpinBox}; self._day_orig
        # = nilai asli record (utk bandingin "apa berubah?" saat simpan).
        # self._cur_src_row = __SRC_ROW record saat ini (None = tak ada →
        # tombol Simpan di-disable dengan pesan jujur).
        self._day_edits: dict[str, QDoubleSpinBox] = {}
        self._day_orig: dict[str, float] = {}
        self._cur_src_row: int | None = None
        # v2.19.2 — daftar semua baris Excel anggota grup (utk tulis-balik
        # multi-anggota). [] = tak ada mapping; [n] = grup 1-anggota / baris
        # tunggal; [n, m, ...] = grup multi-anggota (tulis ke SEMUA).
        self._cur_src_rows: list[int] = []
        self._save_btn: QPushButton | None = None
        # v2.16.1 — no-wheel filter (blok scroll di spinbox) + save worker
        # (background thread supaya UI tak "Not Responding" saat tulis Excel).
        self._no_wheel = _NoWheelFilter(self)
        self._save_worker: SaveEditsWorker | None = None
        self._pending_edits: dict[str, float] | None = None  # utk done handler
        ctx.followup_changed.connect(self._on_fu_state_changed)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(12, 10, 12, 10)
        lay.setSpacing(8)
        self._title = WLabel(self._PROMPT, self)
        self._title.setObjectName("cardTitle")
        lay.addWidget(self._title)

        self._scroll = QScrollArea(self)
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QFrame.Shape.NoFrame)
        lay.addWidget(self._scroll, 1)
        self._content = QWidget()
        self._scroll.setWidget(self._content)

        # v2.13.10 (gel-1 V1): footer AKSI STICKY — DI LUAR QScrollArea.
        # Audit V1 (geometri terukur): tombol "☑ Masuk Follow Up"
        # (y≈623) & pembuka kolom lengkap (y≈698) dulunya anak KONTEN
        # GULIR di bawah lipatan viewport pop-up (578px) — CTA utama tak
        # terlihat sampai user menggulir melewati peta hari (VLM: "tidak
        # ada tombol aksi terlihat"). Footer menampung: judul seksi +
        # tombol follow-up + baris drill fokus + pembuka kolom lengkap;
        # yang tetap digulir: ringkasan → sinyal → alasan → peta hari →
        # kolom lengkap (dibuka → ensureWidgetVisible menggulir otomatis).
        # Dibangun ulang per show_record (teardown di clear()/show_record
        # — ref mayat direset lebih dulu, pola v2.13.5).
        self._actions = QWidget(self)
        self._actions_lay = QVBoxLayout(self._actions)
        self._actions_lay.setContentsMargins(4, 0, 4, 0)
        self._actions_lay.setSpacing(6)
        lay.addWidget(self._actions)

    def clear(self) -> None:
        """Kosongkan panel (V26-L12): df terfilter berubah → record yang
        sedang ditampilkan bisa jadi sudah tidak lolos filter — jangan
        biarkan panel menampilkan data basi (pola teardown show_record).
        v2.13.5: ref tombol follow-up + fp ikut direset (widgetnya
        sudah deleteLater — jangan biarkan handler menyentuh mayat).
        v2.13.9: ref wadah/tombol kolom-lengkap ikut direset (mayat).
        v2.13.10 (gel-1 V1): footer AKSI ikut dikosongkan (pola teardown
        _content — widget mayat tak tersisa)."""
        self._fu_btn = None
        self._cur_fp = None
        self._cur_fps = None
        self._full_box = None
        self._more_btn = None
        # v2.16.0: reset state editable hari (spinbox widget dihapus bersama
        # konten lama di bawah; ref dict dikosongkan supaya handler Simpan
        # tidak menyentuh spinbox mayat).
        self._day_edits = {}
        self._day_orig = {}
        self._cur_src_row = None
        self._cur_src_rows = []
        self._save_btn = None
        self._transfer_btn = None  # v2.23.0 — tombol Pindah Keterangan
        self._title.setText(self._PROMPT)
        old = self._content.layout()
        if old is not None:
            while old.count():
                item = old.takeAt(0)
                w = item.widget()
                if w is not None:
                    w.deleteLater()
        self._teardown_actions()

    def _teardown_actions(self) -> None:
        """v2.13.10 (gel-1 V1) — buang semua widget footer AKSI (dipanggil
        clear() + awal show_record; ref _fu_btn/_more_btn sudah direset
        PEMANGGIL sebelum panggilan ini — handler tak menyentuh mayat)."""
        alay = self._actions.layout()
        if alay is not None:
            while alay.count():
                item = alay.takeAt(0)
                w = item.widget()
                if w is not None:
                    w.deleteLater()

    def show_record(self, rec: pd.Series) -> None:
        """Render ulang konten detail dari record baris terpilih.

        v2.13.9 — desain "hanya yang penting" (permintaan user: pop-up
        lama menampilkan SEMUA kolom sekaligus — membingungkan). Susunan
        KONTEN GULIR: chip status + skor → RINGKASAN (±7 angka kunci) →
        sinyal TERPICU saja (chip merah; jumlah di judul seksi) → alasan
        → peta hari 1-31 → kolom lengkap (±25 baris metrik tersembunyi,
        di balik tombol).
        v2.13.10 (gel-1 V1) — baris TINDAK LANJUT + drill fokus + pembuka
        kolom lengkap pindah ke footer AKSI STICKY di luar area gulir
        (CTA utama selalu terlihat tanpa menggulir — audit V1)."""
        # v2.13.5: reset ref tombol follow-up (konten lama dibuang —
        # tombol lama dideleteLater; nilai baru dipasang di bawah).
        self._fu_btn = None
        self._cur_fp = None
        self._cur_fps = None
        self._full_box = None   # v2.13.9: ref wadah kolom lengkap
        self._more_btn = None   # v2.13.9: ref tombol pembuka kolom lengkap
        # v2.16.0: reset state editable hari (spinbox lama dibuang bersama
        # konten; dict dikosongkan — handler Simpan tak sentuh mayat).
        self._day_edits = {}
        self._day_orig = {}
        self._cur_src_row = None
        self._cur_src_rows = []
        self._save_btn = None
        self._transfer_btn = None  # v2.23.0 — tombol Pindah Keterangan
        # Buang konten lama
        old = self._content.layout()
        if old is not None:
            while old.count():
                item = old.takeAt(0)
                w = item.widget()
                if w is not None:
                    w.deleteLater()
        else:
            from PySide6.QtWidgets import QVBoxLayout as _VL
            old = _VL(self._content)
        # v2.13.10 (gel-1 V1): footer aksi ikut dibangun ulang — widget
        # footer lama dideleteLater (ref direset di atas, mayat tak
        # tersentuh handler).
        self._teardown_actions()

        lay = old
        lay.setContentsMargins(4, 4, 4, 4)
        lay.setSpacing(10)
        alay = self._actions_lay   # footer STICKY (di luar scroll)

        cabang = fmt_cell(rec.get("NAMA RESTO"))
        item_name = fmt_cell(rec.get("NAMA BARANG"))
        status = fmt_cell(rec.get("ANOMALY STATUS"))
        skor = fmt_cell(rec.get("ANOMALY SCORE"))
        self._title.setText(f"Anomali — Skor {skor} — {cabang} — {item_name}")

        # Baris identitas: chip status + skor
        head = QWidget()
        hl = QHBoxLayout(head)
        hl.setContentsMargins(0, 0, 0, 0)
        hl.setSpacing(8)
        hl.addWidget(status_chip_for(status))
        skor_lbl = QLabel(f"Skor {skor} dari 19", head)
        skor_lbl.setStyleSheet("font-weight:700;")
        hl.addWidget(skor_lbl)
        hl.addStretch(1)
        lay.addWidget(head)

        # v2.17.0 rombak P0: urutan SINYAL-DULU — "Sinyal terpicu" (chip
        # merah, inti investigasi) ditampilkan SEBELUM "Ringkasan" (angka
        # konteks). Sebelumnya Ringkasan duluan → user baca 7 angka konteks
        # sebelum tahu SINYAL APA yang menyala. Popup anomali = jawaban
        # "kenapa baris ini muncul" → sinyal wajib terbaca pertama.

        # Sinyal TERPICU SAJA (v2.13.9 — dulu grid 12 chip: 7-11 di
        # antaranya abu-abu "tidak terpicu" = kebisingan visual; yang
        # penting investigasi = chip MERAH. Jumlah total tetap disebut
        # di judul seksi; nilai _s* / fragmen ANOMALY REASONS baca
        # seperti v2.7.0 — lihat komentar SIGNALS di atas).
        reasons_raw = rec.get("ANOMALY REASONS")
        reasons_text = "" if reasons_raw is None else str(reasons_raw)
        if reasons_text in ("nan", "None", "<NA>"):
            reasons_text = ""
        trig: list[tuple[str, str]] = []
        for col, label, fragment in SIGNALS:
            val = rec.get(col, 0)
            try:
                val = float(pd.to_numeric(pd.Series([val])).iloc[0])
            except Exception as exc:  # v2.16.0: log, bukan diam jadi 0.0
                # Sebelumnya: nilai non-numerik DIAM-DIAM jadi 0.0 → sinyal
                # nampak "tidak terpicu" padahal data aneh (menyesatkan).
                # Kini: nilai tetap 0.0 utk display (jangan crash pop-up),
                # TAPI di-log supaya investigasi bisa telusuri.
                import logging
                logging.getLogger("waste_anomaly.ui").warning(
                    "Nilai sinyal %r non-numerik (%r) → dianggap 0 utk "
                    "display. %s", col, val, exc)
                val = 0.0
            triggered = (val > 0) or (fragment in reasons_text)
            if triggered:
                text = (f"{label} ✓ ({fmt_id(val, 0)})" if val > 0
                        else f"{label} ✓")
                trig.append((col, text))
        lay.addWidget(self._section(
            f"Sinyal terpicu ({len(trig)} dari {len(SIGNALS)})"))
        if trig:
            grid = QWidget()
            gl = QGridLayout(grid)
            gl.setContentsMargins(0, 0, 0, 0)
            gl.setSpacing(6)
            for i, (col, text) in enumerate(trig):
                chip = StatusChip(text, "#dc2626", "#fef2f2")
                # v2.9.0: hover chip = penjelasan sinyal Bahasa awam
                # (permintaan user: tooltip SEMUA istilah, bukan hanya S-1).
                tip = _CHIP_TIPS.get(col, "")
                if tip:
                    chip.setToolTip(tip)
                gl.addWidget(chip, i // 3, i % 3)
            lay.addWidget(grid)
        else:
            note = WLabel("Tidak ada sinyal terpicu pada baris ini.",
                          self._content)
            note.setObjectName("muted")
            lay.addWidget(note)

        # v2.13.9 — RINGKASAN PENTING (permintaan user "yang penting-penting
        # aja"): ±7 angka kunci berlabel Bahasa awam, nilai kosong dilewati.
        # Tooltip label/nilai = kamus istilah kolom sumbernya.
        sum_rows = _summary_rows(rec)
        if sum_rows:
            lay.addWidget(self._section("Ringkasan"))
            sum_w = QWidget()
            sfl = QFormLayout(sum_w)
            sfl.setContentsMargins(0, 0, 0, 0)
            sfl.setSpacing(4)
            sfl.setFieldGrowthPolicy(
                QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
            for label, shown, tip in sum_rows:
                key = QLabel(f"{label}:", sum_w)
                key.setStyleSheet("color:#64748b;")
                if tip:
                    key.setToolTip(tip)
                val_lbl = WLabel(shown, sum_w)
                val_lbl.setStyleSheet("font-weight:600;")
                if tip:
                    val_lbl.setToolTip(tip)
                sfl.addRow(key, val_lbl)
            lay.addWidget(sum_w)

        # Alasan (teks lengkap ANOMALY REASONS)
        reasons = fmt_cell(rec.get("ANOMALY REASONS"))
        if reasons:
            lay.addWidget(self._section("Alasan terdeteksi"))
            lay.addWidget(WLabel(reasons))

        # Metrik konteks LENGKAP (v2.13.9: kini di balik tombol — dulu
        # QFormLayout ±25 baris tampil SELALU, sumber "aku jadi bingung").
        # Dibangun utuh seperti v2.8.1 (format persen/rasio/teks sama),
        # lalu disembunyikan; tombol toggle ada di footer AKSI (v2.13.10).
        # v2.13.14 (gel-5 A17): widget DIBANGUN HANYA bila ada kolomnya —
        # dulu full_box + label seksi dibuat duluan lalu tak ditambahkan
        # ke layout mana pun saat n_full==0 → QWidget TANPA PARENT
        # ("yatim") dipegang self._full_box sampai show_record berikutnya
        # (audit A17: box kosong + potensi window liar bila ter-show).
        _FULL_SKIP = ("ANOMALY SCORE", "ANOMALY STATUS", "NAMA RESTO",
                      "NAMA BARANG", "ANOMALY REASONS")
        # v2.13.15 (gel-6 A18): sufiks scope kolom median pembanding di
        # daftar lengkap — "PEER MEDIAN MAX" (median puncak PER HARI
        # cabang lain) vs "PEER MEDIAN TOTAL" (median TOTAL SEBULAN)
        # tampil bersebelahan dgn nama mirip; tanpa pembeda dua baris
        # dibaca sebagai angka sama sekadar beda nama (audit A18: dua
        # "median cabang lain" beda definisi dalam satu pop-up).
        _FULL_SCOPE: dict[str, str] = {
            "PEER MEDIAN TOTAL": " — median cabang lain sebulan",
            "PEER MEDIAN MAX": " — median cabang lain per hari (puncak)",
            "PEER MEDIAN (AKTIF)": " — median cabang lain sebulan "
            "(hanya cabang yang punya waste)",
        }
        full_cols = [col for col in DETAIL_COLS
                     if col not in _FULL_SKIP and col in rec.index]
        n_full = len(full_cols)
        full_box: QWidget | None = None
        if n_full:
            full_box = QWidget()
            fbl = QVBoxLayout(full_box)
            fbl.setContentsMargins(0, 0, 0, 0)
            fbl.setSpacing(4)
            fbl.addWidget(self._section("Konteks & pembanding — semua kolom"))
            metrics = QWidget()
            fl = QFormLayout(metrics)
            fl.setContentsMargins(0, 0, 0, 0)
            fl.setSpacing(4)
            fl.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
            for col in full_cols:
                key = QLabel(
                    f"{col}{_FULL_SCOPE.get(col, '')}:", metrics)
                key.setStyleSheet("color:#64748b;")
                # v2.9.0: label metrik + nilai dapat tooltip kamus istilah
                tip = COLUMN_TOOLTIPS.get(col)
                if tip:
                    key.setToolTip(tip)
                # v2.8.1: kolom rasio (BOM/SHARE) tampil sebagai persen —
                # '0,00080' mentah tak terbaca manusia.
                val = rec.get(col)
                shown = (fmt_pct(val) if col in PCT_COLS
                         else fmt_delta_pct(val) if col in DELTA_PCT_COLS
                         else fmt_ratio_x(val) if col in RATIO_X_COLS
                         else fmt_cell(val))
                val_lbl = WLabel(shown, metrics)
                val_lbl.setStyleSheet("font-weight:600;")
                if tip:
                    val_lbl.setToolTip(tip)
                fl.addRow(key, val_lbl)
            fbl.addWidget(metrics)
            full_box.setVisible(False)
            self._full_box = full_box
        else:
            # A17: tanpa kolom tambahan → TIDAK ada tombol, TIDAK ada box
            # (ref None = _toggle_full no-op guard lama tetap benar).
            self._full_box = None
        # v2.13.12 (gel-3 A11): simpan jumlah kolom lengkap utk siklus
        # toggle berikutnya (teks tombol mempertahankan '(N)').
        self._n_full = n_full

        # Peta hari 1-31 (v2.9.0): nilai waste per hari dalam mini-grid —
        # hari tersangka disorot merah. "Grafik batang" tanpa matplotlib:
        # 31 sel kecil (8 per baris) menunjukkan di tanggal mana angka
        # besar itu duduk — jawaban visual utk "potensi salah angka di
        # tanggal berapa".
        # v2.12.3 (redesain permintaan user): dulu sel berisi '13:1.245'
        # (tanggal:nilai) — PEMBUANGKAN makna: user membaca '13:…' sebagai
        # bagian nilai ("kira 13 itu nilainya"). Kini DUA BARIS: tanggal
        # kecil redup di atas + nilai TEBAL di bawah — tanggal & nilai tak
        # mungkin tertukar lagi.
        # v2.13.12 (gel-3 A14): rentang judul DINAMIS dari kolom hari yang
        # benar-benar ada di record (key_akhir=30 → '1–30'; dulu SELALU
        # '1–31' — judul mendiskripsikan kolom yang tak ada).
        day_names = [c for c in (str(i) for i in range(1, 32))
                     if c in rec.index]
        day_rng = (f"{int(day_names[0])}–{int(day_names[-1])}"
                   if day_names else "1–31")
        # v2.16.0: peta hari kini EDITABLE — QDoubleSpinBox per hari (bukan
        # QLabel read-only). User ubah nilai → klik "Simpan koreksi" di
        # footer → tulis balik ke file Excel sumber (source_writer).
        # v2.19.2 — PULIHKAN jalur edit v2.16.0 yg ter-regresi v2.19.0:
        # grouping selalu membentuk __FPS tuple (bahkan 1 anggota) sehingga
        # `is_group` selalu True → edit DISABLED total di tab Anomali.
        # Sekarang dipakai __SRC_ROWS (tuple nomor baris Excel anggota):
        #   • 1 anggota  → editable (jalur v2.16.0 pulih)
        #   • >1 anggota → editable; koreksi ditulis ke SEMUA anggota grup
        #     (konfirmasi daftar baris diberikan sebelum tulis). Nilai yg
        #     tampil = JUMLAH anggota; ubah salah satu hari = tulis nilai
        #     BARU yg sama ke tiap anggota (bukan distribusi — pilihan
        #     sengaja: user mengoreksi satu nilai spesifik, semua alasan
        #     grup menerima koreksi itu).
        src_rows: list[int] = []
        sr_val = rec.get(_GRP_SRC_ROWS_COL)
        if isinstance(sr_val, tuple):
            for v in sr_val:
                try:
                    src_rows.append(int(v))
                except (TypeError, ValueError):
                    pass
        # Fallback bila __SRC_ROWS tak ada (dataset pra-v2.19.2 / fixture):
        # pakai __SRC_ROW tunggal dari record (jalur lama).
        if not src_rows:
            src_row_val = rec.get(SRC_ROW_COL)
            if src_row_val is not None and not (
                    isinstance(src_row_val, float) and src_row_val != src_row_val):
                try:
                    src_rows = [int(src_row_val)]
                except (TypeError, ValueError):
                    src_rows = []
        self._cur_src_rows = src_rows
        self._cur_src_row = src_rows[0] if len(src_rows) == 1 else None
        # v2.19.5 — simpan record aktif utk label staging (jenis/barang/resto)
        # di _on_stage_edits (tab Update nilai).
        self._cur_rec = rec
        is_multi = len(src_rows) > 1
        if is_multi:
            # v2.22.0 — teks JUJUR: nilai yg tampil = JUMLAH anggota grup.
            # Menampung koreksi akan MEMINTA PILIHAN SATU baris sumber
            # (dialog di _on_stage_edits) — nilai agregat TIDAK lagi
            # ditulis identik ke semua anggota (audit v2.22.0 3a: menulis
            # total grup ke tiap anggota = menggandakan total grup).
            lay.addWidget(self._section(
                f"Nilai per hari ({day_rng}) — GABUNGAN {len(src_rows)} baris "
                f"alasan grup ini (jumlah per hari). EDITABLE: ubah angka → "
                f"saat ditampung, pilih SATU baris sumber penerima koreksi "
                f"(anggota lain TIDAK diubah); sel merah = hari tersangka"))
            lay.addWidget(self._editable_day_map(rec, day_names))
        else:
            lay.addWidget(self._section(
                f"Nilai per hari ({day_rng}) — EDITABLE: ubah angka lalu klik "
                "“Simpan koreksi” di bawah (tulis ke file Excel sumber); "
                "sel merah = hari tersangka"))
            lay.addWidget(self._editable_day_map(rec, day_names))

        # v2.13.10 (gel-1 V1): kolom lengkap = item KONTEN GULIR TERAKHIR
        # (setelah peta hari — data mentah opsional, tak menghalangi CTA).
        # Dibuka → ensureWidgetVisible otomatis menggulir ke daftarnya.
        if n_full:
            lay.addWidget(full_box)
        lay.addStretch(1)

        # ----------------------------------------------------------
        # v2.13.10 (gel-1 V1): FOOTER AKSI STICKY — tindak lanjut + drill
        # fokus + pembuka kolom lengkap DI LUAR QScrollArea (niat
        # eksplisit — satu-satunya jalur fokus sejak v2.13.5; klik-2×
        # baris tak lagi memfilter). Dulu baris ini anak KONTEN GULIR di
        # bawah lipatan viewport pop-up (y≈623-698 vs viewport 578px —
        # CTA tak terlihat tanpa menggulir; audit V1).
        # ----------------------------------------------------------
        alay.addWidget(self._section("Tindak lanjut & drill-down dari baris ini"))
        # v2.19.0 — sidik jari PLURAL: record grup membawa __FPS (semua
        # anggota); tombol follow-up grup = masukkan/keluarkan SEMUA
        # anggota sekaligus. Record baris tunggal: satu fp (v2.12.0).
        # v2.19.2 — is_group = >1 anggota (bukan sekadar punya __FPS tuple,
        # yg selalu True pasca-grouping). Follow-up plural hanya bila grup
        # benar-benar multi-anggota.
        fps = self._row_fingerprints(rec)
        if fps:
            self._cur_fps = fps
            in_list = any(f in self._ctx.followup_set() for f in fps)
            is_group = len(fps) > 1
            self._fu_btn = QPushButton(self._fu_btn_text(in_list, is_group))
            self._fu_btn.setToolTip(
                ("Tambahkan / keluarkan SEMUA baris gabungan ini (grup "
                 "item×cabang) dari daftar Follow Up — tab Follow Up "
                 "menampilkan tiap barisnya.\nSama seperti mencentang "
                 "kolom ✓ di tabel."
                 if is_group else
                 "Tambahkan / keluarkan baris ini dari daftar Follow Up\n"
                 "(tab Follow Up — format rekap siap serah terima petugas).\n"
                 "Sama seperti mencentang kolom ✓ di tabel."))
            self._fu_btn.clicked.connect(self._on_fu_toggle)
            alay.addWidget(self._fu_btn)

        # v2.16.0 — tombol SIMPAN KOREKSI hari 1-31 ke file Excel sumber.
        # Hanya aktif bila record punya __SRC_ROW (dipasang pipeline v2.16
        # via ensure_rekap_header). Tanpa itu, tulis-balik tidak tahu baris
        # Excel mana yang dituju → tombol di-disabled + pesan jujur.
        # v2.19.2 — PULIHKAN edit grup: __SRC_ROWS (tuple anggota) dipakai,
        # grup 1-anggota editable seperti biasa, grup multi-anggota editable
        # dgn tulis ke SEMUA anggota (konfirmasi daftar baris diberikan).
        src_path = self._ctx.summary.get("workbook_path") if self._ctx.summary else None
        save = QPushButton("➡ Pindah ke tab Update nilai")
        save.setStyleSheet(
            "QPushButton { background:#0f766e; color:white; "
            "font-weight:700; border:none; padding:8px 14px; "
            "border-radius:5px; }"
            "QPushButton:hover { background:#115e59; }"
            "QPushButton:disabled { background:#cbd5e1; color:#94a3b8; }")
        # v2.17.3 — edit DISABLED utk file folder-flow (temp gabungan).
        # Edit nilai HANYA utk file asli (mode Pilih REKAP MENTAH / TEGAR).
        is_temp = _workbook_is_folder_temp(src_path)
        src_rows = getattr(self, "_cur_src_rows", []) or []
        if is_temp:
            save.setEnabled(False)
            save.setToolTip(
                "Nonaktif — file ini adalah file SEMENTERARA hasil gabungan "
                "folder (mode Proses dari Folder).\n"
                "Edit nilai akan tersimpan ke file sementara INI, BUKAN file "
                "asli di folder (file asli utuh — tapi edit tidak permanen).\n\n"
                "Untuk edit nilai permanen ke file asli:\n"
                "  1. Tutup pop-up ini.\n"
                "  2. Tab Pipeline → 🧮 Pilih REKAP MENTAH (format REKAP "
                "MENTAH_..._TEGAR dgn kolom NAMA RESTO).\n"
                "  3. Pilih file asli → Mulai Pipeline → edit via pop-up.")
        elif src_rows and src_path:
            save.setEnabled(True)
            if len(src_rows) == 1:
                save.setToolTip(
                    f"Tampung koreksi hari yg diubah ke daftar staging\n"
                    f"(tab Update nilai — BELUM ditulis ke file Excel):\n"
                    f"  File: {src_path}\n"
                    f"  baris Excel #{src_rows[0]} (sheet REKAP MENTAH)\n\n"
                    f"Setelah ditampung, tab pindah otomatis ke Update nilai.\n"
                    f"Kumpulkan koreksi lain, lalu klik 'Proses semua' di\n"
                    f"tab Update nilai utk tulis sekaligus ke file Excel\n"
                    f"(langsung timpa, tanpa backup — TOTAL dihitung ulang).")
            else:
                rows_txt = ", ".join(f"#{r}" for r in src_rows)
                save.setToolTip(
                    f"Tampung koreksi hari yg diubah ke daftar staging\n"
                    f"(tab Update nilai — BELUM ditulis ke file Excel):\n"
                    f"  File: {src_path}\n"
                    f"  baris Excel: {rows_txt} ({len(src_rows)} anggota grup)\n"
                    f"Nilai per hari di pop-up = JUMLAH seluruh anggota.\n"
                    f"Saat menampung, Anda memilih SATU baris sumber\n"
                    f"penerima koreksi — dialog menampilkan nilai AKTUAL\n"
                    f"tiap anggota utk hari yg diubah (v2.22.1) sehingga\n"
                    f"pilihan tak perlu menebak; anggota lain TIDAK diubah,\n"
                    f"dan nilai lama→baru di staging = nilai BARIS\n"
                    f"(bukan jumlah grup).\n\n"
                    f"Setelah ditampung, tab pindah otomatis ke Update nilai.\n"
                    f"Klik 'Proses semua' di sana utk tulis sekaligus.")
        else:
            save.setEnabled(False)
            why = ("__SRC_ROW tidak ada di record"
                   if not src_rows
                   else "workbook_path tidak ada di summary")
            save.setToolTip(
                f"Nonaktif — {why}.\n"
                "Jalankan ulang pipeline (tab Pipeline → 🧮 Pilih REKAP "
                "Mentah → Mulai) supaya mapping baris Excel terpasang.")
        save.clicked.connect(self._on_stage_edits)
        self._save_btn = save
        alay.addWidget(save)

        # v2.23.0 — tombol PINDAH KETERANGAN (transfer nilai antar
        # kategori): buka TransferKetDialog → entry staging op='transfer'
        # (ditulis saat "Proses semua" di tab Update nilai — spec E).
        # Kondisi aktif sama dgn tombol stage (file asli + mapping baris).
        transfer = QPushButton("⇄ Pindah Keterangan (pindah nilai)")
        transfer.setStyleSheet(
            "QPushButton { background:#7c2d12; color:white; "
            "font-weight:700; border:none; padding:8px 14px; "
            "border-radius:5px; }"
            "QPushButton:hover { background:#9a3412; }"
            "QPushButton:disabled { background:#cbd5e1; color:#94a3b8; }")
        if is_temp:
            transfer.setEnabled(False)
            transfer.setToolTip(
                "Nonaktif — file sementara hasil gabungan folder (mode "
                "Proses dari Folder).\nPilih file REKAP MENTAH asli via "
                "tab Pipeline utk transfer permanen.")
        elif src_rows and src_path:
            transfer.setEnabled(True)
            transfer.setToolTip(
                "Pindahkan NILAI hari terpilih dari KETERANGAN baris ini "
                "ke KETERANGAN lain\n(identitas barang·resto·JENIS·satuan·"
                "source data sama).\n\n"
                "  - Baris asal: nilai hari terpilih → 0.\n"
                "  - Baris tujuan: nilai LAMA + dipindah (tidak ditimpa).\n"
                "  - Baris tujuan belum ada → dibuat BARIS BARU.\n"
                "  - TOTAL kedua baris dihitung ulang; JENIS/SATUAN/"
                "SOURCE DATA tidak berubah.\n\n"
                "Ditampung dulu ke tab Update nilai (BELUM ditulis ke "
                "Excel) —\ndiproses saat klik 'Proses semua'.")
        else:
            transfer.setEnabled(False)
            transfer.setToolTip(
                f"Nonaktif — {'__SRC_ROW tidak ada di record' if not src_rows else 'workbook_path tidak ada'}.\n"
                "Jalankan ulang pipeline supaya mapping baris Excel "
                "terpasang.")
        transfer.clicked.connect(self._on_transfer_ket)
        self._transfer_btn = transfer
        alay.addWidget(transfer)

        btns = QWidget()
        bl = QHBoxLayout(btns)
        bl.setContentsMargins(0, 0, 0, 0)
        bl.setSpacing(8)
        if rec.get("NAMA RESTO") is not None:
            b = QPushButton("🏬 Fokus cabang ini")
            b.clicked.connect(lambda _=False, v=rec.get("NAMA RESTO"):
                              self._ctx.set_filter("cabang", v))
            bl.addWidget(b)
        if (rec.get("NAMA BARANG") is not None):
            b = QPushButton("📦 Fokus item ini")
            b.clicked.connect(lambda _=False, v=rec.get("NAMA BARANG"):
                              self._ctx.set_filter("item", v))
            bl.addWidget(b)
        # v2.21.1 — 'Fokus alasan ini' disembunyikan utk record GRUP
        # multi-anggota (satu nilai utk banyak baris mentah) DAN utk
        # keterangan FALLBACK (= JENIS: 'SUSUT'/'TRIAL'): nilai itu tak
        # pernah ada di KETERANGAN baris mentah (barisnya kosong) →
        # filter global level-baris memmatch 0 baris → tab Hari/KPI
        # kosong padahal tabel grup masih tampil. Keterangan ASLI
        # (mis. 'Handling') pada grup 1-anggota tetap boleh difokuskan.
        if (not is_group
                and rec.get("KETERANGAN") is not None
                and str(rec.get("KETERANGAN")) not in ("", "nan")
                and not _keterangan_is_fallback(rec)):
            b = QPushButton("🏷 Fokus alasan ini")
            b.clicked.connect(lambda _=False, v=str(rec.get("KETERANGAN")).strip():
                              self._ctx.set_filter("keterangan", v))
            bl.addWidget(b)
        bl.addStretch(1)
        alay.addWidget(btns)

        # v2.13.9 — tombol pembuka kolom lengkap (v2.13.10: ikut footer
        # sticky — aksi tetap terlihat tanpa gulir; data mentah = opsional).
        # Kolom lengkap = semua DETAIL_COLS baris ini.
        if n_full:
            more = QPushButton(
                f"▸ Tampilkan semua kolom data ({n_full})", self._actions)
            more.setToolTip(
                "Buka / tutup daftar lengkap semua kolom data baris ini.\n"
                "Dulu daftar ini selalu tampil (±25 baris) — kini "
                "tersembunyi supaya pop-up hanya menampilkan yang penting.")
            more.setStyleSheet(
                "QPushButton { text-align:left; color:#64748b; "
                "border:none; background:transparent; padding:2px 0; "
                "font-weight:400; }"
                "QPushButton:hover { color:#0f172a; }")
            more.setCursor(Qt.CursorShape.PointingHandCursor)
            more.clicked.connect(self._toggle_full)
            self._more_btn = more
            alay.addWidget(more)

    def _toggle_full(self) -> None:
        """v2.13.9 — buka/tutup daftar kolom lengkap (teks tombol ikut).
        Baris baru (show_record) selalu mulai TERSEMBUNYI — pop-up "hanya
        yang penting" adalah keadaan default.
        v2.13.10 (gel-1 V1): tombol kini di footer sticky — daftar
        lengkap membuka DI AREA GULIR (bagian bawah konten, setelah peta
        hari); ensureWidgetVisible menggulir otomatis supaya daftar
        langsung terlihat begitu dibuka.
        v2.13.12 (gel-3 A11): '(N)' dipertahankan sepanjang siklus —
        jumlahnya dari self._n_full (dulu angka hilang pasca siklus
        pertama: teks toggle ditulis ulang tanpa angka)."""
        box = self._full_box
        if box is None:
            return
        show = box.isHidden()
        box.setVisible(show)
        if self._more_btn is not None:
            suffix = f" ({self._n_full})" if self._n_full else ""
            self._more_btn.setText(
                ("▾ Sembunyikan daftar kolom lengkap" if show
                 else "▸ Tampilkan semua kolom data") + suffix)
            try:
                self._more_btn.setToolTip(
                    "Klik utk menyembunyikan kembali daftar kolom lengkap."
                    if show else
                    "Buka / tutup daftar lengkap semua kolom data baris ini.")
            except RuntimeError:
                pass
        if show:
            # auto-gulir ke daftar yang baru dibuka (tombol di footer —
            # daftarnya sendiri jauh di bawah lipatan konten).
            try:
                self._scroll.ensureWidgetVisible(box)
            except RuntimeError:
                pass

    # ------------------------------------------------------------
    # v2.13.5 — tombol follow-up di pop-up (satu klik dari investigasi
    # ke daftar tindak lanjut; sinkron dua arah dgn kolom ✓ tabel)
    # ------------------------------------------------------------
    def _row_fingerprint(self, rec: pd.Series) -> str | None:
        """Sidik jari baris utk identitas follow-up.

        Utama: kolom __FP tersembunyi di record (tabel Anomali/Hari/
        Follow Up memasangnya di df tampilan — murah, tinggal baca).
        Fallback: hitung ulang utk 1 baris (record dari fixture tanpa
        __FP; ~ms — md5 satu baris). None hanya bila hash gagal."""
        v = rec.get(FP_COL)
        if v is not None and str(v) not in ("", "nan", "None"):
            return str(v)
        try:
            one = rec.to_frame().T
            fp = fingerprint_series(one)
            if len(fp):
                out = fp.iloc[0]
                if out:
                    return str(out)
        except Exception:  # noqa: BLE001, S110 — record eksotis (test fixture): fallback None memang perilaku yang diinginkan
            pass
        return None

    def _row_fingerprints(self, rec: pd.Series) -> list[str]:
        """v2.19.0 — sidik jari PLURAL utk follow-up pop-up.

        Record GRUP (tampilan item×cabang) membawa __FPS (tuple sidik
        jari semua anggota) → kembalikan semuanya. Record baris tunggal
        → satu sidik jari via _row_fingerprint (fallback lama)."""
        v = rec.get(_GRP_FPS_COL)
        if isinstance(v, tuple) and len(v):
            return [str(x) for x in v if str(x) not in ("", "nan", "None")]
        fp = self._row_fingerprint(rec)
        return [fp] if fp else []

    def _fu_btn_text(self, in_list: bool, is_group: bool = False) -> str:
        if is_group:
            return ("☑ Masuk Follow Up (semua baris grup ini)" if not in_list
                    else "✅ Semua baris grup di Follow Up — klik utk "
                         "keluarkan")
        return ("☑ Masuk Follow Up" if not in_list
                else "✅ Sudah di Follow Up — klik utk keluarkan")

    def _on_fu_toggle(self) -> None:
        """Klik tombol → toggle state ctx (broadcast → badge tab + tabel
        kolom ✓ semua view + tombol ini sendiri via _on_fu_state_changed).
        v2.19.0: record grup = toggle SEMUA anggota (satu broadcast —
        pola add/remove_followup_many)."""
        fps = getattr(self, "_cur_fps", None)
        if not fps:
            return
        fset = self._ctx.followup_set()
        if len(fps) == 1:
            self._ctx.toggle_followup(fps[0], fps[0] not in fset)
        elif any(f not in fset for f in fps):
            self._ctx.add_followup_many(fps)
        else:
            self._ctx.remove_followup_many(fps)
        n = len(self._ctx.followup_keys)
        self._ctx.set_status(
            f"✓ Daftar follow-up kini {fmt_id(n)} baris (dari pop-up "
            "detail)", "done")

    def _on_fu_state_changed(self) -> None:
        """followup_changed (toggle/bulk dari mana pun) → perbarui teks
        tombol pop-up IN-PLACE bila pop-up sedang menampilkan baris.
        v2.19.0: plural — grup di Follow Up bila ADA anggota tercentang."""
        fps = getattr(self, "_cur_fps", None)
        if self._fu_btn is not None and fps:
            try:
                is_group = len(fps) > 1
                self._fu_btn.setText(
                    self._fu_btn_text(
                        any(f in self._ctx.followup_set() for f in fps),
                        is_group))
            except RuntimeError:  # widget sudah dihancurkan Qt (clear)
                self._fu_btn = None

    def _section(self, text: str) -> QLabel:
        lbl = QLabel(text)
        lbl.setStyleSheet(
            "color:#0f172a; font-weight:700; border:none; background:transparent;")
        return lbl

    def _day_map(self, rec: pd.Series) -> QWidget:
        """Mini-grid 31 sel (v2.12.3 — redesain): tanggal kecil redup di
        baris atas + NILAI tebal di baris bawah (dulu 'hari:nilai' satu
        baris — membingungkan, '13' dikira bagian nilai). Hari kosong =
        tanggal redup saja. Sel merah = hari tersangka (HARI TERSANGKA /
        HARI MAX). Tooltip sel = 'Hari N: nilai X'."""
        host = QWidget()
        gl = QGridLayout(host)
        gl.setContentsMargins(0, 0, 0, 0)
        gl.setSpacing(3)
        day_cols = [c for c in (str(i) for i in range(1, 32))
                    if c in rec.index]
        tersangka = None
        for src in ("HARI TERSANGKA", "HARI MAX"):
            v = rec.get(src)
            try:
                if v is not None and not pd.isna(v):
                    tersangka = int(float(v))
                    break
            except (TypeError, ValueError):
                pass
        for i, name in enumerate(day_cols):
            hari = int(name)
            v = pd.to_numeric(pd.Series([rec.get(name)]),
                              errors="coerce").iloc[0]
            has_val = v == v and v and v > 0
            if has_val:
                # tanggal kecil redup + nilai tebal (rich text — warna nilai
                # mengikuti stylesheet QLabel: merah utk tersangka, gelap
                # utk hari biasa).
                # v2.13.12 (gel-3 A12): nilai sel & tooltip MEMAKAI format
                # sama — fmt_cell default 2-desimal (dulu sel fmt_cell(v,0)
                # '7' vs tooltip fmt_cell(v,1) '7,5' — dua angka beda utk
                # data yang sama di dua tempat bersebelahan).
                text = (f'<span style="color:#94a3b8; font-size:9px;">'
                        f"{hari}</span><br><b>{fmt_cell(v)}</b>")
            else:
                text = (f'<span style="color:#cbd5e1; font-size:9px;">'
                        f"{hari}</span>")
            cell = QLabel(text)
            cell.setTextFormat(Qt.TextFormat.RichText)
            cell.setAlignment(Qt.AlignmentFlag.AlignCenter)
            cell.setMinimumWidth(74)
            cell.setMinimumHeight(40)
            if hari == tersangka:
                cell.setStyleSheet(
                    "background:#fee2e2; color:#dc2626; font-weight:700; "
                    "border-radius:4px;")
            elif has_val:
                cell.setStyleSheet(
                    "background:#f1f5f9; color:#334155; "
                    "border-radius:4px;")
            else:
                cell.setStyleSheet(
                    "color:#cbd5e1; background:transparent;")
            tip_val = fmt_cell(v) if has_val else "kosong"
            cell.setToolTip(f"Hari {hari}: {tip_val}")
            gl.addWidget(cell, i // 8, i % 8)
        return host

    # ------------------------------------------------------------
    # v2.16.0 — EDITABLE DAY MAP + SAVE HANDLER (fitur "edit dari pop-up")
    # ------------------------------------------------------------

    def _editable_day_map(self, rec: pd.Series,
                          day_names: list[str]) -> QWidget:
        """Grid 31 sel EDITABLE (v2.16.0) — QDoubleSpinBox per hari.

        Beda dgn _day_map (read-only QLabel): setiap sel = spinbox numerik
        yg user bisa ubah langsung di pop-up. Nilai diambil dari record
        (0 bila NaN/kosong). Hari tersangka disorot merah (visual only —
        masih bisa diedit). Simpan lewat tombol "💾 Simpan koreksi" footer.

        Anti silent-error:
          - Nilai NaN/kosong → 0.0 eksplisit (bukan diam-diam string kosong
            yg gagal parse nanti).
          - Range 0..1e9 (tolak absurd).
          - Original value disimpan di self._day_orig utk banding "apa
            berubah?" — simpan hanya yg CHANGED (bukan rewrite semua).
        """
        host = QWidget()
        gl = QGridLayout(host)
        gl.setContentsMargins(0, 0, 0, 0)
        gl.setSpacing(3)
        # Hari tersangka (visual highlight — tidak mempengaruhi editability)
        tersangka = None
        for src in ("HARI TERSANGKA", "HARI MAX"):
            v = rec.get(src)
            try:
                if v is not None and not pd.isna(v):
                    tersangka = int(float(v))
                    break
            except (TypeError, ValueError):
                pass
        self._day_edits = {}
        self._day_orig = {}
        for i, name in enumerate(day_names):
            hari = int(name)
            raw = rec.get(name)
            v = pd.to_numeric(pd.Series([raw]), errors="coerce").iloc[0]
            val = 0.0 if (v != v or v is None) else float(v)  # NaN → 0
            # Sel: label tanggal kecil + spinbox
            cell_host = QWidget()
            cl = QVBoxLayout(cell_host)
            cl.setContentsMargins(1, 1, 1, 1)
            cl.setSpacing(0)
            lbl = QLabel(str(hari), cell_host)
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lbl.setStyleSheet("color:#94a3b8; font-size:9px; "
                              "font-weight:600; background:transparent;")
            cl.addWidget(lbl)
            sp = QDoubleSpinBox(cell_host)
            sp.setRange(0.0, 1e9)
            sp.setDecimals(2)
            sp.setSingleStep(1.0)
            sp.setValue(val)
            sp.setCorrectionMode(
                sp.CorrectionMode.CorrectToPreviousValue)
            sp.setGroupSeparatorShown(True)
            sp.setAlignment(Qt.AlignmentFlag.AlignCenter)
            sp.setMinimumWidth(74)
            sp.setMinimumHeight(24)
            # v2.16.1 — blok scroll wheel (permintaan user: ketik/klik aja,
            # jangan scroll — khawatir tidak sengaja ubah nilai).
            sp.installEventFilter(self._no_wheel)
            sp.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
            if hari == tersangka:
                sp.setStyleSheet(
                    "QDoubleSpinBox { background:#fee2e2; color:#dc2626; "
                    "font-weight:700; border:1px solid #fca5a5; "
                    "border-radius:4px; }")
                sp.setToolTip(f"Hari {hari} — TERSANGKA. Nilai asli: "
                              f"{fmt_cell(val)}. Ubah lalu Simpan.")
            elif val > 0:
                sp.setStyleSheet(
                    "QDoubleSpinBox { background:#f1f5f9; color:#334155; "
                    "border:1px solid #cbd5e1; border-radius:4px; }")
                sp.setToolTip(f"Hari {hari}. Nilai asli: {fmt_cell(val)}.")
            else:
                sp.setStyleSheet(
                    "QDoubleSpinBox { background:transparent; color:#94a3b8; "
                    "border:1px solid #e2e8f0; border-radius:4px; }")
                sp.setToolTip(f"Hari {hari} — kosong (0).")
            cl.addWidget(sp)
            self._day_edits[name] = sp
            self._day_orig[name] = val
            gl.addWidget(cell_host, i // 8, i % 8)
        return host

    @staticmethod
    def _find_df_label_by_src_row(df: pd.DataFrame,
                                  src_row: int) -> object | None:
        """Cari index label di df yg punya __SRC_ROW == src_row.

        Return label (utk df.at[label, col]) atau None bila tak ketemu /
        df tidak punya kolom __SRC_ROW. Transparan — tidak raise (caller
        yg putuskan: skip dengan pesan vs raise).
        """
        if df is None or df.empty or SRC_ROW_COL not in df.columns:
            return None
        col = df[SRC_ROW_COL]
        if not pd.api.types.is_numeric_dtype(col):
            return None
        mask = col == src_row
        if not mask.any():
            return None
        # Seharusnya persis 1 match. Bila duplikat (anomali), ambil
        # pertama + LOG supaya tidak senyap.
        idx = df.index[mask]
        if len(idx) > 1:
            import logging
            logging.getLogger("waste_anomaly.ui").warning(
                "__SRC_ROW=%d match %d baris di df (seharusnya 1) — "
                "ambil pertama. Duplikasi __SRC_ROW menandakan bug di "
                "ensure_rekap_header.", src_row, len(idx))
        return idx[0]

    def _member_day_values(self, src_rows: list[int],
                           days: list[str]) -> dict[int, dict[str, float]]:
        """v2.22.1 — nilai hari TERKINI per baris anggota grup (dari ctx.df).

        Dipakai _on_stage_edits utk melengkapi semantik edit grup: nilai
        yang tampil di pop-up = JUMLAH anggota, tapi koreksi ditulis ke
        SATU baris — user berhak tahu nilai AKTUAL baris tsb (bukan
        jumlah) sebelum memilih, dan entry staging membawa nilai-lama
        level BARIS (bukan jumlah grup) supaya tabel Update nilai
        menampilkan lama→baru yang SESUNGGUHNYA ditulis ke Excel.

        Return {row: {day: float}}; baris tanpa mapping / df tak tersedia
        → kosong (caller fallback ke nilai agregat lama — jujur
        ditandai). Kosong/None → 0.0 (konsistensi TOTAL sum hari).
        """
        df = getattr(self._ctx, "df", None)
        if df is None or df.empty or SRC_ROW_COL not in df.columns:
            return {}
        col = df[SRC_ROW_COL]
        if not pd.api.types.is_numeric_dtype(col):
            return {}
        out: dict[int, dict[str, float]] = {}
        for r in src_rows:
            mask = col == int(r)
            if not mask.any():
                continue  # tak ketemu → fallback agregat utk baris ini
            lbl = df.index[mask][0]
            vals: dict[str, float] = {}
            for day in days:
                if day in df.columns:
                    v = df.at[lbl, day]
                    try:
                        vals[day] = 0.0 if v is None or v != v else float(v)
                    except (TypeError, ValueError):
                        vals[day] = 0.0
            out[int(r)] = vals
        return out

    def _on_stage_edits(self) -> None:
        """v2.19.5 — Handler klik "➡ Pindah ke tab Update nilai".

        Kumpulkan hari yg diubah → tampung ke ctx.pending_updates (staging)
        → MainWindow pindah tab ke "Update nilai" (signal ctx.update_staged).
        TIDAK menulis ke file Excel di sini — user klik "Proses semua" di
        tab Update nilai utk tulis batch (permintaan user: "kumpulin dulu
        terus baru proses dari pada proses satu per satu").

        Menggantikan _on_save_edits (v2.16.0 — simpan-satu-per-satu ke
        Excel via SaveEditsWorker). SaveEditsWorker tetap tersedia sbg API
        (BatchUpdateWorker memakai write_day_edits langsung).
        """
        if self._save_btn is None:
            return  # tombol mayat — jangan sentuh
        # v2.17.3 — guard: edit DISABLED utk file folder-flow (temp).
        src_path = (self._ctx.summary.get("workbook_path")
                    if self._ctx.summary else None)
        if _workbook_is_folder_temp(src_path):
            QMessageBox.information(
                self, "Edit tidak tersedia",
                "File ini adalah file SEMENTERARA hasil gabungan folder "
                "(mode Proses dari Folder).\n\n"
                "Edit nilai tidak tersedia karena akan tersimpan ke file "
                "sementara INI, BUKAN file asli di folder (file asli utuh, "
                "tapi edit tidak permanen).\n\n"
                "Untuk edit nilai permanen ke file asli:\n"
                "  Tab Pipeline → 🧮 Pilih REKAP MENTAH → pilih file format "
                "REKAP MENTAH_..._TEGAR (dgn kolom NAMA RESTO) → edit via "
                "pop-up.")
            return
        # 1. Kumpulkan perubahan
        if not self._day_edits:
            QMessageBox.information(
                self, "Tidak ada hari untuk diedit",
                "Pop-up belum memuat grid hari. Klik baris tabel lain "
                "untuk membuka detail.")
            return
        # v2.19.2 — src_rows (list, dukungan grup multi-anggota). Fallback
        # ke _cur_src_row tunggal utk jalur lama (dataset pra-v2.19.2).
        src_rows = list(getattr(self, "_cur_src_rows", []) or [])
        if not src_rows and self._cur_src_row is not None:
            src_rows = [int(self._cur_src_row)]
        if not src_rows:
            QMessageBox.warning(
                self, "Tidak bisa menampung koreksi",
                "Record ini tidak punya mapping baris Excel (__SRC_ROW / "
                "__SRC_ROWS).\n"
                "Jalankan ulang pipeline (tab Pipeline → 🧮 Pilih REKAP "
                "Mentah → Mulai) supaya mapping terpasang.\n\n"
                "Kemungkinan sebab: record dari dataset lama yang dimuat "
                "sebelum fitur edit pop-up aktif.")
            return
        if not src_path:
            QMessageBox.warning(
                self, "Tidak bisa menampung koreksi",
                "Path file Excel sumber tidak ada di summary context.\n"
                "Jalankan ulang pipeline dari tab Pipeline.")
            return
        day_edits: dict[str, float] = {}
        day_orig: dict[str, float] = {}
        for name, sp in self._day_edits.items():
            try:
                new_val = float(sp.value())
            except (TypeError, ValueError):
                QMessageBox.critical(
                    self, "Nilai tidak valid",
                    f"Nilai hari {name} bukan angka yang valid. Perbaiki "
                    f"lalu coba lagi.")
                return
            orig = self._day_orig.get(name, 0.0)
            if abs(new_val - orig) > 1e-9:  # hanya yg berubah
                day_edits[name] = new_val
                day_orig[name] = float(orig)
        if not day_edits:
            QMessageBox.information(
                self, "Tidak ada perubahan",
                "Tidak ada nilai hari yang berubah dari nilai asli.\n"
                "Ubah minimal satu hari di grid atas lalu klik tombol "
                "Pindah ke tab Update nilai.")
            return
        # 2. Bangun entry staging + label dari record aktif.
        rec = getattr(self, "_cur_rec", None)

        def _s(name: str) -> str:
            v = rec.get(name) if rec is not None else None
            if v is None:
                return ""
            if isinstance(v, float) and v != v:  # NaN
                return ""
            return str(v).strip()

        jenis = _s("JENIS")
        barang = _s("NAMA BARANG")
        resto = _s("NAMA RESTO")
        keterangan = _s("KETERANGAN")

        # v2.22.0 — GUARD KONSISTENSI GRUP: entry grup multi-baris
        # TIDAK lagi membawa seluruh anggota (nilai agregat ambigu —
        # batch worker lama menulis nilai sama ke SEMUA anggota =
        # menggandakan total grup; audit v2.22.0 3a). User memilih
        # SATU baris sumber penerima koreksi; anggota lain tak disentuh.
        # v2.24.0 — DUA OPSI PEMILIHAN BARIS (spec A): (1) Pilih Baris
        # Tertentu (cara lama — satu baris penerima koreksi) atau
        # (2) Semua Baris yang Cocok — seluruh anggota diproses
        # sekaligus dgn nilai koreksi PER BARIS (dialog AllRowsStage-
        # Dialog; nilai agregat grup TIDAK PERNAH ditulis ke semua baris).
        if len(src_rows) > 1:
            from PySide6.QtWidgets import QInputDialog
            # v2.22.1 — SEMANTIK TUNTAS: tampilkan nilai AKTUAL tiap
            # anggota utk hari yang diedit (pop-up hanya menampilkan
            # JUMLAH anggota — memilih tanpa tahu nilai per-baris =
            # menebak). Item: "Baris Excel #12 — h5=40, h13=0".
            member_vals = self._member_day_values(
                src_rows, [str(d) for d in day_edits])
            days_sorted = sorted(day_edits, key=lambda d: int(d))
            items = []
            # v2.24.0 — opsi 2 "Semua Baris yang Cocok" (spec A.2):
            # seluruh baris diproses SEKALIGUS — jumlah baris yang akan
            # diproses ditampilkan di pilihan ini, nilai koreksi diatur
            # PER BARIS di dialog berikutnya (nilai aktual tiap baris).
            all_txt = (f"▸ SEMUA {len(src_rows)} BARIS — koreksi diatur "
                       f"per baris")
            items.append(all_txt)
            for r in src_rows:
                vals = member_vals.get(r)
                if vals is None:
                    items.append(f"Baris Excel #{r} — nilai per-baris "
                                 f"tak tersedia")
                else:
                    detail = ", ".join(
                        f"h{d}={vals.get(d, 0.0):g}" for d in days_sorted)
                    items.append(f"Baris Excel #{r} — {detail}")
            choice, ok = QInputDialog.getItem(
                self, "Pilih baris sumber",
                f"Grup ini memiliki {len(src_rows)} baris sumber "
                f"({', '.join(f'#{r}' for r in src_rows)}).\n"
                f"Nilai per hari di pop-up adalah JUMLAH semua baris —\n"
                f"program TIDAK bisa menebar koreksi otomatis antar "
                f"anggota.\n\n"
                f"Dua opsi (v2.24.0):\n"
                f"  • 'SEMUA {len(src_rows)} BARIS' — proses seluruh "
                f"baris\n"
                f"    sekaligus; nilai koreksi diatur PER BARIS pada\n"
                f"    dialog berikutnya (nilai aktual tiap baris "
                f"ditampilkan).\n"
                f"  • Baris '#N' — koreksi hanya ke SATU baris tsb\n"
                f"    (anggota lain TIDAK diubah).\n\n"
                f"Nilai AKTUAL tiap baris utk hari yang Anda ubah "
                f"tertera\npada pilihan di bawah (h5 = hari ke-5, dst).",
                items, 0, False)
            if not ok:
                self._ctx.set_status(
                    "Tampung koreksi dibatalkan (belum pilih baris).", "info")
                return
            if str(choice) == all_txt:
                # v2.24.0 — opsi "Semua Baris yang Cocok" (spec A.2).
                self._stage_all_rows_group(
                    src_path, rec, list(src_rows), member_vals,
                    days_sorted, jenis, barang, resto, keterangan)
                return
            try:
                chosen_row = int(str(choice).rsplit("#", 1)[1].split(
                    "—")[0].strip())
            except (IndexError, ValueError):
                QMessageBox.warning(
                    self, "Baris tidak valid",
                    f"Pilihan baris tidak dikenali: {choice!r}")
                return
            if chosen_row not in src_rows:
                QMessageBox.warning(
                    self, "Baris tidak valid",
                    f"Baris #{chosen_row} bukan anggota grup ini.")
                return
            # v2.22.1 — REBASE nilai-lama ke LEVEL BARIS TERPILIH:
            # entry staging harus menampilkan lama→baru yang BENAR-BENAR
            # ditulis ke Excel (nilai baris #N, bukan jumlah grup). Tanpa
            # ini tabel Update nilai menampilkan "100 → 55" padahal
            # tulisan sesungguhnya "40 → 55" — display menipu.
            all_members = list(src_rows)
            chosen_vals = member_vals.get(chosen_row)
            if chosen_vals:
                for d in list(day_orig):
                    if d in chosen_vals:
                        day_orig[d] = chosen_vals[d]
            src_rows = [chosen_row]
            group_ctx = {
                "members": all_members,        # semua anggota grup asli
                "chosen": chosen_row,          # penerima koreksi
                "member_vals": member_vals,    # nilai per-baris per-hari
                "rebased": chosen_vals is not None,
            }
        else:
            group_ctx = None

        # v2.21.1 — label identitas staging = KETERANGAN · BARANG ·
        # RESTO (identitas grup tab Anomali sejak v2.21.0; jenis rep
        # bisa menyesatkan utk grup ber-JENIS campuran).
        label = " · ".join(p for p in (keterangan, barang, resto) if p)
        rows_txt = ", ".join(f"#{r}" for r in src_rows)
        changes_txt = "\n".join(
            f"  Hari {d}: {fmt_cell(day_orig.get(d, 0.0))} → "
            f"{fmt_color_styled_write_day_value(day_edits[d])}"
            for d in sorted(day_edits, key=int))
        # v2.22.1 — blok semantik grup: eksplisitkan PENERIMA koreksi +
        # dampak total grup (nilai yang diedit di pop-up = jumlah grup;
        # tulisan = nilai mutlak baris terpilih — tanpa blok ini user
        # bisa mengira "mengubah total grup").
        group_note = ""
        if group_ctx is not None:
            others = [r for r in group_ctx["members"]
                      if r != group_ctx["chosen"]]
            mvals = group_ctx["member_vals"]
            lines = [f"  Penerima koreksi: baris Excel "
                     f"#{group_ctx['chosen']} (grup "
                     f"{len(group_ctx['members'])} anggota)"]
            if group_ctx["rebased"]:
                for d in sorted(day_edits, key=int):
                    new_v = float(day_edits[d])
                    row_old = (mvals.get(group_ctx["chosen"], {})
                               .get(d, 0.0))
                    grp_old = row_old + sum(
                        (mvals.get(r, {}).get(d, 0.0) for r in others),
                        0.0)
                    # anggota tanpa mapping df → pakai selisih agregat
                    # (jumlah grup diketahui dari day_orig pra-rebase? tak
                    # disimpan — jujur: hanya tampil bila SEMUA anggota
                    # terpetakan).
                    if len(mvals) >= len(group_ctx["members"]):
                        grp_new = grp_old - row_old + new_v
                        lines.append(
                            f"  Hari {d}: baris #{group_ctx['chosen']} "
                            f"{row_old:g} → {new_v:g} · total grup "
                            f"{grp_old:g} → {grp_new:g}")
                lines.append(
                    "  (anggota lain TIDAK diubah — nilai lama di atas "
                    "= nilai BARIS, bukan jumlah grup)")
            else:
                lines.append(
                    "  (nilai per-baris tak tersedia dari dataset — nilai "
                    "lama yang ditampilkan = JUMLAH grup; tulisan ke Excel "
                    "= nilai mutlak baris terpilih)")
            group_note = "\n".join(lines) + "\n\n"
        from pathlib import Path
        # 3. Konfirmasi tampung (BELUM tulis Excel — aman dibatalkan).
        confirm = QMessageBox(self)
        confirm.setIcon(QMessageBox.Icon.Question)
        confirm.setWindowTitle("Tampung koreksi ke Update nilai")
        confirm.setText(
            f"Tampung {len(day_edits)} koreksi hari ke daftar staging?\n\n"
            f"  File: {Path(src_path).name}\n"
            f"  Baris Excel: {rows_txt}\n"
            f"  Item: {label}\n\n"
            f"Perubahan:\n{changes_txt}\n\n"
            f"{group_note}"
            f"Koreksi BELUM ditulis ke file Excel — ditampung dulu di\n"
            f"tab Update nilai. Kumpulkan koreksi lain, lalu klik\n"
            f"'Proses semua' di tab Update nilai utk menulis sekaligus.")
        confirm.setStandardButtons(
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        confirm.setDefaultButton(QMessageBox.StandardButton.Yes)
        if confirm.exec() != QMessageBox.StandardButton.Yes:
            self._ctx.set_status("Tampung koreksi dibatalkan user.", "info")
            return
        confirm.deleteLater()
        # 4. Tampung ke ctx.pending_updates → pancar update_staged
        # (MainWindow pindah tab) + updates_changed (UpdateView refresh).
        entry = {
            "source": str(src_path),
            "src_rows": list(src_rows),
            "day_edits": dict(day_edits),
            "day_orig": dict(day_orig),
            "label": label,
            "jenis": jenis,
            "barang": barang,
            "resto": resto,
            # v2.21.1 — keterangan grup (utk kolom 'Keterangan' tab
            # Update nilai: entri beda klaster alasan j terbedakan;
            # entry lama tanpa kunci ini → kolom kosong).
            "keterangan": keterangan,
        }
        idx = self._ctx.add_update(entry)
        n_total = self._ctx.pending_count()
        self._ctx.set_status(
            f"Koreksi ditampung ke tab Update nilai (#{idx + 1} — total "
            f"{n_total}). Klik 'Proses semua' di tab Update nilai utk "
            f"tulis ke file Excel.", "info")
        self._ctx.log(
            f"[edit-pop-up] STAGE: {len(day_edits)} hari ke {rows_txt} "
            f"({label}) — total staging {n_total}.")

    def _stage_all_rows_group(self, src_path, rec, src_rows: list[int],
                              member_vals: dict, days_sorted: list[str],
                              jenis: str, barang: str, resto: str,
                              keterangan: str) -> None:
        """v2.24.0 — mode "Semua Baris yang Cocok" (spec A.2): tampung
        koreksi utk SELURUH baris anggota grup sekaligus.

        Buka AllRowsStageDialog (nilai AKTUAL tiap baris utk hari yang
        diedit + input koreksi PER BARIS). Setiap baris = SATU entry
        staging sendiri (src_rows=[baris tsb], day_edits = nilai BARIS) —
        nilai agregat grup TIDAK PERNAH ditulis ke seluruh baris. Baris
        tanpa nilai per-baris (tak terpetakan di dataset) DILEWATI dgn
        catatan (jujur — bukan menebak dgn nilai agregat).
        """
        rows_with_vals = [r for r in src_rows if member_vals.get(r)]
        skipped = [r for r in src_rows if not member_vals.get(r)]
        if not rows_with_vals:
            QMessageBox.warning(
                self, "Tidak bisa diproses massal",
                "Nilai per-baris tidak tersedia dari dataset utk seluruh "
                "anggota grup.\nGunakan opsi pilih SATU baris sumber.")
            return
        dlg = AllRowsStageDialog(
            self._ctx, str(src_path), rows_with_vals, member_vals,
            days_sorted, jenis, barang, resto, keterangan, parent=self)
        dlg.exec()
        entries = getattr(dlg, "entries", None) or []
        dlg.deleteLater()
        if not entries:
            self._ctx.set_status(
                "Tampung koreksi massal dibatalkan (tidak ada baris "
                "berubah).", "info")
            return
        # SATU broadcast utk seluruh batch (bukan per-baris — anti
        # spam signal + rebuild tabel N kali).
        n = self._ctx.add_updates_many(entries)
        n_days = sum(len(e.get("day_edits") or {}) for e in entries)
        self._ctx.set_status(
            f"{n} koreksi baris ({n_days} hari) ditampung ke tab Update "
            f"nilai. Klik 'Proses semua' di tab Update nilai utk menulis "
            f"ke file Excel.", "info")
        from pathlib import Path
        self._ctx.log(
            f"[edit-pop-up] STAGE-ALL: {n} baris grup ({n_days} hari "
            f"koreksi, {Path(src_path).name}) — total staging "
            f"{self._ctx.pending_count()}."
            + (f" Baris tanpa mapping dilewati: {skipped}."
               if skipped else ""))

    def _on_transfer_ket(self) -> None:
        """v2.23.0 — Handler klik "⇄ Pindah Keterangan (pindah nilai)".

        Buka TransferKetDialog (info identitas + pilih KETERANGAN tujuan
        + pilih hari bernilai > 0 + preview tujuan lama → lama +
        dipindah). OK → entry staging op='transfer' via ctx.add_update —
        BELUM menulis ke Excel (ditulis saat "Proses semua" di tab
        Update nilai — spec E.9/F)."""
        if getattr(self, "_transfer_btn", None) is None:
            return  # tombol mayat — jangan sentuh
        src_path = (self._ctx.summary.get("workbook_path")
                    if self._ctx.summary else None)
        if _workbook_is_folder_temp(src_path):
            QMessageBox.information(
                self, "Transfer tidak tersedia",
                "File ini adalah file SEMENTERARA hasil gabungan folder "
                "(mode Proses dari Folder).\n\nTransfer Keterangan harus "
                "ditulis ke file asli — pilih file REKAP MENTAH via tab "
                "Pipeline.")
            return
        rec = getattr(self, "_cur_rec", None)
        src_rows = list(getattr(self, "_cur_src_rows", []) or [])
        if not src_rows and self._cur_src_row is not None:
            src_rows = [int(self._cur_src_row)]
        if not src_rows:
            QMessageBox.warning(
                self, "Tidak bisa transfer",
                "Record ini tidak punya mapping baris Excel "
                "(__SRC_ROW/__SRC_ROWS).\nJalankan ulang pipeline (tab "
                "Pipeline → Mulai) supaya mapping terpasang.")
            return
        if not src_path or rec is None:
            QMessageBox.warning(
                self, "Tidak bisa transfer",
                "Path file Excel sumber / record aktif tidak tersedia.\n"
                "Jalankan ulang pipeline dari tab Pipeline.")
            return
        dlg = TransferKetDialog(self._ctx, rec, src_rows, str(src_path),
                                parent=self)
        dlg.exec()
        # v2.24.0 — dialog bisa menghasilkan BANYAK entry (mode "SEMUA
        # baris grup": satu entry per baris anggota). entry tunggal =
        # kontrak lama (jalur satu-baris).
        entries = list(getattr(dlg, "entries", None) or [])
        entry = getattr(dlg, "entry", None)
        if not entries and entry:
            entries = [entry]
        n_ambig = int(getattr(dlg, "skipped_ambiguous", 0) or 0)
        dlg.deleteLater()
        if not entries:
            msg = "Transfer dibatalkan (belum ditampung)."
            if n_ambig:
                msg += (f" {n_ambig} baris tujuan AMBIGU dilewati — "
                        f"proses baris itu satu per satu lewat pop-up.")
            self._ctx.set_status(msg, "info")
            return
        if len(entries) == 1:
            idx = self._ctx.add_update(entries[0])
            n_total = self._ctx.pending_count()
            e = entries[0]
            n_days = len(e.get("days") or {})
            tgt_txt = (f"baris #{e.get('target_row')}"
                       if e.get("target_row") else "baris baru")
            self._ctx.set_status(
                f"Transfer {n_days} hari ({e.get('ket_asal', '')} → "
                f"{e.get('ket_tujuan', '')}, → {tgt_txt}) ditampung ke tab "
                f"Update nilai (#{idx + 1} — total {n_total}). Klik 'Proses "
                f"semua' di tab Update nilai utk menulis ke file Excel.",
                "info")
            self._ctx.log(
                f"[transfer-ket] STAGE: {n_days} hari baris "
                f"#{e['src_rows'][0]} {e.get('ket_asal', '')!r} → "
                f"{e.get('ket_tujuan', '')!r} ({e.get('barang', '')} · "
                f"{e.get('resto', '')}) — total staging {n_total}.")
        else:
            n = self._ctx.add_updates_many(entries)
            n_total = self._ctx.pending_count()
            n_days = sum(len(e.get("days") or {}) for e in entries)
            self._ctx.set_status(
                f"Transfer MASSAL: {n} baris ({n_days} hari nilai) "
                f"ditampung ke tab Update nilai (total {n_total}). "
                f"Klik 'Proses semua' di tab Update nilai utk menulis ke "
                f"file Excel.", "info")
            self._ctx.log(
                f"[transfer-ket] STAGE-ALL: {n} baris grup "
                f"({n_days} hari nilai, {entries[0].get('ket_asal', '')!r} → "
                f"{entries[0].get('ket_tujuan', '')!r}) — total staging "
                f"{n_total}."
                + (f" {n_ambig} baris ambigu dilewati."
                   if n_ambig else ""))

    def _on_save_done(self, result: dict) -> None:
        """Worker selesai SUKSES — update df + emit signal + dialog hasil.

        Dipanggil di UI thread (signal Qt cross-thread). result = dict dari
        write_day_edits (ok/sheet/src_row/cells_written/total_new/...).
        v2.19.2 — result["src_rows"] (list) utk grup multi-anggota: ctx.df
        disinkron utk SEMUA anggota + day_edited dipancar per-anggota.
        """
        if self._save_worker is not None:
            self._save_worker.deleteLater()
            self._save_worker = None
        src_row = result.get("src_row")
        # v2.19.2 — daftar semua baris anggota grup (multi) atau [src_row].
        result_rows = list(result.get("src_rows") or ([src_row] if src_row else []))
        day_edits = self._pending_edits or {}
        self._pending_edits = None
        n_written = result.get("cells_written", 0)
        total_new = result.get("total_new")
        # total per-anggota (utk sinkron ctx.df akurat — tiap anggota punya
        # TOTAL sendiri = sum hari setelah koreksi).
        per_row_results = result.get("results") or [result]
        src_path = (self._ctx.summary.get("workbook_path")
                    if self._ctx.summary else "")
        from pathlib import Path
        # Re-enable tombol + spinbox
        self._reset_save_ui()
        # Update ctx.df utk SEMUA baris anggota grup (v2.19.2)
        ctx_df = self._ctx.df
        synced: list[int] = []
        skipped_sync: list[int] = []
        if ctx_df is not None and SRC_ROW_COL in ctx_df.columns:
            for r, pres in zip(result_rows, per_row_results):
                lbl = self._find_df_label_by_src_row(ctx_df, r)
                if lbl is None:
                    skipped_sync.append(r)
                    continue
                for day, val in day_edits.items():
                    if day in ctx_df.columns:
                        ctx_df.at[lbl, day] = val
                t_new = pres.get("total_new")
                if t_new is not None and "TOTAL" in ctx_df.columns:
                    ctx_df.at[lbl, "TOTAL"] = t_new
                synced.append(r)
        elif result_rows:
            skipped_sync = list(result_rows)
        for r in skipped_sync:
            self._ctx.log(
                f"[edit-pop-up] WARNING: baris __SRC_ROW={r} tak ketemu di "
                f"ctx.df — update tabel dilewati. File Excel SUDAH tersimpan; "
                f"re-run pipeline utk sinkron.")
        # Pancar signal per-anggota — view pemilik update model df +
        # emit dataChanged (memberi tahu tiap baris berubah).
        for r, pres in zip(result_rows, per_row_results):
            self.day_edited.emit(r, dict(day_edits), pres.get("total_new"))
        # Update spinbox "original" HANYA bila pop-up masih tampilkan record
        # yg sama (user tak klik baris lain saat worker jalan). Bila record
        # berganti, spinbox sekarang = record baru — jangan sentuh style-nya.
        cur_rows = getattr(self, "_cur_src_rows", None) or (
            [self._cur_src_row] if self._cur_src_row is not None else [])
        same_record = bool(cur_rows) and set(cur_rows) == set(result_rows)
        if same_record:
            for day, val in day_edits.items():
                self._day_orig[day] = float(val)
                sp = self._day_edits.get(day)
                if sp is not None:
                    try:
                        sp.setStyleSheet(
                            "QDoubleSpinBox { background:#dcfce7; color:#166534; "
                            "border:1px solid #86efac; border-radius:4px; "
                            "font-weight:600; }")
                    except RuntimeError:
                        pass
        # Status + log transparan
        is_multi = result.get("multi", False)
        rows_lbl = (f"{len(result_rows)} baris grup "
                    f"({', '.join(f'#{r}' for r in result_rows)})"
                    if is_multi else f"baris #{src_row}")
        self._ctx.log(
            f"[edit-pop-up] SIMPAN OK: {n_written} sel hari ditulis ke "
            f"'{Path(src_path).name}' {rows_lbl}. "
            f"TOTAL: {result.get('prev_total')!r} → {total_new!r}.")
        self._ctx.set_status(
            f"Tersimpan: {n_written} hari ke {rows_lbl} "
            f"({Path(src_path).name}). TOTAL={fmt_cell(total_new)}. "
            f"Skor anomali/AVG/MAX STALE — re-run pipeline utk update.",
            "done")
        # v2.16.2: dialog sukses HANYA bila panel masih visible.
        if self.isVisible():
            QMessageBox.information(
                self, "Koreksi Tersimpan",
                f"Berhasil menulis {n_written} koreksi hari ke file Excel:\n"
                f"  {Path(src_path).name}\n"
                f"  {rows_lbl} (sheet '{result.get('sheet', '?')}')\n\n"
                f"TOTAL diperbarui: {fmt_cell(result.get('prev_total'))} → "
                f"{fmt_cell(total_new)}\n\n"
                f"PERHATIAN: Skor anomali, AVG, MAX, dan metrik turunan di "
                f"tabel masih pakai nilai LAMA (dihitung pipeline sebelum "
                f"koreksi).\n"
                f"Untuk recompute penuh: jalankan ulang pipeline (tab Pipeline "
                f"→ Mulai).")

    def _on_save_failed(self, msg: str, tb: str) -> None:
        """Worker GAGAL — dialog error eksplisit + log. JANGAN sentuh df."""
        if self._save_worker is not None:
            self._save_worker.deleteLater()
            self._save_worker = None
        self._pending_edits = None
        self._reset_save_ui()
        self._ctx.log(f"[edit-pop-up] GAGAL simpan: {msg}")
        if tb:
            self._ctx.log(f"[edit-pop-up] traceback:\n{tb}")
        self._ctx.set_status(f"Gagal simpan koreksi: {msg}", "error")
        QMessageBox.critical(
            self, "GAGAL Simpan Koreksi",
            f"Penulisan ke file Excel GAGAL:\n\n{msg}\n\n"
            + (f"Detail teknis:\n{tb}\n\n" if tb else "")
            + f"File sumber TIDAK berubah. Lihat log utk detail.")

    def _reset_save_ui(self) -> None:
        """Re-enable tombol Simpan + spinbox setelah worker selesai."""
        if self._save_btn is not None:
            try:
                # v2.17.3 — tetap disabled bila workbook = folder temp.
                src_path = (self._ctx.summary.get("workbook_path")
                            if self._ctx.summary else None)
                if _workbook_is_folder_temp(src_path):
                    self._save_btn.setEnabled(False)
                else:
                    self._save_btn.setEnabled(self._cur_src_row is not None)
                self._save_btn.setText("💾 Simpan koreksi hari ke file Excel")
            except RuntimeError:
                pass
        for sp in self._day_edits.values():
            try:
                sp.setEnabled(True)
            except RuntimeError:
                pass


def fmt_color_styled_write_day_value(v: float) -> str:
    """Helper kecil: format nilai utk dialog konfirmasi (str, 2 desimal)."""
    try:
        f = float(v)
        if f.is_integer():
            return str(int(f))
        return f"{f:.2f}"
    except (TypeError, ValueError):
        return str(v)


class DetailDialog(QDialog):
    """Pop-up detail baris anomali (v2.8.1) — pengganti panel inline.

    Non-modal: tabel tetap bisa diklik / di-sort / di-scroll saat pop-up
    terbuka. Satu instance dipakai ulang — setiap klik-ganda baris (atau
    Enter) memperbarui isi pop-up yang sama (bukan menumpuk jendela
    baru). Tutup lewat X kapan saja; klik-ganda baris lain membukanya
    kembali. Saat pop-up TERBUKA, klik-1×/panah cukup mengganti isinya.

    v2.18.6 (permintaan user: "klik sekali aja pop up langsung muncul…
    kadang bikin klik yang gak sengaja ketriger"): pop-up HANYA terbuka
    lewat klik-ganda / Enter — klik 1× saat pop-up tertutup tak lagi
    memicu apa pun (dulu v2.8.1: klik 1× langsung buka pop-up).
    v2.13.5: klik baris YANG SAMA (pop-up sempat ditutup X / refresh)
    membuka pop-up kembali — dulu currentRowChanged tak memicu karena
    index tak berubah. Guard idempoten: show_record dipanggil dua kali
    berturut untuk record sama (klik = currentRowChanged + clicked)
    cukup membangun SEKALI.

    v2.13.9: isi panel RINGKAS (lihat DetailPanel) — kolom lengkap
    di balik tombol "▸ Tampilkan semua kolom data".
    v2.13.10 (gel-1 V1): tombol aksi di footer sticky panel (selalu
    terlihat tanpa menggulir).
    """

    def __init__(self, ctx: AppContext, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        # v2.13.9: judul jujur — isi kini ringkas (bukan lagi 12 chip +
        # ±25 baris metrik sekaligus).
        self.setWindowTitle("Detail Anomali — Ringkasan Baris")
        self.setModal(False)
        self.resize(920, 640)
        self._shown_sig: tuple | None = None
        # v2.13.13 (gel-4 A3): pop-up navigasi baris TAK mencuri fokus —
        # dulu activateWindow() tiap ganti baris memindahkan fokus dari
        # tabel: 1× panah keyboard = navigasi tabel MATI (fokus lompat ke
        # pop-up; audit A3). WA_ShowWithoutActivating membuat show() tanpa
        # aktivasi; drill/⛶ (niat eksplisit user) TETAP activateWindow
        # (pemanggilan mereka di luar kelas ini tidak berubah).
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating, True)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 8, 8, 8)
        self._panel = DetailPanel(ctx, self)
        lay.addWidget(self._panel)

    def _record_sig(self, rec: pd.Series) -> tuple:
        """Identitas record utk guard idempoten (fp utama, identitas
        kunci sbg cadangan — membedakan klik-baris-sama dari klik-berganti).

        v2.13.14 (gel-5 A16): jalur FALLBACK (record tanpa __FP — fixture
        sintetis / jalur test) kini memuat IDENTITAS BARIS: posisi baris
        (rec.name) + nilai hari 1-31 — dulu sig hanya 6 kolom kunci: dua
        record BEDA yang kebetulan sama di 6 kolom itu (mis. item sama,
        hari beda) dianggap SAMA → show_record ke-2 di-skip SENYAP,
        pop-up menampilkan record LAMA (audit A16: guard idempoten salah
        anggap record beda = sama). Jalur __FP tetap persis seperti lama
        (fp = md5 baris penuh — identitas sudah unik; menambah posisi
        justru memicu rebuild sia-sia saat sort menggeser baris)."""
        fp = rec.get(FP_COL)
        if fp is not None:
            return (
                str(fp),
                str(rec.get("NAMA RESTO")), str(rec.get("NAMA BARANG")),
                str(rec.get("JENIS")), str(rec.get("KETERANGAN")),
                str(rec.get("SOURCE DATA")), str(rec.get("TOTAL")),
            )
        days = tuple(
            str(rec.get(c))
            for c in (str(i) for i in range(1, 32)) if c in rec.index)
        return (
            None, rec.name if rec.name is not None else -1,
            str(rec.get("NAMA RESTO")), str(rec.get("NAMA BARANG")),
            str(rec.get("JENIS")), str(rec.get("KETERANGAN")),
            str(rec.get("SOURCE DATA")), str(rec.get("TOTAL")),
            days,
        )

    def show_record(self, rec: pd.Series) -> None:
        """Tampilkan record di panel + munculkan pop-up di depan.

        Idempoten (v2.13.5): record SAMA & pop-up masih tampak → tidak
        dibangun ulang (klik tunggal memicu currentRowChanged + clicked;
        klik ulang baris saat pop-up terbuka tak boleh mengedipkan
        rebuild ~70 widget).

        v2.13.13 (gel-4 A3): show() TANPA aktivasi jendela (WA dipasang
        di __init__) dan raise_() HANYA saat pop-up BARU muncul —
        navigasi baris (panah/klik) saat pop-up sudah terbuka cukup
        mengganti kontennya; activateWindow() dihapus dari jalur ini
        (fokus tabel tetap milik tabel — navigasi keyboard hidup).
        Jalur niat-eksplisit (drill banding / ⛶ layar penuh) tidak
        tersentuh — mereka tetap mengaktifkan."""
        sig = self._record_sig(rec)
        if self.isVisible() and sig == self._shown_sig:
            return
        self._shown_sig = sig
        self._panel.show_record(rec)
        was_visible = self.isVisible()
        self.show()
        if not was_visible:
            # pop-up BARU → pastikan terlihat di atas jendela lain
            # (TANPA mengambil fokus dari tabel pemanggil).
            self.raise_()


# ============================================================
# v2.23.0 — PINDAH KETERANGAN (transfer nilai antar kategori)
# ============================================================
# Permintaan user: "mengembangkan fitur Update Nilai agar selain
# mengubah nilai, aplikasi juga dapat memindahkan nilai dari satu
# KETERANGAN ke KETERANGAN lainnya … TRANSFER NILAI ANTAR
# KETERANGAN" (bukan sekadar ganti teks kolom): nilai hari terpilih
# pada baris asal dinol-kan dan DITAMBAHKAN ke baris identitas sama
# ber-KETERANGAN tujuan (baris tujuan baru dibuat bila belum ada —
# spec A/C/D).
#
# Identitas record (spec D — audit workbook aktual membuktikan):
#   NAMA BARANG × NAMA RESTO × JENIS × SATUAN × SOURCE DATA.
# KETERANGAN = kolom yg SENGAJA dibedakan asal↔tujuan (bukan identitas).
# JENIS TIDAK PERNAH ikut berubah (SUSUT/TRIAL adalah nilai JENIS sah).

# Kolom identitas utk pencarian baris tujuan (harus sinkron dgn
# TRANSFER_IDENTITY_COLS di waste_anomaly/source_writer.py — writer
# memvalidasi ulang saat menulis: J.7/J.8).
_TR_IDENTITY_FIELDS = ("NAMA BARANG", "NAMA RESTO", "JENIS", "SATUAN",
                       "SOURCE DATA")
_TR_KET_COL = "KETERANGAN"

# v2.24.0 — sentinel opsi "SEMUA baris grup" di combo baris sumber
# TransferKetDialog (data item, BUKAN int — tidak pernah bentrok dgn
# nomor baris Excel fisik ≥2).
_ALL_ROWS_SENTINEL = "__ALL_ROWS__"

# v2.25.0 (P1-2) — placeholder pemetaan massal: combo KETERANGAN asal &
# tujuan MassTransferDialog MULAI dari placeholder, TIDAK terpilih
# otomatis (default berisiko: user tak menyadari SOURCE DATA sudah
# termapping). Data item sentinel membedakan placeholder dari nilai
# workbook asli yg kebetulan sama teksnya.
_PH_DATA = "__PLACEHOLDER__"
_PH_KET_ASAL = "(Pilih KETERANGAN asal)"
_PH_KET_TUJUAN = "(Pilih KETERANGAN tujuan)"


def _tr_norm(v) -> str:
    """Normalisasi teks utk pencocokan (strip + casefold + collapse)."""
    if v is None:
        return ""
    s = str(v)
    if s.lower() in ("nan", "none", "<na>"):
        return ""
    return " ".join(s.strip().casefold().split())


def _tr_df_row(df: "pd.DataFrame | None", src_row: int):
    """Cari baris df mentah dgn __SRC_ROW == src_row (return Series /
    None — baris tak terpetakan / df tak tersedia)."""
    if df is None or df.empty or SRC_ROW_COL not in df.columns:
        return None
    col = df[SRC_ROW_COL]
    if not pd.api.types.is_numeric_dtype(col):
        return None
    mask = col == int(src_row)
    if not mask.any():
        return None
    return df.loc[df.index[mask][0]]


def _tr_identity(df_row: "pd.Series") -> dict:
    """Nilai KANONIK kolom identitas dari satu baris df (teks asli
    workbook dipertahankan — normalisasi hanya utk MEMBANDINGKAN)."""
    out: dict[str, str] = {}
    for f in _TR_IDENTITY_FIELDS:
        v = df_row.get(f)
        out[f] = "" if v is None or v != v else str(v).strip()
    return out


def _tr_identity_norm(identity: dict) -> tuple:
    """Kunci identitas ternormalisasi (utk pencocokan)."""
    return tuple(_tr_norm(identity.get(f, "")) for f in _TR_IDENTITY_FIELDS)


def _tr_day_vals(df_row: "pd.Series") -> dict:
    """Nilai hari 1-31 satu baris df: {day_str: float} (kosong/NaN → 0)."""
    out: dict[str, float] = {}
    for d in range(1, 32):
        name = str(d)
        if name in df_row.index:
            v = df_row.get(name)
            try:
                out[name] = 0.0 if v is None or v != v else float(v)
            except (TypeError, ValueError):
                out[name] = 0.0
        else:
            out[name] = 0.0
    return out


def _tr_total(df_row: "pd.Series"):
    """Nilai TOTAL baris (None bila kosong/non-numerik)."""
    v = df_row.get("TOTAL")
    try:
        return None if v is None or v != v else float(v)
    except (TypeError, ValueError):
        return None


def _tr_candidates(df: "pd.DataFrame | None", identity: dict,
                   ket_tujuan_norm: str) -> list:
    """Cari baris df dgn identitas sama + KETERANGAN == tujuan.

    Kolom identitas yg ABSEN di df dikecualikan dr pencocokan (fallback
    jujur — df format lain). Return list nomor baris Excel (__SRC_ROW)
    urut naik. Kosong = baris tujuan belum ada (akan dibuat)."""
    if df is None or df.empty or _TR_KET_COL not in df.columns:
        return []
    ket_norm = df[_TR_KET_COL].map(_tr_norm)
    mask = ket_norm == ket_tujuan_norm
    for f in _TR_IDENTITY_FIELDS:
        if f not in df.columns:
            continue
        want = _tr_norm(identity.get(f, ""))
        col = df[f]
        if pd.api.types.is_numeric_dtype(col):
            field_norm = col.map(lambda x: "" if x is None or x != x
                                 else _tr_norm(x))
        else:
            field_norm = col.map(_tr_norm)
        mask &= field_norm == want
    if not mask.any():
        return []
    rows = df.loc[mask, SRC_ROW_COL] if SRC_ROW_COL in df.columns else []
    out: list[int] = []
    for v in rows:
        try:
            r = int(v)
        except (TypeError, ValueError):
            continue
        out.append(r)
    return sorted(set(out))


def _tr_ket_options(df: "pd.DataFrame | None",
                    exclude_norm: str) -> list:
    """Daftar KETERANGAN unik kanonik (frekuensi turun) — nilai asal
    dikecualikan (J.1: asal ≠ tujuan). Dipakai combo tujuan dialog."""
    if df is None or df.empty or _TR_KET_COL not in df.columns:
        return []
    col = df[_TR_KET_COL]
    counts: "OrderedDict[str, int]" = OrderedDict()
    for v in col:
        s = "" if v is None or v != v else str(v).strip()
        if not s or s.lower() == "nan":
            continue
        counts[s] = counts.get(s, 0) + 1
    opts = [k for k in counts if _tr_norm(k) != exclude_norm]
    # urut frekuensi turun lalu abjad (stabil & prediktabel)
    opts.sort(key=lambda k: (-counts[k], k.casefold()))
    return opts


def _tr_fmt_num(v) -> str:
    try:
        f = float(v)
    except (TypeError, ValueError):
        return str(v) if v is not None else ""
    if f.is_integer():
        return str(int(f))
    return f"{f:.2f}"


def _tr_unique_values(df: "pd.DataFrame | None", col: str,
                      limit: int = 0) -> list[str]:
    """v2.24.0 — nilai unik KANONIK kolom (frekuensi turun, lalu abjad).
    Nilai kosong/NaN dikecualikan. limit > 0 → potong daftar."""
    if df is None or df.empty or col not in df.columns:
        return []
    counts: "OrderedDict[str, int]" = OrderedDict()
    for v in df[col]:
        s = "" if v is None or v != v else str(v).strip()
        if not s or s.lower() == "nan":
            continue
        counts[s] = counts.get(s, 0) + 1
    opts = list(counts)
    opts.sort(key=lambda k: (-counts[k], k.casefold()))
    return opts[:limit] if limit > 0 else opts


def _tr_ket_options_for_sd(df: "pd.DataFrame | None", sd_norm: str,
                           exclude_norm: str = "") -> list[str]:
    """v2.24.0 — KETERANGAN unik khusus SATU SOURCE DATA (massal).

    Pemetaan massal hanya menawarkan asal yg BENAR-BENAR muncul di
    SOURCE DATA tsb (nilai workbook nyata — bukan tebakan), tujuan =
    kategori lain di SOURCE DATA yg sama."""
    if df is None or df.empty or _TR_KET_COL not in df.columns \
            or "SOURCE DATA" not in df.columns:
        return []
    sd_col = df["SOURCE DATA"]
    ket_col = df[_TR_KET_COL]
    counts: "OrderedDict[str, int]" = OrderedDict()
    for sd, ket in zip(sd_col, ket_col):
        if _tr_norm(sd) != sd_norm:
            continue
        s = "" if ket is None or ket != ket else str(ket).strip()
        if not s or s.lower() == "nan":
            continue
        counts[s] = counts.get(s, 0) + 1
    opts = [k for k in counts if _tr_norm(k) != exclude_norm]
    opts.sort(key=lambda k: (-counts[k], k.casefold()))
    return opts


def build_mass_transfer_plan(
    df: "pd.DataFrame | None", src_path: str,
    mappings: "list[dict] | tuple[dict, ...]",
    filters: "dict | None" = None,
    day_mode: str = "auto",
    day_sel: "set[str] | list[str] | tuple[str, ...] | None" = None,
) -> dict:
    """v2.25.0 — hitung RENCANA Pindah Keterangan Massal (spec B/C).

    PURE (tanpa Qt — dipakai MassTransferDialog & test regression):
      mappings : [{"source_data": str, "ket_asal": str,
                   "ket_tujuan": str}, ...] — satu per SOURCE DATA
                   terpilih (pemetaan bisa BEDA per SOURCE DATA; nama
                   SOURCE DATA TIDAK pernah dibuat/dipecah — nilai
                   sebenarnya workbook).
      filters  : {"jenis": str|None, "barang": str|None,
                  "resto": str|None, "ket_asal": str|None} — None/kosong
                  = seluruh nilai kriteria (spec B.3).
      day_mode : "auto" = semua hari bernilai > 0 PER BARIS (default
                  spec B.4); "manual" = hanya hari di day_sel.
      day_sel  : hari terpilih (mode manual).

    Mekanisme (spec B.5 — identitas per transfer):
      NAMA BARANG × NAMA RESTO × JENIS × SATUAN × SOURCE DATA tetap —
      hanya KETERANGAN membedakan asal↔tujuan. WASTE BAHAN tidak
      pernah dipasangkan dgn baris PACKAGING (SOURCE DATA bagian
      identitas). Tiap baris Excel membawa nilai AKTUALNYA sendiri.

    Target (spec D.8): 1 kandidat → target_row + target_vals preview
    (J.8); 0 kandidat → baris tujuan baru (target_row=None); >1
    kandidat → AMBIGU — DILEWATI + dilaporkan (tidak pernah dipilih
    acak / digabung diam-diam).

    v2.25.0 (audit performa & satuan):
      - Indeks & nilai hari dibangun SATU pass vektor per kolom
        (bukan per-baris `.at`): 100.000 baris ±0,5s (dulu ±4,7s —
        Python loop per baris df). Kontrak output & pesan error
        IDENTIK (regresi test lama tetap hijau).
      - stats["total_by_unit"] : {SATUAN: total} — agregasi NILAI
        DIPISAH per SATUAN (GR/KG/PCS tak pernah dijumlah jadi satu
        angka menyesatkan); stats["n_no_unit"] menghitung entry tanpa
        satuan ("Tanpa Satuan"). stats["total_value"] (legacy v2.24.0)
        tetap ada utk kompatibilitas kontrak lama.
      - entry membawa "satuan"; skipped/ambiguous membawa identitas
        (barang/resto/satuan) supaya preview & ekspor jujur per baris.

    Return {"entries": [entry staging op='transfer' per BARIS SUMBER],
    "ambiguous": [{sd, ket_asal, ket_tujuan, src_row, candidates,
    barang, resto, satuan}], "skipped": [{sd, src_row, alasan,
    barang, resto, satuan}], "stats": {...}, "error": str|None}.
    Entri kontrak TransferKetDialog (op/source/src_rows/ket_asal/
    ket_tujuan/days/target_row/target_vals/label/jenis/barang/resto/
    keterangan/source_data/satuan)."""
    out: dict = {
        "entries": [], "ambiguous": [], "skipped": [],
        "stats": {
            "n_mappings": 0, "n_src_rows": 0, "n_transfers": 0,
            "n_tgt_existing": 0, "n_tgt_new": 0, "n_ambiguous": 0,
            "n_days": 0, "total_value": 0.0, "n_skipped_no_value": 0,
            "n_matched_rows": 0, "total_by_unit": {}, "n_no_unit": 0,
        },
        "error": None,
    }
    if df is None or df.empty or SRC_ROW_COL not in df.columns \
            or "SOURCE DATA" not in df.columns \
            or _TR_KET_COL not in df.columns:
        out["error"] = ("Dataset tidak punya kolom SOURCE DATA / "
                        "KETERANGAN / __SRC_ROW — jalankan ulang pipeline "
                        "sebelum Pindah Keterangan Massal.")
        return out
    for f in _TR_IDENTITY_FIELDS:
        if f not in df.columns:
            out["error"] = (f"Kolom identitas '{f}' tidak ada di dataset — "
                            f"transfer tidak bisa memasangkan baris tujuan.")
            return out
    filters = dict(filters or {})
    day_sel = {str(d) for d in (day_sel or set())}
    # Dedup mapping (norm) — mapping ganda dari dialog = dihitung sekali.
    seen_map: set[tuple[str, str, str]] = set()
    maps: list[dict] = []
    for m in mappings or []:
        sd = str(m.get("source_data") or "").strip()
        ka = str(m.get("ket_asal") or "").strip()
        kt = str(m.get("ket_tujuan") or "").strip()
        if not sd or not ka or not kt:
            continue
        if _tr_norm(ka) == _tr_norm(kt):
            continue  # J.1 — asal = tujuan ditolak senyap di sini
            # (dialog memblokir; di sini defensif utk pemanggil test).
        key = (_tr_norm(sd), _tr_norm(ka), _tr_norm(kt))
        if key in seen_map:
            continue
        seen_map.add(key)
        maps.append({"source_data": sd, "ket_asal": ka, "ket_tujuan": kt,
                     "sd_norm": key[0], "ka_norm": key[1],
                     "kt_norm": key[2]})
    if not maps:
        out["error"] = ("Tidak ada pemetaan valid (SOURCE DATA terpilih + "
                        "KETERANGAN asal + tujuan).")
        return out
    out["stats"]["n_mappings"] = len(maps)

    # ------------------------------------------------------------------
    # v2.25.0 — pra-hitung VEKTOR per kolom (sekali, O(n) vektor pandas):
    # 100k baris ±0,1-0,3s per kolom vs ±1s per-baris `.at` lama.
    # ------------------------------------------------------------------
    n = len(df)
    sd_list = df["SOURCE DATA"].map(_tr_norm).tolist()
    ket_list = df[_TR_KET_COL].map(_tr_norm).tolist()
    ident_lists = [df[f].map(_tr_norm).tolist()
                   for f in _TR_IDENTITY_FIELDS]
    # Nilai KANONIK identitas (teks workbook asli — utk label entry).
    raw_lists: dict[str, list] = {}
    for f in _TR_IDENTITY_FIELDS:
        col = df[f]
        raw_lists[f] = ["" if v is None or v != v else str(v).strip()
                        for v in col.tolist()]
    # Nilai hari 1-31 (kolom str(d) yg ADA di df; kolom absen = 0 —
    # konvensi _tr_day_vals lama) — matrix n × 31 float.
    day_cols = [str(d) for d in range(1, 32) if str(d) in df.columns]
    day_pos = {d: i for i, d in enumerate(day_cols)}
    if day_cols:
        day_mat = (df[day_cols].apply(pd.to_numeric, errors="coerce")
                   .fillna(0.0).to_numpy(dtype="float64"))
    else:
        day_mat = None  # dataset tanpa kolom hari = semua nilai 0
    # __SRC_ROW numerik (coerce — invalid jadi NaN, dilaporkan jujur).
    src_num = pd.to_numeric(df[SRC_ROW_COL], errors="coerce").tolist()

    # Indeks identitas × KETERANGAN → [__SRC_ROW] + posisi baris df —
    # SATU pass O(n) (v2.25.0: loop list Python, bukan `.at` per baris;
    # dedup __SRC_ROW: baris PERTAMA menang — doktrin v2.24.1 fix #4).
    ident_index: dict[tuple, list[int]] = {}
    pos_by_row: dict[int, int] = {}
    identity_by_row: dict[int, tuple] = {}
    for pos in range(n):
        r_f = src_num[pos]
        if r_f is None or r_f != r_f:
            continue
        r = int(r_f)
        if r in pos_by_row:
            continue  # __SRC_ROW duplikat (anomali loader) — pertama menang
        pos_by_row[r] = pos
        ket_n = ket_list[pos]
        identity_by_row[r] = tuple(lst[pos] for lst in ident_lists)
        if ket_n:
            ident_index.setdefault(
                (identity_by_row[r], ket_n), []).append(r)

    # Baris sumber per mapping: SATU pass pengelompokan (mask vektor lama
    # per mapping = O(n × jumlah mapping); ini O(n) total + filter di
    # list posisi — urutan ENTRIES tetap mapping-major lalu urutan baris
    # (kontrak v2.24.0: `for m in maps: for lbl in df.index[mask]`).
    want_keys = {(m["sd_norm"], m["ka_norm"]) for m in maps}
    matched: dict[tuple[str, str], list[int]] = {}
    for pos in range(n):
        key = (sd_list[pos], ket_list[pos])
        if key in want_keys:
            matched.setdefault(key, []).append(pos)
    flt_jenis = _tr_norm(filters.get("jenis") or "")
    flt_barang = _tr_norm(filters.get("barang") or "")
    flt_resto = _tr_norm(filters.get("resto") or "")
    flt_ket = _tr_norm(filters.get("ket_asal") or "")

    def _idn(pos: int) -> dict:
        return {f: raw_lists[f][pos] for f in _TR_IDENTITY_FIELDS}

    def _day_vals(pos: int) -> dict:
        """Nilai hari > 0 satu baris (pos) — {day_str: float}."""
        if day_mat is None:
            return {}
        vals = day_mat[pos]
        return {d: float(vals[day_pos[d]])
                for d in day_cols if vals[day_pos[d]] > 0}

    def _tgt_old_vals(tgt_row: int, days: dict) -> dict:
        """Nilai hari TUJUAN saat ini (basis preview J.8)."""
        tpos = pos_by_row.get(tgt_row)
        if tpos is None or day_mat is None:
            return {d: 0.0 for d in days}
        vals = day_mat[tpos]
        return {d: (float(vals[day_pos[d]]) if d in day_pos else 0.0)
                for d in days}

    def _add_unit_total(satuan: str, value: float) -> None:
        """Agregasi nilai PER SATUAN (GR/KG/PCS tak pernah dijumlah)."""
        key = _tr_norm(satuan).upper()
        if not key:
            out["stats"]["n_no_unit"] += 1
            key = "(tanpa satuan)"
        out["stats"]["total_by_unit"][key] = (
            out["stats"]["total_by_unit"].get(key, 0.0) + float(value))

    # v2.24.1 (audit fix #4): __SRC_ROW duplikat di dataset (anomali
    # loader / merge) DEDUP — baris PERTAMA menang. Tanpa dedup, dua
    # baris df ber-__SRC_ROW sama menghasilkan DUA entry ber-src_rows
    # identik → nilai sumber dihitung 2× di preview.
    seen_src_rows: set[int] = set()
    for m in maps:
        sd_n = m["sd_norm"]
        ka_n = m["ka_norm"]
        poss = matched.get((sd_n, ka_n), [])
        kept = 0  # n_matched_rows: baris yg lolos mapping + SEMUA filter
        for pos in poss:
            if flt_jenis and ident_lists[2][pos] != flt_jenis:
                continue
            if flt_barang and ident_lists[0][pos] != flt_barang:
                continue
            if flt_resto and ident_lists[1][pos] != flt_resto:
                continue
            if flt_ket and ket_list[pos] != flt_ket:
                # Filter KETERANGAN asal global (spec B.3) — hanya baris
                # asal yg cocok filter (mapping asal SUDAH menyaring; ini
                # mempersempit lagi bila user memilih nilai spesifik).
                continue
            kept += 1
            r_f = src_num[pos]
            if r_f is None or r_f != r_f:
                out["skipped"].append({
                    "sd": m["source_data"], "src_row": None,
                    "barang": raw_lists["NAMA BARANG"][pos],
                    "resto": raw_lists["NAMA RESTO"][pos],
                    "satuan": raw_lists["SATUAN"][pos],
                    "alasan": "__SRC_ROW tidak valid"})
                continue
            r = int(r_f)
            if r in seen_src_rows:
                # v2.24.1 (audit fix #4) — duplikat __SRC_ROW: baris
                # pertama sudah diproses; duplikat TIDAK membuat entry
                # ganda.
                out["skipped"].append({
                    "sd": m["source_data"], "src_row": r,
                    "barang": raw_lists["NAMA BARANG"][pos],
                    "resto": raw_lists["NAMA RESTO"][pos],
                    "satuan": raw_lists["SATUAN"][pos],
                    "alasan": "__SRC_ROW duplikat di dataset — baris "
                              "pertama menang"})
                continue
            ident = identity_by_row.get(r)
            if ident is None:
                out["skipped"].append({
                    "sd": m["source_data"], "src_row": r,
                    "barang": raw_lists["NAMA BARANG"][pos],
                    "resto": raw_lists["NAMA RESTO"][pos],
                    "satuan": raw_lists["SATUAN"][pos],
                    "alasan": "identitas tidak terpetakan"})
                continue
            seen_src_rows.add(r)
            days = _day_vals(pos)
            if day_mode == "manual":
                days = {d: v for d, v in days.items() if d in day_sel}
            if not days:
                out["stats"]["n_skipped_no_value"] += 1
                out["skipped"].append({
                    "sd": m["source_data"], "src_row": r,
                    "barang": raw_lists["NAMA BARANG"][pos],
                    "resto": raw_lists["NAMA RESTO"][pos],
                    "satuan": raw_lists["SATUAN"][pos],
                    "alasan": "tidak ada nilai > 0 pada hari terpilih"})
                continue
            out["stats"]["n_src_rows"] += 1
            # Baris tujuan: identitas SAMA (SOURCE DATA termasuk — WASTE
            # BAHAN tidak pernah bercampur dgn PACKAGING) + KETERANGAN
            # tujuan (spec D.8: >1 kandidat = ambigu, DILEWATI).
            cands = ident_index.get((ident, m["kt_norm"]), [])
            if len(cands) > 1:
                out["ambiguous"].append({
                    "sd": m["source_data"], "ket_asal": m["ket_asal"],
                    "ket_tujuan": m["ket_tujuan"], "src_row": r,
                    "candidates": list(cands),
                    "barang": raw_lists["NAMA BARANG"][pos],
                    "resto": raw_lists["NAMA RESTO"][pos],
                    "satuan": raw_lists["SATUAN"][pos]})
                out["stats"]["n_ambiguous"] += 1
                continue
            tgt_row = cands[0] if cands else None
            tgt_days = _tgt_old_vals(tgt_row, days)
            idn = _idn(pos)
            out["entries"].append({
                "op": "transfer",
                "source": str(src_path),
                "src_rows": [int(r)],
                "ket_asal": m["ket_asal"],
                "ket_tujuan": m["ket_tujuan"],
                "days": {d: float(v) for d, v in days.items()},
                "target_row": (int(tgt_row) if tgt_row is not None
                               else None),
                "target_vals": {d: float(v) for d, v in tgt_days.items()},
                "label": " · ".join(p for p in (
                    m["ket_asal"], idn.get("NAMA BARANG", ""),
                    idn.get("NAMA RESTO", "")) if p),
                "jenis": idn.get("JENIS", ""),
                "barang": idn.get("NAMA BARANG", ""),
                "resto": idn.get("NAMA RESTO", ""),
                "keterangan": m["ket_asal"],
                "source_data": m["source_data"],
                "satuan": idn.get("SATUAN", ""),
            })
            out["stats"]["n_transfers"] += 1
            out["stats"]["n_days"] += len(days)
            out["stats"]["total_value"] += float(sum(days.values()))
            _add_unit_total(idn.get("SATUAN", ""), sum(days.values()))
            if tgt_row is not None:
                out["stats"]["n_tgt_existing"] += 1
            else:
                out["stats"]["n_tgt_new"] += 1
        out["stats"]["n_matched_rows"] += kept
    return out


def _fmt_unit_totals(stats: dict) -> str:
    """v2.25.0 — ringkas agregasi per SATUAN utk label/konfirmasi.

    Contoh: "GR 247 · KG 3 · PCS 20 · Tanpa Satuan 5". Kunci
    "(tanpa satuan)" ditampilkan sbg "Tanpa Satuan" (konvensi tampilan,
    nilai asli TIDAK diubah/dikonversi)."""
    parts = []
    for unit, total in sorted(stats.get("total_by_unit", {}).items(),
                               key=lambda kv: (-kv[1], kv[0])):
        label = ("Tanpa Satuan" if unit == "(tanpa satuan)" else unit)
        parts.append(f"{label} {total:g}")
    return " · ".join(parts) if parts else "0"


# Kolom ekspor preview lengkap (spec §9 — 18 kolom wajib + Status).
_EXPORT_COLS = (
    "No", "Status", "SOURCE DATA", "JENIS", "NAMA BARANG", "NAMA RESTO",
    "SATUAN", "KETERANGAN ASAL", "KETERANGAN TUJUAN", "BARIS SUMBER",
    "BARIS TUJUAN", "STATUS TUJUAN", "HARI DIPINDAHKAN",
    "NILAI DIPINDAHKAN", "SUMBER SEBELUM", "SUMBER SESUDAH",
    "TUJUAN SEBELUM", "TUJUAN SESUDAH", "ALASAN DILEWATI/AMBIGU",
)
_EXPORT_VALUE_COL_IDX = 14  # 1-based kolom "NILAI DIPINDAHKAN"


def _days_text(days: dict) -> str:
    """'h7=255; h8=100' (urut hari) — kompak utk sel ekspor/preview."""
    return "; ".join(f"h{d}={_tr_fmt_num(v)}"
                     for d, v in sorted(days.items(), key=lambda kv: int(kv[0]))
                     )


def export_mass_transfer_preview(plan: dict, out_path: str) -> dict:
    """v2.25.0 — ekspor PREVIEW LENGKAP Pindah Keterangan Massal ke xlsx.

    Menulis SELURUH rencana (bukan cap 300 baris tampilan): entry SIAP +
    baris AMBIGU + baris DILEWATI dgn status & alasan masing-masing, nilai
    sebelum/sesudah per hari (sumber → 0; tujuan = lama + dipindah — spec
    §8), nomor baris Excel sumber & tujuan, penanda tujuan BARU.

    Sheet 2 "Ringkasan": cakupan (jumlah rencana/ambigu/dilewati/tujuan
    baru) + agregasi nilai PER SATUAN (spec §7 — GR/KG/PCS terpisah,
    tidak ada penjumlahan lintas satuan menyesatkan).

    Format: header tebal + fill, freeze header, auto filter, lebar kolom,
    format numerik konsisten. File BARU — staging & workbook SUMBER tidak
    tersentuh. Return {"rows": n, "path": str, "units": {...}}.

    Raise ValueError bila plan kosong/tak valid."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as _xl_col

    if not isinstance(plan, dict) or plan.get("error"):
        raise ValueError(
            "Rencana transfer tidak valid — hitung ulang preview sebelum "
            "mengekspor.")
    entries = plan.get("entries") or []
    ambiguous = plan.get("ambiguous") or []
    skipped = plan.get("skipped") or []
    n_rows = len(entries) + len(ambiguous) + len(skipped)
    if not n_rows:
        raise ValueError(
            "Tidak ada baris rencana utk diekspor (0 transfer, 0 ambigu, "
            "0 dilewati).")

    wb = Workbook()
    ws = wb.active
    ws.title = "Preview Pindah Keterangan"
    ws.append(list(_EXPORT_COLS))
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="0F766E")
    for c in range(1, len(_EXPORT_COLS) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = head_font
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    def _row_for_entry(no: int, e: dict) -> list:
        days = e.get("days") or {}
        tgt_vals = e.get("target_vals") or {}
        moved = float(sum(days.values()))
        tgt_new = e.get("target_row") is None
        return [
            no, "Siap", e.get("source_data", ""), e.get("jenis", ""),
            e.get("barang", ""), e.get("resto", ""),
            e.get("satuan", "") or "Tanpa Satuan",
            e.get("ket_asal", ""), e.get("ket_tujuan", ""),
            e.get("src_rows", [None])[0],
            ("—" if tgt_new else e.get("target_row")),
            ("BARU" if tgt_new else "EXISTING"),
            ", ".join(sorted(days, key=int)),
            moved,
            _days_text(days),
            _days_text({d: 0.0 for d in days}),
            _days_text(tgt_vals),
            _days_text({d: float(tgt_vals.get(d, 0.0)) + float(v)
                        for d, v in days.items()}),
            "",
        ]

    no = 0
    for e in entries:
        no += 1
        ws.append(_row_for_entry(no, e))
    for a in ambiguous:
        no += 1
        cands = a.get("candidates") or []
        ws.append([
            no, "Ambigu", a.get("sd", ""), "", a.get("barang", ""),
            a.get("resto", ""), a.get("satuan", "") or "Tanpa Satuan",
            a.get("ket_asal", ""), a.get("ket_tujuan", ""),
            a.get("src_row"), "—", "—",
            "", 0, "", "", "", "",
            (f"AMBIGU — {len(cands)} baris tujuan cocok identitas: "
             + ", ".join(f"#{c}" for c in cands[:12])
             + (f" (+{len(cands) - 12} lainnya)" if len(cands) > 12 else "")
             + " — pilih manual via pop-up Pindah Keterangan."),
        ])
    for s in skipped:
        no += 1
        ws.append([
            no, "Dilewati", s.get("sd", ""), "", s.get("barang", ""),
            s.get("resto", ""), s.get("satuan", "") or "Tanpa Satuan",
            "", "", s.get("src_row"), "—", "—", "", 0,
            "", "", "", "", str(s.get("alasan", "")),
        ])

    last = _xl_col(len(_EXPORT_COLS))
    ws.auto_filter.ref = f"A1:{last}{n_rows + 1}"
    ws.freeze_panes = "A2"
    # Lebar kolom nyaman dibaca (kolom teks panjang lebih lebar).
    widths = (6, 10, 26, 10, 26, 16, 10, 18, 18, 12, 12, 11, 18, 16,
              30, 30, 30, 30, 42)
    for i, w in enumerate(widths[:len(_EXPORT_COLS)], start=1):
        ws.column_dimensions[_xl_col(i)].width = w
    # Format numerik konsisten kolom NILAI DIPINDAHKAN.
    for r in range(2, n_rows + 2):
        ws.cell(row=r, column=_EXPORT_VALUE_COL_IDX).number_format = \
            "#,##0.##"

    # ---------------- Sheet 2: Ringkasan (cakupan + per SATUAN) ----------------
    st = plan.get("stats") or {}
    sm = wb.create_sheet("Ringkasan")
    sm.append(["Ringkasan Preview Pindah Keterangan Massal"])
    sm["A1"].font = Font(bold=True, size=12)
    sm.append([])
    sm.append(["Jumlah rencana transfer (Siap)", st.get("n_transfers", 0)])
    sm.append(["Baris tujuan existing", st.get("n_tgt_existing", 0)])
    sm.append(["Baris tujuan BARU", st.get("n_tgt_new", 0)])
    sm.append(["Baris AMBIGU (dilewati)", st.get("n_ambiguous", 0)])
    sm.append(["Baris DILEWATI", len(skipped)])
    sm.append(["Hari nilai dipindah", st.get("n_days", 0)])
    sm.append(["Baris sumber ditemukan", st.get("n_matched_rows", 0)])
    sm.append([])
    sm.append(["Agregasi nilai PER SATUAN (tidak dijumlah lintas satuan)"])
    sm["A" + str(sm.max_row)].font = Font(bold=True)
    sm.append(["SATUAN", "Total nilai dipindahkan", "Jumlah entry"])
    units = st.get("total_by_unit") or {}
    n_no_unit = st.get("n_no_unit", 0)
    for unit, total in sorted(units.items(),
                              key=lambda kv: (-kv[1], kv[0])):
        label = ("Tanpa Satuan" if unit == "(tanpa satuan)" else unit)
        n_e = sum(1 for e in entries
                  if ((_tr_norm(e.get("satuan", "")).upper() or
                       "(tanpa satuan)") == unit))
        sm.append([label, float(total), n_e])
    if not units:
        sm.append(["(tidak ada nilai)", 0.0, 0])
    for r in range(3, sm.max_row + 1):
        sm.cell(row=r, column=2).number_format = "#,##0.##"
    sm.column_dimensions["A"].width = 44
    sm.column_dimensions["B"].width = 22
    sm.column_dimensions["C"].width = 14

    wb.save(out_path)
    return {"rows": n_rows, "path": str(out_path),
            "units": dict(units), "n_no_unit": n_no_unit}


class TransferKetDialog(QDialog):
    """v2.23.0 — dialog PINDAH KETERANGAN dari pop-up detail tab Anomali.

    Alur (spec E):
      1. Info barang/resto/JENIS(asal — TIDAK berubah)/SATUAN/SOURCE DATA.
      2. Grup multi-baris → pilih SATU baris sumber (nilai per-baris
         ditampilkan — baris grup menampilkan JUMLAH anggota).
      3. Pilih KETERANGAN tujuan (nilai unik kanonik workbook).
      4. Pilih hari yg dipindahkan (hanya hari bernilai > 0 — spec E.5;
         nilai PENUH sel dipindah, BUKAN input ulang — spec E.6).
      5. Preview: nilai sumber, nilai tujuan saat ini, hasil sesudah
         (= tujuan lama + dipindah — spec C.2: JANGAN menimpa).
      6. >1 baris tujuan cocok → daftar nomor baris + pilih eksplisit
         (spec D.8); 0 kandidat → "baris tujuan baru akan dibuat".
      7. OK → entry staging op='transfer' ke tab Update nilai (BELUM
         ditulis ke Excel — ditulis saat "Proses semua" — spec E.9).

    Validasi konflik J.7/J.8 (nilai berubah sejak staging) dijalankan
    ULANG oleh writer saat penulisan — preview di sini hanya estimasi
    berbasis dataset dimuat (bisa usang)."""

    def __init__(self, ctx: AppContext, rec: "pd.Series",
                 src_rows: list[int], src_path: str,
                 parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._ctx = ctx
        self._rec = rec
        self._src_rows = [int(r) for r in src_rows]
        self._src_path = str(src_path)
        self.entry: dict | None = None  # diisi saat OK (jalur tunggal)
        # v2.24.0 — mode SEMUA baris grup: SATU entry PER BARIS (kontrak
        # sama dgn MassTransferDialog; dipakai _on_transfer_ket utk
        # add_update / add_updates_many).
        self.entries: list[dict] = []
        self.skipped_ambiguous = 0
        # v2.24.0 — init state awal: sinyal combo ber-DI-EMIT saat
        # addItems/clear (PySide6) mencapai handler SEBELUM _on_src_
        # changed pertama — tanpa init ini, AttributeError tersapu
        # Qt ke stderr (noise) & state parsial.
        self._identity: dict = {}
        self._src_days: dict = {}
        self._target_days: dict = {}
        self._day_checks: dict = {}
        self._ket_tujuan = ""
        self.setWindowTitle("Pindah Keterangan — transfer nilai antar kategori")
        self.setModal(True)
        self.setMinimumWidth(560)
        self._build_ui()

    # ----------------------------------------------------------------
    # UI
    # ----------------------------------------------------------------
    def _build_ui(self) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(8)

        intro = QLabel(
            "Pindahkan NILAI hari dari KETERANGAN asal ke KETERANGAN "
            "tujuan (identitas barang·resto·JENIS·satuan·source data "
            "SAMA).\nBaris asal: nilai terpilih → 0. Baris tujuan: "
            "nilai LAMA + dipindah (tidak ditimpa).\nJENIS / SATUAN / "
            "SOURCE DATA / NAMA BARANG / RESTO TIDAK berubah.", self)
        intro.setWordWrap(True)
        intro.setStyleSheet("color:#475569;")
        lay.addWidget(intro)

        df = self._ctx.df
        if df is None or df.empty or SRC_ROW_COL not in df.columns:
            err = QLabel(
                "Dataset tidak punya mapping baris Excel (__SRC_ROW) — "
                "jalankan ulang pipeline (tab Pipeline → Mulai) supaya "
                "transfer bisa mengenali baris sumber/tujuan.", self)
            err.setWordWrap(True)
            err.setStyleSheet("color:#dc2626;")
            lay.addWidget(err)
            btns = QWidget(self)
            bl = QHBoxLayout(btns)
            bl.setContentsMargins(0, 0, 0, 0)
            close = QPushButton("Tutup", btns)
            close.clicked.connect(self.reject)
            bl.addWidget(close)
            lay.addWidget(btns)
            self._cannot_proceed = True
            return
        self._cannot_proceed = False

        # --- Baris sumber (grup multi-anggota → WAJIB pilih satu) ---
        self._src_combo: QComboBox | None = None
        self._all_mode = False  # v2.24.0 — "SEMUA baris grup" aktif?
        if len(self._src_rows) > 1:
            src_lbl = QLabel(
                f"Grup ini punya {len(self._src_rows)} baris sumber — "
                f"pilih baris ASAL (nilai per-baris tertera), atau SEMUA "
                f"baris (v2.24.0 — tiap baris dipindah TERPISAH):", self)
            src_lbl.setWordWrap(True)
            lay.addWidget(src_lbl)
            self._src_combo = QComboBox(self)
            # v2.24.0 — opsi "SEMUA baris grup" (spec A utk transfer):
            # seluruh anggota dipindah sekaligus, masing-masing sbg entry
            # staging sendiri (nilai & baris tujuan PER BARIS).
            self._src_combo.addItem(
                f"▸ SEMUA {len(self._src_rows)} BARIS GRUP "
                f"(dipindah masing-masing terpisah)", _ALL_ROWS_SENTINEL)
            for r in self._src_rows:
                row = _tr_df_row(df, r)
                if row is None:
                    self._src_combo.addItem(f"Baris Excel #{r}", r)
                    continue
                days = _tr_day_vals(row)
                pos_days = [f"h{d}={_tr_fmt_num(v)}"
                            for d, v in sorted(days.items(), key=lambda kv: int(kv[0]))
                            if v > 0]
                total = _tr_total(row)
                tot_txt = (f" · TOTAL {_tr_fmt_num(total)}"
                           if total is not None else "")
                self._src_combo.addItem(
                    f"Baris Excel #{r}{tot_txt} — {', '.join(pos_days[:8])}"
                    + (" …" if len(pos_days) > 8 else ""), r)
            self._src_combo.currentIndexChanged.connect(self._on_src_changed)
            lay.addWidget(self._src_combo)
        self._src_row = self._src_rows[0]

        # --- Identitas baris sumber (read-only) ---
        idn_box = QWidget(self)
        idn = QFormLayout(idn_box)
        idn.setContentsMargins(0, 0, 0, 0)
        idn.setSpacing(3)
        self._lbl_barang = QLabel("", idn_box)
        self._lbl_resto = QLabel("", idn_box)
        self._lbl_jenis = QLabel("", idn_box)  # + catatan TIDAK berubah
        self._lbl_satuan = QLabel("", idn_box)
        self._lbl_source = QLabel("", idn_box)
        self._lbl_ket_asal = QLabel("", idn_box)
        self._lbl_ket_asal.setStyleSheet("font-weight:700; color:#0f766e;")
        for label, w in (("Barang", self._lbl_barang),
                         ("Resto", self._lbl_resto),
                         ("JENIS (tidak berubah)", self._lbl_jenis),
                         ("Satuan", self._lbl_satuan),
                         ("Source data", self._lbl_source),
                         ("KETERANGAN asal", self._lbl_ket_asal)):
            k = QLabel(f"{label}:", idn_box)
            k.setStyleSheet("color:#64748b;")
            w.setStyleSheet("font-weight:600;")
            idn.addRow(k, w)
        lay.addWidget(idn_box)

        # --- KETERANGAN tujuan ---
        tgt_lbl = QLabel("KETERANGAN tujuan (pilih kategori):", self)
        lay.addWidget(tgt_lbl)
        self._tgt_combo = QComboBox(self)
        self._tgt_combo.currentIndexChanged.connect(self._on_tgt_changed)
        lay.addWidget(self._tgt_combo)

        # --- Info baris tujuan ---
        self._tgt_info = QLabel("", self)
        self._tgt_info.setWordWrap(True)
        lay.addWidget(self._tgt_info)
        self._tgt_row_combo: QComboBox | None = None

        # --- Pilihan hari (hanya bernilai > 0) ---
        self._days_title = QLabel("", self)
        lay.addWidget(self._days_title)
        self._days_host = QWidget(self)
        self._days_grid = QGridLayout(self._days_host)
        self._days_grid.setContentsMargins(0, 0, 0, 0)
        self._days_grid.setSpacing(4)
        lay.addWidget(self._days_host)
        self._day_checks: dict[str, QCheckBox] = {}

        # --- Preview hasil transfer ---
        prev_title = QLabel("Preview hasil transfer (sebelum ditulis):",
                            self)
        prev_title.setStyleSheet("font-weight:700;")
        lay.addWidget(prev_title)
        self._preview = QTableWidget(0, 4, self)
        self._preview.setHorizontalHeaderLabels(
            ["Hari", "Sumber (→ 0)", "Tujuan sebelum", "Tujuan sesudah"])
        ph = self._preview.horizontalHeader()
        ph.setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self._preview.setEditTriggers(
            QTableWidget.EditTrigger.NoEditTriggers)
        self._preview.verticalHeader().setVisible(False)
        self._preview.setMaximumHeight(150)
        lay.addWidget(self._preview)

        # --- Tombol ---
        btns = QWidget(self)
        bl = QHBoxLayout(btns)
        bl.setContentsMargins(0, 0, 0, 0)
        self._btn_ok = QPushButton("➡ Tampung ke tab Update nilai", btns)
        self._btn_ok.setStyleSheet(
            "QPushButton { background:#0f766e; color:white; "
            "font-weight:700; border:none; padding:8px 14px; "
            "border-radius:5px; }"
            "QPushButton:hover { background:#115e59; }"
            "QPushButton:disabled { background:#cbd5e1; color:#94a3b8; }")
        self._btn_ok.setToolTip(
            "Tampung operasi transfer ke daftar staging (tab Update "
            "nilai).\nBELUM ditulis ke file Excel — kumpulkan operasi "
            "lain, lalu klik 'Proses semua ke file Excel'.\nSaat "
            "diproses: nilai sumber → 0, nilai tujuan = lama + "
            "dipindah, TOTAL dihitung ulang, ditulis & diverifikasi.")
        self._btn_ok.clicked.connect(self._on_ok)
        bl.addWidget(self._btn_ok)
        cancel = QPushButton("Batal", btns)
        cancel.clicked.connect(self.reject)
        bl.addWidget(cancel)
        lay.addWidget(btns)

        self._refresh_static()
        self._on_src_changed()

    # ----------------------------------------------------------------
    # Data & refresh
    # ----------------------------------------------------------------
    def _df_row(self, src_row: int):
        return _tr_df_row(self._ctx.df, src_row)

    def _refresh_static(self) -> None:
        """Isi combo KETERANGAN tujuan (sekali — nilai asal dikecualikan)."""
        df_row = self._df_row(self._src_row)
        ket_asal = (str(df_row.get(_TR_KET_COL)).strip()
                    if df_row is not None else "")
        self._ket_asal = ket_asal
        opts = _tr_ket_options(self._ctx.df, _tr_norm(ket_asal))
        self._tgt_combo.clear()
        self._tgt_combo.addItems(opts)
        if opts:
            self._tgt_combo.setCurrentIndex(0)
        else:
            self._tgt_info.setText(
                "Tidak ada kategori lain ditemukan di kolom KETERANGAN "
                "dataset ini.")

    def _on_src_changed(self, *_a) -> None:
        """Baris sumber berganti → identitas + hari + tujuan + preview."""
        if self._cannot_proceed:
            return
        self._all_mode = False
        if self._src_combo is not None:
            r = self._src_combo.currentData()
            if r == _ALL_ROWS_SENTINEL:
                # v2.24.0 — mode "SEMUA baris grup": seluruh anggota
                # dipindah masing-masing terpisah (identitas & baris
                # tujuan PER BARIS — anggota grup bisa beda JENIS/satuan).
                self._all_mode = True
            elif isinstance(r, int):
                self._src_row = r
        if self._all_mode:
            self._on_src_all_mode()
            return
        df_row = self._df_row(self._src_row)
        if df_row is None:
            self._tgt_info.setText(
                f"Baris Excel #{self._src_row} tak terpetakan di dataset — "
                f"jalankan ulang pipeline.")
            self._btn_ok.setEnabled(False)
            return
        idn = _tr_identity(df_row)
        self._identity = idn
        self._lbl_barang.setText(idn.get("NAMA BARANG", "") or "—")
        self._lbl_resto.setText(idn.get("NAMA RESTO", "") or "—")
        self._lbl_jenis.setText(idn.get("JENIS", "") or "—")
        self._lbl_satuan.setText(idn.get("SATUAN", "") or "—")
        self._lbl_source.setText(idn.get("SOURCE DATA", "") or "—")
        ket = str(df_row.get(_TR_KET_COL) or "").strip()
        self._ket_asal = ket
        self._lbl_ket_asal.setText(ket or "—")
        # Hari bernilai > 0 (spec E.5 — hanya hari bersumber nilai).
        days = _tr_day_vals(df_row)
        self._src_days = {d: v for d, v in days.items() if v > 0}
        # Bersihkan grid lama.
        while self._days_grid.count():
            item = self._days_grid.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()
        self._day_checks = {}
        pos_days = sorted(self._src_days, key=int)
        if pos_days:
            self._days_title.setText(
                "Pilih hari yg dipindahkan (nilai PENUH sel — bukan "
                "sebagian):")
            for i, d in enumerate(pos_days):
                v = self._src_days[d]
                cb = QCheckBox(f"h{d} = {_tr_fmt_num(v)}", self._days_host)
                cb.setToolTip(f"Hari {d}: nilai sumber {_tr_fmt_num(v)} "
                              f"(penuh) dipindah ke tujuan.")
                cb.stateChanged.connect(self._refresh_preview)
                self._days_grid.addWidget(cb, i // 6, i % 6)
                self._day_checks[d] = cb
        else:
            self._days_title.setText(
                "Baris sumber ini tidak punya nilai > 0 pada hari mana pun "
                "— tidak ada yang bisa dipindahkan.")
        self._on_tgt_changed()

    def _on_src_all_mode(self) -> None:
        """v2.24.0 — mode "SEMUA baris grup" (spec A utk transfer):
        seluruh anggota dipindah sekaligus, tiap baris sbg entry staging
        sendiri dgn identitas + baris tujuan PER BARIS (anggota grup bisa
        beda JENIS/SATUAN/SOURCE DATA — pasangan tujuan TIDAK pernah
        silang antar anggota).

        Hari = UNION hari bernilai > 0 semua anggota; tiap hari
        menampilkan nilai PER BARIS di tooltip. Baris tujuan dicari PER
        BARIS saat ditampung (ambigu → baris itu DILEWATI + dilaporkan —
        tidak pernah dipilih acak, spec D.8)."""
        df = self._ctx.df
        rows_map: dict[int, dict] = {}
        for r in self._src_rows:
            row = _tr_df_row(df, r)
            if row is None:
                continue
            rows_map[r] = row
        if not rows_map:
            self._tgt_info.setText(
                "Tidak ada baris anggota terpetakan di dataset — jalankan "
                "ulang pipeline.")
            self._btn_ok.setEnabled(False)
            return
        first = next(iter(rows_map.values()))
        idn = _tr_identity(first)
        self._identity = idn  # fallback (display saja)
        self._lbl_barang.setText(idn.get("NAMA BARANG", "") or "—")
        self._lbl_resto.setText(idn.get("NAMA RESTO", "") or "—")
        # JENIS/SATUAN/SOURCE DATA anggota bisa BEDA — tampilan jujur.
        self._lbl_jenis.setText("(per baris — anggota bisa beda)")
        self._lbl_satuan.setText("(per baris)")
        self._lbl_source.setText("(per baris)")
        ket = str(first.get(_TR_KET_COL) or "").strip()
        self._ket_asal = ket  # grup: KETERANGAN sama utk semua anggota
        self._lbl_ket_asal.setText(f"{ket or '—'} (semua baris)")
        # Union hari bernilai > 0 dgn nilai PER BARIS utk tooltip.
        union_days: dict[str, dict[int, float]] = {}
        for r, row in rows_map.items():
            for d, v in _tr_day_vals(row).items():
                if v > 0:
                    union_days.setdefault(d, {})[r] = v
        self._src_days = {d: sum(m.values()) for d, m in union_days.items()}
        self._all_rows_map = rows_map
        while self._days_grid.count():
            item = self._days_grid.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()
        self._day_checks = {}
        pos_days = sorted(union_days, key=int)
        if pos_days:
            self._days_title.setText(
                "Pilih hari yg dipindahkan (nilai PENUH sel PER BARIS — "
                "baris bernilai 0 di hari itu TIDAK ikut):")
            for i, d in enumerate(pos_days):
                per_row = union_days[d]
                total = sum(per_row.values())
                cb = QCheckBox(f"h{d} = {total:g} ({len(per_row)} baris)",
                               self._days_host)
                cb.setToolTip(
                    f"Hari {d} — nilai PER BARIS yg dipindah:\n"
                    + "\n".join(f"  baris #{r}: {v:g}"
                                for r, v in sorted(per_row.items())))
                cb.stateChanged.connect(self._refresh_preview)
                self._days_grid.addWidget(cb, i // 6, i % 6)
                self._day_checks[d] = cb
        else:
            self._days_title.setText(
                "Tidak ada baris anggota punya nilai > 0 — tidak ada yg "
                "bisa dipindahkan.")
        self._on_tgt_changed()

    def _on_tgt_changed(self, *_a) -> None:
        """KETERANGAN tujuan berganti → cari baris tujuan + preview."""
        if self._cannot_proceed:
            return
        ket_t = self._tgt_combo.currentText().strip()
        self._ket_tujuan = ket_t
        # Buang combo baris tujuan lama (dibuat ulang bila ambigu).
        if self._tgt_row_combo is not None:
            self._tgt_row_combo.hide()
            self._tgt_row_combo.deleteLater()
            self._tgt_row_combo = None
        self._tgt_row = None
        self._target_days: dict[str, float] = {}
        if not ket_t:
            self._btn_ok.setEnabled(False)
            return
        if getattr(self, "_all_mode", False):
            # v2.24.0 — mode SEMUA baris: baris tujuan dicari PER BARIS
            # saat ditampung (preview per baris menampilkan hasilnya);
            # tujuan ambigu per baris → DILEWATI + dilaporkan (D.8).
            self._tgt_info.setText(
                f"Tiap baris dipindah ke baris '{ket_t}' dgn identitas "
                f"SENDIRI (barang·resto·jenis·satuan·source data sama "
                f"per baris) — dicari otomatis saat ditampung. Baris yg "
                f"menemukan >1 kandidat tujuan DILEWATI (dilaporkan — "
                f"tidak dipilih acak); tanpa kandidat → baris tujuan baru "
                f"dibuat.")
            self._refresh_preview()
            return
        cands = _tr_candidates(self._ctx.df, self._identity,
                               _tr_norm(ket_t))
        if len(cands) == 0:
            self._tgt_info.setText(
                "Baris tujuan BELUM ADA → sistem akan MEMBUAT BARIS TUJUAN "
                "BARU (identitas sama, KETERANGAN tujuan, hanya hari "
                "terpilih terisi — hari lain 0) di akhir sheet.")
        elif len(cands) == 1:
            self._tgt_row = cands[0]
            row = self._df_row(self._tgt_row)
            self._target_days = (_tr_day_vals(row)
                                 if row is not None else {})
            tot = (_tr_total(row) if row is not None else None)
            tot_txt = f" · TOTAL {_tr_fmt_num(tot)}" if tot is not None else ""
            self._tgt_info.setText(
                f"Baris tujuan ditemukan: Excel #{self._tgt_row}{tot_txt} "
                f"(nilai yg sudah ada akan DITAMBAH nilai dipindah — "
                f"tidak ditimpa).")
        else:
            # Spec D.8 — >1 kandidat: pilih eksplisit (bukan acak /
            # gabung diam-diam). Nilai tujuan ditampilkan per baris.
            self._tgt_info.setText(
                f"⚠ Ditemukan {len(cands)} baris cocok identitas "
                f"ber-KETERANGAN '{ket_t}' — WAJIB pilih satu:")
            self._tgt_row_combo = QComboBox(self)
            for r in cands:
                row = self._df_row(r)
                if row is None:
                    self._tgt_row_combo.addItem(f"Baris Excel #{r}", r)
                    continue
                days = _tr_day_vals(row)
                tot = _tr_total(row)
                tot_txt = (f" · TOTAL {_tr_fmt_num(tot)}"
                           if tot is not None else "")
                self._tgt_row_combo.addItem(f"Baris Excel #{r}{tot_txt}", r)
            self._tgt_row_combo.currentIndexChanged.connect(
                self._on_tgt_row_changed)
            # Sisipkan combo setelah label info.
            self.layout().insertWidget(self.layout().indexOf(
                self._tgt_info) + 1, self._tgt_row_combo)
            self._on_tgt_row_changed()
        self._refresh_preview()

    def _on_tgt_row_changed(self, *_a) -> None:
        if self._tgt_row_combo is None:
            return
        r = self._tgt_row_combo.currentData()
        if isinstance(r, int):
            self._tgt_row = r
            row = self._df_row(r)
            self._target_days = _tr_day_vals(row) if row is not None else {}
        self._refresh_preview()

    def _selected_days(self) -> dict:
        return {d: self._src_days[d] for d, cb in
                self._day_checks.items() if cb.isChecked()}

    def _refresh_preview(self, *_a) -> None:
        """Tabel preview: hari | sumber | tujuan sebelum | tujuan sesudah."""
        if getattr(self, "_all_mode", False):
            self._refresh_preview_all_mode()
            return
        sel = self._selected_days()
        self._preview.setRowCount(0)
        for d in sorted(sel, key=int):
            i = self._preview.rowCount()
            self._preview.insertRow(i)
            src = sel[d]
            tgt_old = self._target_days.get(d, 0.0)
            self._preview.setItem(i, 0, QTableWidgetItem(f"h{d}"))
            self._preview.setItem(
                i, 1, QTableWidgetItem(f"{_tr_fmt_num(src)} → 0"))
            self._preview.setItem(
                i, 2, QTableWidgetItem(_tr_fmt_num(tgt_old)))
            after = QTableWidgetItem(_tr_fmt_num(tgt_old + src))
            after.setForeground(QColor("#0f766e"))
            self._preview.setItem(i, 3, after)
        ok = bool(sel) and bool(self._ket_tujuan)
        self._btn_ok.setEnabled(ok)

    def _refresh_preview_all_mode(self) -> None:
        """v2.24.0 — preview mode SEMUA baris: satu baris tabel per
        (baris anggota × hari terpilih bernilai) + baris tujuan per
        baris (dicari kini, preview jujur)."""
        sel_days = {d for d, cb in self._day_checks.items()
                    if cb.isChecked()}
        ket_t = getattr(self, "_ket_tujuan", "") or ""
        df = self._ctx.df
        rows_map = getattr(self, "_all_rows_map", {}) or {}
        self._preview.setRowCount(0)
        n_rows = 0
        for r in sorted(rows_map):
            row = rows_map[r]
            day_vals = _tr_day_vals(row)
            idn = _tr_identity(row)
            cands = (_tr_candidates(df, idn, _tr_norm(ket_t))
                     if ket_t else [])
            for d in sorted(sel_days, key=int):
                v = day_vals.get(d, 0.0)
                if v <= 0:
                    continue  # baris tak bernilai di hari ini — tak ikut
                tgt_old = 0.0
                if len(cands) == 1:
                    tgt_series = _tr_df_row(df, cands[0])
                    tgt_row_vals = (tgt_series if tgt_series is not None
                                    else row)
                    tgt_old = _tr_day_vals(tgt_row_vals).get(d, 0.0)
                i = self._preview.rowCount()
                self._preview.insertRow(i)
                self._preview.setItem(
                    i, 0, QTableWidgetItem(f"#{r} h{d}"))
                self._preview.setItem(
                    i, 1, QTableWidgetItem(f"{_tr_fmt_num(v)} → 0"))
                self._preview.setItem(
                    i, 2, QTableWidgetItem(_tr_fmt_num(tgt_old)))
                if len(cands) == 1:
                    after = QTableWidgetItem(
                        _tr_fmt_num(tgt_old + v))
                    after.setForeground(QColor("#0f766e"))
                    self._preview.setItem(i, 3, after)
                elif not cands:
                    ni = QTableWidgetItem("baris baru")
                    ni.setForeground(QColor("#0f766e"))
                    self._preview.setItem(i, 3, ni)
                else:
                    ai = QTableWidgetItem(f"⚠ {len(cands)} kandidat")
                    ai.setForeground(QColor("#b45309"))
                    self._preview.setItem(i, 3, ai)
                n_rows += 1
                if n_rows >= 200:  # cap render — data penuh di konfirmasi
                    break
            if n_rows >= 200:
                break
        ok = bool(sel_days) and bool(ket_t)
        self._btn_ok.setEnabled(ok)

    # ----------------------------------------------------------------
    # OK → entry staging (BELUM tulis Excel — spec E.9)
    # ----------------------------------------------------------------
    def _on_ok(self) -> None:
        if getattr(self, "_all_mode", False):
            self._on_ok_all_mode()
            return
        sel = self._selected_days()
        if not sel:
            QMessageBox.information(
                self, "Belum pilih hari",
                "Centang minimal satu hari untuk dipindahkan.")
            return
        ket_asal = getattr(self, "_ket_asal", "") or ""
        ket_tujuan = getattr(self, "_ket_tujuan", "") or ""
        if _tr_norm(ket_asal) == _tr_norm(ket_tujuan):
            QMessageBox.warning(
                self, "Kategori sama",
                "KETERANGAN asal dan tujuan tidak boleh sama (J.1).")
            return
        src_row = self._src_row
        tgt_row = getattr(self, "_tgt_row", None)
        tgt_days = {d: self._target_days.get(d, 0.0) for d in sel}
        idn = getattr(self, "_identity", {})
        entry = {
            "op": "transfer",
            "source": self._src_path,
            "src_rows": [int(src_row)],
            "ket_asal": ket_asal,
            "ket_tujuan": ket_tujuan,
            "days": {d: float(v) for d, v in sel.items()},
            # Preferensi baris tujuan (writer re-validasi — J.8/D.8:
            # bila data berubah, entry gagal jujur dgn pesan konflik).
            "target_row": (int(tgt_row) if isinstance(tgt_row, int)
                           else None),
            "target_vals": {d: float(v) for d, v in tgt_days.items()},
            "label": " · ".join(p for p in (
                ket_asal, idn.get("NAMA BARANG", ""),
                idn.get("NAMA RESTO", "")) if p),
            "jenis": idn.get("JENIS", ""),
            "barang": idn.get("NAMA BARANG", ""),
            "resto": idn.get("NAMA RESTO", ""),
            "keterangan": ket_asal,
        }
        # Konfirmasi ringkas (spec E.8 — opsi pembatalan SEBELUM staging).
        rows_txt = "\n".join(
            f"  h{d}: sumber {_tr_fmt_num(v)} → 0 · tujuan "
            f"{_tr_fmt_num(tgt_days.get(d, 0.0))} → "
            f"{_tr_fmt_num(tgt_days.get(d, 0.0) + v)}"
            for d, v in sorted(sel.items(), key=lambda kv: int(kv[0])))
        tgt_txt = (f"baris Excel #{tgt_row}" if isinstance(tgt_row, int)
                   else "BARIS TUJUAN BARU (dibuat saat diproses)")
        confirm = QMessageBox(self)
        confirm.setIcon(QMessageBox.Icon.Question)
        confirm.setWindowTitle("Tampung transfer ke Update nilai")
        confirm.setText(
            f"Tampung operasi PINDAH KETERANGAN ke daftar staging?\n\n"
            f"  Barang : {idn.get('NAMA BARANG', '')}\n"
            f"  Resto  : {idn.get('NAMA RESTO', '')}\n"
            f"  JENIS  : {idn.get('JENIS', '')} (TIDAK berubah)\n"
            f"  Dari   : {ket_asal}\n"
            f"  Ke     : {ket_tujuan}\n"
            f"  Tujuan : {tgt_txt}\n\n"
            f"{rows_txt}\n\n"
            f"Transfer BELUM ditulis ke file Excel — ditampung di tab "
            f"Update nilai.\nKlik 'Proses semua' di sana utk menulis "
            f"sekaligus (validasi ulang + verifikasi).")
        confirm.setStandardButtons(
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        confirm.setDefaultButton(QMessageBox.StandardButton.Yes)
        if confirm.exec() != QMessageBox.StandardButton.Yes:
            return
        confirm.deleteLater()
        self.entry = entry
        self.entries = [entry]  # v2.24.0 — kontrak list (jalur tunggal)
        self.accept()

    def _on_ok_all_mode(self) -> None:
        """v2.24.0 — OK mode "SEMUA baris grup": bangun SATU entry
        transfer PER BARIS anggota (nilai per baris sendiri; baris
        tujuan dicari per baris; ambigu → DILEWATI + dilaporkan —
        tidak pernah dipilih acak, spec D.8)."""
        sel_days = sorted(
            (d for d, cb in self._day_checks.items() if cb.isChecked()),
            key=int)
        if not sel_days:
            QMessageBox.information(
                self, "Belum pilih hari",
                "Centang minimal satu hari untuk dipindahkan.")
            return
        ket_asal = getattr(self, "_ket_asal", "") or ""
        ket_tujuan = getattr(self, "_ket_tujuan", "") or ""
        if _tr_norm(ket_asal) == _tr_norm(ket_tujuan):
            QMessageBox.warning(
                self, "Kategori sama",
                "KETERANGAN asal dan tujuan tidak boleh sama (J.1).")
            return
        df = self._ctx.df
        rows_map = getattr(self, "_all_rows_map", {}) or {}
        entries: list[dict] = []
        ambiguous: list[int] = []
        no_value: list[int] = []
        for r in sorted(rows_map):
            row = rows_map[r]
            days = {d: v for d, v in _tr_day_vals(row).items()
                    if d in sel_days and v > 0}
            if not days:
                no_value.append(r)  # tak bernilai di hari terpilih → no-op
                continue
            idn = _tr_identity(row)
            cands = _tr_candidates(df, idn, _tr_norm(ket_tujuan))
            if len(cands) > 1:
                ambiguous.append(r)  # spec D.8 — dilewati, tak dipilih acak
                continue
            tgt_row = cands[0] if cands else None
            tgt_days = {d: 0.0 for d in days}
            if tgt_row is not None:
                tgt_row_series = _tr_df_row(df, tgt_row)
                tgt_days = (_tr_day_vals(tgt_row_series)
                            if tgt_row_series is not None
                            else {d: 0.0 for d in days})
            entries.append({
                "op": "transfer",
                "source": self._src_path,
                "src_rows": [int(r)],
                "ket_asal": ket_asal,
                "ket_tujuan": ket_tujuan,
                "days": {d: float(v) for d, v in days.items()},
                "target_row": (int(tgt_row) if tgt_row is not None
                               else None),
                "target_vals": {d: float(tgt_days.get(d, 0.0))
                                for d in days},
                "label": " · ".join(p for p in (
                    ket_asal, idn.get("NAMA BARANG", ""),
                    idn.get("NAMA RESTO", "")) if p),
                "jenis": idn.get("JENIS", ""),
                "barang": idn.get("NAMA BARANG", ""),
                "resto": idn.get("NAMA RESTO", ""),
                "keterangan": ket_asal,
            })
        if not entries:
            parts = []
            if ambiguous:
                parts.append(
                    f"  ⚠ {len(ambiguous)} baris tujuan AMBIGU (>1 kandidat "
                    f"— proses satu-per-satu lewat pop-up): "
                    f"{', '.join(f'#{r}' for r in ambiguous)}")
            if no_value:
                parts.append(
                    f"  {len(no_value)} baris tak bernilai di hari terpilih.")
            self.skipped_ambiguous = len(ambiguous)  # jujur walau batal
            QMessageBox.information(
                self, "Tidak ada transfer ditampung",
                "Tidak ada baris anggota yg bisa dipindahkan.\n"
                + "\n".join(parts))
            return
        # Konfirmasi ringkas (opsi pembatalan SEBELUM staging — spec E.8).
        n_days = sum(len(e["days"]) for e in entries)
        total_val = sum(v for e in entries for v in e["days"].values())
        n_new = sum(1 for e in entries if e["target_row"] is None)
        rows_txt = ", ".join(f"#{e['src_rows'][0]}" for e in entries)
        ambig_txt = ""
        if ambiguous:
            ambig_txt = (f"\n⚠ {len(ambiguous)} baris DILEWATI (tujuan "
                         f"ambigu >1 kandidat — proses baris itu satu per "
                         f"satu lewat pop-up): "
                         f"{', '.join(f'#{r}' for r in ambiguous)}\n")
        confirm = QMessageBox(self)
        confirm.setIcon(QMessageBox.Icon.Question)
        confirm.setWindowTitle("Tampung transfer massal grup ke Update nilai")
        confirm.setText(
            f"Tampung {len(entries)} operasi PINDAH KETERANGAN (per baris) "
            f"ke daftar staging?\n\n"
            f"  Dari   : {ket_asal}\n"
            f"  Ke     : {ket_tujuan}\n"
            f"  Baris  : {rows_txt}\n"
            f"  Nilai  : {n_days} hari nilai · total {total_val:g}\n"
            f"  Tujuan : {len(entries) - n_new} baris existing · "
            f"{n_new} baris baru\n{ambig_txt}\n"
            f"Tiap baris dipindah TERPISAH dgn identitas sendiri "
            f"(barang·resto·jenis·satuan·source data) — tidak pernah "
            f"silang antar baris.\n\n"
            f"Transfer BELUM ditulis ke file Excel — ditampung di tab "
            f"Update nilai.\nKlik 'Proses semua' di sana utk menulis "
            f"sekaligus (validasi ulang + verifikasi).")
        confirm.setStandardButtons(
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        confirm.setDefaultButton(QMessageBox.StandardButton.Yes)
        if confirm.exec() != QMessageBox.StandardButton.Yes:
            return
        confirm.deleteLater()
        self.entries = entries
        self.entry = entries[0]  # kontrak lama (jalur tunggal)
        self.skipped_ambiguous = len(ambiguous)
        self.accept()


class AllRowsStageDialog(QDialog):
    """v2.24.0 — dialog koreksi SEMUA baris anggota grup (spec A.2).

    Dipakai DetailPanel._on_stage_edits saat user memilih opsi "SEMUA N
    BARIS" di pilihan baris sumber: menampilkan nilai AKTUAL tiap baris
    utk hari yang diedit + input koreksi PER BARIS (QDoubleSpinBox per
    sel — bukan nilai agregat grup). Baris dapat di-CHECK/UN-CHECK;
    jumlah baris yang akan diproses tampil LIVE sebelum menyetujui.

    OK → SATU entry staging PER BARIS tercentang yang nilainya berubah
    (day_edits = nilai BARIS; agregat grup TIDAK PERNAH ditulis ke semua
    baris — spec A.PENTING)."""

    def __init__(self, ctx: AppContext, src_path: str, src_rows: list[int],
                 member_vals: dict, days: list[str],
                 jenis: str, barang: str, resto: str, keterangan: str,
                 parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._ctx = ctx
        self._src_path = str(src_path)
        self._rows = [int(r) for r in src_rows]
        self._days = [str(d) for d in days]
        self._mvals = dict(member_vals or {})  # {row: {day: float}}
        self._jenis = jenis
        self._barang = barang
        self._resto = resto
        self._ket = keterangan
        self.entries: list[dict] = []
        self.setWindowTitle("Semua Baris yang Cocok — koreksi per baris")
        self.setModal(True)
        self.setMinimumWidth(640)
        self._build_ui(jenis, barang, resto, keterangan)

    def _build_ui(self, jenis: str, barang: str, resto: str,
                  keterangan: str) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(8)
        intro = QLabel(
            f"Grup {keterangan or '—'} · {barang or '—'} · "
            f"{resto or '—'} — {len(self._rows)} baris sumber.\n"
            f"Setiap baris dikoreksi dgn nilai PER BARIS sendiri (nilai "
            f"agregat grup TIDAK ditulis ke seluruh baris).\nUbah nilai "
            f"hari per baris di tabel, lalu tampung — tiap baris menjadi "
            f"koreksi sendiri di tab Update nilai.", self)
        intro.setWordWrap(True)
        intro.setStyleSheet("color:#475569;")
        lay.addWidget(intro)
        # Tabel: ✓ | Baris | satu kolom per hari yang diedit.
        self._table = QTableWidget(0, 2 + len(self._days), self)
        headers = ["Proses", "Baris Excel"] + [f"h{d}" for d in self._days]
        self._table.setHorizontalHeaderLabels(headers)
        self._table.setMinimumHeight(160)
        self._table.setMaximumHeight(320)
        hh = self._table.horizontalHeader()
        hh.setSectionResizeMode(0, hh.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(1, hh.ResizeMode.ResizeToContents)
        for c in range(2, 2 + len(self._days)):
            hh.setSectionResizeMode(c, hh.ResizeMode.ResizeToContents)
        self._table.verticalHeader().setVisible(False)
        lay.addWidget(self._table)
        self._checks: dict[int, QCheckBox] = {}
        self._spins: dict[int, dict[str, QDoubleSpinBox]] = {}
        for i, r in enumerate(self._rows):
            # v2.24.1 (audit fix #1): insertRow dulu — QTableWidget(0, …)
            # TANPA insertRow membuat setCellWidget diam-diam DROPPED
            # (index di luar rowCount = no-op Qt) → tabel tampil KOSONG
            # padahal label bilang "N baris akan diproses".
            self._table.insertRow(i)
            # nilai per-baris aktual (pra-ambil pemanggil dari ctx.df).
            mvals = self._mvals.get(r, {})
            cb = QCheckBox(f"#{r}")
            cb.setChecked(True)
            cb.stateChanged.connect(self._update_count)
            self._table.setCellWidget(i, 0, cb)
            self._checks[r] = cb
            self._spins[r] = {}
            for j, d in enumerate(self._days):
                old_v = float(mvals.get(d, 0.0))
                sp = QDoubleSpinBox(self._table)
                sp.setRange(0.0, 1_000_000_000.0)
                sp.setDecimals(2)
                sp.setValue(old_v)
                sp.setToolTip(
                    f"Baris #{r} hari {d} — nilai LAMA (aktual baris): "
                    f"{_tr_fmt_num(old_v)}.\nAtur nilai BARU utk baris ini "
                    f"(bukan jumlah grup).")
                sp.valueChanged.connect(self._on_spin_changed)
                self._table.setCellWidget(i, 2 + j, sp)
                self._spins[r][d] = sp
        self._lbl_count = QLabel("", self)
        self._lbl_count.setStyleSheet("font-weight:700; color:#0f766e;")
        lay.addWidget(self._lbl_count)
        # Tombol.
        btns = QWidget(self)
        bl = QHBoxLayout(btns)
        bl.setContentsMargins(0, 0, 0, 0)
        self._btn_ok = QPushButton("➡ Tampung ke tab Update nilai", btns)
        self._btn_ok.setStyleSheet(
            "QPushButton { background:#dc2626; color:white; "
            "font-weight:700; border:none; padding:8px 14px; "
            "border-radius:5px; }"
            "QPushButton:hover { background:#b91c1c; }")
        self._btn_ok.setToolTip(
            "Tampung SATU koreksi PER BARIS tercentang yg nilainya "
            "berubah ke daftar staging (tab Update nilai).\nBELUM ditulis "
            "ke file Excel — klik 'Proses semua' di tab Update nilai.")
        self._btn_ok.clicked.connect(self._on_ok)
        bl.addWidget(self._btn_ok)
        cancel = QPushButton("Batal", btns)
        cancel.clicked.connect(self.reject)
        bl.addWidget(cancel)
        lay.addWidget(btns)
        self._update_count()  # setelah tombol ada (handler pakai _btn_ok)

    # Nilai per-baris ({row: {day: float}}) — disuntik pemanggil.
    def _member_vals(self) -> dict:
        return getattr(self, "_mvals", {}) or {}

    def set_member_vals(self, mvals: dict) -> None:
        """Isi ulang nilai per-baris {row: {day: float}} (utk test)."""
        self._mvals = dict(mvals or {})

    def _on_spin_changed(self, *_a) -> None:
        """Highlight sel yg berubah dari nilai lama (pola pop-up detail).
        """
        for r, per_day in self._spins.items():
            for d, sp in per_day.items():
                old = float(self._member_vals().get(r, {}).get(d, 0.0))
                try:
                    if abs(sp.value() - old) > 1e-9:
                        sp.setStyleSheet(
                            "QDoubleSpinBox { background:#dcfce7; "
                            "color:#166534; border:1px solid #86efac; "
                            "border-radius:4px; font-weight:600; }")
                    else:
                        sp.setStyleSheet(
                            "QDoubleSpinBox { background:transparent; "
                            "color:#94a3b8; border:1px solid #e2e8f0; "
                            "border-radius:4px; }")
                except RuntimeError:
                    pass

    def _update_count(self, *_a) -> None:
        n = sum(1 for r, cb in self._checks.items() if cb.isChecked())
        n_changed = 0
        for r, per_day in self._spins.items():
            for d, sp in per_day.items():
                old = float(self._member_vals().get(r, {}).get(d, 0.0))
                try:
                    if abs(sp.value() - old) > 1e-9:
                        n_changed += 1
                        break
                except RuntimeError:
                    pass
        self._lbl_count.setText(
            f"{n} dari {len(self._checks)} baris akan diproses · "
            f"{n_changed} baris punya nilai berubah")
        self._btn_ok.setText(
            f"➡ Tampung koreksi ke tab Update nilai"
            + (f" ({n} baris)" if n else ""))

    def _build_entries(self) -> list[dict]:
        entries: list[dict] = []
        for r, cb in self._checks.items():
            if not cb.isChecked():
                continue
            mvals = self._member_vals().get(r, {})
            day_edits: dict[str, float] = {}
            day_orig: dict[str, float] = {}
            for d, sp in self._spins[r].items():
                old = float(mvals.get(d, 0.0))
                try:
                    new = float(sp.value())
                except RuntimeError:
                    continue
                if abs(new - old) > 1e-9:  # hanya yg berubah (kontrak lama)
                    day_edits[d] = new
                    day_orig[d] = old
            if not day_edits:
                continue  # baris tanpa perubahan = tak ada entry
            entries.append({
                "source": self._src_path,
                "src_rows": [int(r)],
                "day_edits": day_edits,
                "day_orig": day_orig,
                "label": " · ".join(p for p in (
                    getattr(self, "_ket", ""), getattr(self, "_barang", ""),
                    getattr(self, "_resto", "")) if p),
                "jenis": getattr(self, "_jenis", ""),
                "barang": getattr(self, "_barang", ""),
                "resto": getattr(self, "_resto", ""),
                "keterangan": getattr(self, "_ket", ""),
            })
        return entries

    def _on_ok(self) -> None:
        entries = self._build_entries()
        if not entries:
            QMessageBox.information(
                self, "Tidak ada perubahan",
                "Tidak ada baris tercentang dengan nilai yang berubah "
                "dari nilai aktualnya.\nUbah minimal satu nilai hari di "
                "tabel lalu coba lagi.")
            return
        # Ringkasan per-baris (cap 12 baris — sisanya dijumlah).
        lines = []
        n_shown = 0
        for e in entries:
            r = e["src_rows"][0]
            changes = ", ".join(
                f"h{d}: {e['day_orig'][d]:g} → {e['day_edits'][d]:g}"
                for d in sorted(e["day_edits"], key=int))
            if n_shown < 12:
                lines.append(f"  #{r}: {changes}")
                n_shown += 1
        if len(entries) > 12:
            lines.append(f"  … (+{len(entries) - 12} baris lagi)")
        n_days = sum(len(e["day_edits"]) for e in entries)
        confirm = QMessageBox(self)
        confirm.setIcon(QMessageBox.Icon.Question)
        confirm.setWindowTitle("Tampung koreksi massal ke Update nilai")
        confirm.setText(
            f"Tampung {len(entries)} koreksi baris ({n_days} hari) ke "
            f"daftar staging?\n\n"
            + "\n".join(lines)
            + "\n\nKoreksi BELUM ditulis ke file Excel — ditampung di "
              "tab Update nilai.\nKlik 'Proses semua' di sana utk "
              "menulis sekaligus (validasi + verifikasi).")
        confirm.setStandardButtons(
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        confirm.setDefaultButton(QMessageBox.StandardButton.Yes)
        if confirm.exec() != QMessageBox.StandardButton.Yes:
            return
        confirm.deleteLater()
        self.entries = entries
        self.accept()


class _MassPlanWorker(QThread):
    """v2.25.0 — hitung rencana massal di THREAD BACKGROUND (spec §11).

    Dataset besar (≥ _ASYNC_MIN_ROWS baris): build_mass_transfer_plan
    murni pandas (tanpa Qt) — dijalankan di worker supaya UI tak freeze;
    hasil dikirim ke UI thread via signal (Qt widget HANYA disentuh dari
    thread UI). Generation ID menegaskan hasil recompute LAMA tak
    menimpa pilihan TERBARU (stale-result guard)."""

    plan_ready = Signal(int, dict)

    def __init__(self, gen: int, df, src_path: str, mappings: list,
                 filters: dict, day_mode: str, day_sel: set,
                 parent=None) -> None:
        super().__init__(parent)
        self._gen = int(gen)
        self._df = df
        self._src_path = src_path
        self._mappings = mappings
        self._filters = filters
        self._day_mode = day_mode
        self._day_sel = day_sel

    def run(self) -> None:
        try:
            plan = build_mass_transfer_plan(
                self._df, self._src_path, self._mappings,
                filters=self._filters, day_mode=self._day_mode,
                day_sel=self._day_sel)
        except Exception:  # noqa: BLE001 — worker tak boleh crash app
            plan = {"entries": [], "ambiguous": [], "skipped": [],
                    "stats": {}, "error": "kesalahan internal perhitungan "
                    "rencana (lihat log)"}
        self.plan_ready.emit(self._gen, plan)


# Registry modul: jaga QThread HIDUP tetap tereferensi Python sampai
# selesai (GC prematur atas QThread berjalan = crash). Dipangkas saat
# tiap worker selesai (finished).
_MASS_PLAN_WORKERS: list = []


def _prune_mass_plan_workers() -> None:
    _MASS_PLAN_WORKERS[:] = [
        w for w in _MASS_PLAN_WORKERS if w is not None and w.isRunning()]


class MassTransferDialog(QDialog):
    """v2.25.0 — PINDAH KETERANGAN MASSAL (deep audit UX + safety).

    Tombol pembuka: "⇄ Pindah Keterangan Massal" di tab Update nilai.

    Perubahan v2.25.0 (audit P1/P2):
      [P1-1] SELURUH formulir (1 SOURCE DATA · 2 pemetaan · 3 filter ·
             4 hari · 5 mode · 6 preview) dibungkus QScrollArea dgn
             FOOTER PERMANEN di luar scroll (Batal + Tampung selalu
             terlihat). Dialog menyesuaikan layar: tinggi maks ±90%
             tinggi layar tersedia, lebar adaptif — tombol tak pernah
             terpotong di laptop 1366×768 @125-150%.
      [P1-2] PEMETAAN TANPA DEFAULT BERISIKO: combo asal & tujuan mulai
             dari placeholder "(Pilih KETERANGAN asal/tujuan)" — TIDAK
             ada asal terpilih otomatis (kategori tersering). Tombol
             Tampung nonaktif sampai SELURUH SOURCE DATA terpilih punya
             pemetaan valid (asal≠tujuan); preview hanya dihitung saat
             lengkap; label status menampilkan SD yg belum lengkap.
      [P1-3] FILTER TRANSPARAN: default "(semua)", tombol ↺ Reset Semua
             Filter, ringkasan cakupan (JENIS/BARANG/RESTO/KETERANGAN)
             selalu tampil, peringatan bila NAMA BARANG difilter ke satu
             item, filter aktif jelas sebelum staging.
      [P1-4] MODE TRANSAKSI: MODE AMAN (default) — satu transfer gagal
             validasi saat penulisan → SELURUH transaksi file itu
             dibatalkan (tak ada setengah-transaksi); MODE PARSIAL —
             transfer valid tetap ditulis, yang gagal dilaporkan jujur
             & tetap di staging utk retry. Mode tercetak di konfirmasi
             & pada entry staging (kunci "atomic").
      [P2-1] Total nilai dipisah PER SATUAN (GR/KG/PCS — tak pernah
             dijumlah lintas satuan; tanpa satuan = "Tanpa Satuan").
      [P2-2] Preview menampilkan SEBELUM→SESUDAH per hari (asal→0,
             tujuan lama+dipindah), nomor baris sumber & tujuan, marker
             BARIS BARU, rincian per hari yang bisa DIPERLUAS (panel
             detail — bukan cuma tooltip).
      [P2-3] Tombol 📥 Ekspor Preview Lengkap — SELURUH rencana (Siap +
             Ambigu + Dilewati) ke file xlsx baru (freeze + autofilter +
             ringkasan per satuan); staging & workbook sumber tak
             tersentuh.
      [P2-4] Pencarian + filter pada tabel preview (barang/resto, SD,
             KET asal/tujuan, status) — hanya tampilan; total operasi
             tetap ditampilkan.
      [P2-5] Dataset besar (≥20.000 baris): rencana dihitung di worker
             background (indikator "Menghitung…", generation ID anti
             stale-result, widget Qt hanya dari thread UI). Dataset
             kecil tetap sinkron (cepat + deterministik utk test).
    """

    _PREVIEW_CAP = 300  # cap render tabel preview (data penuh di ringkasan)
    _ASYNC_MIN_ROWS = 20_000  # ≥ → hitung rencana di background (spec §11)

    def __init__(self, ctx: AppContext, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._ctx = ctx
        self.entries: list[dict] = []
        self._plan: dict | None = None
        self._plan_gen = 0  # generation ID recompute (anti stale-result)
        src_path = (ctx.summary.get("workbook_path")
                    if ctx.summary else None)
        self._src_path = str(src_path) if src_path else ""
        df = ctx.df
        ok = (df is not None and not df.empty
              and SRC_ROW_COL in df.columns
              and "SOURCE DATA" in df.columns
              and _TR_KET_COL in df.columns
              and all(f in df.columns for f in _TR_IDENTITY_FIELDS)
              and bool(self._src_path))
        self._cannot_proceed = not ok
        self.setWindowTitle("Pindah Keterangan Massal — per SOURCE DATA")
        self.setModal(True)
        # P1-1 — responsif: muat di laptop 1366×768 @125% (±614px tinggi
        # logis) & jangan melebihi ±90% tinggi layar tersedia.
        self.setMinimumSize(680, 460)
        self.setSizeGripEnabled(True)
        screen = self.screen() or QApplication.primaryScreen()
        if screen is not None:
            avail = screen.availableGeometry()
            if avail.isValid() and avail.height() > 0:
                self.setMaximumHeight(max(460, int(avail.height() * 0.90)))
                self.resize(min(1000, max(680, avail.width() - 120)),
                            min(740, max(460, int(avail.height() * 0.86))))
            else:
                self.resize(960, 680)
        else:
            self.resize(960, 680)
        self._sd_options = self._unique_sd(df) if ok else []
        self._ket_global = _tr_ket_options(df, "") if ok else []
        self._build_ui()
        if ok:
            QTimer.singleShot(0, self._recompute_dispatch)

    # ------------------------------------------------------------ helpers
    @staticmethod
    def _unique_sd(df) -> list[tuple[str, int]]:
        """[(SOURCE DATA kanonik, jumlah baris)] — frekuensi turun."""
        if df is None or df.empty or "SOURCE DATA" not in df.columns:
            return []
        counts: "OrderedDict[str, int]" = OrderedDict()
        for v in df["SOURCE DATA"]:
            s = "" if v is None or v != v else str(v).strip()
            if not s or s.lower() == "nan":
                continue
            counts[s] = counts.get(s, 0) + 1
        return sorted(counts.items(), key=lambda kv: (-kv[1], kv[0].casefold()))

    # ------------------------------------------------------------ bangun UI
    def _build_ui(self) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(12, 10, 12, 10)
        lay.setSpacing(8)
        if self._cannot_proceed:
            err = QLabel(
                "Pindah Keterangan Massal butuh dataset lengkap (kolom "
                "SOURCE DATA, KETERANGAN, identitas, __SRC_ROW) + file "
                "REKAP MENTAH sumber.\nJalankan pipeline (tab Pipeline → "
                "🧮 Pilih REKAP MENTAH → Mulai) dulu.", self)
            err.setWordWrap(True)
            err.setStyleSheet("color:#dc2626;")
            lay.addWidget(err)
            btns = QWidget(self)
            bl = QHBoxLayout(btns)
            bl.setContentsMargins(0, 0, 0, 0)
            close = QPushButton("Tutup", btns)
            close.clicked.connect(self.reject)
            bl.addWidget(close)
            lay.addWidget(btns)
            return

        # ===== P1-1: QScrollArea seluruh formulir + footer permanen =====
        scroll = QScrollArea(self)
        scroll.setObjectName("massScroll")
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        content = QWidget()
        cl = QVBoxLayout(content)
        cl.setContentsMargins(2, 2, 8, 2)
        cl.setSpacing(8)

        intro = QLabel(
            "Pindahkan nilai hari antar KETERANGAN utk BANYAK baris "
            "sekaligus — per SOURCE DATA.\n"
            "Identitas tiap transfer: barang·resto·JENIS·satuan·SOURCE "
            "DATA SAMA — hanya KETERANGAN berubah (asal → 0, tujuan = "
            "lama + dipindah).\n"
            "SOURCE DATA tidak pernah dicampur (WASTE BAHAN tidak "
            "pernah dipasangkan dgn PACKAGING).", content)
        intro.setWordWrap(True)
        intro.setStyleSheet("color:#475569;")
        cl.addWidget(intro)

        # ============ 1 · SOURCE DATA ============
        g1 = QGroupBox("1 · Pilih SOURCE DATA", content)
        g1.setToolTip(
            "Nilai SOURCE DATA sebenarnya dari workbook (tidak dipecah "
            "atau dibuat). Centang beberapa sekaligus — hanya baris "
            "SOURCE DATA terpilih yg diproses.")
        v1 = QVBoxLayout(g1)
        v1.setSpacing(4)
        top1 = QWidget(g1)
        h1 = QHBoxLayout(top1)
        h1.setContentsMargins(0, 0, 0, 0)
        h1.setSpacing(6)
        self._sd_search = QLineEdit(top1)
        self._sd_search.setPlaceholderText("Cari SOURCE DATA…")
        self._sd_search.setClearButtonEnabled(True)
        self._sd_search.setToolTip("Saring daftar (tampilan saja — "
                                   "pemilihan tak berubah).")
        self._sd_search.textChanged.connect(self._on_sd_search)
        h1.addWidget(self._sd_search, 1)
        b_all = QPushButton("Pilih Semua", top1)
        b_all.clicked.connect(lambda: self._set_all_sd(True))
        h1.addWidget(b_all)
        b_none = QPushButton("Kosongkan Pilihan", top1)
        b_none.clicked.connect(lambda: self._set_all_sd(False))
        h1.addWidget(b_none)
        v1.addWidget(top1)
        self._sd_list = QListWidget(g1)
        self._sd_list.setToolTip(
            "Centang SOURCE DATA yg diproses (multi). Jumlah baris "
            "workbook per SOURCE DATA tampil di kanan.")
        for sd, n in self._sd_options:
            item = QListWidgetItem(f"{sd}  ({n} baris)")
            item.setData(Qt.ItemDataRole.UserRole, sd)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Unchecked)
            self._sd_list.addItem(item)
        self._sd_list.setMaximumHeight(120)
        self._sd_list.itemChanged.connect(self._on_sd_item_changed)
        v1.addWidget(self._sd_list)
        self._lbl_sd = QLabel("0 dari %d dipilih" % len(self._sd_options),
                              g1)
        self._lbl_sd.setObjectName("hint")
        v1.addWidget(self._lbl_sd)
        cl.addWidget(g1)

        # ============ 2 · Pemetaan KETERANGAN (P1-2: placeholder) ============
        g2 = QGroupBox("2 · Pemetaan KETERANGAN (asal → tujuan) per "
                       "SOURCE DATA", content)
        g2.setToolTip(
            "Pemetaan berbeda per SOURCE DATA diizinkan (mis. WASTE "
            "BAHAN: Handling → Over Stock; PACKAGING: Handling → Over "
            "Stock).\nSOURCE DATA TIDAK berubah — hanya nilai hari "
            "berpindah kelompok KETERANGAN.\nTIDAK ADA default otomatis: "
            "pilih KETERANGAN asal & tujuan secara EKSPLISIT — tombol "
            "Tampung aktif hanya setelah seluruh pemetaan lengkap.")
        v2 = QVBoxLayout(g2)
        v2.setSpacing(4)
        self._cb_same = QCheckBox(
            "Gunakan pemetaan yg sama utk SEMUA SOURCE DATA terpilih", g2)
        self._cb_same.setToolTip(
            "Isi satu (asal → tujuan) — diterapkan ke seluruh SOURCE "
            "DATA terpilih (tak perlu mengisi berulang). Asal & tujuan "
            "tetap harus dipilih EKSPLISIT (tidak ada default otomatis).")
        self._cb_same.toggled.connect(self._on_same_toggled)
        v2.addWidget(self._cb_same)
        self._same_row = QWidget(g2)
        srl = QHBoxLayout(self._same_row)
        srl.setContentsMargins(0, 0, 0, 0)
        srl.setSpacing(6)
        self._same_asal = QComboBox(self._same_row)
        self._same_tujuan = QComboBox(self._same_row)
        for cb in (self._same_asal, self._same_tujuan):
            cb.setMinimumWidth(160)
            cb.setFocusPolicy(Qt.FocusPolicy.StrongFocus)  # anti wheel-slip
            cb.setMaxVisibleItems(18)
        self._same_asal.setToolTip("KETERANGAN asal (baris sumber) — "
                                   "pilih eksplisit.")
        self._same_tujuan.setToolTip("KETERANGAN tujuan (baris penerima) "
                                      "— pilih eksplisit.")
        self._same_asal.currentIndexChanged.connect(self._on_same_map_changed)
        self._same_tujuan.currentIndexChanged.connect(self._on_same_map_changed)
        srl.addWidget(QLabel("Asal:", self._same_row))
        srl.addWidget(self._same_asal, 1)
        arrow = QLabel("→", self._same_row)
        arrow.setStyleSheet("font-weight:700; color:#0f766e;")
        srl.addWidget(arrow)
        srl.addWidget(QLabel("Tujuan:", self._same_row))
        srl.addWidget(self._same_tujuan, 1)
        self._same_row.setVisible(False)
        v2.addWidget(self._same_row)
        self._map_table = QTableWidget(0, 3, g2)
        self._map_table.setHorizontalHeaderLabels(
            ["SOURCE DATA", "KETERANGAN ASAL", "KETERANGAN TUJUAN"])
        self._map_table.setToolTip(
            "Asal = KETERANGAN yg benar-benar muncul di SOURCE DATA itu; "
            "tujuan = kategori lain (0 baris cocok = baris tujuan baru "
            "dibuat saat diproses).\nPlaceholder = belum dipilih — "
            "pemetaan TIDAK terisi otomatis.")
        mh = self._map_table.horizontalHeader()
        mh.setSectionResizeMode(0, mh.ResizeMode.Stretch)
        mh.setSectionResizeMode(1, mh.ResizeMode.Stretch)
        mh.setSectionResizeMode(2, mh.ResizeMode.Stretch)
        self._map_table.verticalHeader().setVisible(False)
        self._map_table.setMaximumHeight(150)
        self._map_table.setEditTriggers(
            QTableWidget.EditTrigger.NoEditTriggers)
        v2.addWidget(self._map_table)
        # P1-2.E — status kelengkapan pemetaan (SD yg belum lengkap).
        self._lbl_map = QLabel("Centang SOURCE DATA dulu.", g2)
        self._lbl_map.setObjectName("hint")
        self._lbl_map.setWordWrap(True)
        v2.addWidget(self._lbl_map)
        cl.addWidget(g2)

        # ============ 3 · Filter (P1-3: reset + ringkasan + warning) ============
        g3 = QGroupBox("3 · Filter tambahan (opsional — kosong = seluruh "
                       "nilai)", content)
        g3.setToolTip(
            "Mempersempit baris sumber yg diproses. '(semua)' = tanpa "
            "filter utk kriteria itu. SOURCE DATA sudah disaring oleh "
            "pilihan langkah 1.\nReset Semua Filter mengembalikan "
            "seluruh kriteria ke '(semua)'.")
        v3 = QVBoxLayout(g3)
        v3.setSpacing(4)
        f3 = QFormLayout()
        f3.setSpacing(4)
        self._flt_jenis = self._make_filter_combo("JENIS")
        self._flt_barang = self._make_filter_combo("NAMA BARANG")
        self._flt_resto = self._make_filter_combo("NAMA RESTO")
        self._flt_ket = self._make_filter_combo("KETERANGAN")
        f3.addRow("JENIS:", self._flt_jenis)
        f3.addRow("NAMA BARANG:", self._flt_barang)
        f3.addRow("NAMA RESTO:", self._flt_resto)
        f3.addRow("KETERANGAN asal:", self._flt_ket)
        v3.addLayout(f3)
        frow = QWidget(g3)
        frl = QHBoxLayout(frow)
        frl.setContentsMargins(0, 0, 0, 0)
        frl.setSpacing(6)
        b_reset = QPushButton("↺ Reset Semua Filter", frow)
        b_reset.setToolTip("Kembalikan SELURUH filter ke '(semua)'.")
        b_reset.clicked.connect(self._on_reset_filters)
        frl.addWidget(b_reset)
        frl.addStretch(1)
        v3.addWidget(frow)
        # Ringkasan cakupan filter (selalu tampil — transparan).
        self._lbl_flt = QLabel("JENIS: Semua | BARANG: Semua | RESTO: "
                               "Semua | KETERANGAN: Semua", g3)
        self._lbl_flt.setObjectName("hint")
        self._lbl_flt.setWordWrap(True)
        v3.addWidget(self._lbl_flt)
        # Peringatan satu barang (P1-3 — jangan biarkan user tak sadar
        # proses hanya mencakup satu barang).
        self._lbl_flt_warn = QLabel("", g3)
        self._lbl_flt_warn.setStyleSheet("color:#b45309;")
        self._lbl_flt_warn.setWordWrap(True)
        self._lbl_flt_warn.hide()
        v3.addWidget(self._lbl_flt_warn)
        cl.addWidget(g3)

        # ============ 4 · Hari ============
        g4 = QGroupBox("4 · Hari yg dipindahkan", content)
        g4.setToolTip(
            "Default disarankan: SEMUA hari bernilai > 0 per baris "
            "(baris dgn nilai 0 di hari itu tak ikut). Manual: centang "
            "hari spesifik.")
        v4 = QVBoxLayout(g4)
        v4.setSpacing(4)
        self._rb_auto = QRadioButton(
            "Semua hari yg bernilai > 0 (disarankan)", g4)
        self._rb_auto.setChecked(True)
        self._rb_manual = QRadioButton("Pilih hari manual", g4)
        self._rb_auto.toggled.connect(self._on_day_mode)
        self._rb_manual.toggled.connect(self._on_day_mode)
        v4.addWidget(self._rb_auto)
        v4.addWidget(self._rb_manual)
        drow = QWidget(g4)
        drl = QHBoxLayout(drow)
        drl.setContentsMargins(0, 0, 0, 0)
        drl.setSpacing(6)
        b_dall = QPushButton("Pilih Semua Hari", drow)
        b_dall.clicked.connect(lambda: self._set_all_days(True))
        drl.addWidget(b_dall)
        b_dnone = QPushButton("Kosongkan Pilihan", drow)
        b_dnone.clicked.connect(lambda: self._set_all_days(False))
        drl.addWidget(b_dnone)
        drl.addStretch(1)
        v4.addWidget(drow)
        dhost = QWidget(g4)
        self._days_grid = QGridLayout(dhost)
        self._days_grid.setContentsMargins(0, 0, 0, 0)
        self._days_grid.setSpacing(3)
        self._day_checks: dict[str, QCheckBox] = {}
        for i, d in enumerate(range(1, 32)):
            cb = QCheckBox(f"h{d}", dhost)
            cb.stateChanged.connect(self._schedule_recompute)
            self._days_grid.addWidget(cb, i // 8, i % 8)
            self._day_checks[str(d)] = cb
        v4.addWidget(dhost)
        dhost.setEnabled(False)
        self._days_host = dhost
        cl.addWidget(g4)

        # ============ 5 · Mode transaksi (P1-4) ============
        g5 = QGroupBox("5 · Mode transaksi saat ditulis ke Excel", content)
        g5.setToolTip(
            "MODE AMAN (default): seluruh transfer di SATU file harus "
            "lolos validasi saat penulisan. Satu saja gagal (target "
            "ambigu / nilai berubah sejak staging / konflik) → SELURUH "
            "transaksi file itu DIBATALKAN — tidak ada yang ditulis, "
            "termasuk koreksi nilai lain di file yang sama (tidak ada "
            "setengah transaksi).\nMODE PARSIAL: transfer valid tetap "
            "ditulis; yang gagal dilaporkan jujur per baris & tetap di "
            "staging utk dicoba ulang.")
        v5 = QVBoxLayout(g5)
        v5.setSpacing(4)
        mrow = QWidget(g5)
        mrl = QHBoxLayout(mrow)
        mrl.setContentsMargins(0, 0, 0, 0)
        mrl.setSpacing(16)
        self._rb_aman = QRadioButton("🛡 MODE AMAN (disarankan)", mrow)
        self._rb_parsial = QRadioButton("⚖ MODE PARSIAL", mrow)
        self._rb_aman.setChecked(True)  # P1-4 — Mode Aman pilihan awal
        for rb in (self._rb_aman, self._rb_parsial):
            rb.toggled.connect(self._on_mode_changed)
            mrl.addWidget(rb)
        mrl.addStretch(1)
        v5.addWidget(mrow)
        self._lbl_mode = QLabel(
            "Mode Aman: satu transfer gagal validasi → SELURUH transaksi "
            "file itu dibatalkan (termasuk koreksi nilai lain di file "
            "yg sama) — tidak ada setengah-transaksi.", g5)
        self._lbl_mode.setObjectName("hint")
        self._lbl_mode.setWordWrap(True)
        v5.addWidget(self._lbl_mode)
        cl.addWidget(g5)

        # ============ 6 · Preview (P2-1/2/3/4) ============
        g6 = QGroupBox("6 · Preview sebelum ditampung", content)
        g6.setToolTip(
            "Ringkasan cakupan + rincian per transfer. Ambigu = >1 baris "
            "tujuan cocok identitas — DILEWATI (diproses manual lewat "
            "pop-up Pindah Keterangan; tidak dipilih acak).\nTotal nilai "
            "dipisah PER SATUAN (GR/KG/PCS tak dijumlah lintas satuan).")
        v6 = QVBoxLayout(g6)
        v6.setSpacing(4)
        self._lbl_prev = QLabel("Menghitung…", g6)
        self._lbl_prev.setWordWrap(True)
        v6.addWidget(self._lbl_prev)

        # P2-4 — baris pencarian & filter preview (tampilan saja).
        pfrow = QWidget(g6)
        pfl = QHBoxLayout(pfrow)
        pfl.setContentsMargins(0, 0, 0, 0)
        pfl.setSpacing(6)
        self._pf_search = QLineEdit(pfrow)
        self._pf_search.setPlaceholderText("Cari barang / resto…")
        self._pf_search.setClearButtonEnabled(True)
        self._pf_search.setToolTip("Saring TAMPILAN preview (barang / "
                                  "resto / SOURCE DATA) — tidak mengubah "
                                  "daftar entry yg akan ditampung.")
        self._pf_search.textChanged.connect(self._rerender_preview_only)
        pfl.addWidget(self._pf_search, 1)
        self._pf_sd = QComboBox(pfrow)
        self._pf_asal = QComboBox(pfrow)
        self._pf_tujuan = QComboBox(pfrow)
        self._pf_status = QComboBox(pfrow)
        for cb, label in ((self._pf_sd, "SD"),
                          (self._pf_asal, "Asal"),
                          (self._pf_tujuan, "Tujuan"),
                          (self._pf_status, "Status")):
            cb.addItem("(semua)", "")
            cb.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
            cb.setToolTip("Filter TAMPILAN preview (tampilan saja — "
                          "tidak mengubah daftar entry).")
            cb.currentIndexChanged.connect(self._rerender_preview_only)
            pfl.addWidget(QLabel(f"{label}:", pfrow))
            pfl.addWidget(cb, 1)
        for txt in ("Siap", "Ambigu", "Dilewati", "Tujuan Baru"):
            self._pf_status.addItem(txt, txt)
        b_pf_reset = QPushButton("↺ Reset", pfrow)
        b_pf_reset.setToolTip("Kosongkan seluruh filter preview.")
        b_pf_reset.clicked.connect(self._on_reset_preview_filter)
        pfl.addWidget(b_pf_reset)
        v6.addWidget(pfrow)

        self._preview = QTableWidget(0, 9, g6)
        self._preview.setHorizontalHeaderLabels([
            "SOURCE DATA", "BARANG", "RESTO", "KET. ASAL", "KET. TUJUAN",
            "BARIS SUMBER → TUJUAN", "NILAI DIPINDAHKAN", "SATUAN",
            "SEBELUM → SESUDAH (per hari)"])
        ph = self._preview.horizontalHeader()
        ph.setSectionResizeMode(0, ph.ResizeMode.ResizeToContents)
        ph.setSectionResizeMode(1, ph.ResizeMode.Stretch)
        ph.setSectionResizeMode(2, ph.ResizeMode.ResizeToContents)
        ph.setSectionResizeMode(3, ph.ResizeMode.ResizeToContents)
        ph.setSectionResizeMode(4, ph.ResizeMode.ResizeToContents)
        ph.setSectionResizeMode(5, ph.ResizeMode.ResizeToContents)
        ph.setSectionResizeMode(6, ph.ResizeMode.ResizeToContents)
        ph.setSectionResizeMode(7, ph.ResizeMode.ResizeToContents)
        ph.setSectionResizeMode(8, ph.ResizeMode.Stretch)
        self._preview.setEditTriggers(
            QTableWidget.EditTrigger.NoEditTriggers)
        self._preview.verticalHeader().setVisible(False)
        self._preview.setAlternatingRowColors(True)
        self._preview.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows)
        self._preview.setMinimumHeight(150)
        self._preview.itemClicked.connect(self._show_detail_for_row)
        v6.addWidget(self._preview, 1)

        self._lbl_pf = QLabel("", g6)  # "menampilkan X dari Y · total Z"
        self._lbl_pf.setObjectName("hint")
        v6.addWidget(self._lbl_pf)

        # P2-2 — rincian per hari yang bisa diperluas (bukan cuma tooltip).
        drow2 = QWidget(g6)
        drl2 = QHBoxLayout(drow2)
        drl2.setContentsMargins(0, 0, 0, 0)
        drl2.setSpacing(6)
        self._btn_detail = QPushButton("▸ Rincian per hari (baris "
                                       "terpilih)", drow2)
        self._btn_detail.setCheckable(True)
        self._btn_detail.setToolTip(
            "Buka panel rincian: nilai SEBELUM → SESUDAH per hari utk "
            "baris terpilih (asal → 0; tujuan = lama + dipindah).")
        self._btn_detail.toggled.connect(self._on_detail_toggled)
        drl2.addWidget(self._btn_detail)
        drl2.addStretch(1)
        self._btn_export = QPushButton("📥 Ekspor Preview Lengkap", drow2)
        self._btn_export.setToolTip(
            "Ekspor SELURUH rencana (Siap + Ambigu + Dilewati, tanpa cap "
            "300 baris) ke file Excel BARU.\nMengandung identitas, nomor "
            "baris sumber & tujuan, nilai sebelum/sesudah per hari, "
            "alasan dilewati, + ringkasan per SATUAN.\nTIDAK mengubah "
            "staging atau file sumber.")
        self._btn_export.setEnabled(False)
        self._btn_export.clicked.connect(self._on_export_preview)
        drl2.addWidget(self._btn_export)
        v6.addWidget(drow2)
        self._detail = QPlainTextEdit(g6)
        self._detail.setReadOnly(True)
        self._detail.setMaximumHeight(120)
        self._detail.setPlaceholderText(
            "Klik baris preview utk melihat rincian nilai per hari "
            "(sebelum → sesudah, sumber & tujuan, hari lain tak berubah).")
        self._detail.setVisible(False)
        v6.addWidget(self._detail)
        cl.addWidget(g6, 1)

        scroll.setWidget(content)
        lay.addWidget(scroll, 1)
        self._scroll = scroll

        # ===== FOOTER PERMANEN (di LUAR scroll — P1-1) =====
        footer = QWidget(self)
        footer.setObjectName("massFooter")
        fl = QHBoxLayout(footer)
        fl.setContentsMargins(2, 6, 2, 2)
        fl.setSpacing(10)
        batal = QPushButton("Batal", footer)
        batal.clicked.connect(self.reject)
        fl.addWidget(batal)
        fl.addStretch(1)
        self._btn_ok = QPushButton("➡ Tampung semua ke tab Update nilai",
                                   footer)
        self._btn_ok.setStyleSheet(
            "QPushButton { background:#0f766e; color:white; "
            "font-weight:700; border:none; padding:8px 16px; "
            "border-radius:5px; }"
            "QPushButton:hover { background:#115e59; }"
            "QPushButton:disabled { background:#cbd5e1; color:#94a3b8; }")
        self._btn_ok.setToolTip(
            "Tampung SEMUA transfer ke daftar staging (tab Update "
            "nilai) SEKALIGUS.\nBELUM ditulis ke file Excel — kumpulkan "
            "operasi lain, lalu klik '💾 Proses semua ke file Excel' "
            "(satu transaksi per file + validasi + verifikasi).\n"
            "Aktif bila minimal satu SOURCE DATA terpilih memiliki "
            "pemetaan asal & tujuan yg valid. Hanya SOURCE DATA yg sudah "
            "dipetakan yg masuk preview dan staging; yg belum dipetakan "
            "diabaikan dan ditandai jelas.")
        self._btn_ok.setEnabled(False)
        self._btn_ok.clicked.connect(self._on_ok)
        fl.addWidget(self._btn_ok)
        lay.addWidget(footer)
        self._footer = footer

        # Debounce recompute (anti badut hit saat checklist diklik cepat).
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(150)
        self._timer.timeout.connect(self._recompute_dispatch)

    def _make_filter_combo(self, col: str) -> QComboBox:
        """Combo filter opsional: '(semua)' + nilai unik kolom + completer.

        v2.25.0 (P1-3): StrongFocus — scroll wheel di atas combo TIDAK
        mengganti pilihan (harus klik/fokus dulu) supaya filter tak
        berubah tanpa disadari user."""
        cb = QComboBox(self)
        cb.setEditable(True)
        cb.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        cb.setMaxVisibleItems(18)
        cb.addItem("(semua)", "")
        for v in _tr_unique_values(self._ctx.df, col, limit=3000):
            cb.addItem(v, v)
        comp = QCompleter([cb.itemText(i) for i in range(cb.count())], cb)
        comp.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        comp.setFilterMode(Qt.MatchFlag.MatchContains)
        cb.setCompleter(comp)
        # teks diketik bebas; '(semua)' = tanpa filter. currentText dipakai
        # apa adanya (norm match — teks tak cocok = 0 baris, preview jujur).
        cb.currentIndexChanged.connect(self._schedule_recompute)
        cb.editTextChanged.connect(self._schedule_recompute)
        cb.setToolTip(f"Filter {col} (kosong / '(semua)' = seluruh nilai). "
                      f"Ketik utk mencari.")
        return cb

    # ------------------------------------------------------------ aksi UI
    def _on_sd_search(self, text: str) -> None:
        t = str(text).strip().casefold()
        for i in range(self._sd_list.count()):
            item = self._sd_list.item(i)
            item.setHidden(bool(t) and t not in item.text().casefold())

    def _set_all_sd(self, checked: bool) -> None:
        state = (Qt.CheckState.Checked if checked
                 else Qt.CheckState.Unchecked)
        self._sd_list.blockSignals(True)
        for i in range(self._sd_list.count()):
            self._sd_list.item(i).setCheckState(state)
        self._sd_list.blockSignals(False)
        self._on_sd_selection_changed()

    def _selected_sds(self) -> list[str]:
        """SOURCE DATA tercentang. v2.24.1 (audit fix #3): item tersembunyi
        oleh pencarian TIDAK dibuang — tooltip pencarian berjanji "tampilan
        saja — pemilihan tak berubah". Status centang = satu-satunya sumber
        kebenaran pilihan."""
        out = []
        for i in range(self._sd_list.count()):
            item = self._sd_list.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                out.append(str(item.data(Qt.ItemDataRole.UserRole) or
                               item.text()))
        return out

    def _on_sd_item_changed(self, *_a) -> None:
        self._on_sd_selection_changed()

    def _on_sd_selection_changed(self) -> None:
        sds = self._selected_sds()
        self._lbl_sd.setText(
            f"{len(sds)} dari {len(self._sd_options)} dipilih"
            + (f": {', '.join(sds[:6])}{' …' if len(sds) > 6 else ''}"
               if sds else ""))
        self._rebuild_map_table(sds)
        self._update_map_status()
        self._schedule_recompute()

    # ---------------------------------------- pemetaan (P1-2 placeholder)
    def _mapping_status(self) -> tuple[int, int, list[str]]:
        """(n_lengkap, n_terpilih, [SD belum lengkap]) — P1-2.C/E."""
        sds = self._selected_sds()
        incomplete = [sd for sd in sds
                      if not self._map_valid_for(sd)]
        return len(sds) - len(incomplete), len(sds), incomplete

    def _map_row_for(self, sd: str) -> int | None:
        """v2.25.1 (P1-A) — index baris tabel pemetaan utk SOURCE DATA
        ini (None bila SD tak punya baris — mis. tak terpilih)."""
        for i in range(self._map_table.rowCount()):
            it = self._map_table.item(i, 0)
            if it is not None and it.text() == sd:
                return i
        return None

    def _widget_map_for(self, sd: str) -> tuple[str, str] | None:
        """v2.25.1 (P1-A) — (asal, tujuan) dari pilihan AKTUAL widget
        baris tabel utk SD ini; None bila baris/widget tak ada ATAU
        pilihan tak lengkap/tak valid (placeholder, asal==tujuan).
        Widget = SATU-SATUNYA sumber kebenaran pemetaan."""
        i = self._map_row_for(sd)
        if i is None:
            return None
        asal_cb = self._map_table.cellWidget(i, 1)
        tujuan_cb = self._map_table.cellWidget(i, 2)
        if asal_cb is None or tujuan_cb is None:
            return None
        asal = asal_cb.currentText().strip()
        tujuan = tujuan_cb.currentText().strip()
        if (asal and tujuan
                and asal_cb.currentData() != _PH_DATA
                and tujuan_cb.currentData() != _PH_DATA
                and _tr_norm(asal) != _tr_norm(tujuan)):
            return asal, tujuan
        return None

    def _map_valid_for(self, sd: str) -> bool:
        """Pemetaan SD lengkap & valid (asal≠tujuan, keduanya eksplisit).

        v2.25.1 (P1-A — fix stale mapping): bila SD punya baris di tabel
        pemetaan, pilihan AKTUAL widget = satu-satunya kebenaran —
        pemetaan lama di _map_state TIDAK lagi dipercaya sendirian
        (bug: asal diganti → tujuan kembali placeholder, tapi _map_state
        masih menyimpan pemetaan lama 'valid' → UI & data internal
        bisa berbeda)."""
        if self._map_row_for(sd) is not None:
            return self._widget_map_for(sd) is not None
        # SD tanpa baris tabel (mis. sedang tak terpilih) — jalur lama
        # utk state yang tak direpresentasikan widget mana pun.
        v = (getattr(self, "_map_state", None) or {}).get(sd)
        return bool(v) and bool(v[0]) and bool(v[1]) \
            and _tr_norm(v[0]) != _tr_norm(v[1])

    def _mappings_complete(self) -> bool:
        """True bila SELURUH SOURCE DATA terpilih telah dipetakan valid."""
        sds = self._selected_sds()
        return bool(sds) and all(self._map_valid_for(sd) for sd in sds)

    def _mappings_ready(self) -> bool:
        """True bila minimal satu SOURCE DATA terpilih punya mapping valid.

        Mapping yang belum lengkap tidak dikirim ke planner dan tidak ikut
        staging; ini memungkinkan SOURCE DATA lain yang sudah siap tetap
        diproses tanpa mengasumsikan pilihan asal/tujuan yang belum dibuat.
        """
        sds = self._selected_sds()
        return bool(sds) and any(self._map_valid_for(sd) for sd in sds)

    def _update_map_status(self) -> None:
        n_ok, n_sel, incomplete = self._mapping_status()
        if not n_sel:
            self._lbl_map.setText("Centang SOURCE DATA dulu.")
        elif incomplete:
            names = ", ".join(incomplete[:5]) + (
                f" (+{len(incomplete) - 5})" if len(incomplete) > 5 else "")
            if n_ok:
                self._lbl_map.setText(
                    f"✓ {n_ok} dari {n_sel} SOURCE DATA sudah dipetakan. "
                    f"{len(incomplete)} belum dipetakan dan TIDAK ikut "
                    f"preview/staging — tombol Tampung dapat dipakai "
                    f"untuk {n_ok} SOURCE DATA yg siap. Belum dipetakan: "
                    f"{names}")
            else:
                self._lbl_map.setText(
                    f"⚠ Belum ada pemetaan valid: {len(incomplete)} dari "
                    f"{n_sel} SOURCE DATA belum punya KETERANGAN asal & "
                    f"tujuan (placeholder berarti BELUM dipilih). Isi "
                    f"minimal satu pemetaan untuk mengaktifkan preview "
                    f"dan tombol Tampung. Belum dipetakan: {names}")
            self._lbl_map.setToolTip(
                "SOURCE DATA yang belum dipetakan (tidak ikut preview/"
                "staging):\n" +
                "\n".join(f"  • {sd}" for sd in incomplete))
        else:
            self._lbl_map.setText(
                f"✓ Pemetaan lengkap utk {n_sel} SOURCE DATA.")

    def _rebuild_map_table(self, sds: list[str]) -> None:
        """Tabel pemetaan: satu baris per SOURCE DATA terpilih; combo
        asal & tujuan MULAI dari placeholder (P1-2 — TIDAK ada default
        otomatis terpilih). Nilai pemetaan user dipertahankan
        (self._map_state)."""
        self._map_table.setRowCount(0)
        if not sds:
            return
        df = self._ctx.df
        map_state = getattr(self, "_map_state", None)
        if map_state is None:
            map_state = {}
            self._map_state = map_state
        for i, sd in enumerate(sds):
            self._map_table.insertRow(i)
            sd_item = QTableWidgetItem(sd)
            sd_item.setToolTip(f"SOURCE DATA — {sd} (nilai workbook, "
                               f"TIDAK berubah).")
            self._map_table.setItem(i, 0, sd_item)
            asal_opts = _tr_ket_options_for_sd(df, _tr_norm(sd))
            tujuan_opts = _tr_ket_options_for_sd(df, _tr_norm(sd), "")
            seen = set(tujuan_opts)
            for v in self._ket_global:
                if _tr_norm(v) not in {_tr_norm(x) for x in tujuan_opts} \
                        and v not in seen:
                    tujuan_opts.append(v)
                    seen.add(v)
            prev = map_state.get(sd)
            asal_cb = QComboBox()
            asal_cb.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
            asal_cb.setMaxVisibleItems(18)
            tujuan_cb = QComboBox()
            tujuan_cb.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
            tujuan_cb.setMaxVisibleItems(18)
            # Placeholder ASAL di depan — pilihan eksplisit user saja.
            asal_cb.addItem(_PH_KET_ASAL, _PH_DATA)
            asal_cb.addItems(asal_opts)
            if prev and prev[0] in asal_opts:
                asal_cb.setCurrentText(prev[0])
            # Placeholder TUJUAN di depan — isi ulang minus asal aktif.
            if asal_cb.currentData() != _PH_DATA:
                tujuan_opts2 = [v for v in tujuan_opts
                                if _tr_norm(v) != _tr_norm(
                                        asal_cb.currentText())]
            else:
                tujuan_opts2 = list(tujuan_opts)
            tujuan_cb.addItem(_PH_KET_TUJUAN, _PH_DATA)
            tujuan_cb.addItems(tujuan_opts2)
            if prev and prev[1] and prev[1] in tujuan_opts2:
                tujuan_cb.setCurrentText(prev[1])
            asal_cb.currentIndexChanged.connect(self._on_map_combo_changed)
            tujuan_cb.currentIndexChanged.connect(self._on_map_combo_changed)
            asal_cb.setProperty("sd", sd)
            tujuan_cb.setProperty("sd", sd)
            self._map_table.setCellWidget(i, 1, asal_cb)
            self._map_table.setCellWidget(i, 2, tujuan_cb)
            # v2.25.1 (P1-A): sinkronkan state dgn pilihan AKTUAL widget
            # baris baru — pemetaan lama yg tak bisa direpresentasikan
            # baris ini (asal/tujuan tak tersedia lagi) DIHAPUS.
            self._store_map(sd, asal_cb.currentText(),
                            tujuan_cb.currentText())
        self._sync_same_combos()

    def _store_map(self, sd: str, asal: str, tujuan: str) -> bool:
        """v2.25.1 (P1-A — fix stale mapping): simpan pemetaan HANYA bila
        pilihan aktual valid (keduanya bukan placeholder, asal≠tujuan);
        SELAIN ITU pemetaan lama utk SD ini DIHAPUS dari _map_state
        (pop) — pemetaan basi tak boleh tertinggal & terpakai staging
        saat dropdown sudah tak lagi mewakilinya."""
        if getattr(self, "_map_state", None) is None:
            self._map_state = {}
        if (asal and tujuan and asal != _PH_KET_ASAL
                and tujuan != _PH_KET_TUJUAN
                and _tr_norm(asal) != _tr_norm(tujuan)):
            self._map_state[sd] = (asal, tujuan)
            return True
        self._map_state.pop(sd, None)
        return False

    def _on_map_combo_changed(self, *_a) -> None:
        """Combo pemetaan di tabel berubah → SINKRONKAN _map_state dgn
        pilihan AKTUAL widget (v2.25.1 P1-A): pilihan lengkap & valid →
        simpan; placeholder asal/tujuan atau asal==tujuan → HAPUS
        pemetaan lama (bug stale mapping: 'Handling → Over Stock'
        tertinggal padahal dropdown kini 'Over Stock → placeholder').

        HANYA perubahan combo ASAL (dikenali via self.sender()) yang
        memicu isi-ulang opsi TUJUAN baris itu: pilihan asal user
        DIPERTAHANKAN (jangan rebuild tabel — rebuild memakai state lama
        & membuang asal baru). Tujuan lama yg masih valid utk asal baru
        DIPERTAHANKAN (P1-A.D); tujuan lama == asal baru / tak tersedia
        → kembali ke placeholder (tak pernah auto-pilih kategori
        pertama). Perubahan combo TUJUAN TIDAK refill — user memilih
        placeholder tujuan adalah keputusan yg harus dihormati
        (pemetaan dihapus, tidak dikembalikan otomatis). Anti
        rekursi: refill memakai blockSignals."""
        sender = self.sender()
        changed = False
        for i in range(self._map_table.rowCount()):
            sd_item = self._map_table.item(i, 0)
            asal_cb = self._map_table.cellWidget(i, 1)
            tujuan_cb = self._map_table.cellWidget(i, 2)
            if sd_item is None or asal_cb is None or tujuan_cb is None:
                continue
            sd = sd_item.text()
            asal = asal_cb.currentText().strip()
            if sender is asal_cb:
                # ASAL baris ini berganti → sesuaikan opsi tujuan utk
                # asal baru (asal placeholder → seluruh opsi). Tujuan
                # lama valid utk asal baru dipertahankan; selain itu
                # kembali ke placeholder.
                self._refill_tujuan_cb(tujuan_cb, sd, asal)
            # simpan bila pilihan aktual valid; HAPUS bila tidak (pop).
            self._store_map(sd, asal, tujuan_cb.currentText().strip())
            changed = True
        if changed:
            self._sync_same_combos()
            self._update_map_status()
            self._schedule_recompute()

    def _refill_tujuan_cb(self, tujuan_cb: QComboBox, sd: str,
                          asal: str) -> None:
        """Isi ulang opsi combo TUJUAN utk satu baris tabel (kecuali
        asal baru; placeholder tetap di depan & TIDAK terpilih otomatis
        — P1-2): kategori di SD itu dulu, lalu kategori lain global
        (target belum ada = baris tujuan baru). Anti signal-storm.

        v2.25.1 (P1-A.D): pilihan tujuan lama DIPERTAHANKAN bila masih
        valid & tersedia utk asal baru — hanya kembali ke placeholder
        bila tujuan lama == asal baru atau tak tersedia."""
        opts = _tr_ket_options_for_sd(self._ctx.df, _tr_norm(sd),
                                      _tr_norm(asal))
        seen = {_tr_norm(v) for v in opts}
        for v in self._ket_global:
            if _tr_norm(v) not in seen and _tr_norm(v) != _tr_norm(asal):
                opts.append(v)
                seen.add(_tr_norm(v))
        keep = tujuan_cb.currentText().strip()
        tujuan_cb.blockSignals(True)
        tujuan_cb.clear()
        tujuan_cb.addItem(_PH_KET_TUJUAN, _PH_DATA)
        tujuan_cb.addItems(opts)
        if keep and keep != _PH_KET_TUJUAN:
            idx = next((j for j, v in enumerate(opts)
                        if _tr_norm(v) == _tr_norm(keep)), -1)
            if idx >= 0:
                tujuan_cb.setCurrentIndex(idx + 1)  # +1: placeholder idx 0
        tujuan_cb.blockSignals(False)

    def _on_same_toggled(self, on: bool) -> None:
        self._same_row.setVisible(on)
        if on:
            self._same_asal.blockSignals(True)
            self._same_tujuan.blockSignals(True)
            self._same_asal.clear()
            self._same_tujuan.clear()
            self._same_asal.addItem(_PH_KET_ASAL, _PH_DATA)
            self._same_asal.addItems(self._ket_global)
            self._same_asal.setCurrentIndex(0)  # placeholder (P1-2)
            # Isi opsi tujuan: asal masih placeholder → seluruh kategori
            # (user boleh pilih tujuan dulu; opsi menyempit bila asal
            # dipilih). Placeholder tetap di depan — tak ada default.
            self._refill_same_tujuan()
            self._same_asal.blockSignals(False)
            self._same_tujuan.blockSignals(False)
            self._apply_same_map()
        self._map_table.setEnabled(not on)
        # v2.25.1 (P1-A.E): combo sama-mapping sinkron dgn pemetaan
        # per-SD yg ada (semua sama → tampil; tidak semua sama /
        # placeholder → combo sama-mapping jujur tak menyarankan apapun).
        self._sync_same_combos()
        self._update_map_status()
        self._schedule_recompute()

    def _refill_same_tujuan(self) -> None:
        """Isi ulang opsi combo TUJUAN utk asal baru — blockSignals WAJIB
        (clear()/addItems() memancar currentIndexChanged REENTRANT →
        rekursi tak terbatas + pilihan tujuan user ter-reset — audit
        v2.24.1 fix #2 dipertahankan). Placeholder tetap di depan & tak
        terpilih otomatis; pilihan tujuan lama DIPERTAHANKAN bila masih
        valid utk asal baru."""
        asal = self._same_asal.currentText()
        asal_ph = self._same_asal.currentData() == _PH_DATA
        keep = self._same_tujuan.currentText()
        opts = ([v for v in self._ket_global
                 if _tr_norm(v) != _tr_norm(asal)] if not asal_ph
                else list(self._ket_global))
        self._same_tujuan.blockSignals(True)
        self._same_tujuan.clear()
        self._same_tujuan.addItem(_PH_KET_TUJUAN, _PH_DATA)
        self._same_tujuan.addItems(opts)
        if keep and any(_tr_norm(v) == _tr_norm(keep) for v in opts):
            self._same_tujuan.setCurrentText(keep)
        self._same_tujuan.blockSignals(False)

    def _on_same_map_changed(self, *_a) -> None:
        if not self._cb_same.isChecked():
            return
        # v2.24.1 (audit fix #2): hanya perubahan ASAL yang mengubah opsi
        # TUJUAN. Sinyal dari combo TUJUAN (user memilih kategori) TIDAK
        # boleh refill — refill mereset pilihan user.
        if self.sender() is self._same_tujuan:
            self._apply_same_map()
            return
        self._refill_same_tujuan()
        self._apply_same_map()

    def _apply_same_map(self) -> None:
        """Terapkan pemetaan (asal → tujuan) yg sama ke seluruh SOURCE
        DATA terpilih (spec B.2). P1-2: pemetaan harus dipilih EKSPLISIT
        (placeholder = belum dipilih — tidak diterapkan)."""
        asal = self._same_asal.currentText().strip()
        tujuan = self._same_tujuan.currentText().strip()
        if (self._same_asal.currentData() == _PH_DATA
                or self._same_tujuan.currentData() == _PH_DATA
                or not asal or not tujuan
                or _tr_norm(asal) == _tr_norm(tujuan)):
            return
        for sd in self._selected_sds():
            self._store_map(sd, asal, tujuan)
        self._rebuild_map_table(self._selected_sds())
        self._update_map_status()
        self._schedule_recompute()

    def _sync_same_combos(self) -> None:
        """Sinkron tampilan combo sama-mapping dgn state pemetaan."""
        if not self._cb_same.isChecked():
            return
        sds = self._selected_sds()
        if not sds:
            return
        vals = {self._map_state.get(sd) for sd in sds}
        if len(vals) == 1:
            v = next(iter(vals))
            if v:
                self._same_asal.blockSignals(True)
                self._same_tujuan.blockSignals(True)
                self._same_asal.setCurrentText(v[0])
                self._refill_same_tujuan()
                self._same_tujuan.setCurrentText(v[1])
                self._same_asal.blockSignals(False)
                self._same_tujuan.blockSignals(False)

    def _on_day_mode(self, *_a) -> None:
        manual = self._rb_manual.isChecked()
        self._days_host.setEnabled(manual)
        self._schedule_recompute()

    def _set_all_days(self, checked: bool) -> None:
        for cb in self._day_checks.values():
            cb.setChecked(checked)
        self._rb_manual.setChecked(True)
        self._on_day_mode()

    # ------------------------------------------------------------ filter
    def _on_reset_filters(self) -> None:
        """P1-3 — Reset Semua Filter ke '(semua)' (sinyal diblok supaya
        tak memicu 4× recompute; satu recompute di akhir)."""
        for cb in (self._flt_jenis, self._flt_barang, self._flt_resto,
                   self._flt_ket):
            cb.blockSignals(True)
            cb.setCurrentIndex(0)  # '(semua)'
            cb.blockSignals(False)
        self._update_filter_labels()
        self._schedule_recompute()

    def _filter_summary(self) -> str:
        """P1-3 — 'JENIS: Semua | BARANG: Semua | RESTO: R1 | …'."""
        f = self._current_filters()

        def _v(x):
            return x if x else "Semua"
        return (f"JENIS: {_v(f['jenis'])} | BARANG: {_v(f['barang'])} | "
                f"RESTO: {_v(f['resto'])} | KETERANGAN: {_v(f['ket_asal'])}")

    def _update_filter_labels(self) -> None:
        """Ringkasan filter aktif + peringatan satu barang (P1-3)."""
        self._lbl_flt.setText("Cakupan filter: " + self._filter_summary())
        barang = (self._current_filters().get("barang") or "").strip()
        if barang:
            self._lbl_flt_warn.setText(
                f"⚠ NAMA BARANG difilter ke SATU item ('{barang}') — "
                f"proses hanya mencakup barang tersebut, BUKAN seluruh "
                f"barang.")
            self._lbl_flt_warn.show()
        else:
            self._lbl_flt_warn.hide()

    # ------------------------------------------------------------ mode
    def _on_mode_changed(self, *_a) -> None:
        if self._rb_aman.isChecked():
            self._lbl_mode.setText(
                "Mode Aman: satu transfer gagal validasi saat penulisan "
                "→ SELURUH transaksi file itu dibatalkan (termasuk "
                "koreksi nilai lain di file yg sama) — tidak ada "
                "setengah-transaksi.\nv2.25.1: transfer AMBIGU di preview "
                "→ tombol Tampung NONAKTIF sampai semua ambigu "
                "selesai (tidak ada entry yg ditampung sebagian tanpa "
                "disadari).")
        else:
            self._lbl_mode.setText(
                "Mode Parsial: transfer valid tetap ditulis; yang gagal "
                "dilaporkan jujur per baris & tetap di staging utk "
                "dicoba ulang. Transfer ambigu tetap DILEWATI (tidak "
                "pernah dipilih acak) — hanya transfer VALID yg "
                "ditampung.")
        # v2.25.1 (P1-B): ganti mode → evaluasi ulang status tombol
        # Tampung SEKARANG (Mode Aman + ambigu = blokir; Parsial = boleh).
        self._refresh_ok_button()
        self._schedule_recompute()  # konfirmasi & label ikut mode

    def _atomic_mode(self) -> bool:
        return self._rb_aman.isChecked()

    def _ambigu_block_active(self) -> bool:
        """v2.25.1 (P1-B): Mode Aman + preview TERKINI masih memuat
        transfer ambigu → staging DIBLOKIR total (tidak boleh ada entry
        yg ditampung — user tak boleh tak sadar sebagian baris pilihannya
        tak ikut ditampung). Selalu membaca plan TERKINI (bukan jumlah
        ambigu dr preview lama)."""
        if not self._atomic_mode():
            return False
        plan = self._plan
        if not plan:
            return False
        try:
            return int((plan.get("stats") or {}).get("n_ambiguous", 0)) > 0
        except (TypeError, ValueError):
            return False

    def _refresh_ok_button(self) -> None:
        """Tombol aktif bila ada entry dari mapping valid; Mode Aman
        tetap memblokir seluruh staging bila preview mengandung ambigu."""
        plan = self._plan
        enabled = bool(plan and plan.get("entries")) \
            and self._mappings_ready()
        if enabled and self._ambigu_block_active():
            enabled = False
        self._btn_ok.setEnabled(enabled)

    # ------------------------------------------------------------ recompute
    def _schedule_recompute(self, *_a) -> None:
        timer = getattr(self, "_timer", None)
        if timer is None:
            return
        # Invalidasi preview SEGERA, bukan setelah debounce. Tanpa ini,
        # tombol masih bisa menampung plan lama selama 150 ms atau ketika
        # worker lama selesai sebelum dispatch recompute terbaru.
        self._plan_gen += 1
        self._plan = None
        self._preview.setRowCount(0)
        self._preview_rows = []
        self._btn_ok.setEnabled(False)
        self._btn_export.setEnabled(False)
        self._lbl_prev.setText(
            "Pilihan berubah — preview sedang dihitung ulang. Tombol "
            "Tampung aktif setelah preview terbaru siap.")
        self._lbl_pf.setText("")
        timer.start()

    def _current_mappings(self) -> list[dict]:
        """v2.25.1 (P1-A): pemetaan dibaca dari pilihan AKTUAL widget
        tabel (sumber kebenaran) — pemetaan lama di _map_state yg tak
        lagi sesuai dropdown TIDAK dikirim (anti stale mapping ke
        staging/preview)."""
        maps = []
        for sd in self._selected_sds():
            pair = self._widget_map_for(sd)
            if pair is None:
                continue
            maps.append({
                "source_data": sd,
                "ket_asal": pair[0],
                "ket_tujuan": pair[1],
            })
        return maps

    def _current_filters(self) -> dict:
        def _txt(cb) -> str:
            t = cb.currentText().strip()
            return "" if t == "(semua)" else t
        return {
            "jenis": _txt(self._flt_jenis),
            "barang": _txt(self._flt_barang),
            "resto": _txt(self._flt_resto),
            "ket_asal": _txt(self._flt_ket),
        }

    def _current_day_mode(self) -> tuple[str, set]:
        if self._rb_manual.isChecked():
            return "manual", {d for d, cb in self._day_checks.items()
                              if cb.isChecked()}
        return "auto", set()

    def _recompute_dispatch(self) -> None:
        """Hitung preview dari SOURCE DATA yang sudah punya mapping valid.

        Dataset besar memakai worker background (P2-5); dataset kecil
        dihitung sinkron. SOURCE DATA terpilih tanpa mapping dilewati.
        """
        if not self._mappings_ready():
            self._clear_plan_ui()
            return
        try:
            n_rows = len(self._ctx.df) if self._ctx.df is not None else 0
        except Exception:  # noqa: BLE001 — df aneh: jalur sinkron saja
            n_rows = 0
        if n_rows >= self._ASYNC_MIN_ROWS:
            self._recompute_async()
        else:
            self._recompute()

    def _recompute(self) -> None:
        """Hitung rencana massal (sinkron — jalur kecil/test) + render."""
        if not self._mappings_ready():
            self._clear_plan_ui()
            return
        self._plan_gen += 1
        mappings = self._current_mappings()
        mode, day_sel = self._current_day_mode()
        plan = build_mass_transfer_plan(
            self._ctx.df, self._src_path, mappings,
            filters=self._current_filters(), day_mode=mode,
            day_sel=day_sel)
        self._accept_plan(plan)

    def _recompute_async(self) -> None:
        """P2-5 — dataset besar: rencana dihitung di QThread background
        (UI tetap responsif; indikator 'Menghitung…'); generation ID
        mencegah hasil recompute LAMA menimpa pilihan TERBARU."""
        self._plan_gen += 1
        gen = self._plan_gen
        self._lbl_prev.setText(
            f"Menghitung rencana transfer (background — "
            f"{len(self._ctx.df):,} baris)…")
        mode, day_sel = self._current_day_mode()
        w = _MassPlanWorker(
            gen, self._ctx.df, self._src_path, self._current_mappings(),
            self._current_filters(), mode, day_sel)
        w.plan_ready.connect(self._on_plan_ready)
        w.finished.connect(w.deleteLater)
        w.finished.connect(_prune_mass_plan_workers)
        _MASS_PLAN_WORKERS.append(w)
        w.start()

    def _on_plan_ready(self, gen: int, plan: dict) -> None:
        """Hasil worker sampai — terima HANYA bila generation masih
        terkini (anti stale-result, spec §11)."""
        if gen != self._plan_gen:
            return  # recompute baru sudah diminta — buang hasil lama
        self._accept_plan(plan)

    def _accept_plan(self, plan: dict) -> None:
        self._plan = plan
        self._render_plan(plan)
        self._update_filter_labels()

    def _clear_plan_ui(self) -> None:
        """P1-2.F — pemetaan belum lengkap: preview kosong + tombol
        nonaktif + petunjuk jelas (bukan rencana parsial yg menyesatkan)."""
        self._plan = None
        self._lbl_prev.setText(
            "Centang SOURCE DATA dan isi pemetaan asal & tujuan yang valid "
            "pada minimal satu SOURCE DATA. Preview/staging hanya memuat "
            "SOURCE DATA yang sudah dipetakan; SOURCE DATA terpilih yang "
            "belum dipetakan tidak ikut diproses.")
        self._preview.setRowCount(0)
        self._preview_rows = []
        self._lbl_pf.setText("")
        self._btn_ok.setEnabled(False)
        self._btn_export.setEnabled(False)
        self._update_map_status()
        self._update_filter_labels()

    # ------------------------------------------------------------ render
    def _preview_filter_active(self) -> bool:
        return bool(self._pf_search.text().strip()) \
            or bool(self._pf_sd.currentData()) \
            or bool(self._pf_asal.currentData()) \
            or bool(self._pf_tujuan.currentData()) \
            or bool(self._pf_status.currentData())

    def _reset_preview_filter_ui(self) -> None:
        """Isi ulang combo filter preview dari rencana terkini."""
        plan = self._plan or {}
        sd_vals: list[str] = []
        for e in plan.get("entries", []):
            v = e.get("source_data", "")
            if v and v not in sd_vals:
                sd_vals.append(v)
        for a in plan.get("ambiguous", []):
            v = a.get("sd", "")
            if v and v not in sd_vals:
                sd_vals.append(v)
        for s in plan.get("skipped", []):
            v = s.get("sd", "")
            if v and v not in sd_vals:
                sd_vals.append(v)
        ket_vals: list[str] = []
        for e in plan.get("entries", []):
            for v in (e.get("ket_asal", ""), e.get("ket_tujuan", "")):
                if v and v not in ket_vals:
                    ket_vals.append(v)
        for a in plan.get("ambiguous", []):
            for v in (a.get("ket_asal", ""), a.get("ket_tujuan", "")):
                if v and v not in ket_vals:
                    ket_vals.append(v)
        for cb, vals in ((self._pf_sd, sd_vals),
                         (self._pf_asal, ket_vals),
                         (self._pf_tujuan, ket_vals)):
            cb.blockSignals(True)
            cur = cb.currentData() or ""
            cb.clear()
            cb.addItem("(semua)", "")
            for v in vals:
                cb.addItem(v, v)
            idx = cb.findData(cur)
            cb.setCurrentIndex(idx if idx >= 0 else 0)
            cb.blockSignals(False)

    def _rerender_preview_only(self, *_a) -> None:
        """P2-4 — filter preview mengubah TAMPILAN saja: render ulang
        dari rencana terkini tanpa menghitung ulang / mengubah staging."""
        if self._plan is not None:
            self._render_plan(self._plan)

    def _on_reset_preview_filter(self) -> None:
        self._pf_search.blockSignals(True)
        self._pf_search.clear()
        self._pf_search.blockSignals(False)
        for cb in (self._pf_sd, self._pf_asal, self._pf_tujuan,
                   self._pf_status):
            cb.blockSignals(True)
            cb.setCurrentIndex(0)
            cb.blockSignals(False)
        self._rerender_preview_only()

    def _render_plan(self, plan: dict) -> None:
        st = plan["stats"]
        entries = plan["entries"]
        n_amb = st.get("n_ambiguous", 0)
        n_skip = len(plan.get("skipped") or [])
        units_txt = _fmt_unit_totals(st)
        n_selected = len(self._selected_sds())
        _, _n_sel, unmapped_sds = self._mapping_status()
        lines = [
            f"{st.get('n_mappings', 0)} SOURCE DATA dipetakan dari "
            f"{n_selected} dipilih · "
            f"{st.get('n_matched_rows', 0)} baris sumber ditemukan → "
            f"{st.get('n_transfers', 0)} transfer siap "
            f"({st.get('n_tgt_existing', 0)} ke baris tujuan existing · "
            f"{st.get('n_tgt_new', 0)} baris tujuan baru) · "
            f"{st.get('n_days', 0)} hari nilai · total per SATUAN: "
            f"{units_txt}"
        ]
        if unmapped_sds:
            names = ", ".join(unmapped_sds[:5]) + (
                f" (+{len(unmapped_sds) - 5})"
                if len(unmapped_sds) > 5 else "")
            lines.append(
                f"⚠ {len(unmapped_sds)} SOURCE DATA belum dipetakan dan "
                f"TIDAK ikut preview/staging: {names}.")
        if n_amb:
            lines.append(
                f"⚠ {n_amb} transfer AMBIGU (>1 baris tujuan cocok "
                f"identitas) — DILEWATI: proses baris itu manual lewat "
                f"pop-up Pindah Keterangan. Tidak pernah dipilih acak.")
            if self._atomic_mode():
                # v2.25.1 (P1-B): Mode Aman + ambigu = staging diblokir
                # total — tampilkan jumlah + alasan + instruksi.
                lines.append(
                    f"⛔ MODE AMAN: tombol Tampung NONAKTIF — {n_amb} "
                    f"transfer ambigu belum selesai. Tidak ada operasi "
                    f"yg ditampung selama ambigu tersisa. Selesaikan "
                    f"baris ambigu lewat pemilihan baris tujuan manual "
                    f"(pop-up Pindah Keterangan) atau perbaiki cakupan "
                    f"pemilihan, lalu buat preview ulang. Mode Parsial "
                    f"tetap dapat menampung transfer valid saja.")
        if n_skip:
            lines.append(
                f"{n_skip} baris DILEWATI (lihat tabel & rincian — alasan "
                f"per baris: tanpa nilai > 0 / duplikat / identitas).")
        self._lbl_prev.setText("\n".join(lines))
        self._reset_preview_filter_ui()
        # Tabel preview: transfer + ambigu (ditandai) + dilewati (P2-4).
        self._preview.setRowCount(0)
        self._preview_rows: list[dict] = []
        rows_spec: list[tuple[str, dict]] = \
            [(e.get("source_data", ""), e) for e in entries]
        rows_spec += [("AMBIGU", a) for a in plan.get("ambiguous") or []]
        rows_spec += [("DILEWATI", s) for s in plan.get("skipped") or []]
        flt_q = self._pf_search.text().strip().casefold()
        flt_sd = self._pf_sd.currentData() or ""
        flt_ka = self._pf_asal.currentData() or ""
        flt_kt = self._pf_tujuan.currentData() or ""
        flt_st = self._pf_status.currentData() or ""

        def _row_visible(sd: str, e: dict) -> bool:
            is_skip = sd == "DILEWATI"
            amb = not e.get("op") and not is_skip
            status = ("Dilewati" if is_skip else
                      ("Ambigu" if amb else "Siap"))
            if flt_q:
                hay = " ".join((str(e.get("barang", "")),
                                str(e.get("resto", "")),
                                str(e.get("sd", sd)))).casefold()
                if flt_q not in hay:
                    return False
            if flt_sd and (e.get("sd", sd) or sd) != flt_sd:
                return False
            if flt_ka and e.get("ket_asal", "") != flt_ka:
                return False
            if flt_kt and e.get("ket_tujuan", "") != flt_kt:
                return False
            if flt_st == "Tujuan Baru":
                return (not amb) and sd != "DILEWATI" \
                    and e.get("target_row") is None
            if flt_st:
                return status == flt_st
            return True

        visible = [(sd, e) for sd, e in rows_spec if _row_visible(sd, e)]
        shown = 0
        for sd, e in visible:
            if shown >= self._PREVIEW_CAP:
                break
            i = self._preview.rowCount()
            self._preview.insertRow(i)
            amb = not e.get("op") and sd != "DILEWATI"
            self._preview.setItem(i, 0, QTableWidgetItem(sd))
            self._preview.setItem(i, 1, QTableWidgetItem(
                e.get("barang", "")))
            self._preview.setItem(i, 2, QTableWidgetItem(
                e.get("resto", "")))
            self._preview.setItem(i, 3, QTableWidgetItem(
                e.get("ket_asal", "")))
            if sd == "DILEWATI":
                ti = QTableWidgetItem("⊘ DILEWAT")
                ti.setForeground(QColor("#64748b"))
                self._preview.setItem(i, 4, ti)
                self._preview.setItem(i, 5, QTableWidgetItem(
                    f"#{e.get('src_row')}"))
                self._preview.setItem(i, 6, QTableWidgetItem(""))
                self._preview.setItem(i, 7, QTableWidgetItem(
                    e.get("satuan", "") or "—"))
                al = QTableWidgetItem(str(e.get("alasan", "")))
                al.setForeground(QColor("#64748b"))
                self._preview.setItem(i, 8, al)
            elif amb:
                ti = QTableWidgetItem("⚠ DILEWAT")
                ti.setForeground(QColor("#b45309"))
                self._preview.setItem(i, 4, ti)
                cands = ", ".join(f"#{c}" for c in e.get("candidates", [])[:6])
                ri = QTableWidgetItem(f"#{e.get('src_row')} → {cands}")
                ri.setForeground(QColor("#b45309"))
                self._preview.setItem(i, 5, ri)
                ni = QTableWidgetItem(
                    f"{len(e.get('candidates', []))} kandidat — pilih "
                    f"manual")
                ni.setForeground(QColor("#b45309"))
                self._preview.setItem(i, 6, ni)
                self._preview.setItem(i, 7, QTableWidgetItem(
                    e.get("satuan", "") or "—"))
                al = QTableWidgetItem("AMBIGU — pilih baris tujuan manual "
                                     "via pop-up Pindah Keterangan")
                al.setForeground(QColor("#b45309"))
                self._preview.setItem(i, 8, al)
            else:
                self._preview.setItem(i, 4, QTableWidgetItem(
                    e.get("ket_tujuan", "")))
                self._preview.setItem(i, 5, QTableWidgetItem(
                    f"#{e['src_rows'][0]}"
                    + (f" → #{e['target_row']}"
                       if e.get("target_row") is not None else
                       " → BARIS BARU")))
                days = e.get("days") or {}
                day_txt = ", ".join(
                    f"h{d}={v:g}" for d, v in sorted(days.items(),
                                                     key=lambda kv: int(kv[0]))
                )[:120]
                val_item = QTableWidgetItem(
                    f"{len(days)} hari · {sum(days.values()):g}")
                val_item.setToolTip(day_txt)
                self._preview.setItem(i, 6, val_item)
                self._preview.setItem(i, 7, QTableWidgetItem(
                    e.get("satuan", "") or "—"))
                ba_item = QTableWidgetItem(self._before_after_text(e))
                ba_item.setToolTip(
                    "Per hari — asal: nilai → 0 · tujuan: lama → "
                    "lama + dipindah. Rincian penuh: klik baris + tombol "
                    "'Rincian per hari' / ekspor lengkap.")
                self._preview.setItem(i, 8, ba_item)
            self._preview_rows.append({"sd": sd, "e": e})
            shown += 1
        # Total operasi TETAP tampil meski preview difilter (P2-4).
        total_ops = len(rows_spec)
        if self._preview_filter_active():
            self._lbl_pf.setText(
                f"Menampilkan {shown} dari {len(visible)} baris cocok "
                f"filter · TOTAL operasi rencana tetap {total_ops} "
                f"(filter preview tidak mengubah daftar yg ditampung).")
        elif len(visible) > shown:
            i = self._preview.rowCount()
            self._preview.insertRow(i)
            more = QTableWidgetItem(
                f"… menampilkan {self._PREVIEW_CAP} dari {len(visible)} — "
                f"seluruh operasi tetap ditampung & bisa diekspor (📥).")
            self._preview.setItem(i, 0, more)
            self._lbl_pf.setText(
                f"Menampilkan {shown} dari {len(visible)} (cap render) · "
                f"TOTAL operasi tetap {total_ops}.")
        else:
            self._lbl_pf.setText(
                f"Menampilkan {shown} baris · total operasi rencana "
                f"{total_ops}.")
        # v2.25.1 (P1-B): Mode Aman + transfer ambigu → tombol Tampung
        # NONAKTIF (tidak ada entry ditampung sebagian tanpa disadari);
        # Mode Parsial tetap boleh menampung transfer valid saja.
        self._refresh_ok_button()
        self._btn_export.setEnabled(total_ops > 0)
        self._btn_export.setToolTip(
            "Ekspor SELURUH %d baris rencana (Siap + Ambigu + Dilewati, "
            "tanpa cap 300) ke file Excel BARU." % total_ops)
        if self._detail.isVisible():
            row = self._preview.currentRow()
            if 0 <= row < len(self._preview_rows):
                self._show_detail(self._preview_rows[row])

    @staticmethod
    def _before_after_text(e: dict) -> str:
        """P2-2 — teks ringkas 'h7: 255→0 · 40→295' per hari (asal→0,
        tujuan lama→lama+dipindah); maks 3 hari + ringkasan sisanya
        (rincian penuh di panel detail / ekspor / tooltip)."""
        days = e.get("days") or {}
        tgt = e.get("target_vals") or {}
        parts = []
        for d in sorted(days, key=int)[:3]:
            s = days.get(d, 0.0)
            t_old = tgt.get(d, 0.0)
            parts.append(f"h{d}: {s:g}→0 · {t_old:g}→{t_old + s:g}")
        if len(days) > 3:
            parts.append(f"+{len(days) - 3} hari")
        return " ; ".join(parts)

    def _show_detail_for_row(self, item: QTableWidgetItem) -> None:
        """Klik baris preview → rincian per hari di panel detail (bila
        terbuka — P2-2: bukan cuma tooltip)."""
        row = item.row()
        if 0 <= row < len(getattr(self, "_preview_rows", [])):
            self._show_detail(self._preview_rows[row])

    def _show_detail(self, payload: dict) -> None:
        e = payload.get("e") or {}
        sd = payload.get("sd", "")
        amb = not e.get("op") and sd != "DILEWATI"
        lines: list[str] = []
        if amb:
            cands = e.get("candidates") or []
            lines.append(
                f"AMBIGU — {len(cands)} baris tujuan cocok identitas "
                f"({', '.join(f'#{c}' for c in cands[:10])}"
                f"{' …' if len(cands) > 10 else ''}): pilih SATU via "
                f"pop-up Pindah Keterangan (tidak pernah otomatis).")
            lines.append(f"Baris sumber #{e.get('src_row')} · "
                         f"{e.get('barang', '')} · {e.get('resto', '')}")
            lines.append(f"{e.get('ket_asal', '')} → "
                         f"{e.get('ket_tujuan', '')} · SATUAN "
                         f"{e.get('satuan', '') or 'Tanpa Satuan'}")
        elif sd == "DILEWATI":
            lines.append(f"DILEWATI — {e.get('alasan', '')}")
            lines.append(f"SOURCE DATA {e.get('sd', '')} · baris "
                         f"#{e.get('src_row')} · {e.get('barang', '')} · "
                         f"{e.get('resto', '')}")
        else:
            tgt = e.get("target_row")
            tgt_txt = (f"#{tgt} (EXISTING)" if tgt is not None
                       else "BARIS BARU (dibuat di akhir sheet saat "
                            "ditulis — identitas & SD sumber)")
            lines.append(
                f"{e.get('barang', '')} · {e.get('resto', '')} · "
                f"{e.get('source_data', '')} · SATUAN "
                f"{e.get('satuan', '') or 'Tanpa Satuan'}")
            lines.append(f"{e.get('ket_asal', '')} → "
                         f"{e.get('ket_tujuan', '')} · baris sumber "
                         f"#{e['src_rows'][0]} → tujuan {tgt_txt}")
            days = e.get("days") or {}
            tv = e.get("target_vals") or {}
            if days:
                lines.append("Hari dipindahkan (asal: nilai → 0 · "
                            "tujuan: lama → lama + dipindah):")
                for d in sorted(days, key=int):
                    s = days.get(d, 0.0)
                    t_old = tv.get(d, 0.0)
                    lines.append(
                        f"  h{d:>2} : asal {s:g} → 0 · tujuan "
                        f"{t_old:g} → {t_old + s:g}")
                lines.append("Hari lain tidak berubah (tidak ikut "
                             "dipindahkan).")
            else:
                lines.append("(tidak ada hari bernilai — baris tak jadi "
                             "transfer)")
        self._detail.setPlainText("\n".join(lines))

    def _on_detail_toggled(self, on: bool) -> None:
        self._detail.setVisible(on)
        self._btn_detail.setText("▾ Rincian per hari (baris terpilih)"
                                 if on else
                                 "▸ Rincian per hari (baris terpilih)")
        if on:
            row = self._preview.currentRow()
            if 0 <= row < len(getattr(self, "_preview_rows", [])):
                self._show_detail(self._preview_rows[row])

    # ------------------------------------------------------------ ekspor
    def _on_export_preview(self) -> None:
        """P2-3 — ekspor SELURUH rencana (bukan tampilan terfilter/cap
        300) ke file xlsx baru; staging & file sumber tak tersentuh."""
        plan = self._plan
        if not plan:
            QMessageBox.information(
                self, "Belum ada rencana",
                "Hitung rencana transfer dulu sebelum mengekspor.")
            return
        n = (len(plan.get("entries") or []) + len(plan.get("ambiguous") or [])
             + len(plan.get("skipped") or []))
        if not n:
            QMessageBox.information(
                self, "Tidak ada baris rencana",
                "Rencana saat ini kosong (0 Siap, 0 Ambigu, 0 Dilewati).")
            return
        from datetime import datetime
        default = ("preview_pindah_keterangan_"
                   + datetime.now().strftime("%Y%m%d_%H%M") + ".xlsx")
        path, _f = QFileDialog.getSaveFileName(
            self, "Ekspor Preview Lengkap", default, "Excel (*.xlsx)")
        if not path:
            return
        try:
            res = export_mass_transfer_preview(plan, path)
        except Exception as exc:  # noqa: BLE001 — error ke user, bukan crash
            QMessageBox.warning(
                self, "Ekspor gagal",
                f"Ekspor preview gagal: {exc}")
            return
        QMessageBox.information(
            self, "Ekspor selesai",
            f"✓ {res['rows']} baris rencana (Siap + Ambigu + Dilewati) "
            f"diekspor ke:\n{res['path']}\n\n"
            f"Total per SATUAN: {_fmt_unit_totals(plan['stats'])}\n"
            f"Staging & file sumber tidak tersentuh.")

    # ------------------------------------------------------------ OK
    def _on_ok(self) -> None:
        plan = self._plan
        if not plan or not plan.get("entries"):
            QMessageBox.information(
                self, "Tidak ada transfer",
                "Tidak ada baris yang bisa dipindahkan dgn pilihan "
                "saat ini.\nPeriksa SOURCE DATA terpilih, pemetaan, "
                "filter, dan hari.")
            return
        if not self._mappings_ready():
            # Defensive: tidak boleh ada staging tanpa mapping valid.
            QMessageBox.information(
                self, "Pemetaan belum tersedia",
                "Pilih SOURCE DATA dan isi pemetaan asal serta tujuan yang "
                "valid pada minimal satu SOURCE DATA sebelum menampung.")
            return
        # v2.25.1 (P1-B): MODE AMAN + transfer ambigu → TIDAK ADA entry
        # boleh ditampung (defensif — tombol sudah nonaktif; jaga bahwa
        # sebagian baris pilihan user tak diam-diam tak ikut ditampung).
        if self._ambigu_block_active():
            st_bl = plan.get("stats") or {}
            n_amb_bl = int(st_bl.get("n_ambiguous", 0) or 0)
            QMessageBox.warning(
                self, "MODE AMAN TIDAK DAPAT MELANJUTKAN",
                "MODE AMAN TIDAK DAPAT MELANJUTKAN.\n\n"
                f"Ditemukan {n_amb_bl} transfer ambigu dari "
                f"{st_bl.get('n_transfers', 0)} rencana.\n"
                "Tidak ada operasi yang ditampung. Selesaikan baris "
                "ambigu terlebih dahulu melalui pemilihan baris tujuan "
                "secara manual (pop-up Pindah Keterangan) atau perbaiki "
                "cakupan pemilihan, kemudian buat preview kembali.\n\n"
                "Mode Parsial tetap dapat menampung transfer valid "
                "saja.")
            return
        st = plan["stats"]
        n_amb = st["n_ambiguous"]
        n_skip = len(plan.get("skipped") or [])
        _, n_selected, unmapped_sds = self._mapping_status()
        unmapped_txt = ""
        if unmapped_sds:
            names = ", ".join(unmapped_sds[:6]) + (
                f" (+{len(unmapped_sds) - 6})"
                if len(unmapped_sds) > 6 else "")
            unmapped_txt = (
                f"⚠ {len(unmapped_sds)} SOURCE DATA terpilih belum "
                f"dipetakan dan TIDAK ikut ditampung: {names}.\n")
        atomic = self._atomic_mode()
        if atomic:
            # P1-B: saat sampai sini dgn Mode Aman berarti n_amb == 0.
            amb_txt = ""
        else:
            # v2.25.1 (P1-B): Mode Parsial + ambigu → PEMBERITAHUAN
            # EKSPLISIT: hanya transfer VALID yg masuk staging; baris
            # ambigu tetap terlihat di preview & terekspor lengkap.
            amb_txt = (
                f"\n⚠ {n_amb} transfer ambigu TIDAK ikut diproses "
                f"(dilewati — selesaikan manual lewat pop-up Pindah "
                f"Keterangan; tetap tampil di preview & diekspor "
                f"lengkap).\nHANYA {st['n_transfers']} transfer VALID "
                f"yg ditampung — BUKAN seluruh baris terpilih.\n"
                if n_amb else "")
        skip_txt = (f"  Dilewati     : {n_skip} (alasan per baris di "
                    f"tabel/ekspor)\n" if n_skip else "")
        mode_txt = (
            "🛡 MODE AMAN — satu transfer gagal validasi saat penulisan → "
            "SELURUH transaksi file itu DIBATALKAN (koreksi nilai lain di "
            "file yg sama juga tidak ditulis)" if atomic else
            "⚖ MODE PARSIAL — transfer valid tetap ditulis; yang gagal "
            "dilaporkan jujur & tetap di staging utk dicoba ulang")
        flt_txt = self._filter_summary()
        confirm = QMessageBox(self)
        confirm.setIcon(QMessageBox.Icon.Question)
        confirm.setWindowTitle("Tampung transfer massal ke Update nilai")
        confirm.setText(
            f"Tampung {st['n_transfers']} operasi PINDAH KETERANGAN ke "
            f"daftar staging?\n\n"
            f"  Mode        : {mode_txt}\n\n"
            f"  SOURCE DATA : {st['n_mappings']} dipetakan dari "
            f"{n_selected} dipilih\n"
            f"{unmapped_txt}"
            f"  Baris sumber: {st['n_matched_rows']} cocok filter → "
            f"{st['n_transfers']} diproses\n"
            f"  Transfer    : {st['n_transfers']} "
            f"({st['n_tgt_existing']} ke baris existing · "
            f"{st['n_tgt_new']} baris baru)\n"
            f"  Hari nilai  : {st['n_days']}\n"
            f"  Total/satuan: {_fmt_unit_totals(st)}\n"
            f"  Filter      : {flt_txt}\n"
            f"{skip_txt}{amb_txt}"
            f"Tiap baris memakai nilai AKTUALNYA sendiri; identitas "
            f"barang·resto·jenis·satuan·source data dipertahankan.\n\n"
            f"BELUM ditulis ke file Excel — ditampung di tab Update "
            f"nilai.\nKlik '💾 Proses semua ke file Excel' di sana: satu "
            f"transaksi per file + validasi + verifikasi.")
        confirm.setStandardButtons(
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        confirm.setDefaultButton(QMessageBox.StandardButton.Yes)
        if confirm.exec() != QMessageBox.StandardButton.Yes:
            return
        confirm.deleteLater()
        self.entries = [dict(e, atomic=bool(atomic))
                        for e in plan["entries"]]
        self.accept()



class AnomaliView(FollowupTableMixin, QWidget):
    """View 'Anomali': KPI + tabel ranking (penuh) + pop-up detail.

    v2.13.8 (gel-C): 10 metode kembar ✓-follow-up/funnel diwariskan dari
    FollowupTableMixin (konsolidasi dgn HariView — dulu salinan ±250
    baris); _DISP_LRU khusus view ini = 8."""

    _DISP_LRU = 8

    def __init__(self, ctx: AppContext, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._ctx = ctx
        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(8)

        # KPI strip (nilai mengikuti filter — DD-M3)
        self._kpi = KpiStrip(self)
        lay.addWidget(self._kpi)

        # Bar kontrol: ambang skor + jumlah anomali + filter perubahan
        ctrl = QWidget(self)
        cl = QHBoxLayout(ctrl)
        cl.setContentsMargins(8, 0, 8, 0)
        cl.setSpacing(10)
        lbl = WLabel("Anomali dengan skor ≥", ctrl)
        cl.addWidget(lbl)
        self._spin_score = QSpinBox(ctrl)
        self._spin_score.setRange(0, 19)
        self._spin_score.setValue(0)
        self._spin_score.setToolTip(
            "Sembunyikan anomali ber-skor rendah (0 = tampilkan semua).\n"
            "Skor komposit maksimum = 19 (S1..S12).")
        self._spin_score.valueChanged.connect(self._on_score_changed)
        cl.addWidget(self._spin_score)
        # v2.18.7 (permintaan user: "aku bisa pilih tampilkan yang sudah
        # masuk follow up atau tampilkan semua") — combo Tampilkan: filter
        # LOKAL view (pola combo Kategori PERUBAHAN): hanya menyaring
        # tabel ini; KPI, daftar Follow Up & ekspor tak tersentuh.
        lbl_fu = WLabel("Tampilkan:", ctrl)
        lbl_fu.setToolTip(
            "Saring tabel anomali menurut status follow-up:\n"
            "• Semua = tampilkan semua anomali (bawaan);\n"
            "• ✓ Sudah masuk Follow Up = hanya baris yang sudah\n"
            "  terkumpul di daftar Follow Up (tercentang ✓).\n"
            "Filter tampilan tabel ini saja — KPI, daftar Follow Up\n"
            "dan ekspor tidak terpengaruh.")
        cl.addWidget(lbl_fu)
        self._cb_followup = QComboBox(ctrl)
        self._cb_followup.addItem("Semua", None)
        self._cb_followup.addItem("✓ Sudah masuk Follow Up", "fu")
        self._cb_followup.setToolTip(lbl_fu.toolTip())
        self._cb_followup.currentIndexChanged.connect(
            lambda _i: self._on_fu_filter())
        cl.addWidget(self._cb_followup)
        # v2.10.2 — filter kuadran perubahan vs bulan lalu (permintaan user:
        # "analisa dengan perubahan yang tinggi atau rendah"). Filter LOKAL
        # view (bukan state) — kolom PERUBAHAN hanya ada setelah enrich.
        lbl_chg = WLabel("Perubahan:", ctrl)
        lbl_chg.setToolTip(
            "Saring anomali menurut perubahan totalnya vs bulan lalu:\n"
            "• Naik Tinggi = lonjakan baru (kandidat salah input / "
            "kejadian baru);\n"
            "• Stabil = waste kronis (sudah tinggi tiap bulan — masalah "
            "proses, bukan salah ketik);\n"
            "• Baru = belum ada riwayat bulan lalu.\n"
            "Butuh file pembanding di tab 'Banding Periode'.")
        cl.addWidget(lbl_chg)
        self._cb_change = QComboBox(ctrl)
        self._cb_change.addItem("Semua", None)
        for cat in CHANGE_CATEGORIES:
            icon = {"Baru": "🆕", "Naik Tinggi": "🔺", "Naik Sedang": "↗",
                    "Stabil": "➡️", "Turun": "↘", "Turun Tinggi": "🔻"}.get(
                        cat, "")
            self._cb_change.addItem(f"{icon} {cat}", cat)
        self._cb_change.setToolTip(lbl_chg.toolTip())
        self._cb_change.setEnabled(False)  # aktif begitu pembanding ada
        self._cb_change.currentIndexChanged.connect(
            lambda _i: self._on_change_filter())
        cl.addWidget(self._cb_change)
        # v2.20.0 (permintaan user: "tambah fitur juga aku bisa hide dan
        # unhide kolom di tab anomali") — tombol menu kolom: centang =
        # tampil, lepas centang = sembunyikan (data tetap ada di model —
        # hanya setColumnHidden; record pop-up detail tetap lengkap).
        self._btn_cols = QPushButton("⇔ Kolom", ctrl)
        self._btn_cols.setToolTip(
            "Sembunyikan / tampilkan kolom tabel Anomali:\n"
            "• lepas centang = kolom disembunyikan (data tetap ada —\n"
            "  pop-up detail & ekspor tidak terpengaruh);\n"
            "• 'Tampilkan semua kolom' mengembalikan semuanya.\n"
            "Berguna utk fokus kolom tertentu di layar sempit.")
        self._btn_cols.clicked.connect(self._on_column_menu)
        cl.addWidget(self._btn_cols)
        self._lbl_count = WLabel("", ctrl)
        self._lbl_count.setObjectName("hint")
        cl.addWidget(self._lbl_count, 1)
        # v2.12.0 — aksi follow-up massal: centang SEMUA baris yang sedang
        # tampil (setelah funnel kolom menyempitkan — mis. 43 SUSUT)
        # sekaligus ke daftar Follow Up.
        self._btn_fu_all = QPushButton("☑ Centang yang tampil", ctrl)
        self._btn_fu_all.setToolTip(
            "Centang SEMUA baris anomali yang sedang tampil (hasil filter "
            "saat ini) sekaligus ke daftar Follow Up.\n"
            "Cocok dipakai setelah funnel kolom menyempitkan daftar: "
            "saring → centang massal → tinjau di tab Follow Up.")
        self._btn_fu_all.clicked.connect(self._on_check_all)
        cl.addWidget(self._btn_fu_all)
        # v2.12.4 — pengganti tombol '✕ Hapus Semua Filter' sidebar (kini
        # dihapus): lepas SEMUA filter (funnel global + lokal) sekaligus.
        self._btn_clear = QPushButton("✕ Hapus Filter", ctrl)
        self._btn_clear.setToolTip(
            "Hapus SEMUA filter yang sedang aktif — funnel kolom (global "
            "maupun tampilan), ambang skor, dan combo Tampilkan:/Perubahan: "
            "— kembali ke tampilan anomali penuh.")
        self._btn_clear.clicked.connect(self._on_clear_filters)
        cl.addWidget(self._btn_clear)
        lay.addWidget(ctrl)
        self._ctrl = ctrl  # v2.12.2: toggle ⤢ (KPI + bar kontrol)

        # v2.16.1 — SortControl di bar kontrol (dibuat setelah self._table
        # ada, lalu disisipkan ke layout ctrl). Kolom di-refresh tiap render.
        # (self._table dibuat di bawah — SortControl dibuat setelahnya.)
        self._sort: SortControl | None = None

        # Kartu tabel — memenuhi SELURUH sisa tinggi view (v2.8.1: tanpa
        # splitter/panel inline; detail hadir sebagai pop-up saat baris
        # diklik).
        table_card = Card(self)
        table_card.setMinimumHeight(240)
        tcl = QVBoxLayout(table_card)
        tcl.setContentsMargins(12, 10, 12, 10)
        tcl.setSpacing(6)
        # v2.8.0: judul satu baris (dulu wrap 2-3 baris — makan ±100px);
        # v2.12.2: judul + tombol melebarkan tabel SATU baris (pola tombol
        # kartu hasil tab Banding Periode — permintaan user "tabel anomali
        # bisa diperbesar seperti di tab banding periode").
        head = QWidget(table_card)
        hcl = QHBoxLayout(head)
        hcl.setContentsMargins(0, 0, 0, 0)
        hcl.setSpacing(8)
        title = WLabel("Tabel Anomali Ter-ranking", head)
        title.setObjectName("cardTitle")
        hcl.addWidget(title)
        hcl.addStretch(1)
        self._btn_expand = QPushButton("⤢ Perbesar Tabel", head)
        self._btn_expand.setToolTip(
            "Sembunyikan KPI & bar kontrol supaya tabel memakai seluruh\n"
            "tinggi tampilan (funnel header tetap hidup — filter tetap\n"
            "aktif). Klik lagi untuk mengembalikan.")
        self._btn_expand.clicked.connect(self._on_expand)
        hcl.addWidget(self._btn_expand)
        self._btn_full = QPushButton("⛶ Layar Penuh", head)
        self._btn_full.setToolTip(
            "Buka tabel ini di jendela LAYAR PENUH (tekan Esc atau Tutup\n"
            "untuk kembali). Centang ✓ / sort / pop-up detail tetap\n"
            "berfungsi penuh di jendela itu.")
        self._btn_full.clicked.connect(self._on_fullscreen)
        hcl.addWidget(self._btn_full)
        tcl.addWidget(head)
        self._tcl = tcl  # v2.12.2: reparent ⛶ (pulihkan index layout tabel)
        self._table = DataTable(table_card)
        self._table.setMinimumHeight(200)
        # v2.12.0 — kolom centang follow-up (✓) in-place: klik sel = flip
        # bool + sinyal check_toggled → state ctx (TANPA render ulang:
        # dataChanged satu sel, cache fit DataTable tak tersentuh).
        self._table.model().set_check_column(CHECK_COL)
        self._table.model().set_row_key_column(FP_COL)
        self._table.model().check_toggled.connect(self._on_check_toggled)
        # v2.20.0 — heatmap kolom '% to BOM' (permintaan user: "diberi warna
        # semacam heat map ... diabsolutekan dulu ... tampilkan nilai asli"):
        # background sel dari |nilai| (campur +/-), teks tetap nilai asli.
        # Skala dihitung ulang otomatis tiap set_dataframe (p99 |nilai|).
        self._table.model().set_heat_column("% to BOM")
        # v2.12.3: funnel filter + opsi sort di header tabel.
        # v2.12.4: SEMUA kolom ber-funnel (skip kolom ✓ + identitas __FP);
        # kolom mapping = state global ctx, lainnya = filter lokal view.
        # v2.19.0: + skip __FPS (daftar sidik jari anggota grup — kolom
        # internal tampilan grup, bukan nilai yang layak difilter).
        # v2.19.3: + skip __SEP (penanda baris pemisah layout sampel).
        self._table.setup_header_filters(
            _HF_COLS, self._on_header_filter, self._hf_state,
            all_cols=True,
            skip=(CHECK_COL, FP_COL, SRC_ROW_COL, FPS_LIST_COL, SEP_COL))
        self._table.selectionModel().currentRowChanged.connect(
            lambda *_: self._on_selection())
        # v2.13.5: sinyal QTableView.clicked memicu di SETIAP klik — termasuk
        # klik baris yang SAMA (currentRowChanged diam saat index tak
        # berubah). Tanpa ini: tutup pop-up (X) → klik baris sama → pop-up
        # TIDAK muncul lagi (keluhan user "klik 1× pop-up kadang tidak
        # muncul"). Guard idempoten DetailDialog membuat pemanggilan ganda
        # (currentRowChanged + clicked utk satu klik) tetap membangun sekali.
        # v2.18.6 (permintaan user: "klik sekali aja pop up langsung muncul
        # … kadang bikin klik yang gak sengaja ketriger"): klik 1× kini
        # hanya MEfollow pop-up yang SUDAH terbuka (guard isVisible di
        # _on_selection) — membuka pop-up = KLIK-GANDA / Enter
        # (_open_popup_row). v2.13.5: klik-2× → filter DIHAPUS (permintaan
        # user) — double_clicked kini berlangganan _open_popup_row.
        self._table.row_clicked.connect(lambda *_: self._on_selection())
        self._table.double_clicked.connect(self._open_popup_row)
        tcl.addWidget(self._table, 1)
        lay.addWidget(table_card, 1)

        # v2.12.2 — jendela layar penuh tabel (dibuat malas, dipakai ulang):
        # WIDGET TABEL ASLI di-reparent sementara → interaksi ✓/sort/
        # pop-up detail tetap 100% hidup (bukan salinan). Esc/Tutup →
        # dikembalikan ke kartu pada POSISI LAYOUT ASLI (index dicatat).
        self._fs_dlg: QDialog | None = None
        self._fs_idx: int = 1  # v2.12.4: head(0) + tabel(1) — slicer/hint dihapus
        # Pop-up detail (v2.8.1) — satu instance dipakai ulang.
        self._popup = DetailDialog(ctx, self)
        # v2.16.0: dengarkan signal koreksi hari dari pop-up — update model
        # df + emit dataChanged supaya tabel re-render sel baris ini.
        self._popup._panel.day_edited.connect(self._on_day_edited)

        # v2.16.1 — SortControl (tombol sort eksplisit di bar kontrol).
        # Dibuat setelah self._table ada; disisipkan ke ctrl layout.
        self._sort = SortControl(self._table, self._ctrl)
        self._ctrl.layout().insertWidget(self._ctrl.layout().count() - 1,
                                         self._sort)

        # Reaksi state — pola lazy H2: view tak terlihat → tandai dirty,
        # render saat dibuka (on_shown). View default biasanya terlihat saat
        # pipeline selesai → render langsung.
        self._dirty = True
        # v2.13.14 (gel-5 A7): set_dataset memancarkan data_ready LALU
        # filters_changed BERPASANGAN (state.py) — render penuh di
        # _on_data_ready sudah memakai state filter yang di-reset;
        # filters_changed yang menyusul = render penuh KEDUA yang identik
        # (dulu full-render ×2 tiap run saat view terlihat — audit A7:
        # docstring state.py menjanjikan 'partial refresh', kenyataannya
        # _refresh_table penuh dua kali). Flag konsumsi-sekali: skip
        # TEPAT pasangan emit itu; set_filter/drill user (filters_changed
        # yang TIDAK didahului data_ready) tetap render normal.
        self._skip_filters_once = False
        # v2.10.2: versi cache enrich (df + baseline + data/history) —
        # kombinasi sama → salinan berkolom sama dipakai ulang.
        # v2.12.1: satu slot → LRU weakref (bolak-balik antar state filter
        # dulu selalu miss → change_vs_history dihitung ulang tiap toggle).
        self._change_cache: OrderedDict[tuple, tuple] = OrderedDict()
        # v2.12.0: memo display (df + ✓/__FP) & memo fingerprint — objek
        # STABIL per objek df supaya cache fit DataTable tetap kena;
        # nilai ✓ disegarkan tiap pemakaian (state bisa berubah).
        # v2.12.1: SATU SLOT → LRU-8 per objek df (weakref — pola cache fit
        # DataTable). Diukur profil data asli: toggle slicer bolak-balik
        # antar 2 state filter → memo satu slot SELALU miss → fingerprint
        # md5 + salinan df + objek display BARU → kunci cache fit (id objek)
        # tak pernah cocok lagi → jalur 'balik baseline' yang dulu ~30 ms
        # (v2.9.0) membesar ~350 ms. LRU mengembalikan objek display PERSIS
        # sama per state → cache fit kena seperti sebelum v2.12.0.
        self._disp_cache: OrderedDict[int, tuple] = OrderedDict()
        self._fps_src: pd.DataFrame | None = None
        self._fps: pd.Series | None = None
        # v2.12.4: funnel LOKAL kolom non-ctx (SEMUA kolom ber-funnel;
        # kolom mapping tetap global). {kolom: nilai terpilih} — hanya
        # menyaring TAMPILAN tabel ini (KPI + Follow Up tak tersentuh).
        self._hfilters: dict[str, list] = {}
        # v2.20.0 — kolom TABEL yang disembunyikan user (tombol '⇔ Kolom'):
        # nama kanonik TABLE_COLS; visible_cols di _refresh_table_impl
        # mengurangi keduanya (kanonik + alias). Data TETAP di model df —
        # hanya setColumnHidden (pop-up detail/ekspor tak tersentuh).
        self._hidden_cols: set[str] = set()
        # v2.12.4: memo hasil mask per (objek display, state filter) —
        # objek mask stabil per state → cache fit DataTable tetap kena
        # (pola _disp_cache LRU; A→B→A memakai ulang objek A).
        # v2.13.13 (gel-4 A5): entri = (weakref, hasil) dgn validasi
        # identitas (lihat followup_table._mask_local — anti tabrakan id
        # pasca-GC, audit A5).
        self._mask_cache: OrderedDict[tuple, tuple] = OrderedDict()
        # v2.19.3: memo df tampilan GRUP+PEMISAH (layout sampel) — objek
        # STABIL per objek shown (pola _disp_cache LRU-8 + weakref) supaya
        # cache fit DataTable tetap kena antar-refresh (kontrak perf
        # v2.9.0/test_v2120 'display memo objek stabil').
        self._sep_cache: OrderedDict[int, tuple] = OrderedDict()
        # v2.19.1 (audit bug C): memo 1-slot df sumber anomali tanpa
        # filter baris keterangan/status (jalur rebuild lintas-tab).
        self._src_cache: tuple | None = None
        ctx.data_ready.connect(self._on_data_ready)
        ctx.filters_changed.connect(self._on_filters_changed)
        # v2.10.2: pembanding siap / pilihan combo berganti → kolom
        # BULAN LALU-PERUBAHAN muncul / dihitung ulang.
        ctx.history_ready.connect(self._on_history_ready)
        ctx.baseline_changed.connect(self._on_baseline_changed)
        # v2.12.0: daftar follow-up berubah (toggle di mana pun / bulk /
        # prune) → segarkan kolom ✓ in-place (bukan render ulang).
        ctx.followup_changed.connect(self._on_followup_changed)

    def _on_data_ready(self) -> None:
        # v2.12.1: memo display/fingerprint/enrich berasal dataset LAMA —
        # kosongkan (weakref objek tua mati sendiri, tapi salinan display
        # yang dipegang kuat dilepas instan supaya memori tak menumpuk).
        self._disp_cache.clear()
        self._fps_src, self._fps = None, None
        self._change_cache.clear()
        # v2.19.1 (audit bug C): memo df sumber ikut basi bersama dataset.
        self._src_cache = None
        # v2.19.3: memo pemisah grup ikut basi bersama dataset.
        self._sep_cache.clear()
        # v2.12.4: dataset baru → nilai funnel lokal bisa jadi tak ada lagi
        # di data baru — reset (state global sudah direset set_dataset).
        self._hfilters.clear()
        self._mask_cache.clear()
        if self.isVisible():
            self.refresh()
            # A7 (gel-5): render di atas sudah final utk dataset baru —
            # pasangan filters_changed dari set_dataset tak perlu render.
            self._skip_filters_once = True
        else:
            self._dirty = True

    def _on_filters_changed(self) -> None:
        if self._skip_filters_once:
            # A7 (gel-5): konsumsi flag — emit pasangan set_dataset.
            self._skip_filters_once = False
            return
        if self.isVisible():
            self._refresh_table()
        else:
            self._dirty = True

    def _on_history_ready(self) -> None:
        """Pembanding selesai dimuat → kolom perubahan bisa dihitung."""
        if self.isVisible():
            self._refresh_table()
        else:
            self._dirty = True

    def _on_baseline_changed(self) -> None:
        """Combo 'Banding dengan:' berganti → hitung ulang vs bulan itu."""
        if self.isVisible():
            self._refresh_table()
        else:
            self._dirty = True

    def _on_change_filter(self) -> None:
        """Combo kategori perubahan → saring tabel (lokal, tanpa state).

        Tanpa guard isVisible: combo hanya bisa diklik saat view terlihat,
        dan pemanggilan programatik (test / refresh eksternal) tetap bekerja.
        (Pola _on_score_changed — aksi kontrol = refresh langsung.)"""
        self._refresh_table()

    def _on_fu_filter(self) -> None:
        """v2.18.7 — combo "Tampilkan:" (Semua / ✓ Sudah masuk Follow Up)
        → saring tabel (lokal view, tanpa state — pola _on_change_filter)."""
        self._refresh_table()

    # ------------------------------------------------------------
    # v2.20.0 — sembunyi/tampil kolom tabel (tombol '⇔ Kolom')
    # ------------------------------------------------------------
    def _on_column_menu(self) -> None:
        """Buka menu kolom (dibangun _build_column_menu) di bawah tombol."""
        menu = self._build_column_menu()
        btn = self._btn_cols
        menu.exec(btn.mapToGlobal(QPoint(0, btn.height())))
        # v2.18.0 audit (UI-6): menu parented tak pernah dihapus otomatis
        # (per klik) — pensiunkan pasca exec (pola funnel/_on_context_menu).
        menu.deleteLater()

    def _build_column_menu(self) -> QMenu:
        """Menu kolom: centang = tampil, lepas = sembunyikan.

        Daftar = TABLE_COLS yang ada di dataset (kolom banding opsional
        tak tampil bila pembanding belum ada). Dibangun TERPISAH dari
        eksekusi supaya testable tanpa loop event modal (_on_column_menu
        memanggil ini lalu exec). Klik aksi menutup menu (perilaku
        bawaan QMenu) → refresh tabel lewat sinyal toggled."""
        mdf = self._table.model().dataframe
        cols = [c for c in TABLE_COLS if c in mdf.columns]
        menu = QMenu(self)
        menu.setToolTipsVisible(True)
        for name in cols:
            title = _TABLE_ALIASES.get(name, name)
            act = QAction(title, menu)
            act.setCheckable(True)
            act.setChecked(name not in self._hidden_cols)
            tip = COLUMN_TOOLTIPS.get(name)
            if tip:
                act.setToolTip(tip)
            act.toggled.connect(
                lambda on, n=name: self._set_column_hidden(n, not on))
            menu.addAction(act)
        menu.addSeparator()
        act_all = QAction("Tampilkan semua kolom", menu)
        act_all.setToolTip("Kembalikan SEMUA kolom tabel yang sempat "
                           "disembunyikan.")
        act_all.triggered.connect(lambda: self._show_all_columns())
        menu.addAction(act_all)
        return menu

    def _set_column_hidden(self, name: str, hidden: bool) -> None:
        """Sembunyikan/tampilkan SATU kolom (nama kanonik TABLE_COLS).

        Jalur mekanis: nama dibuang dari visible_cols pada render
        berikutnya → DataTable._auto_columns menyembunyikan + TIDAK
        mengukur lebar kolom itu (persisten lintas re-fit, beda dari
        setColumnHidden manual yang ditimpa ulang tiap auto-fit)."""
        if hidden:
            self._hidden_cols.add(name)
        else:
            self._hidden_cols.discard(name)
        if self._ctx.df is not None:
            self._refresh_table()

    def _show_all_columns(self) -> None:
        """Kembalikan semua kolom tabel yang disembunyikan."""
        if self._hidden_cols:
            self._hidden_cols.clear()
            if self._ctx.df is not None:
                self._refresh_table()

    def _reset_view_controls(self) -> None:
        """v2.13.10 (gel-1 A1+A2) — override hook mixin: reset combo
        'Kategori PERUBAHAN' ke 'Semua' (index 0).

        Combo itu filter LOKAL view yang di-apply ulang di
        _refresh_table_impl lewat currentData() — tanpa reset ini:
        (A1) tombol '✕ Hapus Filter' menjanjikan 'SEMUA' tapi kategori
        tetap aktif; (A2) dataset baru mewarisi kategori run lama.
        blockSignals: index berganti memicu currentIndexChanged →
        _on_change_filter → render — pemanggil (_on_clear_filters /
        refresh) sudah me-render SETELAH ini; tanpa blok = render ganda
        (pola _cb_mode HariView.refresh).
        v2.18.7: combo "Tampilkan:" (follow-up) ikut direset — dua combo
        filter lokal kini diperlakukan SAMA (tooltip Hapus Filter menjanjikan
        SEMUA; dataset baru tak mewarisi pilihan run lama)."""
        self._cb_change.blockSignals(True)
        self._cb_change.setCurrentIndex(0)
        self._cb_change.blockSignals(False)
        self._cb_followup.blockSignals(True)
        self._cb_followup.setCurrentIndex(0)
        self._cb_followup.blockSignals(False)

    def on_shown(self) -> None:
        """Kontrak lazy-render: view dibuka setelah data baru / filter basi."""
        if self._dirty:
            self.refresh()

    # ------------------------------------------------------------
    def refresh(self) -> None:
        """Dataset baru: KPI + tabel (filter sudah direset oleh state)."""
        self._dirty = False
        self._spin_score.blockSignals(True)
        self._spin_score.setValue(0)
        self._ctx.score_min = 0
        self._spin_score.blockSignals(False)
        # v2.13.10 (gel-1 A2): combo 'Kategori PERUBAHAN' ikut direset —
        # kategori dataset lama bisa tak ada lagi di data baru (tabel
        # diam-diah hanya menampilkan subset). Pola _cb_mode HariView
        # — dulu asimetri antar view kembar (HariView reset, ini tidak).
        self._reset_view_controls()
        self._refresh_kpi()
        self._refresh_table()

    def _on_score_changed(self, value: int) -> None:
        self._ctx.set_score_min(value)

    def _followup_filter_active(self) -> bool:
        """v2.18.7 — override hook mixin (pola _reset_view_controls):
        combo "Tampilkan:" = ✓ Sudah masuk Follow Up → keanggotaan
        follow-up = hasil filter tabel → _on_followup_changed mixin
        me-render ulang (lepas centang ✓ = baris LANGSUNG hilang),
        bukan sekadar menyegarkan kolom ✓ in-place."""
        return self._cb_followup.currentData() == "fu"

    # ------------------------------------------------------------
    # v2.21.0 — TAMPILAN GRUP per (KETERANGAN × NAMA BARANG × NAMA RESTO)
    # (permintaan user: "grouping pakai keterangan terus nama barang").
    # Override mixin baris-tunggal: ✓ grup = SEMUA sidik jari anggota
    # sekaligus.
    # ------------------------------------------------------------
    def _key_akhir(self) -> int:
        """Hari terakhir periode run (penyebut AVG grup; fallback 31)."""
        try:
            return int((self._ctx.summary or {}).get("key_akhir", 31))
        except (TypeError, ValueError):
            return 31

    # v2.19.1 (audit bug B+C) — kolom TURUNAN grup yang TIDAK boleh
    # difilter di level baris: nilai KETERANGAN grup sejak v2.21.0 =
    # KUNCI grup (nilai TUNGGAL — bisa fallback 'SUSUT'/'TRIAL' dari
    # baris ber-keterangan kosong), ANOMALY STATUS grup = paling parah
    # (worst-of-group → filter baris memangkas TOTAL grup diam-diam:
    # grup 2-anggota 100+40 tampil TOTAL 40). Keduanya difilter LEVEL
    # GRUP: isin pada df grup SETELAH agregasi (pola combo 'Perubahan:'
    # v2.19.0). Kunci grup (KETERANGAN/NAMA BARANG/NAMA RESTO) tetap
    # GLOBAL level-baris — isin kunci ≡ isin grup, TOTAL utuh, sinkron
    # antar-tab tetap hidup. JENIS BUKAN lagi kunci grup (v2.21.0):
    # filter jenis global memangkas KEANGGOTAAN grup (baris non-JENIS
    # terfilter keluar SEBELUM agregasi → TOTAL grup berubah) —
    # semantik baris, disengaja & konsisten tab Hari.
    _GRP_FILTER_COLS = frozenset({"KETERANGAN", "ANOMALY STATUS"})
    _GRP_FILTER_KEYS = frozenset({"keterangan", "status"})

    def _on_header_filter(self, col: str, key: str, values) -> None:
        """Override mixin — funnel KETERANGAN/ANOMALY STATUS = LOKAL grup.

        Funnel di tab ini menawarkan nilai KOLOM TAMPILAN (nilai grup /
        worst-of-group — menu dibaca dari df model), jadi filternya harus
        isin pada df grup, BUKAN set_filter global level-baris (nilai
        tak match baris → 0 baris; status memangkas TOTAL).
        Interaksi funnel kolom ini = AMBIL ALIH dim dari filter global
        (anti-loop: tanpa ini, membersihkan lokal membuat filter global
        — dipasang dari tab Hari — muncul kembali; baris yang barusan
        di-uncheck tetap tampil)."""
        if col in self._GRP_FILTER_COLS or key in self._GRP_FILTER_KEYS:
            vals = [v for v in (values or [])]
            if vals:
                self._hfilters[col] = vals
            else:
                self._hfilters.pop(col, None)
            gv = self._ctx.active_filters.get(key)
            if gv:
                # Lepas dim global (broadcast → render view ini + tab
                # lain; TANPA render ganda — jalur lokal tak refresh lagi).
                self._ctx.set_filter(key, None)
                return
            self._refresh_table()
            return
        FollowupTableMixin._on_header_filter(self, col, key, values)

    def _hf_state(self, col: str):
        """Override mixin — status funnel KETERANGAN/ANOMALY STATUS.

        Aktif (terisi merah) bila filter LOKAL grup aktif, ATAU filter
        GLOBAL dim itu aktif (dipasang dari tab Hari — data grup ikut
        tersaring level grup oleh _anomali_source_df + _grp_global_mask).
        Utk kasus global, nilai yg dikembalikan = nilai grup yg SEDANG
        TAMPIL (cache per-render _grp_paint_vals) supaya menu funnel
        membuka dgn centangan yg benar (nilai grup — bukan nilai baris
        global yg tak pernah match)."""
        if col in self._GRP_FILTER_COLS:
            v = self._hfilters.get(col)
            if v:
                return list(v)
            key = _HF_COLS.get(col)
            gv = self._ctx.active_filters.get(key) if key else None
            if isinstance(gv, list) and gv or (isinstance(gv, str) and gv):
                paint = getattr(self, "_grp_paint_vals", None) or {}
                return list(paint.get(col) or [])
            return None
        return FollowupTableMixin._hf_state(self, col)

    def _grp_global_mask(self, shown: pd.DataFrame, col: str):
        """Mask level-grup utk filter GLOBAL dim kolom turunan (v2.19.1;
        keterangan fallback-aware v2.21.1).

        Filter global keterangan/status dipasang dari tab HARI (level
        baris di sana). Di view grup, penerapannya:
        - KETERANGAN  : nilai grup TUNGGAL (kunci grup v2.21.0 — bukan
          lagi join 'A | B') dicocokkan langsung via
          _keterangan_group_mask; pilihan '(kosong)' (NaN) mencocokkan
          klaster fallback (keterangan = JENIS baris kosong) supaya
          tab Anomali & tab Hari sepakat soal baris kosong.
        - ANOMALY STATUS: worst-of-group (nilai yg TAMPIL di kolom) in
          vals — konsisten dgn kolom tampilan.
        Return None bila dim tak difilter global (funnel lokal sudah
        di-apply _mask_local di atas — isin nilai grup persis)."""
        v = self._hfilters.get(col)
        if v:
            return None  # lokal aktif — global diambil alih (anti-loop)
        key = _HF_COLS.get(col)
        gv = self._ctx.active_filters.get(key) if key else None
        if isinstance(gv, list) and gv:
            vals = gv
        elif isinstance(gv, str) and gv:
            vals = [gv]
        else:
            return None
        if col == "KETERANGAN":
            return _keterangan_group_mask(shown, vals)
        return shown[col].isin(vals)

    def _anomali_source_df(self) -> pd.DataFrame | None:
        """v2.19.1 (audit bug C lintas-tab) — df anomali TANPA filter
        baris-level keterangan/status.

        Filter global kedua dim itu (dipasang dari funnel tab Hari /
        drill pop-up baris) diterapkan LEVEL GRUP di view ini (lihat
        _refresh_table_impl) supaya TOTAL grup tak terpangkas diam-diam.
        Tanpa filter itu aktif → ctx.anomali_df() apa adanya (memoized,
        objek stabil → cache fit/enrich tetap kena). Memo 1-slot utk
        jalur rebuild (df baru per panggilan tanpa memo akan terus
        me-miss cache enrich change_vs_history)."""
        ctx = self._ctx
        af = ctx.active_filters or {}
        if not any(af.get(k) for k in self._GRP_FILTER_KEYS):
            self._src_cache = None
            return ctx.anomali_df()
        if ctx.df is None:
            return None
        sig = (id(ctx.df), ctx.data_version, ctx.score_min,
               tuple(sorted((k, tuple(v) if isinstance(v, list) else v)
                            for k, v in af.items()
                            if k not in self._GRP_FILTER_KEYS)))
        cached = self._src_cache
        if cached is not None and cached[0] == sig and cached[1] is not None:
            return cached[1]
        safe = {k: v for k, v in af.items()
                if k not in self._GRP_FILTER_KEYS}
        base = _apply_filters(ctx.df, safe) if safe else ctx.df
        # v2.19.8 — baris Normal TIDAK lagi dibuang (permintaan user:
        # "tampilkan semua data"). Ambang skor (spinner "Skor ≥") tetap
        # jalan — TANPA filter keterangan/status (lokal grup via funnel).
        if ctx.score_min > 0 and "ANOMALY SCORE" in base.columns:
            base = base[pd.to_numeric(base["ANOMALY SCORE"], errors="coerce")
                        .fillna(0) >= ctx.score_min]
        self._src_cache = (sig, base)
        return base

    def _display_df(self, df: pd.DataFrame) -> pd.DataFrame:
        """Override mixin — df tampilan = AGRAGASI GRUP per item×cabang.

        Memo LRU per objek df (pola mixin — objek stabil → cache fit
        DataTable kena antar-state); ✓ grup disegarkan tiap pemakaian.
        Bila df TAK punya kunci grup (fixture minimal), fallback jalur
        mixin baris-tunggal supaya tabel tetap tampil (defensif).
        v2.21.0 — kunci grup = GROUP_KEYS grouping.py (KETERANGAN dulu)."""
        if df is None or df.empty or not all(
                k in df.columns for k in GROUP_KEYS):
            return FollowupTableMixin._display_df(self, df)
        key = id(df)
        entry = self._disp_cache.get(key)
        if entry is not None and entry[0]() is df and entry[1] is not None:
            self._disp_cache.move_to_end(key)
            disp = entry[1]
            self._refresh_check_col(disp)
            return disp
        baseline = self._ctx.banding_baseline_effective()
        fps = self._fps_for(df)
        disp = group_anomali_display(
            df, fps, self._ctx.config,
            key_akhir=self._key_akhir(),
            has_baseline=baseline is not None)
        disp.insert(0, CHECK_COL, False)
        self._refresh_check_col(disp)
        self._disp_cache[key] = (weakref.ref(df), disp)
        while len(self._disp_cache) > self._DISP_LRU:
            self._disp_cache.popitem(last=False)
        return disp

    def _separated_df(self, shown: pd.DataFrame) -> pd.DataFrame:
        """v2.19.3 — df tampilan GRUP urut-sampel + BARIS PEMISAH kosong.

        Urut (KETERANGAN, NAMA BARANG, NAMA RESTO) lalu sisip pemisah antar
        grup (KETERANGAN, NAMA BARANG) — layout SAMPEL TAMPILAN BARU.xlsx di
        TABEL tab Anomali (v2.21.0 kunci pertama JENIS → KETERANGAN —
        permintaan user: "grouping pakai keterangan terus nama barang").
        Memo LRU per objek shown (pola _display_df) — objek df
        ber-pemisah STABIL antar-refresh → cache fit DataTable tetap
        kena (kontrak perf v2.9.0). Defensif: grouping/tanpa kunci grup /
        error → shown apa adanya (tabel tetap jalan tanpa spasi).
        """
        try:
            if (shown is None or shown.empty
                    or not all(k in shown.columns for k in GROUP_KEYS)):
                return shown
            key = id(shown)
            entry = self._sep_cache.get(key)
            if (entry is not None and entry[0]() is shown
                    and entry[1] is not None):
                self._sep_cache.move_to_end(key)
                return entry[1]
            disp = shown.sort_values(
                GROUP_KEYS, na_position="last", kind="mergesort")
            disp = insert_group_separators(disp)
            self._sep_cache[key] = (weakref.ref(shown), disp)
            while len(self._sep_cache) > self._DISP_LRU:
                self._sep_cache.popitem(last=False)
            return disp
        except Exception:  # noqa: BLE001 — layout spasi opsional, defensif
            return shown

    def _refresh_check_col(self, d: pd.DataFrame) -> None:
        """Override hook mixin — ✓ GRUP = ADA anggota yang tercentang."""
        if (CHECK_COL in d.columns and _GRP_FPS_COL in d.columns):
            fset = self._ctx.followup_set()
            d[CHECK_COL] = [
                any(str(f) in fset for f in fps)
                if isinstance(fps, tuple) else False
                for fps in d[_GRP_FPS_COL]]
        elif CHECK_COL in d.columns and FP_COL in d.columns:
            d[CHECK_COL] = d[FP_COL].isin(self._ctx.followup_set())

    def _on_check_toggled(self, row: int, checked: bool) -> None:
        """Override mixin — klik ✓ GRUP = masukkan/keluarkan SEMUA baris
        anggota grup (satu broadcast, pola add/remove_followup_many)."""
        rec = self._table.model().record(row)
        fps = rec.get(_GRP_FPS_COL) if rec is not None else None
        if not isinstance(fps, tuple) or not fps:
            return FollowupTableMixin._on_check_toggled(self, row, checked)
        members = [str(f) for f in fps if str(f) not in ("", "nan")]
        if checked:
            self._ctx.add_followup_many(members)
        else:
            self._ctx.remove_followup_many(members)
        n = len(self._ctx.followup_keys)
        self._ctx.set_status(
            (f"✓ {fmt_id(len(members))} baris grup masuk Follow Up"
             if checked else
             f"✓ {fmt_id(len(members))} baris grup dikeluarkan")
            + f" — total {fmt_id(n)} baris", "done")

    def _on_check_all(self) -> None:
        """Override mixin — '☑ Centang yang tampil': semua baris ANGGOTA
        semua grup yang tampil masuk follow-up (SATU broadcast)."""
        mdf = self._table.model().dataframe
        if (mdf is None or len(mdf) == 0
                or _GRP_FPS_COL not in mdf.columns):
            return FollowupTableMixin._on_check_all(self)
        all_fps: list[str] = []
        seen: set[str] = set()
        for fps in mdf[_GRP_FPS_COL]:
            if isinstance(fps, tuple):
                for f in fps:
                    s = str(f)
                    if s and s != "nan" and s not in seen:
                        seen.add(s)
                        all_fps.append(s)
        if not all_fps:
            self._ctx.set_status("Tidak ada baris yang tampil — longgarkan "
                                 "filter dulu.", "error")
            return
        added = self._ctx.add_followup_many(all_fps)
        total = len(self._ctx.followup_keys)
        if added:
            self._ctx.set_status(
                f"✓ {fmt_id(added)} baris masuk Follow Up — total "
                f"{fmt_id(total)}", "done")
        else:
            self._ctx.set_status(
                f"Semua baris yang tampil sudah tercentang (total "
                f"{fmt_id(total)})", "done")

    def _refresh_table(self) -> None:
        """v2.8.3 — titik tunggal SEMUA jalur render tabel (filter/search/
        rentang hari/Hapus Filter/drill-down/dataset baru) dibungkus
        busy_feedback: cursor sibuk + pesan status "⏳ …" dipasang SEBELUM
        kerja berat sinkron (auto-fit kolom + ukur tinggi baris per sel;
        diukur data asli: 75–460 ms sandbox = 1–2+ dtk di laptop user) —
        proses terlihat 'masih jalan', bukan beku senyap. Selesai → durasi
        dilaporkan ke status bar.
        v2.13.13 (gel-4 D6): first-run TANPA dataset TIDAK dibungkus —
        busy_feedback akan mengklaim "✓ Menyaring & menampilkan data
        selesai (0 ms)" padahal tak ada data yang disaring (residual D6
        gel-2 — user membaca pekerjaan filter sebagai hasil akhir).
        Render BERDATA tetap dibungkus utuh (kerja nyata)."""
        if self._ctx.df is None:
            self._refresh_table_impl()
            return
        with busy_feedback(self._ctx.set_status, "Menyaring & menampilkan data"):
            self._refresh_table_impl()

    def _refresh_table_impl(self) -> None:
        # v2.7.0 (V26-L12): dataset/filter berubah → seleksi + detail lama
        # bisa basi (record terpilih mungkin sudah tak lolos filter) —
        # kosongkan keduanya (model reset mengosongkan seleksi).
        # v2.8.1: panel detail kini di pop-up → tutup + kosongkan.
        self._table.clearSelection()
        self._popup.hide()
        self._popup._panel.clear()
        # Sinkron spin ambang skor (reset eksternal, mis. tombol Hapus Filter)
        if self._spin_score.value() != self._ctx.score_min:
            self._spin_score.blockSignals(True)
            self._spin_score.setValue(self._ctx.score_min)
            self._spin_score.blockSignals(False)
        # v2.19.1 (audit bug C): df sumber TANPA filter baris keterangan/
        # status — kedua dim itu kolom TURUNAN grup (join alasan /
        # worst-of-group), filternya diterapkan LEVEL GRUP setelah
        # agregasi supaya TOTAL grup tak terpangkas diam-diam.
        df = self._anomali_source_df()
        if df is None:
            self._table.set_dataframe(None)
            self._lbl_count.setText("Belum ada data — buka tab Pipeline, pilih workbook, jalankan.")
            return
        # v2.10.2 — kolom perubahan vs bulan lalu (permintaan user: "persen
        # perubahan ke anomali sebagai analisa perubahan tinggi/rendah").
        # Enrich di SALINAN (kontrak 'konsumen hanya membaca' — mem-memo per
        # (df, baseline, versi) supaya refresh dgn state sama mengembalikan
        # objek sama → cache fit DataTable tetap kena).
        baseline = self._ctx.banding_baseline_effective()
        if baseline is not None and not df.empty:
            key = (id(df), self._ctx.data_version, self._ctx.history_version,
                   id(baseline))
            cached = self._change_cache.get(key)
            if cached is not None and cached[0]() is df:
                self._change_cache.move_to_end(key)
                df = cached[1]
            else:
                src = df  # weakref menunjuk SUMBER (df ter-reassign di bawah)
                with busy_feedback(
                        self._ctx.set_status,
                        "Menghitung perubahan vs bulan lalu"):
                    df = change_vs_history(df, baseline, self._ctx.config)
                    # v2.13.0: PROFIL "+ Baru" (pasangan tidak ada/nol di
                    # bulan pembanding) — dibaca dari kolom BULAN LALU yang
                    # baru dihitung; idempoten, vektor, murah.
                    df = annotate_profile_vs_history(df)
                self._change_cache[key] = (weakref.ref(src), df)
                while len(self._change_cache) > 4:
                    self._change_cache.popitem(last=False)
        # Filter kategori perubahan (LOKAL view — bukan state): hanya
        # menyaring tampilan, KPI/label lain tidak terpengaruh.
        # v2.19.0: filter kini LEVEL GRUP (dijalankan SETELAH agregasi —
        # lihat bawah); dulu level baris sebelum grouping, yang membuat
        # TOTAL grup terpangkas diam-diah saat kategori aktif.
        cat = self._cb_change.currentData() if self._cb_change.isEnabled() \
            else None
        self._cb_change.setEnabled(baseline is not None)
        # v2.13.14 (gel-5 C15) → v2.19.0: tooltip kolom banding menyebut
        # SUMBER pembandingnya (bulan pilihan combo Banding Periode /
        # Tipikal) — dulu label polos di SEMUA tab padahal "bulan lalu"
        # beda sumber antar tab. Alias judul sampel user ([TOTAL]/[% to
        # BOM]) dipasang bersamaan; kolom gabungan TOTAL BULAN LALU & %
        # Selisih menerima tooltip sumber pembanding (judulnya tetap nama
        # sampel — data/sort/record nama kanonik).
        lbl_b = baseline_label(baseline)
        aliases = dict(_TABLE_ALIASES)
        tips: dict[str, str] = {}
        if lbl_b:
            tips[LASTMONTH_COMBINED_COL] = (
                COLUMN_TOOLTIPS.get(LASTMONTH_COMBINED_COL, "")
                + f"\nSumber saat ini: {lbl_b} (mengikuti combo tab "
                "'Banding Periode')")
        self._table.model().set_header_map(aliases or None)
        self._table.model().set_tooltip_map(tips or None)
        # v2.7.0 (V26-C1): model memegang df PENUH (bukan irisan TABLE_COLS
        # lagi) — kolom non-tabel disembunyikan via visible_cols. Record
        # terpilih / double-klik tetap membawa SEMUA kolom (12 sinyal,
        # ANOMALY REASONS, peer, MAX, ...) ke pop-up detail + drill-down.
        # v2.19.0: df tampilan = AGRAGASI GRUP per (KETERANGAN×NAMA BARANG×
        # NAMA RESTO — kunci pertama KETERANGAN sejak v2.21.0) — sampel
        # user "SAMPEL TAMPILAN BARU.xlsx" (lihat _display_df override +
        # ui/grouping.py).
        # v2.12.0: objek display di-memo per objek df → cache fit DataTable
        # tetap kena (kontrak 'konsumen hanya membaca' utk objek LRU/enriched
        # tetap utuh — grup dibangun dari salinan).
        disp = self._display_df(df)
        # v2.12.4: funnel LOKAL kolom non-ctx — mask isin di atas display
        # (memo per state; ✓ disegarkan tiap pemakaian). 'Perubahan:' combo
        # dulu di sini — v2.19.0 dipindah SETELAH agregasi grup (lihat
        # bawah) supaya TOTAL grup tak terpangkas.
        shown = self._mask_local(disp)
        # v2.19.0 — filter kategori PERUBAHAN di level GRUP: kategori
        # dihitung dari TOTAL grup vs bulan lalu grup (bukan memangkas
        # anggota grup — TOTAL yang tampil selalu utuh).
        if cat and "PERUBAHAN" in shown.columns:
            sel = shown[shown["PERUBAHAN"] == cat]
            shown = sel.copy() if len(sel) else sel
        # v2.19.1 (audit bug B+C) — filter KETERANGAN/ANOMALY STATUS di
        # LEVEL GRUP. Funnel LOKAL kolom ini sudah di-apply _mask_local
        # di atas (isin nilai grup persis — nilai menu = nilai kolom).
        # Filter GLOBAL dim itu (dipasang dari tab Hari; df sumber sudah
        # dibangun tanpa keduanya oleh _anomali_source_df) diterapkan di
        # sini: KETERANGAN = keanggotaan alasan dalam join, STATUS =
        # worst-of-group — TOTAL grup tak perpangkas.
        grp_paint: dict[str, list] = {}
        for gcol in sorted(self._GRP_FILTER_COLS):
            if gcol not in shown.columns:
                continue
            mask = self._grp_global_mask(shown, gcol)
            if mask is not None:
                sel = shown[mask]
                shown = sel.copy() if len(sel) else sel
            # cache lukisan funnel: nilai kolom yg TAMPIL pasca-filter
            # (menu membuka dgn centangan benar saat global aktif).
            try:
                grp_paint[gcol] = [str(v) for v in pd.unique(shown[gcol])]
            except Exception:  # noqa: BLE001 — nilai eksotis: skip cache
                pass
        self._grp_paint_vals = grp_paint
        # v2.18.7 — combo "Tampilkan:" ✓ Sudah masuk Follow Up: hanya
        # baris ber-✓ (filter LOKAL view — KPI/daftar Follow Up tak
        # tersentuh). .copy() eksplisit: hasil slice membawa _is_copy —
        # mixin _on_followup_changed menulis kolom ✓ pada df model.
        fu_only = self._cb_followup.currentData() == "fu"
        if fu_only and CHECK_COL in shown.columns:
            sel = shown[shown[CHECK_COL].astype(bool)]
            shown = sel.copy() if len(sel) else sel
        # v2.19.1 (audit bug A): visible_cols dihitung dari df GRUP FINAL
        # (shown) — dulu dari df BARIS awal, yang tak pernah punya kolom
        # khusus grup (SOURCE DATA GABUNGAN, TOTAL BULAN LALU & % Selisih,
        # Selisih Bulan Lalu) → kolom2 inti redesain TERSEMBUNYI selamanya.
        # Alias judul WAJIB ikut (set_dataframe mencocokkan nama JUDUL/
        # alias — pola view_followup v2.12.3) tanpa merusak SortControl
        # (entri non-kanonik dibuang sejak v2.19.0).
        # v2.20.0: kolom yang disembunyikan user (tombol '⇔ Kolom') dibuang
        # dari daftar — mekanisme visible_cols dipakai (bukan setColumnHidden
        # manual) supaya status sembunyi PERSISTEN lintas auto-fit tabel.
        visible = ([CHECK_COL]
                   + [c for c in TABLE_COLS
                      if c in shown.columns and c not in self._hidden_cols]
                   + [_TABLE_ALIASES[c] for c in TABLE_COLS
                      if c in shown.columns and c in _TABLE_ALIASES
                      and c not in self._hidden_cols])
        # v2.19.3 — TABEL layout SAMPEL TAMPILAN BARU (permintaan user:
        # "tampilan di tab anomali kok gak ada spasi nya ... insert blank
        # line after each item label dari kolom jenis dan nama barang"):
        # urut per GRUP ITEM (KETERANGAN, NAMA BARANG, NAMA RESTO) — bukan
        # skor turun (dulu) — + BARIS KOSONG pemisah antar grup
        # (KETERANGAN, NAMA BARANG). v2.21.0: kunci pertama JENIS →
        # KETERANGAN (permintaan user: "grouping pakai keterangan terus
        # nama barang"). Sort by skor/angka lain tetap tersedia via
        # SortControl / klik judul (model.sort separator-aware: sort
        # kolom non-grup = tabel polos ter-ranked; sort kolom grup =
        # pemisah disisip ulang; "(urut default)" mengembalikan layout
        # grup+spasi).
        # MEMO LRU per objek shown (pola _disp_cache) — objek df ber-pemisah
        # STABIL antar-refresh supaya cache fit DataTable tetap kena
        # (kontrak perf v2.9.0; insert membangun df baru tiap kali tanpa memo).
        disp = self._separated_df(shown)
        self._table.set_dataframe(disp, sort_desc=None,
                                  narrow_hide=[SRC_GAB_COL, "PERUBAHAN"],
                                  visible_cols=visible,
                                  width_caps=_WIDTH_CAPS)
        # Aktifkan render separator (baris kosong) di model — SETELAH
        # set_dataframe (setter tak memicu render ulang; data()/flags()
        # membaca kolom __SEP per baris).
        self._table.model().set_separator_column(
            SEP_COL, group_keys=SEP_KEYS)
        # v2.16.1 — refresh pilihan kolom SortControl sesuai dataset baru
        if self._sort is not None:
            self._sort.refresh_columns()
        if len(shown) == 0:
            # v2.18.7: pesan 0-baris dibedakan per penyebab — filter
            # follow-up aktif tapi belum ada centangan vs filter/skor
            # umum (pola D6/D24: pesan kontekstual, bukan generik).
            if fu_only:
                self._lbl_count.setText(
                    "0 anomali lolos filter — belum ada baris yang masuk "
                    "Follow Up (centang ✓ dulu, atau ganti Tampilkan: ke "
                    "Semua).")
            else:
                self._lbl_count.setText("0 anomali lolos filter — longgarkan "
                                        "filter atau ambang skor.")
        else:
            self._lbl_count.setText(
                f"{fmt_id(len(shown))} grup item×cabang tampil")
        self._refresh_kpi()

    def _refresh_kpi(self) -> None:
        filtered = self._ctx.filtered_df()
        if filtered is not None:
            self._kpi.update_from(filtered)

    # ------------------------------------------------------------
    # v2.16.0 — handler signal koreksi hari dari pop-up detail
    # ------------------------------------------------------------
    def _on_day_edited(self, src_row: int, day_edits: dict,
                       total_new: object) -> None:
        """Koreksi hari tersimpan ke Excel + ctx.df diupdate oleh pop-up.

        Tugas view: update MODEL df (display copy) utk baris ini + emit
        dataChanged supaya tabel re-render sel hari + TOTAL yg berubah.

        Transparan: bila baris tak ketemu di model df (terfilter keluar
        / di-reparent ke jendela layar penuh), LOG + jangan crash — data
        ctx.df sudah benar, re-render berikutnya akan ambil nilai baru.
        Metrik turunan (AVG/MAX/skor anomali) TETAP STALE sampai re-run
        pipeline — itu kontrak yg sudah diumumkan ke user di dialog sukses.
        """
        model = None
        try:
            model = self._table.model() if self._table is not None else None
        except RuntimeError:
            model = None
        if model is None:
            self._ctx.log(
                f"[edit-pop-up] model tabel tak tersedia — skip re-render "
                f"sel. ctx.df sudah diupdate; nilai baru tampak setelah "
                f"refresh tabel berikutnya.")
            return
        mdf = model.dataframe
        if mdf is None or mdf.empty:
            self._ctx.log(
                f"[edit-pop-up] model df kosong — skip re-render sel. "
                f"Refresh tabel berikutnya ambil nilai baru.")
            return
        # v2.19.2 — tampilan GRUP: model df punya __SRC_ROWS (tuple anggota),
        # BUKAN __SRC_ROW tunggal. Cari baris grup yg anggotanya memuat
        # src_row, lalu recomput JUMLAH hari grup dari ctx.df (sum semua
        # anggota — bukan pakai nilai tunggal). Total grup = sum hari grup.
        ctx_df = self._ctx.df
        if (_GRP_SRC_ROWS_COL in mdf.columns
                and ctx_df is not None and SRC_ROW_COL in ctx_df.columns):
            grp_label = None
            for lbl, rows in mdf[_GRP_SRC_ROWS_COL].items():
                if isinstance(rows, tuple) and src_row in rows:
                    grp_label = lbl
                    break
            if grp_label is None:
                self._ctx.log(
                    f"[edit-pop-up] baris __SRC_ROW={src_row} tak tampak di "
                    f"tabel grup (terfilter keluar) — skip re-render. ctx.df "
                    f"sudah diupdate.")
                return
            # Recomput sum hari grup dari ctx.df (anggota via __SRC_ROWS).
            member_rows = list(mdf.at[grp_label, _GRP_SRC_ROWS_COL])
            src_col = ctx_df[SRC_ROW_COL]
            member_mask = src_col.isin(member_rows)
            members = ctx_df[member_mask]
            for day in day_edits:
                if day in mdf.columns and day in members.columns:
                    new_sum = pd.to_numeric(
                        members[day], errors="coerce").fillna(0.0).sum()
                    mdf.at[grp_label, day] = float(new_sum)
                    try:
                        model.notify_column_changed(day)
                    except Exception as exc:  # noqa: BLE001
                        self._ctx.log(
                            f"[edit-pop-up] WARNING: notify_column_changed "
                            f"hari {day} gagal ({exc}).")
            if "TOTAL" in mdf.columns:
                day_cols = [c for c in (str(i) for i in range(1, 32))
                            if c in members.columns]
                new_total = (pd.to_numeric(members[day_cols], errors="coerce")
                             .fillna(0.0).sum().sum() if day_cols
                             else pd.to_numeric(
                                 members.get("TOTAL", pd.Series([0])),
                                 errors="coerce").fillna(0.0).sum())
                mdf.at[grp_label, "TOTAL"] = float(new_total)
                try:
                    model.notify_column_changed("TOTAL")
                except Exception as exc:  # noqa: BLE001
                    self._ctx.log(
                        f"[edit-pop-up] WARNING: notify_column_changed TOTAL "
                        f"gagal ({exc}).")
            return
        # Jalur lama (baris tunggal — tab Hari / Follow Up / fixture tanpa
        # grouping): cari baris via __SRC_ROW langsung.
        if SRC_ROW_COL not in mdf.columns:
            self._ctx.log(
                f"[edit-pop-up] model df tak punya {SRC_ROW_COL}/{_GRP_SRC_ROWS_COL} "
                f"— skip re-render sel. Refresh tabel berikutnya ambil nilai baru.")
            return
        col = mdf[SRC_ROW_COL]
        if not pd.api.types.is_numeric_dtype(col):
            return
        mask = col == src_row
        if not mask.any():
            self._ctx.log(
                f"[edit-pop-up] baris __SRC_ROW={src_row} tak tampak di "
                f"tabel (terfilter keluar) — skip re-render sel. ctx.df "
                f"sudah diupdate.")
            return
        label = mdf.index[mask][0]
        # v2.16.2 FIX: pakai model.notify_column_changed(name) BUKAN manual
        # mdf.at + dataChanged.emit. Sebelumnya: _texts cache model TIDAK
        # di-invalidasi → sel tabel tampilkan nilai LAMA pasca-save.
        # notify_column_changed sync _arr + clear _texts + emit dataChanged
        # utk seluruh kolom (API benar, lihat models.py:531).
        for day, val in day_edits.items():
            if day in mdf.columns:
                mdf.at[label, day] = val
                try:
                    model.notify_column_changed(day)
                except Exception as exc:  # noqa: BLE001 — log, jangan crash
                    self._ctx.log(
                        f"[edit-pop-up] WARNING: notify_column_changed hari "
                        f"{day} gagal ({exc}) — tabel mungkin perlu manual "
                        f"refresh.")
        if total_new is not None and "TOTAL" in mdf.columns:
            mdf.at[label, "TOTAL"] = total_new
            try:
                model.notify_column_changed("TOTAL")
            except Exception as exc:  # noqa: BLE001 — log, jangan crash
                self._ctx.log(
                    f"[edit-pop-up] WARNING: notify_column_changed TOTAL "
                    f"gagal ({exc}) — tabel mungkin perlu manual refresh.")

    # ------------------------------------------------------------
    # v2.13.8 (gel-C): 10 metode ✓-follow-up + funnel (dulu §v2.12.0
    # s/d _on_selection) DIWARISKAN dari FollowupTableMixin —
    # konsolidasi kembar AnomaliView ⇄ HariView (±250 baris → 1 sumber).
    # ------------------------------------------------------------


    # ------------------------------------------------------------
    # v2.12.2 — MELEBARKAN TABEL (pola tab Banding Periode)
    # ------------------------------------------------------------
    def _on_expand(self) -> None:
        """Ciutkan/kembalikan KPI + bar kontrol (tabel makan tinggi penuh).

        isHidden() (bukan isVisible()) — toggle benar walau view induk
        sedang tak tampak (di-balik tab lain) — pola _on_expand PeriodeView.
        Funnel header tetap hidup: filter tetap aktif saat diperbesar."""
        collapsed = self._kpi.isHidden()
        show = collapsed
        self._kpi.setVisible(show)
        self._ctrl.setVisible(show)
        self._btn_expand.setText(
            "⤢ Perbesar Tabel" if show else "⤡ Tampilkan KPI & Filter")
        self._ctx.set_status(
            "⤡ KPI disembunyikan — tabel diperbesar" if not show
            else "⤢ KPI & filter ditampilkan kembali", "done")

    def _on_fullscreen(self) -> None:
        """Pop-out TABEL ASLI ke jendela maximized (Esc = kembali).

        Reparent widget tabel (bukan salinan render) → centang ✓, sort,
        seleksi→pop-up detail — semua tetap hidup dan IKUT TERBARUI saat
        filter berganti (model sama, sinyal sama). Posisi layout asli
        dicatat utk dipulihkan utuh saat ditutup.
        v2.13.12 (gel-3 A9): tabel 0 baris kini DIBEDAKAN — 0-baris-
        KARENA-FILTER (dataset ADA tapi funnel/skor menyaring semua)
        → pesan menyebut filter + cara melepasnya; tanpa dataset →
        arahan ke Pipeline tetap (kontrol positif; dulu kedua-duanya
        satu pesan 'belum ada data' — menyesatkan saat datanya ADA)."""
        if self._table.model().rowCount() == 0:
            df = self._ctx.df
            if df is not None and not df.empty:
                self._ctx.set_status(
                    "Tabel 0 baris — filter/ambang skor sedang menyaring "
                    "semua baris; lepas filter dulu (tombol ✕ Hapus Filter "
                    "/ naikkan ambang skor), lalu perbesar tabel.", "done")
            else:
                self._ctx.set_status(
                    "Belum ada data utk dibesarkan — jalankan pipeline dulu "
                    "(tab Pipeline)", "done")
            return
        if self._fs_dlg is None:
            dlg = QDialog(self)
            dlg.setWindowTitle(
                "Tabel Anomali — Layar Penuh (Esc = kembali)")
            dlay = QVBoxLayout(dlg)
            dlay.setContentsMargins(10, 8, 10, 8)
            dlay.setSpacing(6)
            btn = QPushButton("⤡ Kembali ke Tab (Esc)", dlg)
            btn.clicked.connect(dlg.close)
            brow = QWidget(dlg)
            brl = QHBoxLayout(brow)
            brl.setContentsMargins(0, 0, 0, 0)
            brl.addStretch(1)
            brl.addWidget(btn)
            dlay.addWidget(brow)
            # rejected = Esc (default QDialog) DAN tombol Tutup X (close-
            # Event default QDialog → reject) — satu jalur pemulihan.
            dlg.rejected.connect(self._restore_table_from_fs)
            self._fs_dlg = dlg
        idx = self._tcl.indexOf(self._table)
        self._fs_idx = idx if idx >= 0 else 1
        self._tcl.removeWidget(self._table)
        # insert DI BAWAH baris tombol (hint dihapus v2.12.4)
        self._fs_dlg.layout().insertWidget(0, self._table, 1)
        self._fs_dlg.showMaximized()
        self._fs_dlg.raise_()
        self._fs_dlg.activateWindow()
        self._ctx.set_status("⛶ Tabel anomali dibuka layar penuh — Esc "
                             "utk kembali", "done")

    def _restore_table_from_fs(self) -> None:
        """Kembalikan tabel ke kartu pada index layout asli (idempoten —
        guard parent supaya pemanggilan ganda tak mengacak urutan)."""
        if (self._fs_dlg is None
                or self._table.parent() is not self._fs_dlg):
            return
        self._fs_dlg.layout().removeWidget(self._table)
        self._tcl.insertWidget(self._fs_idx, self._table, 1)
        self._ctx.set_status("⤡ Tabel kembali ke tab Anomali", "done")

    # v2.13.5: _on_double (klik-2× → filter cabang+item) DIHAPUS atas
    # permintaan user — perilaku itu membuat pop-up detail "kadang tidak
    # muncul" (klik-2× → set_filter → render → _popup.hide() di awal
    # _refresh_table_impl; klik#1-nya malah menjadikan klik tunggal yang
    # seolah tidak membuka apa-apa). Jalur fokus drill kini HANYA tombol
    # eksplisit di pop-up detail ("🏬 Fokus cabang ini" dst. — niat user
    # jelas, tak pernah terpicu tak sengaja). Guard _batch_filters ikut
    # hilang bersama satu-satunya pemakainya.
