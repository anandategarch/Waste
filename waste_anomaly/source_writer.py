"""
source_writer.py — Tulis balik koreksi nilai HARI (1-31) langsung ke file
Excel sumber REKAP MENTAH (v2.16.0 — fitur "edit dari pop-up").

MASALAH yang diselesaikan:
Sebelumnya pop-up DetailDialog 100% read-only — user lihat detail anomali
tapi tidak bisa mengoreksi nilai waste yang salah. Koreksi harus dilakukan
manual di Excel lalu re-run pipeline. User minta: "bisa gak aku langsung
revisi nilai dari program ketika pop up?" + "disimpan langsung ke file
rekap mentahnya" + "jangan ada silent error, semua transparan dan akurat".
v2.19.4: "kalau ubah nilai langsung timpa file nya jangan buat back up" →
jalur UI default backup=False (langsung timpa file asli — user yakin
perubahan, tidak mau .bak berpuluh-puluh). backup=True tetap tersedia utk
operasi lain yang minta cadangan.

Modul ini JUJUR & TRANSPARAN (anti silent-error):
  - TIMPA LANGSUNG file asli (permintaan user v2.19.4) — tanpa backup di
    jalur UI default. Aman via rantai: tulis ke tmp → os.replace ATOMIK
    (file utuh ATAU tmp utuh, tak pernah setengah). v2.22.1: fallback
    in-place (buka r+b + salin) DIHAPUS TOTAL — commit kini MURNI
    atomik: replace gagal setelah retry ~9 dtk → file asli DIJAMIN utuh
    + hasil diselamatkan sbg <nama>_KOREKSI.xlsx + raise ramah. (Dulu
    fallback in-place menulis file asli NON-atomik; crash/listrik di
    tengah salin + backup=False = SATU-satunya salinan data user
    hancur — risiko tak acceptable.)
  - Setiap koreksi di-log eksplisit (file + konsol): siapa, baris Excel
    berapa, kolom hari berapa, nilai lama → nilai baru.
  - Validasi ketat: src_row integer ≥2 (header=row 1), day 1-31, nilai
    numerik ≥0. Input invalid → raise SourceWriteError (bukan ditelan).
  - Verifikasi post-write: baca ulang sel yang ditulis, bandingkan nilai
    yang dikembalikan engine vs nilai yang diminta — mismatch = raise
    (tulisan gagal diam-diam).
  - File terkunci (dibuka di Excel / read-only attr / AV scan) → error
    jelas, bukan crash. v2.19.4: pre-check bersihkan atribut read-only
    Windows dulu + retry backoff panjang (~9 dtk utk AV scan file 9MB).
    v2.22.1: pre-check os.open pun retry singkat (kunci transien AV /
    OneDrive) + v2.22.1 fix LEAK HANDLE: iterator openpyxl read-only
    yang tak habis dikonsumsi menahan fd file sumber terbuka →
    os.replace DIBLOKIR di Windows (WinError 5, handle tanpa
    FILE_SHARE_DELETE) → commit jatuh ke fallback berbahaya. Semua
    iterator kini ditutup eksplisit sebelum commit.
  - TOTAL (kolom 42) dihitung ulang = sum hari 1-31 supaya file tetap
    konsisten (TOTAL ≠ sum hari = korupsi data senyap).

Kontrak:
  SRC_ROW_COL = "__SRC_ROW" — kolom tersembunyi di df, nilai = nomor baris
  fisik di sheet sumber (1-based; baris 1 = header, data mulai baris 2).
  Dipasang oleh rekap_import.ensure_rekap_header() (injection point tunggal
  — row-accounting terjadi di sana). Disurvive pipeline stages (kolom
  biasa, tidak di-drop). Tidak ditampilkan (bukan anggota TABLE_COLS /
  DETAIL_COLS).

API utama:
  write_day_edits(source_path, src_row, day_edits, logger=None,
                  backup=False)
    → {"ok": True, "cells_written": int, "total_updated": bool,
       "backup": str, "sheet": str, "changes": [...]}
    → raise SourceWriteError bila gagal (pesan ramah, ada konteks).

  make_backup(source_path) → Path backup (opsional; dipakai hanya bila
    backup=True — bisa dipanggil manual sebelum operasi berbahaya).
"""
from __future__ import annotations

import logging
import os
import re
import shutil
import stat
import time
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Callable
from xml.etree import ElementTree as ET

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from .rekap_import import SRC_ROW_COL
from .utils import load_config

_LOG = logging.getLogger("waste_anomaly.source_writer")

# Kolom hari valid "1".."31" (string — kanonik df setelah _normalize_columns).
DAY_COLUMNS: tuple[str, ...] = tuple(str(d) for d in range(1, 32))


class SourceWriteError(Exception):
    """Gagal menulis koreksi ke file sumber. Pesan ramah-user + konteks."""


def _log(logger: Callable[[str], None] | None, msg: str) -> None:
    """Kirim ke callback logger pipeline-style DAN ke modul logging."""
    _LOG.info(msg)
    if logger is not None:
        try:
            logger(msg)
        except Exception:  # noqa: BLE001 — logger gagal tidak boleh crash write
            _LOG.warning("logger callback gagal (pesan: %s)", msg,
                         exc_info=True)


def _assert_writable(src: Path,
                     logger: Callable[[str], None] | None = None) -> None:
    """v2.19.3 — PRE-CHECK kunci tulis SEBELUM kerja berat dimulai.

    Laporan user (WinError 5 saat "Simpan koreksi"): file rekap terbuka
    di Excel mengunci file → os.replace gagal SETELAH seluruh kerja tulis
    selesai — jelek: tmp file tercecer, user baru tahu di akhir, koreksi
    "hilang". Uji kunci di muka: buat handle tulis SEBENTAR (os.open
    O_RDWR + tutup). File yang:
      - dibuka di Excel (sharing violation menolak tulis),
      - ber-atribut read-only,
      - sedang di-sinkron OneDrive / discan antivirus
    → PermissionError → raise pesan ramah LANGSUNG (sebelum backup/
    tmp/verifikasi jalan; tidak ada file tercecer).

    v2.19.4 — bersihkan atribut READ-ONLY Windows DULU (sebab umum
    WinError 5 yang BUKAN kunci Excel: file download/internet/salin CD
    punya flag read-only → os.open O_RDWR ditolak padahal Excel TIDAK
    membukanya). _clear_readonly hapus flag → os.open retry.

    Kegagalan OSError lain (platform eksotis) → diabaikan diam-diam:
    jalur os.replace asli tetap jadi sumber kebenaran terakhir.
    """
    # v2.19.4 — read-only attr Windows dibersihkan otomatis (no-op POSIX).
    # v2.22.1 — RETRY SINGKAT (2 percobaan, jeda 0,5 dtk): kunci TRANSIEN
    # (AV baru memegang file hasil wb.save / OneDrive sync) bisa menolak
    # os.open SESAT lalu lepas — terukur di CI Windows (errno 13 pada file
    # yang barusan dibuat). Kedua percobaan bersihkan read-only ulang
    # (attr bisa terpasang terlambat). Kunci PERMANEN (Excel terbuka)
    # tetap gagal cepat dgn pesan ramah yang sama.
    _clear_readonly(src, logger=logger)
    last_perm: PermissionError | None = None
    for attempt in range(2):
        try:
            fd = os.open(str(src), os.O_RDWR | getattr(os, "O_BINARY", 0))
        except PermissionError as exc:
            last_perm = exc
            _log(logger, f"[source_writer] PRE-CHECK: percobaan "
                         f"{attempt + 1}/2 ditolak: {exc}")
            if attempt == 0:
                _clear_readonly(src, logger=logger)
                time.sleep(0.5)
            continue
        except OSError:
            return
        else:
            os.close(fd)
            return
    _log(logger, f"[source_writer] PRE-CHECK: file terkunci: {last_perm}")
    raise SourceWriteError(
        f"File '{src.name}' sedang TERKUNI — tidak bisa ditulis.\n"
        "Kemungkinan: (1) masih DIBUKA di Excel — paling sering; "
        "(2) sedang disinkronkan OneDrive / discan antivirus.\n"
        "Solusi: TUTUP dulu file-nya (Excel: File → Close, atau keluar "
        "Excel), lalu klik \"Simpan koreksi\" ulang.\n"
        "(File asli TIDAK tersentuh — pengecekan ini jalan sebelum "
        "penulisan.)") from last_perm


# v2.19.4 — RETRY backoff panjang utk os.replace. File besar (9MB) +
# Windows Defender real-time scan bisa pegang handle detik-detikan saat
# tmp baru ditulis → 4×0,4 dtk (v2.19.3) tak cukup. 8 jeda naik
# (0,3→2,0 dtk) = ~9 dtk jendela total; kunci PERMANEN (Excel terbuka)
# tak akan lepas → rescue _KOREKSI + raise (v2.22.1: fallback
# in-place DIHAPUS — commit murni atomik; lihat _commit_replacement).
_REPLACE_RETRY_DELAYS: tuple[float, ...] = (
    0.3, 0.5, 0.7, 1.0, 1.0, 1.5, 2.0, 2.0,
)


def _file_is_readonly(src: Path) -> bool:
    """v2.19.4 — deteksi atribut READ-ONLY Windows (sebab umum WinError 5
    yang BUKAN kunci Excel — file download/internet/salin CD punya flag
    read-only). POSIX: st_file_attributes tak ada → False (chmod-perm
    ditangani jalur OSError biasa)."""
    try:
        st = os.stat(str(src))
    except OSError:
        return False
    # v2.22.1 BUG FIX (KRITIS, empiris CI Windows Server 2025): nama field
    # os.stat_result yang benar = st_file_attributes (DUA underscore).
    # Sejak v2.19.4 kode memanggil "st_fileattributes" (satu underscore)
    # → getattr selalu default 0 → deteksi read-only TIDAK PERNAH
    # jalan → _clear_readonly no-op senyap → fitur "bersihkan
    # read-only otomatis" tak pernah bekerja di Windows (file read-only
    # ditolak dgn pesan menyesatkan "dibuka di Excel"). Bukti probe CI:
    # dir(st) memuat st_file_attributes; chmod 444 → nilai 33
    # (ARCHIVE|READONLY); chmod 600 → 128 (NORMAL) + os.open sukses.
    attrs = getattr(st, "st_file_attributes", None)
    if attrs is None:
        attrs = getattr(st, "st_fileattributes", 0)  # toleransi typo lama
    return bool(attrs & getattr(stat, "FILE_ATTRIBUTE_READONLY", 0x1))


def _clear_readonly(src: Path,
                    logger: Callable[[str], None] | None = None) -> bool:
    """v2.19.4 — bersihkan atribut READ-ONLY Windows (PermissionError di
    os.open utk file ber-flag read-only). Return True bila dibersihkan.
    POSIX no-op (st_file_attributes tak ada). v2.22.1: kini BENAR-BENAR
    bekerja — sejak v2.19.4 deteksi di _file_is_readonly salah nama
    field (st_fileattributes, satu underscore) → fungsi ini no-op
    senyap selama itu; fix nama field (lihat docstring sana)."""
    if not _file_is_readonly(src):
        return False
    try:
        os.chmod(str(src), stat.S_IWRITE | stat.S_IREAD)
    except OSError as exc:
        _log(logger, f"[source_writer] read-only terdeteksi tapi chmod "
                     f"gagal: {exc}")
        return False
    _log(logger, "[source_writer] atribut READ-ONLY dihapus otomatis "
                 "(file download/salin punya flag read-only).")
    return True


def _rescue_result_file(tmp_out: Path, src: Path,
                        logger: Callable[[str], None] | None = None) -> Path:
    """v2.19.4 — TOTAL gagal menimpa: file hasil (berisi koreksi) diberi
    nama ramah <stem>_KOREKSI.xlsx di folder sama (siap dibuka Excel —
    beda dgn .tmp_write.PID tak dikenal Windows). Bila rename pun
    diblokir, tmp dipertahankan apa adanya (path dikembalikan).

    Return: path file hasil koreksi (rescue kalau rename ok, tmp kalau
    tidak) — ditampilkan ke user utk pemulihan manual.
    """
    rescue = src.with_name(f"{src.stem}_KOREKSI{src.suffix}")
    if rescue == src:
        # suffix kosong / nama aneh — jangan tabrak file asli.
        return tmp_out
    try:
        os.replace(tmp_out, rescue)
        return rescue
    except OSError as exc:
        _log(logger, f"[source_writer] rescue-rename ke {rescue.name} "
                     f"gagal ({exc}) — tmp dipertahankan: {tmp_out.name}")
        return tmp_out


def make_backup(source_path: str | os.PathLike,
                logger: Callable[[str], None] | None = None) -> Path:
    """Salin file sumber ke backup timestamped di folder yang sama.

    Format: <name>.bak-YYYYMMDD-HHMMSS.xlsx (bukan .bak.xlsx polos —
    supaya backup berulang tidak menimpa cadangan sebelumnya; user bisa
    mengaudit riwayat koreksi). Raise SourceWriteError bila gagal (disk
    penuh / file terkunci / path tak ada) — TIDAK diam.
    """
    src = Path(source_path)
    if not src.exists():
        raise SourceWriteError(
            f"File sumber tidak ditemukan: {src}")
    if not src.is_file():
        raise SourceWriteError(
            f"Path sumber bukan file: {src}")
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    bak = src.with_name(f"{src.stem}.bak-{stamp}{src.suffix}")
    # v2.18.0 audit (L-9): dua backup dalam sedetik sama saling menimpa
    # (copy2 menimpa diam-diam) — suffix penghitung bila nama sudah ada.
    if bak.exists():
        i = 1
        while bak.exists():
            bak = src.with_name(f"{src.stem}.bak-{stamp}-{i}{src.suffix}")
            i += 1
    try:
        shutil.copy2(src, bak)
    except OSError as exc:
        raise SourceWriteError(
            f"Gagal membuat backup '{bak}': {exc}") from exc
    _log(logger, f"[source_writer] backup dibuat: {bak.name}")
    return bak


def _resolve_sheet(path: Path, config: dict | None = None,
                   logger: Callable[[str], None] | None = None
                   ) -> tuple[str, int]:
    """Resolve nama sheet rekap di workbook sumber + baris header (0-based).

    v2.16.2 BUG FIX: sebelumnya hardcoded `return name, 0` (header_row=0
    selalu) → SHIFTED-HEADER file (title row 1, header row 3, data row 4+)
    diproses dgn header_row=0 → writer baca Excel row 1 (title) sbg header
    → 0 kolom hari ditemukan → SourceWriteError menyesatkan.
    Fix: panggil find_rekap_sheet (rekap_import) yg memakai _detect_header_row
    utk scan ≤6 baris pertama + temukan header SESUNGGUHNYA. Return header_row
    0-based yg benar.
    """
    from .rekap_import import find_rekap_sheet, RekapImportError
    config = config if config is not None else load_config()
    try:
        name, header_row_0 = find_rekap_sheet(path, config, logger=logger)
    except RekapImportError as exc:
        raise SourceWriteError(
            f"Tidak bisa resolve sheet rekap di '{path.name}': {exc}"
        ) from exc
    return name, header_row_0


# v2.16.2: _find_day_columns & _find_total_column DIHAPUS (dead code —
# write_day_edits baca header inline via iter_rows, bukan helper ini).


# ============================================================
# v2.16.0 — XML writer (memory-efficient, surgical)
# ============================================================
# File .xlsx = ZIP berisi XML. Sheet data di xl/worksheets/sheetN.xml.
# openpyxl load_workbook(read_only=False) memuat SEMUA sel ke objek Python
# (~450MB untuk file 54rb×42kolom) → OOM di mesin terbatas. Writer XML ini
# membaca HANYA sheet XML target sbg string (~67MB), replace <v> nilai sel
# spesifik via regex (well-formed xlsx → pola konsisten), lalu tulis ZIP
# baru dgn semua entry disalin tak berubah kecuali sheet XML yg dimodifikasi.
#
# Sel hari (I3, U3, dst.) = numerik murni: <c r="I3"><v>1005</v></c>.
# Sel TOTAL (AP3) = shared formula + cached value:
#   <c r="AP3"><f t="shared" si="0"/><v>20610</v></c>
# Writer UPDATE <v> cached value saja; <f> formula dibiarkan utuh supaya
# Excel recompute saat dibuka (nilai = sum hari baru = sama dgn <v> baru).
#
# Anti silent-error:
#   - Sel tipe string (t="s"/"str") → RAISE (sel hari seharusnya numerik).
#   - Sel tak ditemukan di XML → RAISE (jangan skip diam-diam).
#   - Verifikasi post-write baca ulang via openpyxl read_only.

_XLSX_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_XLSX_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _resolve_sheet_xml_path(zip_reader: zipfile.ZipFile,
                            sheet_name: str) -> str:
    """Map nama sheet → path file XML sheet di dalam ZIP xlsx.

    Baca xl/workbook.xml (daftar sheet + r:id) lalu xl/_rels/workbook.xml.rels
    (map r:id → target file). Return path absolut dlm ZIP mis.
    'xl/worksheets/sheet1.xml'. Raise SourceWriteError bila tak ketemu.
    """
    try:
        wb_xml = zip_reader.read("xl/workbook.xml")
    except KeyError as exc:
        raise SourceWriteError(
            f"Workbook rusak — 'xl/workbook.xml' tak ada di ZIP: {exc}"
        ) from exc
    try:
        root = ET.fromstring(wb_xml)
    except ET.ParseError as exc:
        raise SourceWriteError(
            f"xl/workbook.xml XML rusak (ParseError): {exc}") from exc
    sheets_el = root.find(f"{{{_XLSX_MAIN_NS}}}sheets")
    if sheets_el is None:
        raise SourceWriteError(
            "workbook.xml tak punya elemen <sheets> — file bukan xlsx valid")
    r_id = None
    for s in sheets_el.findall(f"{{{_XLSX_MAIN_NS}}}sheet"):
        if s.get("name") == sheet_name:
            r_id = s.get(f"{{{_XLSX_REL_NS}}}id")
            break
    if r_id is None:
        raise SourceWriteError(
            f"Sheet {sheet_name!r} tak ditemukan di workbook.xml")
    try:
        rels_xml = zip_reader.read("xl/_rels/workbook.xml.rels")
    except KeyError as exc:
        raise SourceWriteError(
            f"workbook.xml.rels tak ada di ZIP: {exc}") from exc
    try:
        rels_root = ET.fromstring(rels_xml)
    except ET.ParseError as exc:
        raise SourceWriteError(
            f"workbook.xml.rels XML rusak (ParseError): {exc}") from exc
    target = None
    for rel in rels_root:
        if rel.get("Id") == r_id:
            target = rel.get("Target")
            break
    if target is None:
        raise SourceWriteError(
            f"Relationship {r_id} (sheet {sheet_name!r}) tak ada di rels")
    # Target dari rels bisa: "worksheets/sheet1.xml" (relatif ke xl/),
    # "/xl/worksheets/sheet1.xml" (absolut dgn leading slash), atau
    # "xl/worksheets/sheet1.xml" (sudah absolut tanpa leading slash).
    # v2.16.2: normalisasi lengkap — handle leading slash, ../ , duplikasi.
    import posixpath
    target = target.lstrip("/")
    if not target.startswith("xl/"):
        target = f"xl/{target}"
    # posixpath.normpath resolve ../ dan ./ (ZIP flat namespace tak resolve)
    target = posixpath.normpath(target)
    # Pastikan masih di bawah xl/ (normpath bisa naik ke atas)
    if not target.startswith("xl/"):
        target = f"xl/{target.split('/')[-1]}"
    return target


def _replace_cell_v_xml(xml_str: str, cell_ref: str,
                        new_value_str: str) -> tuple[str, bool, str | None]:
    """Ganti nilai <v> di dalam <c r="cell_ref" ...>...</c>.

    Return (xml_str_baru, found: bool, old_value_str | None).
    Kasus yg ditangani:
      - Sel dgn <v>: ganti nilai, PRESERVE <f> formula (TOTAL shared formula).
      - Sel tanpa <v> (hanya <f> atau kosong): tambah <v>.
      - Sel self-closing (<c r="X" .../>): konversi ke sel lengkap dgn <v>.
      - Sel tipe string (t="s"/"str"/"inlineStr"/"b"/"e"): RAISE.
      - Sel tak ditemukan: found=False (caller putuskan: raise vs skip).

    v2.16.2 BUG FIX: regex lama `[^>]*` menelan `/` di self-closing cell
    (`<c r="I3" s="5"/>`) → match `</c>` cell SEBELAHNYA → korupsi cell lain.
    Fix: attrs pattern `[^>/]*` exclude `/` → self-closing tak match full-cell
    pattern, jatuh ke self-closing handler di bawah.
    """
    # Cari sel lengkap: <c r="REF" attrs> inner </c>
    # attrs = [^>/]* (exclude / supaya self-closing tak match di sini)
    cell_pat = re.compile(
        r'<c r="' + re.escape(cell_ref) + r'"([^>/]*?)>(.*?)</c>',
        re.DOTALL)
    m = cell_pat.search(xml_str)
    old_val: str | None = None
    if m:
        attrs = m.group(1)
        inner = m.group(2)
        # v2.16.2: tolak SEMUA tipe non-numerik (s/str/inlineStr/b/e).
        # Sebelumnya: substring check 't="s"' lolos 't="inlineStr"' & 't="b"'.
        # Kini: regex extract t= value, tolak jika bukan "n" (numeric).
        t_match = re.search(r'\st="([^"]*)"', attrs)
        if t_match and t_match.group(1) != "n":
            raise SourceWriteError(
                f"Sel {cell_ref} bertipe non-numerik (t=\"{t_match.group(1)}\") "
                f"— tidak bisa tulis nilai numerik. Sel hari seharusnya "
                f"numerik; periksa file Excel sumber.")
        # Cari <v>...</v> di inner.
        # v2.18.0 audit (M-2): pola lama r'<v>[^<]*</v>' TIDAK match
        # bentuk self-closing '<v/>' (sel kosong bergaya dari tool lain
        # — openpyxl menulis '<c r=.. s=../>' tapi pustaka lain bisa
        # '<c r=..><v/></c>') → <v> baru DITAMBAHKAN setelahnya → dua
        # anak <v> = XML invalid → file sumber KORUP sebelum verifikasi
        # jalan. Pola baru meng-cover dua-duanya dan MENGGANTI.
        # v2.23.1 CI FIX (akar 28 kegagalan CI): openpyxl TANPA lxml
        # (etree_write_cell — kondisi runner CI; lxml bukan dependensi
        # requirements.txt) menserialisasi sel formula TANPA cache sbg
        # '<v />' — self-closing dgn SPASI. Pola v2.18.0 '<v(?:/>|...)'
        # TIDAK match bentuk ber-spasi → cabang "tambah <v>" → DUA anak
        # <v> = XML invalid → verifikasi baca-ulang None → 28 test CI
        # merah (test_1..test_17 + J + worker E2E) padahal lokal hijau
        # (lxml terpasang → '<v></v>' ter-match). '\s*' menutup SEMUA
        # bentuk: <v/>, <v />, <v\n/> + pasangan <v>..</v> / <v></v>.
        v_pat = re.compile(r'<v(?:\s*/>|>[^<]*</v>)')
        v_m = v_pat.search(inner)
        if v_m:
            raw_v = v_m.group(0)
            old_val = (None if raw_v.endswith("/>")
                       else raw_v[3:-4])
            new_inner = (inner[:v_m.start()] + f'<v>{new_value_str}</v>'
                         + inner[v_m.end():])
        else:
            # Tidak ada <v> — tambahkan (preserve <f> bila ada)
            new_inner = inner + f'<v>{new_value_str}</v>'
        new_cell = f'<c r="{cell_ref}"{attrs}>{new_inner}</c>'
        return xml_str[:m.start()] + new_cell + xml_str[m.end():], True, old_val
    # Coba self-closing: <c r="REF" attrs/>
    sc_pat = re.compile(r'<c r="' + re.escape(cell_ref) + r'"([^>]*)/>')
    sc = sc_pat.search(xml_str)
    if sc:
        attrs = sc.group(1)
        t_match = re.search(r'\st="([^"]*)"', attrs)
        if t_match and t_match.group(1) != "n":
            raise SourceWriteError(
                f"Sel {cell_ref} (self-closing) bertipe non-numerik "
                f"(t=\"{t_match.group(1)}\") — tidak bisa tulis numerik.")
        attrs_clean = re.sub(r'\s+t="[^"]*"', '', attrs)
        new_cell = f'<c r="{cell_ref}"{attrs_clean}><v>{new_value_str}</v></c>'
        return xml_str[:sc.start()] + new_cell + xml_str[sc.end():], True, None
    return xml_str, False, None


def _write_zip_replaced_sheet(source_path: Path,
                              sheet_xml_path: str,
                              new_sheet_xml: str,
                              tmp_out: Path) -> None:
    """Tulis ZIP baru = salin semua entry xlsx, GANTI sheet XML target.

    Semua entry (styles, sharedStrings, sheet lain, pivotTable, theme,
    [Content_Types], rels) disalin APA ADANYA — hanya sheet XML target
    diganti. Kompresi per-entry dipertahankan (ZipInfo.compress_type).
    Raise SourceWriteError bila gagal (disk penuh / I/O error).

    v2.23.0 — implementasi didelegasikan ke _write_zip_replaced_parts
    (generalisasi N-part utk fitur transfer; perilaku 1-part identik).
    """
    _write_zip_replaced_parts(
        source_path, {sheet_xml_path: new_sheet_xml}, frozenset(), tmp_out)


def _commit_replacement(tmp_out: Path, src: Path,
                        logger: Callable[[str], None] | None = None,
                        bak_msg: str = "") -> None:
    """v2.22.1 — commit tmp → file asli: MURNI ATOMIK.

    Rantai: os.replace (retry backoff ~9 dtk utk kunci transien AV /
    OneDrive / Excel baru ditutup) → bila MASIH gagal: file asli DIJAMIN
    utuh (tak pernah dibuka utk tulis) + hasil koreksi diselamatkan sbg
    <nama>_KOREKSI.xlsx + raise SourceWriteError ramah.

    v2.22.1 (permintaan audit keamanan commit): FALLBACK IN-PLACE
    (buka r+b + salin, v2.19.4) DIHAPUS. Alasan: (1) in-place NON-atomik
    — crash/listrik di tengah salin + backup=False (default UI) =
    satu-satunya salinan data user hancur; (2) penyebab umum replace
    gagal di Windows bukan ACL eksotis melainkan LEAK HANDLE baca pada
    file sumber (iterator openpyxl read-only tak habis — fixed: semua
    iterator ditutup eksplisit sebelum commit), jadi jalur in-place
    nyaris selalu indikasi BUG, bukan kondisi lingkungan sah; (3) file
    rescue _KOREKSI.xlsx memberi jalur pemulihan manual yang jujur.

    Dipanggil SETELAH file tmp berisi hasil koreksi lengkap + TERVERIFIKASI.
    Raise SourceWriteError bila total gagal (file asli tetap utuh + file
    hasil diselamatkan sbg <nama>_KOREKSI.xlsx).
    """
    # Ganti file asli dgn tmp — ATOMIK di Windows (MoveFileExW
    # REPLACE_EXISTING); crash/listrik penuh di tengah = file utuh ATAU
    # tmp utuh, tak pernah setengah (anti hancur data senyap).
    # v2.19.3 — RETRY utk kunci transien (AV scan / OneDrive / Excel
    # baru ditutup). v2.19.4 — backoff LEBIH PANJANG (file 9MB + AV
    # Defender bisa pegang handle detik-detikan). v2.22.1 — fallback
    # in-place DIHAPUS (lihat docstring).
    attempts = len(_REPLACE_RETRY_DELAYS) + 1
    last_perm: PermissionError | None = None
    for attempt in range(attempts):
        try:
            os.replace(tmp_out, src)
            last_perm = None
            break
        except PermissionError as exc:
            last_perm = exc
            _log(logger, f"[source_writer] replace gagal (kunci transien?) "
                         f"— percobaan {attempt + 1}/{attempts}: {exc}")
            if attempt < len(_REPLACE_RETRY_DELAYS):
                time.sleep(_REPLACE_RETRY_DELAYS[attempt])
    if last_perm is not None:
        # v2.22.1 — TIDAK ada jalur tulis-file-asli langsung lagi:
        # file asli DIJAMIN byte-identik (tak pernah dibuka mode tulis).
        # Selamatkan hasil koreksi ke <nama>_KOREKSI.xlsx utk pulih
        # manual (siap dibuka Excel / rename menggantikan asli).
        recovery = _rescue_result_file(tmp_out, src, logger=logger)
        is_rescue = ("_KOREKSI" in recovery.name
                     and recovery.suffix == src.suffix)
        raise SourceWriteError(
            f"Gagal menimpa file asli dgn hasil tulis: {last_perm}\n"
            f"Umumnya: file '{src.name}' sedang DIBUKA di Excel/program "
            f"lain (mengunci file). TUTUP dulu (Excel: File → Close / "
            f"keluar Excel), lalu klik \"Simpan koreksi\" ulang.\n"
            f"File HASIL (sudah berisi koreksi + TERVERIFIKASI) aman "
            f"tersimpan di:\n  {recovery}\n"
            + ("— sudah diberi nama _KOREKSI.xlsx: bisa langsung dibuka "
               "di Excel, atau rename menggantikan file asli setelah "
               "Excel ditutup.\n" if is_rescue else
               "— bisa ditukar manual (rename) bila perlu.\n")
            + f"File asli TIDAK berubah (commit murni atomik — file asli "
              f"tak pernah dibuka utk ditulis langsung). "
              f"Backup: {bak_msg}.") from last_perm


def write_day_edits(
    source_path: str | os.PathLike,
    src_row: int,
    day_edits: dict[str, float | int | None],
    logger: Callable[[str], None] | None = None,
    config: dict | None = None,
    backup: bool = False,
) -> dict[str, Any]:
    """Tulis koreksi nilai hari 1-31 ke baris `src_row` sheet rekap sumber.

    Parameter:
      source_path  : path file Excel sumber (REKAP MENTAH / DATA_WASTE).
      src_row      : nomor baris FISIK sheet (1-based; ≥2 — baris 1 header).
      day_edits    : {nama_hari_str: nilai_baru} — mis. {"13": 0.0, "14": 1250}.
                     Hari tak ada di dict TIDAK diubah. Nilai None/NaN
                     ditulis sebagai 0 (bukan sel kosong — konsistensi
                     TOTAL = sum hari; audit v2.18.0 L-7: docstring lama
                     salah menjanjikan "hapus sel"). Nilai harus numerik ≥0.
      logger       : callback pipeline-style (opsional).
      config       : config dict (opsional; default load_config()).
      backup       : v2.16.1 — bila False (default sejak v2.19.4, permintaan
                     user "kalau ubah nilai langsung timpa file nya jangan
                     buat back up"), LEWATI pembuatan backup. True hanya bila
                     pemanggil eksplisit minta cadangan. Bila False, field
                     "backup" di return = "" dan pesan error tak referensi
                     backup (tidak ada cadangan utk pulih).

    Return dict:
      ok=True, sheet, src_row, cells_written, total_updated (bool),
      total_new (float|None), backup (path str or ""), changes (list[dict]),
      prev_total (float|None).

    Raise SourceWriteError bila:
      - src_row < 2 (baris header / invalid)
      - day_edits kosong / berisi hari invalid / nilai non-numerik / negatif
      - file tidak ada / terkunci (dibuka Excel)
      - hari di day_edits tak ada di header sheet
      - verifikasi post-write mismatch (tulis 'X' tapi baca 'Y')

    Backup otomatis dibuat SEBELUM tulis (make_backup) bila backup=True.
    """
    src = Path(source_path)
    # ---- VALIDASI INPUT (sebelum sentuh file) ----
    if not src.exists():
        raise SourceWriteError(f"File sumber tidak ditemukan: {src}")
    # v2.19.3 — pre-check kunci tulis (Excel terbuka / read-only / sync):
    # gagal cepat dgn pesan jelas SEBELUM kerja tulis jalan (anti tmp
    # file tercecer + koreksi "hilang" — laporan user WinError 5).
    _assert_writable(src, logger=logger)
    try:
        src_row_i = int(src_row)
    except (TypeError, ValueError) as exc:
        raise SourceWriteError(
            f"src_row harus integer, dapat {src_row!r}") from exc
    if src_row_i < 2:
        raise SourceWriteError(
            f"src_row harus ≥2 (baris 1 = header); dapat {src_row_i}")
    if not day_edits:
        raise SourceWriteError("day_edits kosong — tidak ada koreksi untuk ditulis")
    # Validasi setiap entry
    cleaned: dict[str, float | None] = {}
    for day, val in day_edits.items():
        day_s = str(day).strip()
        if day_s not in DAY_COLUMNS:
            raise SourceWriteError(
                f"Hari {day!r} invalid — harus salah satu dari "
                f"{', '.join(DAY_COLUMNS)}")
        if val is None or (isinstance(val, float) and val != val):
            cleaned[day_s] = None  # NaN/None → hapus sel
        else:
            try:
                num = float(val)
            except (TypeError, ValueError) as exc:
                raise SourceWriteError(
                    f"Nilai hari {day_s} bukan numerik: {val!r}") from exc
            if num != num:  # NaN check post-conversion
                raise SourceWriteError(
                    f"Nilai hari {day_s} adalah NaN — tolak")
            if num < 0:
                raise SourceWriteError(
                    f"Nilai hari {day_s} negatif ({num}) — tolak "
                    f"(waste tidak boleh < 0)")
            if num > 1e9:
                raise SourceWriteError(
                    f"Nilai hari {day_s} absurd ({num}) — tolak "
                    f"(batas wajar 1e9)")
            cleaned[day_s] = num
    _log(logger, f"[source_writer] mulai tulis {len(cleaned)} koreksi hari "
                 f"ke baris {src_row_i} file '{src.name}'"
                 + ("" if backup else " (TANPA backup — user yakin perubahan)"))

    # ---- BACKUP (sebelum sentuh file) — opsional v2.16.1 ----
    backup_path: Path | None = None
    if backup:
        backup_path = make_backup(src, logger=logger)
    else:
        _log(logger, "[source_writer] backup DILEWATI (backup=False)")
    # Pesan seragam utk error messages: path atau fallback bila tak ada.
    bak_msg = (str(backup_path) if backup_path is not None
               else "(backup dilewati — TIDAK ada cadangan)")

    # ---- RESOLVE SHEET ----
    sheet_name, header_row_0 = _resolve_sheet(src, config=config, logger=logger)
    header_row_1 = header_row_0 + 1  # 1-based untuk openpyxl
    _log(logger, f"[source_writer] sheet target: '{sheet_name}' "
                 f"(header baris {header_row_1})")

    # ---- BACA HEADER + OLD VALUES (openpyxl read_only — memory-efficient) ----
    # v2.16.0: TIDAK memakai openpyxl write mode (OOM di file 54rb×42kolom).
    # Baca header & old values via read_only (streaming), lalu tulis via XML
    # (surgical, hanya sentuh sel target).
    try:
        wb_ro = load_workbook(src, read_only=True, data_only=True)
    except Exception as exc:
        raise SourceWriteError(
            f"Gagal membuka workbook '{src.name}' (read_only): {exc}") from exc
    day_col_map: dict[str, int] = {}
    total_col: int | None = None
    old_day_vals: dict[str, float | None] = {}
    prev_total: float | None = None
    all_day_vals_for_total: dict[str, float] = {}  # semua hari utk sum TOTAL
    try:
        if sheet_name not in wb_ro.sheetnames:
            raise SourceWriteError(
                f"Sheet '{sheet_name}' tidak ada di workbook. "
                f"Tersedia: {', '.join(wb_ro.sheetnames[:5])}")
        ws = wb_ro[sheet_name]
        # read_only: max_row mungkin tak akurat sampai iter. Ambil header
        # via iter_rows baris 1 + baris src_row.
        header_row = ws.iter_rows(min_row=header_row_1, max_row=header_row_1,
                                  values_only=True)
        try:
            header_vals = next(header_row)
        except StopIteration:
            raise SourceWriteError(
                f"Sheet '{sheet_name}' kosong — tak ada baris header")
        finally:
            # v2.22.1 — LEAK FIX: generator openpyxl read-only yang tak
            # habis dikonsumsi menahan fd ZIP terbuka → os.replace
            # DIBLOKIR di Windows (WinError 5, tanpa FILE_SHARE_DELETE).
            header_row.close()
        # Map hari + total dari header.
        # v2.18.0 audit (L-5): duplikat header hari ("1" & "1.1") —
        # dulu assignment terus menimpa (LAST wins) padahal pipeline
        # membaca kemunculan PERTAMA (pandas mangling keep-first) →
        # koreksi ditulis ke kolom salah & "hilang" saat re-run.
        # Kini: kemunculan PERTAMA yang dipakai (konsisten pipeline).
        for ci, hv in enumerate(header_vals, start=1):
            if hv is None:
                continue
            if isinstance(hv, float) and hv.is_integer():
                hv = int(hv)
            s = str(hv).strip()
            if s in DAY_COLUMNS and s not in day_col_map:
                day_col_map[s] = ci
            elif s.upper() == "TOTAL" and total_col is None:
                total_col = ci
        _log(logger, f"[source_writer] header map: {len(day_col_map)} kolom "
                     f"hari ditemukan, TOTAL "
                     f"{'kolom '+str(total_col) if total_col else 'TIDAK ADA'}")
        # Baca baris src_row utk old values (hari + TOTAL + semua hari utk sum)
        target_row_iter = ws.iter_rows(min_row=src_row_i, max_row=src_row_i,
                                       values_only=True)
        try:
            target_vals = next(target_row_iter)
        except StopIteration:
            raise SourceWriteError(
                f"src_row {src_row_i} tak ada di sheet (baris kosong/melebihi "
                f"max_row).")
        finally:
            target_row_iter.close()  # v2.22.1 — LEAK FIX (lihat header_row)
        # Ekstrak old values
        for day_s, xl_col in day_col_map.items():
            if xl_col - 1 < len(target_vals):
                v = target_vals[xl_col - 1]
                if v is None:
                    old_day_vals[day_s] = None
                    all_day_vals_for_total[day_s] = 0.0
                elif isinstance(v, (int, float)) and not (
                        isinstance(v, float) and v != v):
                    old_day_vals[day_s] = float(v)
                    all_day_vals_for_total[day_s] = float(v)
                else:
                    old_day_vals[day_s] = None
                    all_day_vals_for_total[day_s] = 0.0
            else:
                old_day_vals[day_s] = None
                all_day_vals_for_total[day_s] = 0.0
        if total_col is not None and total_col - 1 < len(target_vals):
            tv = target_vals[total_col - 1]
            if isinstance(tv, (int, float)) and not (
                    isinstance(tv, float) and tv != tv):
                prev_total = float(tv)
    finally:
        wb_ro.close()

    # Validasi: semua hari di day_edits harus ada di header
    for day_s in cleaned:
        if day_s not in day_col_map:
            raise SourceWriteError(
                f"Hari {day_s} tidak ada di header sheet '{sheet_name}' "
                f"(baris {header_row_1}). Kolom hari yang tersedia: "
                f"{', '.join(sorted(day_col_map, key=int))}")

    # Hitung TOTAL baru = sum semua hari (old + edits)
    for day_s, new_val in cleaned.items():
        if new_val is None:
            all_day_vals_for_total[day_s] = 0.0
        else:
            all_day_vals_for_total[day_s] = float(new_val)
    day_sum = sum(all_day_vals_for_total.values())
    total_new: float | None = (float(day_sum) if total_col is not None else None)

    # ---- TULIS VIA XML (surgical, memory-efficient) ----
    # 1. Resolve sheet XML path di ZIP
    try:
        with zipfile.ZipFile(src, "r") as zf:
            sheet_xml_path = _resolve_sheet_xml_path(zf, sheet_name)
            sheet_xml_bytes = zf.read(sheet_xml_path)
    except SourceWriteError:
        raise
    except Exception as exc:
        raise SourceWriteError(
            f"Gagal membaca ZIP xlsx '{src.name}': {exc}") from exc
    _log(logger, f"[source_writer] sheet XML path: {sheet_xml_path} "
                 f"({len(sheet_xml_bytes):,} bytes)")
    # v2.18.0 audit: strict decode — errors="replace" menulis U+FFFD
    # kembali ke file (korupsi senyap) utk arsip berkarakter invalid;
    # kini gagal JUJUR sebelum file tersentuh.
    try:
        sheet_xml = sheet_xml_bytes.decode("utf-8")
    except UnicodeDecodeError as exc:
        raise SourceWriteError(
            f"Sheet XML sumber bukan UTF-8 valid ({exc}) — tolak menulis "
            f"supaya file tidak rusak. Backup: {bak_msg}.") from exc

    # 2. Replace setiap sel hari
    changes: list[dict[str, Any]] = []
    cells_written = 0
    for day_s, new_val in cleaned.items():
        xl_col = day_col_map[day_s]
        cell_ref = f"{get_column_letter(xl_col)}{src_row_i}"
        # Format nilai utk XML: numerik (int jika bulat, else float repr)
        if new_val is None:
            # Hapus nilai: tulis 0 (sel hari waste tidak boleh kosong utk
            # konsistensi TOTAL sum; None diperlakukan 0)
            val_str = "0"
            display_new = 0.0
        else:
            if float(new_val).is_integer():
                val_str = str(int(new_val))
            else:
                val_str = repr(float(new_val))
            display_new = float(new_val)
        old_norm = old_day_vals.get(day_s)
        sheet_xml, found, _old_str = _replace_cell_v_xml(
            sheet_xml, cell_ref, val_str)
        if not found:
            raise SourceWriteError(
                f"Sel {cell_ref} (hari {day_s}) tidak ditemukan di sheet XML. "
                f"Baris mungkin tak punya sel itu (data sparse). Backup: "
                f"{bak_msg}. Koreksi dibatalkan — file TIDAK berubah.")
        cells_written += 1
        changes.append({
            "day": day_s,
            "xl_col": xl_col,
            "xl_col_letter": get_column_letter(xl_col),
            "cell_ref": cell_ref,
            "old": old_norm,
            "new": display_new,
        })
        _log(logger, f"  hari {day_s} (sel {cell_ref}): "
                     f"{old_norm!r} → {display_new!r}")

    # 3. Update TOTAL (sum hari 1-31) — preserve <f> formula
    total_updated = False
    if total_col is not None:
        total_ref = f"{get_column_letter(total_col)}{src_row_i}"
        if float(day_sum).is_integer():
            total_str = str(int(day_sum))
        else:
            total_str = repr(float(day_sum))
        sheet_xml, found_t, _ = _replace_cell_v_xml(
            sheet_xml, total_ref, total_str)
        if not found_t:
            _log(logger, f"[source_writer] WARNING: sel TOTAL {total_ref} "
                         f"tak ditemukan di XML — TOTAL tidak diupdate "
                         f"(file tetap disimpan dgn koreksi hari).")
        else:
            total_updated = True
            _log(logger, f"  TOTAL (sel {total_ref}): "
                         f"{prev_total!r} → {total_new!r}")

    # 4. Tulis ZIP baru (semua entry disalin, sheet XML diganti)
    # v2.16.2: tmp file name unik per-PID supaya tak race jika 2 thread
    # tulis file sama bersamaan (mitigated UI guard, tapi defense-in-depth).
    tmp_out = src.with_suffix(f".tmp_write.{os.getpid()}")
    try:
        _write_zip_replaced_sheet(src, sheet_xml_path, sheet_xml, tmp_out)
    except SourceWriteError:
        # Bersihkan tmp
        try:
            tmp_out.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    # Ganti file asli dgn tmp — v2.22.0: logika commit diekstrak ke
    # _commit_replacement (dipakai bersama jalur batch
    # write_day_edits_batch); v2.22.1: rantai MURNI atomik (retry →
    # rescue — fallback in-place dihapus).
    _commit_replacement(tmp_out, src, logger=logger, bak_msg=bak_msg)
    _log(logger, f"[source_writer] SIMPAN OK (via XML) — {cells_written} sel "
                 f"hari + TOTAL {'diupdate' if total_updated else 'tidak ada'}")

    # ---- VERIFIKASI POST-WRITE (openpyxl read_only — baca ulang) ----
    try:
        wb_verify = load_workbook(src, read_only=True, data_only=True)
    except Exception as exc:
        raise SourceWriteError(
            f"Gagal membuka ulang file utk verifikasi: {exc}. "
            f"File MUNGKIN korup — backup: {bak_msg}.") from exc
    try:
        ws_v = wb_verify[sheet_name]
        vrow = ws_v.iter_rows(min_row=src_row_i, max_row=src_row_i,
                              values_only=True)
        try:
            v_vals = next(vrow)
        except StopIteration:
            raise SourceWriteError(
                f"VERIFIKASI GAGAL: baris {src_row_i} tak terbaca ulang. "
                f"Backup: {bak_msg}.")
        finally:
            vrow.close()  # v2.22.1 — LEAK FIX (fd menahan file baru)
        for ch in changes:
            xl_col = ch["xl_col"]
            got = v_vals[xl_col - 1] if xl_col - 1 < len(v_vals) else None
            want = ch["new"]
            if want is None:
                ok = (got is None or got == 0)
            elif isinstance(got, (int, float)):
                ok = abs(float(got) - float(want)) < 1e-9
            else:
                ok = False
            if not ok:
                raise SourceWriteError(
                    f"VERIFIKASI GAGAL hari {ch['day']} (sel {ch['cell_ref']}): "
                    f"tulis {want!r} tapi baca-ulang {got!r}. File MUNGKIN "
                    f"korup — backup: {bak_msg}. JANGAN pakai file ini.")
        if total_updated and total_col is not None:
            got_t = (v_vals[total_col - 1]
                     if total_col - 1 < len(v_vals) else None)
            if isinstance(got_t, (int, float)):
                if abs(float(got_t) - float(total_new)) > 1e-9:
                    raise SourceWriteError(
                        f"VERIFIKASI TOTAL GAGAL: tulis {total_new!r} tapi "
                        f"baca-ulang {got_t!r}. Backup: {bak_msg}.")
            else:
                raise SourceWriteError(
                    f"VERIFIKASI TOTAL GAGAL: baca-ulang non-numerik "
                    f"{got_t!r}. Backup: {bak_msg}.")
    finally:
        wb_verify.close()
    _log(logger, f"[source_writer] verifikasi post-write OK — semua sel "
                 f"terbaca ulang dgn nilai benar")

    return {
        "ok": True,
        "sheet": sheet_name,
        "src_row": src_row_i,
        "cells_written": cells_written,
        "total_updated": total_updated,
        "total_new": total_new,
        "prev_total": prev_total,
        "backup": str(backup_path) if backup_path is not None else "",
        "changes": changes,
    }


# ============================================================
# v2.22.0 — TRUE BATCH WRITER: SATU FILE SUMBER = SATU TRANSAKSI
# ============================================================
# Latar audit v2.22.0 (docs/AUDIT_V2220_UPDATE_NILAI.md):
#   BatchUpdateWorker lama memanggil write_day_edits() PER BARIS —
#   file sumber yang sama dibuka ~2×N×R kali (openpyxl), sheet XML
#   didecode N×R kali, dan SELURUH ZIP workbook DITULIS ULANG +
#   os.replace N×R kali. 20 koreksi di satu file = 20 full rewrite.
#
# write_day_edits_batch() memproses SEMUA koreksi satu file sebagai
# SATU transaksi:
#   1. VALIDASI semua patch (input, konflik sel, hari vs header).
#   2. Resolve sheet + mapping kolom hari SEKALI.
#   3. Baca sheet XML SEKALI; nilai lama semua baris target
#      diparse dari string XML yang sama (tanpa openpyxl per baris).
#   4. Patch XML single-pass per baris (splicing) — TOTAL dihitung
#      ulang HANYA utk baris terdampak; formula <f> dipertahankan.
#   5. SATU full ZIP rewrite (tmp) → verifikasi tmp → SATU commit
#      os.replace (retry → rescue; v2.22.1 murni atomik — tanpa
#      fallback in-place) → verifikasi final.
#
# Kontrak transaksi (anti sebagian-tulis):
#   - Validasi/patch/build gagal → file asli TIDAK tersentuh (tmp
#     dibersihkan; TIDAK ada commit parsial).
#   - Commit gagal → file asli utuh + hasil diselamatkan ke
#     <nama>_KOREKSI.xlsx (v2.22.1: commit murni atomik — file asli
#     tak pernah dibuka utk tulis langsung).
#   - Verifikasi gagal → raise (pemanggil TIDAK menandai sukses).
#
# Progress: payload dict terstruktur per fase (phase/counter/percent)
# dari operasi yang BENAR-BENAR berlangsung — fase tanpa ukuran
# pekerjaan jujur tidak menaikkan persen palsu. Pembatalan hanya di
# checkpoint aman (tidak saat os.replace atomik berlangsung).

# Fase batch (urutan tetap — kontrak UI checklist & test).
# v2.23.0 — dua fase BARU utk fitur Pindah Keterangan (transfer nilai
# antar KETERANGAN): RESOLVING_SOURCE_ROWS (mencari baris sumber +
# memvalidasi identitas & KETERANGAN asal) dan RESOLVING_TARGET_ROWS
# (mencari baris tujuan / memutuskan pembuatan baris baru). Kedua fase
# HANYA dipancar bila batch mengandung transfer — batch nilai-hari murni
# tetap memancar urutan 9 fase v2.22.0 (kontrak test lama tak berubah).
BATCH_PHASES: tuple[str, ...] = (
    "VALIDATING", "READING_SOURCE", "RESOLVING_SHEET",
    "RESOLVING_SOURCE_ROWS", "RESOLVING_TARGET_ROWS",
    "APPLYING_EDITS", "RECALCULATING_TOTAL", "BUILDING_TEMP",
    "REPLACING_SOURCE", "VERIFYING", "COMPLETED",
)
PHASE_FAILED = "FAILED"
PHASE_CANCELLED = "CANCELLED"

# Bobot fase dalam SATU file (fraksi 0..1; total = 1.0). Fase ber-sub
# True punya sub-progres nyata (baris/sel); sub False = persen berhenti
# di batas bawah fase selama operasi berjalan (jujur, bukan timer palsu).
# v2.23.0 — bobot di-rebutir utk 11 fase (2 fase transfer di sisipan
# 0.20-0.40; fase hari digeser — batch tanpa transfer melompati dua
# fase itu, persen tetap monotonik naik).
_PHASE_BOUNDS: dict[str, tuple[float, float, bool]] = {
    "VALIDATING": (0.00, 0.04, False),
    "READING_SOURCE": (0.04, 0.16, False),
    "RESOLVING_SHEET": (0.16, 0.20, False),
    "RESOLVING_SOURCE_ROWS": (0.20, 0.28, True),
    "RESOLVING_TARGET_ROWS": (0.28, 0.40, True),
    "APPLYING_EDITS": (0.40, 0.62, True),
    "RECALCULATING_TOTAL": (0.62, 0.67, True),
    "BUILDING_TEMP": (0.67, 0.78, True),   # sub: 0-0.5 tulis ZIP, 0.5-1 verifikasi tmp
    "REPLACING_SOURCE": (0.78, 0.81, False),
    "VERIFYING": (0.81, 0.98, True),       # verifikasi file final (100% HANYA di COMPLETED)
    "COMPLETED": (1.00, 1.00, False),
}


class SourceWriteCancelled(Exception):
    """Batch dibatalkan user di checkpoint aman.

    File asli TIDAK tersentuh (pembatalan hanya diizinkan sebelum
    commit os.replace). Pemanggil menerjemahkan ke fase CANCELLED
    (entry tetap 'pending' — bukan 'failed')."""


def _batch_emit(cb: Callable[[dict], None] | None, phase: str, message: str,
                fctx: dict, sub: float | None = None,
                processed_rows: int = 0, processed_cells: int = 0) -> None:
    """Kirim payload progres terstruktur ke callback (best-effort —
    callback rusak tidak boleh menggagalkan penulisan)."""
    if cb is None:
        return
    total_files = max(1, int(fctx.get("total_files", 1) or 1))
    file_index = int(fctx.get("file_index", 0) or 0)
    lo, hi, _has_sub = _PHASE_BOUNDS.get(phase, (0.0, 1.0, False))
    if phase == "COMPLETED":
        w = 1.0
    elif sub is None:
        w = lo
    else:
        w = lo + (hi - lo) * max(0.0, min(1.0, float(sub)))
    percent = 100.0 * (file_index + w) / total_files
    payload = {
        "phase": phase,
        "current_file": fctx.get("current_file", ""),
        "file_index": file_index,
        "total_files": total_files,
        "processed_entries": int(fctx.get("processed_entries", 0) or 0),
        "total_entries": int(fctx.get("total_entries", 0) or 0),
        "processed_rows": int(fctx.get("base_rows", 0) or 0) + processed_rows,
        "total_rows": int(fctx.get("total_rows", 0) or 0),
        "processed_cells": int(fctx.get("base_cells", 0) or 0) + processed_cells,
        "total_cells": int(fctx.get("total_cells", 0) or 0),
        "percent": round(percent, 2),
        "message": message,
    }
    try:
        cb(payload)
    except Exception:  # noqa: BLE001 — progres tak boleh merusak penulisan
        _LOG.warning("progress_callback batch gagal", exc_info=True)


def _cancel_checkpoint(cancel_check: Callable[[], bool] | None,
                       where: str) -> None:
    """Checkpoint pembatalan di titik AMAN (sebelum/sesudah kerja blok,
    ANTAR baris — tidak pernah di tengah os.replace atomik)."""
    if cancel_check is not None:
        try:
            if cancel_check():
                raise SourceWriteCancelled(
                    f"Batch dibatalkan ({where}) — file asli tidak "
                    f"tersentuh.")
        except SourceWriteCancelled:
            raise
        except Exception:  # noqa: BLE001 — cancel_check rusak = lanjut
            _LOG.warning("cancel_check batch raise (diabaikan)", exc_info=True)


# --- Parsing XML per-baris (hemat memori: satu scan, string splice) ---

_ROW_OPEN_PAT = re.compile(r"<row\b([^>]*)>")
_ROW_R_PAT = re.compile(r'\br="(\d+)"')
_CELL_TAG_PAT = re.compile(r"<c\b([^>]*?)(/?)>")
# v2.23.1: '\s*' utk bentuk '<v />' (openpyxl tanpa lxml — lihat
# komentar _replace_cell_v_xml). Jalur BACA: '<v />' → None = tanpa
# nilai (semantik sama dgn '<v/>').
_V_PAT = re.compile(r"<v(?:\s*/>|>([^<]*)</v>)")
_CELL_REF_PAT = re.compile(r"([A-Z]+)(\d+)")


def _scan_row_spans(sheet_xml: str,
                    wanted: set[int]) -> dict[int, tuple[int, int]]:
    """Satu scan XML → span (start, end) elemen <row> untuk baris target.

    Return {row: (start, end-exklusive)}. Baris self-closing
    (`<row r="5" .../>`) punya span = tag itu sendiri (caller akan
    membukanya bila perlu menyisip sel). Baris tak ada di XML → TIDAK
    ada di hasil (caller putuskan: raise jujur)."""
    spans: dict[int, tuple[int, int]] = {}
    for m in _ROW_OPEN_PAT.finditer(sheet_xml):
        attrs = m.group(1)
        rm = _ROW_R_PAT.search(attrs)
        if rm is None:
            continue
        r = int(rm.group(1))
        if r not in wanted:
            continue
        if attrs.rstrip().endswith("/"):
            spans[r] = (m.start(), m.end())
        else:
            close = sheet_xml.find("</row>", m.end())
            if close == -1:
                continue  # XML rusak — baris dianggap tak ada (raise jujur)
            spans[r] = (m.start(), close + len("</row>"))
    return spans


def _read_row_cells(row_xml: str) -> dict[str, str]:
    """Parse nilai numerik sel dalam SATU elemen <row>.

    Return {cell_ref: raw <v> str}. Sel non-numerik (t≠n) & self-closing
    dilewati (patch akan raise jujur bila sel itu ditarget)."""
    out: dict[str, str] = {}
    for m in _CELL_TAG_PAT.finditer(row_xml):
        if m.group(2) == "/":
            continue  # self-closing — tak punya nilai
        attrs = m.group(1)
        rm = re.search(r'\br="([A-Z]+\d+)"', attrs)
        if rm is None:
            continue
        tm = re.search(r'\st="([^"]*)"', attrs)
        if tm and tm.group(1) != "n":
            continue  # string/bool/err — bukan nilai hari numerik
        close = row_xml.find("</c>", m.end())
        if close == -1:
            continue
        vm = _V_PAT.search(row_xml[m.end():close])
        if vm is not None:
            # <v/> (kosong bergaya) → "" — caller perlakukan None.
            out[rm.group(1)] = vm.group(1) if vm.group(1) is not None else ""
    return out


def _insert_cell_in_row(row_xml: str, cell_ref: str,
                        val_str: str) -> str:
    """Sisipkan sel baru ke elemen <row> pada posisi kolom yang benar
    (sel dalam row XLSX harus urut kolom naik). Baris self-closing
    dibuka dulu (`<row .../>` → `<row ...>…</row>`).

    Dipakai utk baris SPARSE: sel hari tak ada di XML (data kosong)
    → sel DIBUAT (nilai ditulis) — dulu write_day_edits menolak
    ("Sel tidak ditemukan"); kini baris yang ADA tapi selnya kosong
    ditangani jujur (audit v2.22.0 tugas B: sparse & sel kosong)."""
    new_cell = f'<c r="{cell_ref}"><v>{val_str}</v></c>'
    m = _ROW_OPEN_PAT.match(row_xml)
    if m is None:
        return row_xml  # bukan elemen row — caller sudah guard
    attrs = m.group(1)
    if attrs.rstrip().endswith("/"):
        open_tag = "<row" + attrs.rstrip()[:-1] + ">"
        return open_tag + new_cell + "</row>"
    ref_m = _CELL_REF_PAT.fullmatch(cell_ref)
    if ref_m is None:
        return row_xml
    target_ci = column_index_from_string(ref_m.group(1))
    insert_at: int | None = None
    for cm in _CELL_TAG_PAT.finditer(row_xml):
        cr = re.search(r'\br="([A-Z]+)(\d+)"', cm.group(1))
        if cr is None:
            continue
        ci = column_index_from_string(cr.group(1))
        if ci > target_ci:
            insert_at = cm.start()
            break
    if insert_at is None:
        close = row_xml.rfind("</row>")
        insert_at = close if close != -1 else len(row_xml)
    return row_xml[:insert_at] + new_cell + row_xml[insert_at:]


def _fmt_xml_num(v: float) -> str:
    """Format nilai numerik utk XML: int bulat tanpa desimal, else repr
    (konvensi write_day_edits lama — konsisten parser Excel)."""
    f = float(v)
    if f.is_integer():
        return str(int(f))
    return repr(f)


# ============================================================
# v2.23.0 — HELPERS TRANSFER KETERANGAN (pindah nilai antar kategori)
# ============================================================
# Audit workbook aktual (REKAP MENTAH_01-07 OKTOBER 2026_TEGAR.xlsx):
#   - Sel teks (KETERANGAN dkk.) = shared strings: <c r="F3" t="s"><v>20
#     </v></c> → indeks 20 di xl/sharedStrings.xml ('Handling').
#   - Sel TOTAL = shared FORMULA per-blok: <c r="AP2"><f t="shared"
#     ref="AP2:AP65" si="0">SUM(I2:O2)</f><v>0</v></c> + 855 blok ×63
#     baris. Baris BARU (ditambah di akhir sheet) TIDAK boleh memakai
#     ref shared formula blok lain → tulis formula REGULER
#     <f>SUM(I{r}:AM{r})</f> (total = SUM hari 1-31, kontrak spec).
#   - xl/calcChain.xml ADA → menambah sel formula baru membuat calcChain
#     usang; solusi aman: DROP part + buang Override-nya di
#     [Content_Types].xml (Excel membangun ulang calcChain sendiri;
#     openpyxl sendiri tidak pernah menulis calcChain).
#   - Baris baru ditambah di AKHIR sheetData (append) — INSERT di tengah
#     akan menggeser nomor baris seluruh sheet = merusak ref formula
#     shared blok TOTAL, range pivot, dan mapping __SRC_ROW entry
#     staging lain. Append menjaga "jangan ubah sel lain yang tak
#     terkait".

_SST_PART = "xl/sharedStrings.xml"
_CALCCHAIN_PART = "xl/calcChain.xml"
_CONTENT_TYPES_PART = "[Content_Types].xml"

# Kolom identitas record (audit bagian D spec: kombinasi yang membentuk
# identitas baris di workbook aktual — SOURCE DATA terbukti pembeda:
# 'WASTE BAHAN dan PACKAGING' vs 'WASTEPORSI DINEIN KARNAHANDLING' atas
# pasangan barang×resto×keterangan sama). KETERANGAN SENGAJA dikecualikan
# dari identitas (kolom inilah yang dibedakan antara asal↔tujuan).
TRANSFER_IDENTITY_COLS: tuple[str, ...] = (
    "NAMA BARANG", "NAMA RESTO", "JENIS", "SATUAN", "SOURCE DATA",
)

_XML_ENTITIES = (("&", "&amp;"), ("<", "&lt;"), (">", "&gt;"))
_XML_ENTITIES_REV = tuple((b, a) for a, b in _XML_ENTITIES)


def _xml_escape(s: str) -> str:
    """Escape teks utk XML (hanya 3 entitas konten teks — cukup utk <t>)."""
    out = str(s)
    for a, b in _XML_ENTITIES:
        out = out.replace(a, b)
    return out


def _xml_unescape(s: str) -> str:
    out = str(s)
    for b, a in _XML_ENTITIES_REV:
        out = out.replace(b, a)
    # entitas numerik umum
    out = out.replace("&#10;", "\n").replace("&#13;", "\r").replace("&#9;", "\t")
    # v2.23.1 (audit #6): entitas lain yg ditulis Excel / serializer lain
    # di konten teks — apostrof, kutip, dan entitas numerik desimal/heksa.
    # Tanpa ini identitas/KETERANGAN hasil parsing inline tak cocok dgn
    # teks staging (konflik palsu / verifikasi teks baris baru gagal).
    out = out.replace("&apos;", "'").replace("&quot;", '"')
    def _num_ent(m, base=10):
        try:
            cp = int(m.group(1), base)
            # Surrogate D800-DFFF tak bisa di-encode UTF-8 (XML output
            # akan crash) — biarkan sbg teks entitas aslinya.
            if 0xD800 <= cp <= 0xDFFF:
                return m.group(0)
            return chr(cp)
        except (ValueError, OverflowError):
            return m.group(0)
    out = re.sub(r"&#(\d+);", _num_ent, out)
    out = re.sub(r"&#[xX]([0-9A-Fa-f]+);", lambda m: _num_ent(m, 16), out)
    return out


def _norm_text(v) -> str:
    """Normalisasi teks utk PENCOCOKAN identitas: strip + casefold +
    collapse spasi ganda. Nilai asli workbook TETAP dipertahankan —
    normalisasi hanya utk membandingkan (spec D.3)."""
    if v is None:
        return ""
    s = str(v)
    if s.lower() in ("nan", "none", "<na>"):
        return ""
    return " ".join(s.strip().casefold().split())


def _load_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    """Parse xl/sharedStrings.xml → list teks per indeks <si>.

    Menangani <si><t>teks</t></si> dan rich-text <si><r><t>..</t></r>…
    (run digabung). Entitas XML di-unescape. Return [] bila part tak ada
    (workbook tanpa shared strings — semua teks inline)."""
    try:
        raw = zf.read(_SST_PART)
    except KeyError:
        return []
    try:
        root = ET.fromstring(raw)
    except ET.ParseError:
        raise SourceWriteError("xl/sharedStrings.xml rusak (ParseError)")
    ns = f"{{{_XLSX_MAIN_NS}}}"
    out: list[str] = []
    for si in root.findall(f"{ns}si"):
        parts: list[str] = []
        t = si.find(f"{ns}t")
        if t is not None and t.text is not None:
            parts.append(t.text)
        else:
            for r in si.findall(f"{ns}r"):
                rt = r.find(f"{ns}t")
                if rt is not None and rt.text is not None:
                    parts.append(rt.text)
        out.append("".join(parts))
    return out


def _shared_string_index(ss_list: list[str], text: str) -> int:
    """Cari indeks shared string utk `text` — TAMBAHKAN <si> baru bila
    belum ada (append ke list; pemanggil membangun ulang XML part).

    Case-SENSITIVE exact match (indeks shared string = nilai sel
    persis; jangan menyatukan 'Over Stock' dgn 'over stock')."""
    for i, s in enumerate(ss_list):
        if s == text:
            return i
    ss_list.append(text)
    return len(ss_list) - 1


def _rebuild_shared_strings_xml(orig_xml: str, ss_list: list[str],
                                added_refs: int) -> str:
    """Bangun ulang sharedStrings.xml dgn <si> baru + count/uniqueCount
    akurat: count = refs string TOTAL workbook (tambah tiap sel t="s"
    baru), uniqueCount = jumlah <si> (spec OOXML; Excel toleran tapi kita
    jujur). orig_xml dipertahankan byte-identik sampai posisi insert."""
    insert_at = orig_xml.rfind("</sst>")
    if insert_at == -1:
        raise SourceWriteError(
            "sharedStrings.xml tak punya </sst> — struktur tak dikenal")
    # v2.23.1 (audit #9): SEMUA <si> dihitung — termasuk bentuk self-
    # closing <si/> dan ber-atribut <si ...> (dulu hanya "<si>" persis;
    # selisihnya membuat entry terakhir terduplikasi saat rebuild).
    n_orig_si = len(re.findall(r"<si\b[^>]*>", orig_xml))
    # <si> baru = entri list di belakang jumlah <si> asli (append-only).
    new_si = "".join(f"<si><t>{_xml_escape(s)}</t></si>"
                     for s in ss_list[n_orig_si:])
    if len(ss_list) < n_orig_si:
        raise SourceWriteError(
            "internal: shared string list lebih pendek dr XML asli")
    # v2.23.1 (audit #9): atribut count/uniqueCount hanya disentuh pada
    # TAG <sst> terbuka. Regex lama 'count="\d+"' pertama- mana-saja
    # bisa mengenai TEKS user dalam <si><t>count="71"</t> bila tag sst
    # tak ber-atribut count → teks user berubah diam-diam.
    m_sst = re.search(r"<sst\b[^>]*>", orig_xml)
    if m_sst is None:
        raise SourceWriteError(
            "sharedStrings.xml tak punya tag <sst> — struktur tak dikenal")
    sst_tag = m_sst.group(0)
    m_count = re.search(r'\bcount="(\d+)"', sst_tag)
    old_count = int(m_count.group(1)) if m_count else n_orig_si
    new_count = old_count + added_refs
    new_tag = sst_tag
    if m_count:
        new_tag = re.sub(r'\bcount="\d+"', f'count="{new_count}"',
                         new_tag, count=1)
    else:
        new_tag = new_tag.replace("<sst", f'<sst count="{new_count}"', 1)
    if re.search(r'\buniqueCount="\d+"', new_tag):
        new_tag = re.sub(r'\buniqueCount="\d+"',
                         f'uniqueCount="{len(ss_list)}"', new_tag, count=1)
    else:
        new_tag = new_tag.replace("<sst", f'<sst uniqueCount="{len(ss_list)}"', 1)
    return (orig_xml[:m_sst.start()] + new_tag
            + orig_xml[m_sst.end():insert_at] + new_si
            + orig_xml[insert_at:])


_ROW_CLOSE_PAT = re.compile(r"</row>")
_CELL_FULL_PAT = re.compile(
    r'<c\b([^>/]*?)>(.*?)</c>|<c\b([^>]*)/>', re.DOTALL)


def _read_row_typed(row_xml: str,
                    wanted_letters: set[str]) -> dict[str, str]:
    """Parse sel TEKS + numerik utk kolom yg diminta dlm SATU baris.

    Return {col_letter: nilai-teks-terurai}. Menangani t="s" (shared
    string indeks — caller menyuplai resolver via ss param terpisah utk
    menghindari lookup di fungsi murni), t="inlineStr", t="str", dan
    numerik. Sel self-closing → kosong (tak dikembalikan).

    Nilai yg dikembalikan utk t="s" = "<SST:indeks>" penanda — pemanggil
    memecahkan lewat _resolve_cell_text(). (Pola 2-langkah supaya scan
    massal 54rb baris tak membawa dict ss per sel.)"""
    out: dict[str, str] = {}
    for m in _CELL_FULL_PAT.finditer(row_xml):
        attrs = m.group(1) if m.group(1) is not None else m.group(3)
        inner = m.group(2) or ""
        rm = re.search(r'\br="([A-Z]+)\d+"', attrs or "")
        if rm is None or rm.group(1) not in wanted_letters:
            continue
        letter = rm.group(1)
        tm = re.search(r'\st="([^"]*)"', attrs or "")
        t = tm.group(1) if tm else None
        if t == "s":
            vm = re.search(r"<v(?:\s*/>|>([^<]*)</v>)", inner)
            out[letter] = f"<SST:{vm.group(1)}>" if vm and vm.group(1) else ""
        elif t == "inlineStr":
            tm2 = re.search(r"<t(?:[^>]*)>([^<]*)</t>", inner)
            out[letter] = _xml_unescape(tm2.group(1)) if tm2 else ""
        elif t == "str":
            vm = re.search(r"<v(?:\s*/>|>([^<]*)</v>)", inner)
            out[letter] = _xml_unescape(vm.group(1)) if vm and vm.group(1) else ""
        elif t in ("b", "e"):
            vm = re.search(r"<v(?:\s*/>|>([^<]*)</v>)", inner)
            out[letter] = (vm.group(1) or "") if vm else ""
        else:  # numerik (t=None/"n")
            vm = re.search(r"<v(?:\s*/>|>([^<]*)</v>)", inner)
            out[letter] = (vm.group(1) or "") if vm else ""
    return out


def _resolve_cell_text(raw: str | None, ss: list[str]) -> str:
    """Pecahkan nilai mentah _read_row_typed → teks final (resolve
    <SST:idx> via shared strings)."""
    if raw is None:
        return ""
    if raw.startswith("<SST:") and raw.endswith(">"):
        try:
            idx = int(raw[5:-1])
        except ValueError:
            return ""
        if 0 <= idx < len(ss):
            return ss[idx]
        return ""
    return raw


def _scan_identity_rows(sheet_xml: str, ket_letter: str,
                        ident_letters: tuple[str, ...],
                        ss: list[str],
                        wanted_kets: set[str]) -> tuple[dict, int]:
    """Satu scan XML → indeks identitas utk baris ber-KETERANGAN tujuan.

    Hanya baris yg KETERANGAN-nya (casefold) termasuk wanted_kets yg
    di-parse identitasnya (fast-path: cek sel ket dulu — 54rb baris →
    hanya ±ribuan kandidat di-parse penuh; workbook aktual 'Over Stock'
    = 3.130 baris dari 54.720).

    Return ({(tuple-identitas-norm, ket_norm): [nomor baris naik]},
    nomor baris TERAKHIR di sheetData). Identitas = nilai teks
    TRANSFER_IDENTITY_COLS dinormalisasi _norm_text."""
    letters = {ket_letter, *ident_letters}
    idx: dict[tuple, list[int]] = {}
    last_row = 0
    for m in _ROW_OPEN_PAT.finditer(sheet_xml):
        attrs = m.group(1)
        rm = _ROW_R_PAT.search(attrs)
        if rm is None:
            continue
        r = int(rm.group(1))
        last_row = max(last_row, r)
        if attrs.rstrip().endswith("/"):
            continue  # baris self-closing — tak punya sel
        close = sheet_xml.find("</row>", m.end())
        if close == -1:
            continue
        row_xml = sheet_xml[m.end():close]
        typed = _read_row_typed(row_xml, letters)
        ket_raw = typed.get(ket_letter)
        if ket_raw is None:
            continue
        ket_norm = _norm_text(_resolve_cell_text(ket_raw, ss))
        if ket_norm not in wanted_kets:
            continue
        ident = tuple(
            _norm_text(_resolve_cell_text(typed.get(l), ss))
            for l in ident_letters)
        idx.setdefault((ident, ket_norm), []).append(r)
    return idx, last_row


def _rebase_cell_refs(row_xml: str, old_r: int, new_r: int) -> str:
    """Rebase nomor baris pada SEMUA r="Xn" dlm elemen row (sel) — pola
    hanya menyentuh atribut r (bukan isi <f>: formula tidak dibawa
    baris baru; TOTAL baris baru ditulis segar)."""
    return re.sub(
        r'\br="([A-Z]+)' + str(old_r) + r'"',
        lambda m: f'r="{m.group(1)}{new_r}"', row_xml)


def _build_new_row_xml(src_row_xml: str, new_r: int,
                       ket_letter: str, ket_val: "int | str",
                       ket_shared: bool,
                       day_letters: dict[str, str],
                       day_values: dict[str, float],
                       total_letter: str, total_value: float) -> tuple[str, int]:
    """Bangun XML baris TUJUAN BARU dari clone baris sumber.

    - Tag <row> dibuka ulang dgn r=new_r (spans & atribut lain dipertahankan).
    - Sel identitas (KATEGORI/SOURCE DATA/JENIS/STATUS/NAMA BARANG/
      PENYEBAB/SATUAN/NAMA RESTO/PIC) di-clone APA ADANYA (t="s" indeks
      shared string / t="inlineStr" / style ikut → teks & format identik
      dgn baris sumber) — hanya ref r= direbase.
    - Sel KETERANGAN → nilai kategori tujuan:
      ket_shared=True  → <c t="s"><v>indeks sharedStrings</v></c>
                         (workbook ber-sharedStrings — konvensi file asli);
      ket_shared=False → <c t="inlineStr"><is><t>teks</t></is></c>
                         (workbook inline — openpyxl baru; konsisten
                         konvensi file-nya, part sst tak dipaksa ada).
    - Sel hari → nilai transfer (hari lain 0; style sel hari di-clone).
    - Sel TOTAL → formula REGULER =SUM(hari pertama..terakhir) + cached
      value (bukan shared formula — baris baru di luar semua blok ref).
    Return (row_xml, jumlah sel t="s" baru utk akurasi count sst)."""
    # Buka tag row: ganti r= (atau tambah bila absen), buang self-close.
    m_open = _ROW_OPEN_PAT.match(src_row_xml)
    attrs = m_open.group(1) if m_open else ""
    attrs = re.sub(r'\br="\d+"', "", attrs)
    attrs = attrs.rstrip()
    if attrs.endswith("/"):
        attrs = attrs[:-1].rstrip()
    open_tag = f'<row r="{new_r}"{attrs}>'
    total_s_refs = 0
    # v2.23.1 (audit #1): sel disimpan sbg (col_index, xml) lalu di-SORT
    # kolom naik — baris baru boleh berisi sel hari yg TIDAK ada di baris
    # sumber (baris sparse — ekspor non-Excel): sel tsb DIBUAT bernilai 0
    # supaya verifikasi (31 hari) & TOTAL konsisten. Tanpa sort, sel hasil
    # sisipan bisa keluar urutan kolom (XLSX menuntut urut naik).
    cells_out: list[tuple[int, str]] = []
    day_letters_rev = {v: k for k, v in day_letters.items()}
    # kolom hari pertama & terakhir (utk formula TOTAL = SUM(1..31))
    day_cols = sorted(day_letters.values(),
                      key=column_index_from_string)
    first_day_l = day_cols[0] if day_cols else None
    last_day_l = day_cols[-1] if day_cols else None
    # style sel KETERANGAN sumber (utk dipertahankan di sel tujuan).
    ket_style = ""
    for cm in _CELL_FULL_PAT.finditer(src_row_xml):
        attrs_c = cm.group(1) if cm.group(1) is not None else cm.group(3)
        rm = re.search(r'\br="([A-Z]+)(\d+)"', attrs_c or "")
        if rm and rm.group(1) == ket_letter:
            sm = re.search(r'\bs="(\d+)"', attrs_c or "")
            if sm:
                ket_style = f' s="{sm.group(1)}"'
            break
    if ket_shared:
        ket_cell = (f'<c r="{ket_letter}{new_r}" t="s"{ket_style}>'
                    f'<v>{int(ket_val)}</v></c>')
        total_s_refs += 1
    else:
        ket_cell = (f'<c r="{ket_letter}{new_r}" t="inlineStr"{ket_style}>'
                    f'<is><t>{_xml_escape(str(ket_val))}</t></is></c>')
    emitted_days: set[str] = set()
    for cm in _CELL_FULL_PAT.finditer(src_row_xml):
        attrs_c = cm.group(1) if cm.group(1) is not None else cm.group(3)
        inner = cm.group(2) or ""
        rm = re.search(r'\br="([A-Z]+)(\d+)"', attrs_c or "")
        if rm is None:
            continue  # sel tanpa r= (jarang) — tak dibawa
        letter = rm.group(1)
        col_i = column_index_from_string(letter)
        # style attr utk di-preserve
        sm = re.search(r'\bs="(\d+)"', attrs_c or "")
        s_attr = f' s="{sm.group(1)}"' if sm else ""
        t_m = re.search(r'\st="([^"]*)"', attrs_c or "")
        t_val = t_m.group(1) if t_m else None
        if letter == ket_letter:
            cells_out.append((col_i, ket_cell))
        elif letter == total_letter:
            formula = (f"SUM({first_day_l}{new_r}:{last_day_l}{new_r})"
                       if first_day_l else "0")
            cells_out.append((col_i,
                f'<c r="{total_letter}{new_r}"{s_attr}>'
                f'<f>{formula}</f><v>{_fmt_xml_num(total_value)}</v></c>'))
        elif letter in day_letters_rev:
            day = day_letters_rev[letter]
            emitted_days.add(day)
            val = day_values.get(day, 0.0)
            cells_out.append((col_i,
                f'<c r="{letter}{new_r}"{s_attr}>'
                f'<v>{_fmt_xml_num(val)}</v></c>'))
        else:
            # Sel identitas/teks/angka lain — clone utuh, ref direbase.
            cell = cm.group(0)
            cell = _rebase_cell_refs(cell, int(rm.group(2)), new_r)
            cells_out.append((col_i, cell))
            if t_val == "s":
                total_s_refs += 1
    # Sel hari yg absen di baris sumber (sparse) → dibuat bernilai 0
    # (dgn nilai transfer utk hari terpilih bila baris sumber tak punya
    # selnya — nilai tetap utuh, tak hilang diam-diam).
    for day, letter in day_letters.items():
        if day in emitted_days:
            continue
        val = day_values.get(day, 0.0)
        cells_out.append((
            column_index_from_string(letter),
            f'<c r="{letter}{new_r}"><v>{_fmt_xml_num(val)}</v></c>'))
    cells_out.sort(key=lambda t: t[0])
    return (open_tag + "".join(x[1] for x in cells_out) + "</row>",
            total_s_refs)


def _write_zip_replaced_parts(source_path: Path,
                              parts: dict[str, str],
                              drop_parts: "set[str] | frozenset[str]",
                              tmp_out: Path) -> None:
    """Tulis ZIP baru = salin semua entry xlsx; GANTI beberapa part XML
    sekaligus (sheet + sharedStrings + [Content_Types]) & DROP part
    (calcChain saat sel formula baru ditambah — Excel membangun ulang).

    Generalisasi _write_zip_replaced_sheet (v2.16.0 — 1 part) ke N part
    v2.23.0. Entry lain disalin APA ADANYA (styles, sheet lain, pivot
    cache, theme, rels) — kompresi per-entry dipertahankan."""
    parts = dict(parts)
    drop = set(drop_parts)
    try:
        with zipfile.ZipFile(source_path, "r") as zin:
            with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED,
                                 allowZip64=True) as zout:
                for item in zin.infolist():
                    if item.filename in drop:
                        continue
                    if item.filename in parts:
                        zout.writestr(item, parts.pop(item.filename)
                                      .encode("utf-8"))
                    else:
                        data = zin.read(item.filename)
                        zout.writestr(item, data)
        if parts:
            raise SourceWriteError(
                f"Part tak ditemukan di ZIP sumber (tak bisa diganti): "
                f"{', '.join(sorted(parts))}")
    except SourceWriteError:
        try:
            tmp_out.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    except (OSError, zipfile.BadZipFile) as exc:
        try:
            tmp_out.unlink(missing_ok=True)
        except OSError:
            pass
        raise SourceWriteError(
            f"Gagal menulis ZIP baru '{tmp_out.name}': {exc}") from exc


def _verify_batch_rows(path: Path, sheet_name: str,
                       row_expect: dict[int, dict],
                       day_col_map: dict[str, int],
                       total_col: int | None,
                       what: str, bak_msg: str) -> None:
    """Baca-ulang + verifikasi SEMUA baris target via openpyxl
    (SEKALI per file — bukan per baris seperti jalur lama).

    row_expect: {row: {"days": {day: want}, "total": want | None,
                        "total_updated": bool}}.
    Raise SourceWriteError saat mismatch (anti sukses palsu).

    File sementara (suffix .tmp_write.PID) dibuka sbg FILE OBJECT —
    validasi ekstensi openpyxl hanya berlaku utk path string, padahal
    isi ZIP-nya xlsx valid (commit os.replace menyerahkan nama asli)."""
    try:
        # Path str dgn ekstensi dikenal → buka langsung; tmp (ekstensi
        # asing) → file object (skip extension-check, cek isi ZIP).
        suffix = Path(path).suffix.lower()
        if suffix in (".xlsx", ".xlsm", ".xltx", ".xltm"):
            wb = load_workbook(path, read_only=True, data_only=True)
            wb_ctx = None
        else:
            fh = open(path, "rb")
            wb = load_workbook(fh, read_only=True, data_only=True)
            wb_ctx = fh
    except Exception as exc:
        raise SourceWriteError(
            f"{what} GAGAL: tak bisa membuka ulang workbook: {exc}. "
            f"Backup: {bak_msg}.") from exc
    try:
        if sheet_name not in wb.sheetnames:
            raise SourceWriteError(
                f"{what} GAGAL: sheet '{sheet_name}' tak ada saat "
                f"verifikasi. Backup: {bak_msg}.")
        ws = wb[sheet_name]
        want_rows = set(row_expect)
        max_want = max(want_rows)
        got: dict[int, tuple] = {}
        # v2.22.1 — LEAK FIX: break meninggalkan generator terbuka →
        # fd file terbuka (blokir os.replace Windows bila verifikasi ini
        # jalan pada file yang akan di-commit berikutnya). Kumpulkan
        # generator + tutup eksplisit di finally.
        row_iter = ws.iter_rows(values_only=True)
        try:
            for i, vals in enumerate(row_iter, start=1):
                if i in want_rows:
                    got[i] = vals
                if i >= max_want:
                    break
        finally:
            row_iter.close()
        for r in sorted(row_expect):
            exp = row_expect[r]
            vals = got.get(r)
            if vals is None:
                raise SourceWriteError(
                    f"{what} GAGAL: baris {r} tak terbaca ulang. "
                    f"Backup: {bak_msg}.")
            for day, want in sorted(exp["days"].items()):
                col = day_col_map[day]
                g = vals[col - 1] if col - 1 < len(vals) else None
                if not (isinstance(g, (int, float))
                        and abs(float(g) - float(want)) < 1e-9):
                    raise SourceWriteError(
                        f"{what} GAGAL hari {day} (baris {r}): tulis "
                        f"{want!r} tapi baca-ulang {g!r}. File MUNGKIN "
                        f"korup — jangan dipakai. Backup: {bak_msg}.")
            # v2.23.0 — verifikasi sel TEKS (baris tujuan baru transfer:
            # KETERANGAN tujuan + identitas clone). exp["texts"]:
            # {col_index: teks yang diharapkan}.
            for col, want_txt in sorted((exp.get("texts") or {}).items()):
                g = vals[col - 1] if col - 1 < len(vals) else None
                g_txt = "" if g is None else str(g).strip()
                if g_txt != str(want_txt).strip():
                    raise SourceWriteError(
                        f"{what} GAGAL teks kolom {col} (baris {r}): "
                        f"tulis {want_txt!r} tapi baca-ulang {g_txt!r}. "
                        f"File MUNGKIN korup — jangan dipakai. Backup: "
                        f"{bak_msg}.")
            if exp.get("total_updated") and total_col is not None:
                want_t = exp.get("total")
                gt = (vals[total_col - 1]
                      if total_col - 1 < len(vals) else None)
                if not (isinstance(gt, (int, float))
                        and abs(float(gt) - float(want_t)) < 1e-9):
                    raise SourceWriteError(
                        f"{what} GAGAL TOTAL (baris {r}): tulis {want_t!r} "
                        f"tapi baca-ulang {gt!r}. File MUNGKIN korup. "
                        f"Backup: {bak_msg}.")
    finally:
        wb.close()
        if wb_ctx is not None:
            wb_ctx.close()


def write_update_ops(
    source_path: str | os.PathLike,
    day_updates: "list[dict] | tuple[dict, ...] | None" = (),
    transfers: "list[dict] | tuple[dict, ...] | None" = (),
    progress_callback: Callable[[dict], None] | None = None,
    cancel_check: Callable[[], bool] | None = None,
    logger: Callable[[str], None] | None = None,
    config: dict | None = None,
    backup: bool = False,
    file_context: dict | None = None,
    atomic: bool = False,
) -> dict[str, Any]:
    """v2.23.0 — Tulis BATCH operasi ke SATU file sumber — satu transaksi.

    Dua jenis operasi bercampur dlm SATU commit (spec I: semua operasi
    ke workbook sama = SATU transaksi per file):

      day_updates : [{"src_row": int, "day_edits": {hari: nilai}}, ...]
                    (kontrak v2.22.0 write_day_edits_batch — persis).
      transfers   : [{"src_row": int,            # baris sumber fisik
                      "ket_asal": str,           # KETERANGAN asal (kanonik)
                      "ket_tujuan": str,         # KETERANGAN tujuan
                      "days": {hari: nilai_sumber_staging},
                      "target_row": int | None,  # preferensi baris tujuan
                                                 # (dari dialog; writer
                                                 # re-validasi)
                      "target_vals": {hari: nilai} | None,  # preview staging
                                                 # (deteksi stale J.8)
                      "entry_ref": Any}, ...]     # di-echo ke hasil

    SEMANTIK TRANSFER (spec A/C/D):
      1. Baris sumber = identitas record (NAMA BARANG × NAMA RESTO ×
         JENIS × SATUAN × SOURCE DATA — audit membuktikan SOURCE DATA
         pembeda) + KETERANGAN asal. Nilai hari terpilih → 0.
      2. Baris tujuan = identitas SAMA + KETERANGAN tujuan:
         - tepat 1 baris → nilai tujuan BARU = lama + dipindah (JANGAN
           menimpa — spec C skenario 2);
         - >1 kandidat → entry GAGAL jujur dgn daftar nomor baris (user
           pilih eksplisit via pop-up — spec D) kecuali baris preferensi
           masih cocok;
         - 0 kandidat → BARIS BARU dibuat (clone identitas baris sumber,
           KETERANGAN tujuan, hanya hari terpilih berisi, hari lain 0,
           TOTAL formula =SUM(hari 1..31) + cached value) di AKHIR
           sheetData (append — insert tengah menggeser nomor baris =
           merusak formula shared/pivot/mapping staging lain).
      3. TOTAL dihitung ulang utk SEMUA baris terdampak (sumber, tujuan,
         tujuan baru) = sum kolom hari (formula dipertahankan, cached
         value diperbarui — mekanisme writer v2.22.0).
      4. KETERANGAN baris sumber TIDAK diubah; JENIS/SATUAN/SOURCE DATA/
         NAMA BARANG/NAMA RESTO/PIC TIDAK PERNAH diubah (spec H).

    VALIDASI ULANG SAAT TULIS (spec J — data bisa berubah pasca staging):
      - KETERANGAN aktual baris sumber harus == ket_asal (normalized).
      - Nilai sumber file harus == nilai staging (J.7 — beda → konflik,
        entry gagal, TIDAK last-write-wins).
      - Nilai tujuan file harus == preview staging bila tersedia (J.8).
      - Transfer nilai 0 = no-op jujur (J.4 — bukan perubahan palsu).
      - Hari 1-31, nilai numerik ≥0, ket_asal ≠ ket_tujuan (J.1-J.3).
      - Konflik sel (baris×hari) antar operasi dideteksi; transfer yg
        bertabrakan GAGAL per-entry (entry tak terlibat tetap jalan —
        "batalkan operasi terkait", spec J.12) — bukan last-write-wins.
      - Operasi sekaligus tak menulis apa pun bila semua entry invalid
        (file TIDAK tersentuh — hasil per-entry tetap dilaporkan).

    Entri transfer INVALID (validasi/file berubah) gagal PER-ENTRY via
    return["transfer_results"] — entry nilai-hari dgn masalah struktural
    tetap memakai kontrak v2.22.0 (raise = seluruh file dibatalkan;
    worker pra-validasi konflik hari di muka).

    v2.25.0 — ATOMIC (MODE AMAN): atomic=True mengubah semantik transaksi
    file ini: SATU transfer pun gagal validasi/resolusi (target ambigu,
    identitas tak cocok, nilai sumber/tujuan berubah sejak staging,
    konflik operasi, baris hilang) → RAISE SourceWriteError SEBELUM file
    tersentuh — SELURUH transaksi file dibatalkan (termasuk day_updates &
    transfer valid lain di file yg sama; tidak ada setengah-transaksi).
    Default atomic=False = MODE PARSIAL (perilaku lama: transfer valid
    tetap ditulis, entry invalid gagal jujur per-entry).

    Progress: fase transfer RESOLVING_SOURCE_ROWS / RESOLVING_TARGET_ROWS
    HANYA dipancar bila transfers ada (batch nilai murni = urutan 9 fase
    v2.22.0 — kontrak test lama). Pembatalan hanya di checkpoint aman.

    Return dict (superset v2.22.0):
      ok, sheet, source, rows_written, cells_written, totals_updated,
      backup, changes, row_results, verified, duration_s, rescue,
      + transfers_ok, transfers_failed, transfer_results
        (list per-entry: {entry_ref, ok, error, noop, src_row,
         target_row, new_row, days_moved, target_vals_file,
         target_after}),
      + rows_created, wrote (False bila tak ada operasi valid).

    Raise SourceWriteError / SourceWriteCancelled (kontrak v2.22.0 —
    file asli utuh kecuali commit sukses).
    """
    t0 = time.perf_counter()
    src = Path(source_path)
    fctx = dict(file_context or {})
    fctx.setdefault("current_file", src.name)
    day_updates = list(day_updates or [])
    raw_transfers = list(transfers or [])

    # v2.25.0 — MODE AMAN (atomic=True): kegagalan transfer DIKUMPULKAN;
    # di checkpoint pra-tulis, kegagalan ≥1 → RAISE → seluruh transaksi
    # file dibatalkan (tak ada setengah-transaksi; day_updates di file
    # yg sama juga tidak dikomit).
    atomic_failures: list[str] = []

    def _atomic_guard(where: str) -> None:
        """Checkpoint MODE AMAN — raise SEBELUM file tersentuh bila ada
        kegagalan transfer terkumpul (file asli dijamin utuh)."""
        if not atomic or not atomic_failures:
            return
        n = len(atomic_failures)
        head = "\n  • ".join(atomic_failures[:8])
        more = f"\n  • … (+{n - 8} kegagalan lain)" if n > 8 else ""
        raise SourceWriteError(
            f"MODE AMAN ({where}): {n} transfer gagal validasi — transaksi "
            f"file '{src.name}' DIBATALKAN SELURUHNYA (tidak ada sel yg "
            f"ditulis; koreksi nilai lain di file ini juga tidak "
            f"dikomit).\n  • {head}{more}\nFile TIDAK diubah — perbaiki "
            f"sumber kegagalan lalu ulangi, atau jalankan ulang dgn "
            f"MODE PARSIAL utk menyimpan transfer valid saja.")

    # ---- FASE 1: VALIDATING (file asli BELUM disentuh) ----
    if not src.exists():
        raise SourceWriteError(f"File sumber tidak ditemukan: {src}")
    if not src.is_file():
        raise SourceWriteError(f"Path sumber bukan file: {src}")
    if not day_updates and not raw_transfers:
        raise SourceWriteError(
            "Tidak ada operasi — day_updates dan transfers kosong")
    # Normalisasi + validasi day_updates; gabung per baris; konflik sel.
    merged: dict[int, dict[str, float]] = {}
    provenance: dict[tuple[int, str], float] = {}
    for u in day_updates:
        try:
            r = int(u.get("src_row"))
        except (TypeError, ValueError) as exc:
            raise SourceWriteError(
                f"src_row harus integer, dapat {u.get('src_row')!r}") from exc
        if r < 2:
            raise SourceWriteError(
                f"src_row harus ≥2 (baris 1 = header); dapat {r}")
        day_edits = u.get("day_edits") or {}
        if not day_edits:
            raise SourceWriteError(
                f"day_edits kosong utk baris {r} — tidak ada koreksi")
        for day, val in day_edits.items():
            day_s = str(day).strip()
            if day_s not in DAY_COLUMNS:
                raise SourceWriteError(
                    f"Hari {day!r} invalid (baris {r}) — harus salah satu "
                    f"dari 1..31")
            if val is None or (isinstance(val, float) and val != val):
                num = 0.0  # None/NaN → 0 (konsistensi TOTAL; konvensi lama)
            else:
                try:
                    num = float(val)
                except (TypeError, ValueError) as exc:
                    raise SourceWriteError(
                        f"Nilai hari {day_s} (baris {r}) bukan numerik: "
                        f"{val!r}") from exc
                if num != num:
                    raise SourceWriteError(
                        f"Nilai hari {day_s} (baris {r}) NaN — tolak")
                if num < 0:
                    raise SourceWriteError(
                        f"Nilai hari {day_s} (baris {r}) negatif ({num}) — "
                        f"tolak (waste tidak boleh < 0)")
                if num > 1e9:
                    raise SourceWriteError(
                        f"Nilai hari {day_s} (baris {r}) absurd ({num}) — "
                        f"tolak (batas wajar 1e9)")
            key = (r, day_s)
            if key in provenance:
                if abs(provenance[key] - num) > 1e-9:
                    raise SourceWriteError(
                        f"KONFLIK: baris {r} hari {day_s} diminta dua nilai "
                        f"berbeda ({provenance[key]!r} dan {num!r}) — "
                        f"hapus salah satu koreksi lalu ulangi. File TIDAK "
                        f"diubah.")
                continue  # duplikat nilai sama → merge (idempoten)
            provenance[key] = num
            merged.setdefault(r, {})[day_s] = num

    # Normalisasi + validasi transfer (per-entry error → transfer_results).
    transfer_results: list[dict[str, Any]] = []
    specs: list[dict[str, Any]] = []

    def _terr(ref: Any, msg: str, **extra: Any) -> None:
        transfer_results.append({
            "entry_ref": ref, "ok": False, "noop": False, "error": msg,
            "src_row": extra.get("src_row"), "target_row": None,
            "new_row": False, "days_moved": 0, "target_vals_file": None,
            "target_after": None,
            **extra,
        })
        if atomic:
            # v2.25.0 MODE AMAN — kumpulkan utk dibatalkan serentak di
            # checkpoint pra-tulis (bukan partial-write). Pesan lengkap
            # (alasan + baris) ikut tercetak saat pembatalan.
            loc = extra.get("src_row")
            where = f"transfer #{ref} (baris #{loc})" if loc is not None \
                else f"transfer #{ref}"
            atomic_failures.append(f"{where}: {msg}")

    for t_i, t in enumerate(raw_transfers):
        ref = t.get("entry_ref", t_i)
        try:
            r = int(t.get("src_row"))
        except (TypeError, ValueError):
            _terr(ref, f"src_row transfer harus integer, dapat "
                       f"{t.get('src_row')!r}")
            continue
        if r < 2:
            _terr(ref, f"src_row transfer harus ≥2 (baris 1 = header); "
                       f"dapat {r}")
            continue
        ket_asal = str(t.get("ket_asal") or "").strip()
        ket_tujuan = str(t.get("ket_tujuan") or "").strip()
        if not ket_asal or not ket_tujuan:
            _terr(ref, "ket_asal / ket_tujuan wajib diisi (transfer "
                       "KETERANGAN)")
            continue
        if _norm_text(ket_asal) == _norm_text(ket_tujuan):
            _terr(ref, "KETERANGAN asal dan tujuan TIDAK BOLEH sama "
                       f"({ket_asal!r}) — transfer ke kategori sendiri "
                       "ditolak (spec J.1).")
            continue
        raw_days = t.get("days") or {}
        if not raw_days:
            _terr(ref, "days kosong — tidak ada hari yang dipindahkan")
            continue
        days: dict[str, float] = {}
        bad_day = False
        for day, val in raw_days.items():
            day_s = str(day).strip()
            if day_s not in DAY_COLUMNS:
                _terr(ref, f"Hari {day!r} invalid — harus 1..31 (spec J.2)")
                bad_day = True
                break
            try:
                num = float(val)
            except (TypeError, ValueError):
                _terr(ref, f"Nilai sumber hari {day_s} bukan numerik: "
                           f"{val!r} (spec J.3)")
                bad_day = True
                break
            if num != num or num < 0:
                _terr(ref, f"Nilai sumber hari {day_s} harus numerik ≥ 0 "
                           f"(dapat {val!r}) — spec J.3")
                bad_day = True
                break
            if num > 1e9:
                _terr(ref, f"Nilai sumber hari {day_s} absurd ({num}) — "
                           f"tolak (batas wajar 1e9)")
                bad_day = True
                break
            if num <= 0.0:
                continue  # J.4 — nilai 0 = no-op jujur (bukan error)
            days[day_s] = num
        if bad_day:
            continue
        if not days:
            # Semua hari bernilai 0 → no-op jujur (bukan perubahan palsu).
            transfer_results.append({
                "entry_ref": ref, "ok": True, "noop": True, "error": None,
                "src_row": r, "target_row": None, "new_row": False,
                "days_moved": 0, "target_vals_file": None,
                "target_after": None,
            })
            continue
        # Konflik dgn day_update: hari sumber juga dikoreksi nilai absolut.
        clash = sorted(set(days) & set(merged.get(r, {})), key=int)
        if clash:
            _terr(ref, f"KONFLIK: hari {', '.join(clash)} baris #{r} juga "
                       f"dikoreksi nilai absolut oleh entry Update nilai "
                       f"lain — pilih salah satu (bukan last-write-wins).",
                  src_row=r)
            continue
        # Konflik antar transfer: sel sumber sama (J.10).
        merged_dup: dict[str, Any] | None = None
        conflict_now = False
        for s2 in specs:
            if s2["src_row"] != r:
                continue
            inter = set(days) & set(s2["days"])
            if not inter:
                continue
            if (_norm_text(s2["ket_tujuan"]) == _norm_text(ket_tujuan)
                    and set(s2["days"]) == set(days)
                    and all(abs(s2["days"][d] - days[d]) <= 1e-9
                            for d in days)):
                merged_dup = s2  # duplikat identik → gabung (idempoten)
                break
            # Tujuan beda (atau hari beda) → konflik dua arah (J.10):
            # entry INI dan entry LAMA sama-sama gagal (bukan append —
            # transfer ini tidak boleh ikut tertulis).
            inter_txt = ", ".join(sorted(inter, key=int))
            _terr(ref, f"KONFLIK (J.10): hari {inter_txt} baris #{r} "
                       f"diminta dipindah ke {ket_tujuan!r} DAN "
                       f"{s2['ket_tujuan']!r} — satu nilai tak bisa ke dua "
                       f"tujuan. Hapus salah satu entry.")
            _terr(s2["entry_ref"], f"KONFLIK (J.10): hari {inter_txt} "
                                   f"baris #{r} diminta dipindah ke "
                                   f"{s2['ket_tujuan']!r} DAN {ket_tujuan!r} "
                                   f"— satu nilai tak bisa ke dua tujuan. "
                                   f"Hapus salah satu entry.")
            s2["invalid"] = True
            conflict_now = True
            break
        if conflict_now:
            continue  # entry ini gagal — jangan di-append ke specs
        if merged_dup is not None:
            transfer_results.append({
                "entry_ref": ref, "ok": True, "noop": True, "error": None,
                "src_row": r, "target_row": None, "new_row": False,
                "days_moved": 0, "target_vals_file": None,
                "target_after": None,
                "note": "duplikat identik — digabung ke entry pertama",
            })
            continue
        specs.append({
            "entry_ref": ref, "src_row": r,
            "ket_asal": ket_asal, "ket_asal_norm": _norm_text(ket_asal),
            "ket_tujuan": ket_tujuan,
            "ket_tujuan_norm": _norm_text(ket_tujuan),
            "days": days,
            "target_row_pref": t.get("target_row"),
            "target_vals_staged": t.get("target_vals") or None,
            "invalid": False,
        })
    specs = [s for s in specs if not s.get("invalid")]
    _atomic_guard("validasi input")
    n_updates = len(day_updates)
    n_transfers = len(raw_transfers)
    total_rows = len(merged) + len(specs)
    total_cells = (sum(len(d) for d in merged.values())
                   + sum(len(s["days"]) for s in specs) * 2)
    fctx.setdefault("total_rows", total_rows)
    fctx.setdefault("total_cells", total_cells)
    if not specs and not merged:
        # Semua entry invalid saat VALIDATING — file TIDAK tersentuh;
        # per-entry error tetap dilaporkan jujur (anti sukses palsu).
        _batch_emit(progress_callback, "FAILED",
                    f"Semua {n_transfers} transfer gagal validasi input — "
                    f"file TIDAK diubah.", fctx)
        return {
            "ok": False, "sheet": "", "source": str(src),
            "rows_written": 0, "cells_written": 0, "totals_updated": 0,
            "backup": "", "changes": [], "row_results": [],
            "verified": False, "duration_s": time.perf_counter() - t0,
            "rescue": "", "wrote": False,
            "transfers_ok": 0, "transfers_failed": len(transfer_results),
            "transfer_results": transfer_results, "rows_created": 0,
        }
    # Event VALIDATING dipancar SETELAH validasi selesai (counter akurat).
    if specs:
        msg_val = (f"Validasi OK: {n_updates} koreksi nilai + "
                   f"{n_transfers} transfer → ±{total_rows} baris × "
                   f"{total_cells} sel ke '{src.name}'…")
    else:
        msg_val = (f"Validasi OK: {len(day_updates)} koreksi → "
                   f"{len(merged)} baris × "
                   f"{sum(len(d) for d in merged.values())} sel ke "
                   f"'{src.name}'…")
    _batch_emit(progress_callback, "VALIDATING", msg_val, fctx)
    _log(logger, f"[source_writer][batch] {n_updates} koreksi + "
                 f"{n_transfers} transfer ke '{src.name}'"
                 + ("" if backup else " (TANPA backup — user yakin perubahan)"))
    # Pre-check kunci tulis SEKALI (Excel terbuka / read-only / AV sync).
    _assert_writable(src, logger=logger)
    _cancel_checkpoint(cancel_check, "setelah validasi")
    bak_msg = "(backup dilewati — TIDAK ada cadangan)"

    # ---- FASE 2: READING_SOURCE (resolve sheet — sekali per file) ----
    _batch_emit(progress_callback, "READING_SOURCE",
                f"Membaca workbook sumber '{src.name}'…", fctx)
    sheet_name, header_row_0 = _resolve_sheet(src, config=config,
                                              logger=logger)
    header_row_1 = header_row_0 + 1
    _log(logger, f"[source_writer][batch] sheet target: '{sheet_name}' "
                 f"(header baris {header_row_1})")

    # ---- FASE 3: RESOLVING_SHEET (XML path + mapping kolom + sst) ----
    _batch_emit(progress_callback, "RESOLVING_SHEET",
                "Mencari sheet & mapping kolom hari…", fctx)
    ss_xml: str | None = None
    try:
        with zipfile.ZipFile(src, "r") as zf:
            sheet_xml_path = _resolve_sheet_xml_path(zf, sheet_name)
            sheet_xml_bytes = zf.read(sheet_xml_path)
            try:
                ss_xml = zf.read(_SST_PART).decode("utf-8")
            except KeyError:
                ss_xml = None
    except SourceWriteError:
        raise
    except Exception as exc:
        raise SourceWriteError(
            f"Gagal membaca ZIP xlsx '{src.name}': {exc}") from exc
    _log(logger, f"[source_writer][batch] sheet XML path: {sheet_xml_path} "
                 f"({len(sheet_xml_bytes):,} bytes)")
    try:
        sheet_xml = sheet_xml_bytes.decode("utf-8")
    except UnicodeDecodeError as exc:
        raise SourceWriteError(
            f"Sheet XML sumber bukan UTF-8 valid ({exc}) — tolak menulis "
            f"supaya file tidak rusak. Backup: {bak_msg}.") from exc
    del sheet_xml_bytes
    ss_list: list[str] = []
    if ss_xml is not None:
        try:
            with zipfile.ZipFile(src, "r") as zf:
                ss_list = _load_shared_strings(zf)
        except SourceWriteError:
            raise
        except Exception as exc:
            raise SourceWriteError(
                f"Gagal membaca sharedStrings '{src.name}': {exc}") from exc
    # Mapping kolom via openpyxl read_only SEKALI (kemunculan PERTAMA
    # menang — konsisten v2.22.0) + kolom KETERANGAN & identitas transfer.
    try:
        wb_ro = load_workbook(src, read_only=True, data_only=True)
    except Exception as exc:
        raise SourceWriteError(
            f"Gagal membuka workbook '{src.name}' (read_only): {exc}") from exc
    day_col_map: dict[str, int] = {}
    total_col: int | None = None
    ket_col: int | None = None
    ident_cols: dict[str, int] = {}
    try:
        if sheet_name not in wb_ro.sheetnames:
            raise SourceWriteError(
                f"Sheet '{sheet_name}' tidak ada di workbook. Tersedia: "
                f"{', '.join(wb_ro.sheetnames[:5])}")
        ws = wb_ro[sheet_name]
        # v2.23.1 (audit #4): batas eksplisit min/max_col — workbook dgn
        # <dimension> degenerate (mis. ref="A1" — ditulis tool lain)
        # membuat openpyxl read_only memangkas baris header ke 1 sel;
        # batas eksplisit melewati dimensi (None di luar data nyata,
        # aman di-skip). 128 = langit-langit jauh di atas rekap nyata
        # (42 kolom) — cukup utk semua layout sah.
        header_iter = ws.iter_rows(min_row=header_row_1,
                                   max_row=header_row_1, min_col=1,
                                   max_col=128, values_only=True)
        try:
            header_vals = next(header_iter)
        except StopIteration:
            raise SourceWriteError(
                f"Sheet '{sheet_name}' kosong — tak ada baris header")
        finally:
            header_iter.close()
        for ci, hv in enumerate(header_vals, start=1):
            if hv is None:
                continue
            if isinstance(hv, float) and hv.is_integer():
                hv = int(hv)
            s = str(hv).strip()
            s_norm = s.upper()
            if s in DAY_COLUMNS and s not in day_col_map:
                day_col_map[s] = ci
            elif s_norm == "TOTAL" and total_col is None:
                total_col = ci
            elif s_norm == "KETERANGAN" and ket_col is None:
                ket_col = ci
            else:
                for name in TRANSFER_IDENTITY_COLS:
                    if s_norm == name and name not in ident_cols:
                        ident_cols[name] = ci
                        break
    finally:
        wb_ro.close()
    _log(logger, f"[source_writer][batch] header map: {len(day_col_map)} "
                 f"kolom hari, TOTAL "
                 f"{'kolom ' + str(total_col) if total_col else 'TIDAK ADA'}"
                 f", KETERANGAN "
                 f"{'kolom ' + str(ket_col) if ket_col else 'TIDAK ADA'}")
    for r, days in merged.items():
        for day_s in days:
            if day_s not in day_col_map:
                raise SourceWriteError(
                    f"Hari {day_s} (baris {r}) tidak ada di header sheet "
                    f"'{sheet_name}' (baris {header_row_1}). Kolom hari "
                    f"tersedia: {', '.join(sorted(day_col_map, key=int))}")
    # v2.23.1 (audit #5): hari TRANSFER di luar peta header → gagal
    # per-entry dgn pesan ramah (dulu KeyError mentah 'day_letters[d]'
    # di FASE 4/6 bila staging & header tak sinkron — header diedit /
    # file stale / kolom zero-padded).
    if specs:
        avail_days = ", ".join(sorted(day_col_map, key=int)) or "—"
        for s in specs:
            bad_days = sorted(
                (d for d in s["days"] if d not in day_col_map),
                key=lambda x: int(x) if str(x).lstrip("-").isdigit() else 0)
            if bad_days:
                _terr(s["entry_ref"],
                      f"Hari {', '.join(bad_days)} tidak ada di header sheet "
                      f"'{sheet_name}' (kolom hari tersedia: {avail_days}) "
                      f"— transfer dibatalkan.",
                      src_row=s["src_row"])
                s["invalid"] = True
        specs = [s for s in specs if not s.get("invalid")]
    _cancel_checkpoint(cancel_check, "setelah resolve sheet")
    _atomic_guard("validasi kolom sheet")

    # Kolom transfer wajib — bila tak lengkap, SEMUA transfer gagal
    # per-entry (file tetap bisa menerima day_updates).
    if specs:
        missing_cols: list[str] = []
        if ket_col is None:
            missing_cols.append("KETERANGAN")
        for name in TRANSFER_IDENTITY_COLS:
            if name not in ident_cols:
                missing_cols.append(name)
        if missing_cols:
            # v2.25.1 (P1-C — fix urutan atomic guard): catat kegagalan
            # per-entry + tandai invalid DULU, baru jalankan guard —
            # sebelumnya guard dipanggil SEBELUM kegagalan tercatat, jadi
            # Mode Aman lolos & day_updates di file sama tetap ditulis
            # (partial write). Sekarang: atomic=True → guard melihat
            # kegagalan & RAISE → SELURUH transaksi file dibatalkan
            # SEBELUM file tersentuh (day_updates ikut batal).
            for s in specs:
                _terr(s["entry_ref"],
                      f"Sheet '{sheet_name}' tak punya kolom identitas "
                      f"transfer ({', '.join(missing_cols)}) — transfer "
                      f"KETERANGAN tidak bisa dijalankan di workbook ini.",
                      src_row=s["src_row"])
                s["invalid"] = True
            specs = [s for s in specs if not s.get("invalid")]
            _atomic_guard("validasi kolom identitas sheet")
            if not merged:
                _batch_emit(progress_callback, "FAILED",
                            f"Semua transfer gagal: kolom identitas tak ada "
                            f"— file TIDAK diubah.", fctx)
                return {
                    "ok": False, "sheet": sheet_name, "source": str(src),
                    "rows_written": 0, "cells_written": 0,
                    "totals_updated": 0, "backup": "", "changes": [],
                    "row_results": [], "verified": False,
                    "duration_s": time.perf_counter() - t0, "rescue": "",
                    "wrote": False, "transfers_ok": 0,
                    "transfers_failed": len(transfer_results),
                    "transfer_results": transfer_results,
                    "rows_created": 0,
                }
    ket_letter = get_column_letter(ket_col) if ket_col else ""
    # ident_letters: hanya kolom yg ADA di header (jalur transfer sudah
    # menuntut kelengkapan via missing_cols; jalur nilai murni boleh
    # tanpa kolom identitas — workbook sederhana tak memakainya).
    ident_letters = tuple(
        get_column_letter(ident_cols[n]) for n in TRANSFER_IDENTITY_COLS
        if n in ident_cols)
    day_letters = {d: get_column_letter(ci)
                   for d, ci in day_col_map.items()}

    # ---- FASE 4: RESOLVING_SOURCE_ROWS (transfer: baris sumber) ----
    row_spans: dict[int, tuple[int, int]] = {}
    if specs:
        _batch_emit(progress_callback, "RESOLVING_SOURCE_ROWS",
                    f"Mencari & memvalidasi {len(specs)} baris sumber "
                    f"transfer…", fctx, sub=0.0)
        wanted = set(merged) | {s["src_row"] for s in specs}
        for s in specs:
            pref = s.get("target_row_pref")
            if isinstance(pref, int) and pref >= 2:
                wanted.add(pref)
        row_spans = _scan_row_spans(sheet_xml, wanted)
        missing_rows = sorted(set(merged) - set(row_spans))
        if missing_rows:
            raise SourceWriteError(
                f"Baris {', '.join(f'#{r}' for r in missing_rows[:8])} "
                f"tidak ada di sheet XML '{sheet_name}' (baris kosong total "
                f"/ melebihi data). Koreksi dibatalkan — file TIDAK "
                f"berubah. Backup: {bak_msg}.")
        for s in specs:
            r = s["src_row"]
            span = row_spans.get(r)
            if span is None:
                _terr(s["entry_ref"],
                      f"Baris sumber #{r} tidak ada di sheet (kosong / "
                      f"melebihi data) — transfer dibatalkan.", src_row=r)
                s["invalid"] = True
                continue
            row_xml = sheet_xml[span[0]:span[1]]
            typed = _read_row_typed(row_xml, {ket_letter, *ident_letters})
            actual_ket_txt = _resolve_cell_text(typed.get(ket_letter),
                                                ss_list)
            if _norm_text(actual_ket_txt) != s["ket_asal_norm"]:
                _terr(s["entry_ref"],
                      f"KETERANGAN baris sumber #{r} kini "
                      f"'{actual_ket_txt}' (staging: '{s['ket_asal']}') — "
                      f"data berubah sejak staging; buka pop-up Pindah "
                      f"Keterangan ulang.", src_row=r)
                s["invalid"] = True
                continue
            s["ident"] = tuple(
                _norm_text(_resolve_cell_text(typed.get(l), ss_list))
                for l in ident_letters)
            # Nilai hari aktual baris sumber (utk J.7 + nol-kan sumber).
            cells = _read_row_cells(row_xml)
            s["file_day_vals"] = {
                d: _safe_float(cells.get(f"{day_letters[d]}{r}")) or 0.0
                for d in s["days"]}
        specs = [s for s in specs if not s.get("invalid")]
        _atomic_guard("resolusi baris sumber")
        _batch_emit(progress_callback, "RESOLVING_SOURCE_ROWS",
                    f"{len(specs)} baris sumber valid (dari "
                    f"{len(raw_transfers)} transfer).", fctx, sub=1.0)
        _cancel_checkpoint(cancel_check, "setelah resolve baris sumber")

    # ---- FASE 5: RESOLVING_TARGET_ROWS (transfer: baris tujuan) ----
    new_row_specs: list[dict[str, Any]] = []
    created_registry: dict[tuple, int] = {}
    last_row = 0
    if specs:
        _batch_emit(progress_callback, "RESOLVING_TARGET_ROWS",
                    "Mencari baris tujuan (identitas × KETERANGAN "
                    "tujuan)…", fctx, sub=0.0)
        wanted_kets = {s["ket_tujuan_norm"] for s in specs}
        identity_index, last_row = _scan_identity_rows(
            sheet_xml, ket_letter, ident_letters, ss_list, wanted_kets)
        for s in specs:
            r = s["src_row"]
            # J.7 — nilai sumber berubah sejak staging?
            stale = [(d, s["days"][d], s["file_day_vals"].get(d, 0.0))
                     for d in sorted(s["days"], key=int)
                     if abs(s["file_day_vals"].get(d, 0.0)
                            - s["days"][d]) > 1e-9]
            if stale:
                detail = "; ".join(
                    f"h{d}: staging {st:g}, file {fl:g}"
                    for d, st, fl in stale[:5])
                _terr(s["entry_ref"],
                      f"KONFLIK (J.7): nilai sumber baris #{r} berubah "
                      f"sejak staging ({detail}). Transfer dihentikan — "
                      f"buka pop-up Pindah Keterangan ulang utk validasi "
                      f"baru.", src_row=r)
                s["invalid"] = True
                continue
            # J.5 — sumber tak boleh dikurangi melebihi nilai aktualnya:
            # transfer memindahkan NILAI PENUH; file < staging sudah
            # ditangkap J.7 di atas (file > staging juga konflik — nilai
            # harus persis sama).
            candidates = identity_index.get(
                (s["ident"], s["ket_tujuan_norm"]), [])
            pref = s.get("target_row_pref")
            target: int | None
            # v2.23.1 (audit #2): preferensi baris tujuan dari dialog yg
            # sudah BASI (tak lagi cocok identitas) → GAGAL jujur dgn
            # pesan jelas — JANGAN diam-diam retarget ke satu-satunya
            # kandidat lain (spec D: pilihan eksplisit, tanpa substitusi
            # senyap; J.8 tak selalu menyelamatkan bila nilai tujuan
            # 0==0). Kandidat kosong + pref basi juga gagal (dulu jatuh
            # ke cabang "baris baru" — nomor baris pilihan diabaikan).
            if isinstance(pref, int):
                if pref in candidates:
                    target = pref
                else:
                    rows_txt = (", ".join(f"#{c}" for c in candidates[:12])
                                or "tak ada")
                    _terr(s["entry_ref"],
                          f"Baris tujuan pilihan #{pref} tak lagi cocok "
                          f"identitas — kandidat kini: {rows_txt}. Buka "
                          f"pop-up Pindah Keterangan ulang.", src_row=r)
                    s["invalid"] = True
                    continue
            elif len(candidates) == 1:
                target = candidates[0]
            elif len(candidates) > 1:
                rows_txt = ", ".join(f"#{c}" for c in candidates[:12])
                msg = (f"KETERANGAN '{s['ket_tujuan']}' punya "
                       f"{len(candidates)} baris cocok identitas "
                       f"({rows_txt}) — pilih SATU baris via pop-up "
                       f"Pindah Keterangan (spec D: tak boleh memilih "
                       f"acak / menggabung diam-diam).")
                _terr(s["entry_ref"], msg, src_row=r)
                s["invalid"] = True
                continue
            else:
                target = None  # baris baru — nomor ditetapkan nanti
            s["target_row"] = target
        specs = [s for s in specs if not s.get("invalid")]
        # Baris tujuan existing → butuh span (patch + baca nilai lama).
        tgt_rows = {s["target_row"] for s in specs
                    if s.get("target_row") is not None}
        if tgt_rows:
            row_spans.update(_scan_row_spans(sheet_xml, tgt_rows))
        # Baris baru: nomor = last_row + 1.. (append — urutan naik).
        # Transfer SE-BATCH ke (identitas, ket tujuan) SAMA → SATU baris
        # baru BERSAMA (nilai hari diakumulasi — J.9; dua baris baru
        # identitas kembar justru menciptakan ambiguitas kandidat di
        # batch berikutnya).
        for s in specs:
            if s.get("target_row") is not None:
                s["new_row"] = False
                continue
            key = (s["ident"], s["ket_tujuan_norm"])
            if key in created_registry:
                s["target_row"] = created_registry[key]
                s["new_row"] = True  # kontributor baris baru yg sama
                continue
            new_r = last_row + 1 + len(new_row_specs)
            s["target_row"] = new_r
            s["new_row"] = True
            s["new_row_owner"] = True  # pemilik baris (counter/hitung 1×)
            created_registry[key] = new_r
            new_row_specs.append(s)
        # J.8 — nilai tujuan berubah sejak staging? (hanya bila preview
        # tersedia & baris existing; basis = nilai file di awal transaksi)
        for s in specs:
            if s.get("new_row") or not s.get("target_vals_staged"):
                continue
            tr = s["target_row"]
            span = row_spans.get(tr)
            if span is None:
                continue
            tcells = _read_row_cells(sheet_xml[span[0]:span[1]])
            for d, staged in s["target_vals_staged"].items():
                d_s = str(d).strip()
                if d_s not in s["days"]:
                    continue
                file_v = _safe_float(
                    tcells.get(f"{day_letters[d_s]}{tr}")) or 0.0
                if abs(file_v - float(staged)) > 1e-9:
                    _terr(s["entry_ref"],
                          f"KONFLIK (J.8): nilai TUJUAN baris #{tr} hari "
                          f"{d_s} berubah sejak staging (preview "
                          f"{float(staged):g}, file {file_v:g}). Buka pop-up "
                          f"Pindah Keterangan ulang utk validasi baru.",
                          src_row=s["src_row"])
                    s["invalid"] = True
                    break
        specs = [s for s in specs if not s.get("invalid")]
        new_row_specs = [s for s in specs if s.get("new_row_owner")]
        # Konflik: transfer menambah ke sel yg dikoreksi nilai absolut
        # (day_update) — transfer terkait gagal (tak ada last-write-wins).
        for s in specs:
            if s.get("new_row"):
                continue
            clash = sorted(
                set(s["days"]) & set(merged.get(s["target_row"], {})),
                key=int)
            if clash:
                _terr(s["entry_ref"],
                      f"KONFLIK: hari {', '.join(clash)} baris tujuan "
                      f"#{s['target_row']} juga dikoreksi nilai absolut "
                      f"oleh entry Update nilai — pilih salah satu.",
                      src_row=s["src_row"])
                s["invalid"] = True
        specs = [s for s in specs if not s.get("invalid")]
        new_row_specs = [s for s in specs if s.get("new_row_owner")]
        # Total pasti (baris & sel) setelah resolusi — progres akurat.
        touched = set(merged) | {s["src_row"] for s in specs} | {
            s["target_row"] for s in specs if not s.get("new_row")}
        total_rows = len(touched) + len(new_row_specs)
        total_cells = (sum(len(d) for d in merged.values())
                       + sum(len(s["days"]) for s in specs) * 2)
        fctx["total_rows"] = total_rows
        fctx["total_cells"] = total_cells
        _batch_emit(progress_callback, "RESOLVING_TARGET_ROWS",
                    f"{len(specs)} transfer siap: "
                    f"{sum(1 for s in specs if not s.get('new_row'))} "
                    f"baris tujuan existing + {len(new_row_specs)} baris "
                    f"baru akan dibuat.", fctx, sub=1.0)
        _cancel_checkpoint(cancel_check, "setelah resolve baris tujuan")
        # v2.25.0 — checkpoint MODE AMAN TERAKHIR pra-tulis: campuran
        # valid+gagal pun dibatalkan serentak (bukan ditulis parsial).
        _atomic_guard("resolusi baris tujuan (pra-tulis)")

    if not specs and not merged:
        _atomic_guard("resolusi baris tujuan")
        # Semua transfer invalid di tahap resolusi — file tak tersentuh.
        _batch_emit(progress_callback, "FAILED",
                    f"Semua transfer gagal resolusi baris — file TIDAK "
                    f"diubah ({len(transfer_results)} entry gagal).", fctx)
        return {
            "ok": False, "sheet": sheet_name, "source": str(src),
            "rows_written": 0, "cells_written": 0, "totals_updated": 0,
            "backup": "", "changes": [], "row_results": [],
            "verified": False, "duration_s": time.perf_counter() - t0,
            "rescue": "", "wrote": False, "transfers_ok": 0,
            "transfers_failed": len(transfer_results),
            "transfer_results": transfer_results, "rows_created": 0,
        }

    if not row_spans:
        # Jalur nilai murni (kontrak v2.22.0): scan span baris target
        # klasik + tolak baris hilang jujur (transfer path sudah scan di
        # fase RESOLVING_SOURCE_ROWS).
        row_spans = _scan_row_spans(sheet_xml, set(merged))
        missing_rows = sorted(set(merged) - set(row_spans))
        if missing_rows:
            raise SourceWriteError(
                f"Baris {', '.join(f'#{r}' for r in missing_rows[:8])} "
                f"tidak ada di sheet XML '{sheet_name}' (baris kosong total "
                f"/ melebihi data). Koreksi dibatalkan — file TIDAK "
                f"berubah. Backup: {bak_msg}.")

    # ---- FASE 6: APPLYING_EDITS (patch XML single-pass per baris) ----
    _batch_emit(progress_callback, "APPLYING_EDITS",
                f"Membaca nilai lama {total_rows} baris target & "
                f"menerapkan ±{total_cells} operasi sel…", fctx,
                sub=0.0)
    # Nilai lama semua baris terdampak (existing) + sum hari basis.
    old_vals: dict[int, dict[str, str]] = {}
    row_day_sums: dict[int, float] = {}
    all_rows = sorted(set(merged)
                      | {s["src_row"] for s in specs}
                      | {s["target_row"] for s in specs
                         if not s.get("new_row")})
    for r in all_rows:
        s_e = row_spans[r]
        cells = _read_row_cells(sheet_xml[s_e[0]:s_e[1]])
        old_vals[r] = cells
        day_sum = 0.0
        for day_s, ci in day_col_map.items():
            raw = cells.get(f"{get_column_letter(ci)}{r}")
            if raw:
                try:
                    day_sum += float(raw)
                except ValueError:
                    pass
        row_day_sums[r] = day_sum
    # Operasi sel final: SET (nilai absolut — day update + nol-kan
    # sumber) LALU ADD (delta masuk tujuan — J.9 jumlahk konsisten).
    set_ops: dict[tuple[int, str], float] = {}
    add_ops: dict[tuple[int, str], float] = {}
    for r, days in merged.items():
        for d, v in days.items():
            set_ops[(r, str(d))] = float(v)
    for s in specs:
        r = s["src_row"]
        for d, v in s["days"].items():
            set_ops[(r, d)] = 0.0  # sumber dinol-kan (nilai penuh pindah)
        if s.get("new_row"):
            continue
        tr = s["target_row"]
        for d, v in s["days"].items():
            add_ops[(tr, d)] = add_ops.get((tr, d), 0.0) + float(v)
    # Patch per baris existing.
    changes: list[dict[str, Any]] = []
    new_row_xml: dict[int, str] = {}
    cells_done = 0
    rows_order = all_rows
    for idx, r in enumerate(rows_order):
        _cancel_checkpoint(cancel_check, f"sebelum baris {r}")
        s_e = row_spans[r]
        row_xml = new_row_xml.get(r, sheet_xml[s_e[0]:s_e[1]])
        row_changes: list[dict[str, Any]] = []
        row_set = {d: v for (rr, d), v in set_ops.items() if rr == r}
        row_add = {d: v for (rr, d), v in add_ops.items() if rr == r}
        op_days = sorted(set(row_set) | set(row_add), key=int)
        to_insert: list[tuple[str, str]] = []
        for day_s in op_days:
            ci = day_col_map[day_s]
            cell_ref = f"{get_column_letter(ci)}{r}"
            raw_old = old_vals[r].get(cell_ref)
            old_norm = _safe_float(raw_old) if raw_old else None
            base = old_norm if old_norm is not None else 0.0
            final = row_set.get(day_s, base) + row_add.get(day_s, 0.0)
            if final < 0:
                final = 0.0  # defensif — nilai waste tak boleh negatif
            val_str = _fmt_xml_num(final)
            row_xml, found, _old = _replace_cell_v_xml(
                row_xml, cell_ref, val_str)
            if not found:
                to_insert.append((cell_ref, val_str))
                old_norm = None
            row_changes.append({
                "src_row": r, "day": day_s, "xl_col": ci,
                "xl_col_letter": get_column_letter(ci),
                "cell_ref": cell_ref,
                "old": old_norm, "new": float(final),
            })
            cells_done += 1
        for cell_ref, val_str in sorted(
                to_insert, key=lambda kv: column_index_from_string(
                    _CELL_REF_PAT.fullmatch(kv[0]).group(1))):
            row_xml = _insert_cell_in_row(row_xml, cell_ref, val_str)
            _log(logger, f"[source_writer][batch] sel {cell_ref} tak ada "
                         f"di XML — DIBUAT (baris sparse).")
        new_row_xml[r] = row_xml
        changes.extend(row_changes)
        _batch_emit(progress_callback, "APPLYING_EDITS",
                    f"Menerapkan operasi baris #{r} "
                    f"({idx + 1}/{len(rows_order)})…", fctx,
                    sub=(idx + 1) / max(1, len(rows_order)),
                    processed_rows=idx + 1, processed_cells=cells_done)

    # ---- FASE 7: RECALCULATING_TOTAL (hanya baris terdampak) ----
    _batch_emit(progress_callback, "RECALCULATING_TOTAL",
                f"Menghitung ulang TOTAL {total_rows} baris terdampak…",
                fctx, sub=0.0, processed_rows=len(rows_order),
                processed_cells=cells_done)
    row_results: list[dict[str, Any]] = []
    totals_updated = 0
    row_expect: dict[int, dict] = {}
    for idx, r in enumerate(rows_order):
        _cancel_checkpoint(cancel_check, f"sebelum TOTAL baris {r}")
        row_xml = new_row_xml[r]
        day_sum = row_day_sums[r]
        for (rr, day_s), v in set_ops.items():
            if rr != r:
                continue
            raw_old = old_vals[r].get(
                f"{get_column_letter(day_col_map[day_s])}{r}")
            old_v = _safe_float(raw_old) if raw_old else 0.0
            day_sum += float(v) - old_v
        for (rr, day_s), dv in add_ops.items():
            if rr == r:
                day_sum += float(dv)
        total_updated = False
        prev_total = _safe_float(old_vals[r].get(
            f"{get_column_letter(total_col)}{r}")) if total_col else None
        total_new: float | None = None
        if total_col is not None:
            total_ref = f"{get_column_letter(total_col)}{r}"
            row_xml, found_t, _ = _replace_cell_v_xml(
                row_xml, total_ref, _fmt_xml_num(day_sum))
            if not found_t:
                _log(logger, f"[source_writer][batch] WARNING: sel TOTAL "
                             f"{total_ref} tak ditemukan — TOTAL baris {r} "
                             f"tidak diupdate (koreksi hari tetap "
                             f"tersimpan).")
            else:
                total_updated = True
                totals_updated += 1
                total_new = float(day_sum)
            new_row_xml[r] = row_xml
        row_results.append({
            "src_row": r,
            "cells_written": sum(1 for (rr, _d) in
                                 set(list(set_ops) + list(add_ops))
                                 if rr == r),
            "total_updated": total_updated,
            "prev_total": prev_total,
            "total_new": total_new,
            "changes": [c for c in changes if c["src_row"] == r],
        })
        exp_days: dict[str, float] = {}
        for day_s in sorted({d for (rr, d) in set_ops if rr == r}
                            | {d for (rr, d) in add_ops if rr == r},
                            key=int):
            ci = day_col_map[day_s]
            raw_old = old_vals[r].get(f"{get_column_letter(ci)}{r}")
            base = _safe_float(raw_old) if raw_old else 0.0
            exp_days[day_s] = float(
                set_ops.get((r, day_s), base) + add_ops.get((r, day_s), 0.0))
        row_expect[r] = {
            "days": exp_days, "total": total_new,
            "total_updated": total_updated,
        }
        _batch_emit(progress_callback, "RECALCULATING_TOTAL",
                    f"TOTAL baris #{r} dihitung ulang ({idx + 1}/"
                    f"{len(rows_order)})…", fctx,
                    sub=(idx + 1) / max(1, len(rows_order)),
                    processed_rows=len(rows_order),
                    processed_cells=cells_done)

    # Baris TUJUAN BARU — clone baris sumber + KETERANGAN tujuan.
    ss_added_refs = 0
    ket_ss_idx_cache: dict[str, int] = {}
    use_shared = ss_xml is not None  # workbook ber-sharedStrings?
    for s in new_row_specs:
        new_r = s["target_row"]
        src_span = row_spans[s["src_row"]]
        src_row_xml = sheet_xml[src_span[0]:src_span[1]]
        ket_t = s["ket_tujuan"]
        if use_shared:
            # Indeks shared string target (tambah <si> bila belum ada).
            if ket_t not in ket_ss_idx_cache:
                ket_ss_idx_cache[ket_t] = _shared_string_index(
                    ss_list, ket_t)
            ket_val: "int | str" = ket_ss_idx_cache[ket_t]
        else:
            ket_val = ket_t  # inline string (konvensi workbook ini)
        # Nilai hari baris baru: hanya hari terpilih (akumulasi konsisten
        # bila beberapa transfer se-transaksi mengarah ke baris sama).
        day_vals: dict[str, float] = {d: 0.0 for d in day_col_map}
        for s2 in specs:
            if s2.get("new_row") and s2["target_row"] == new_r:
                for d, v in s2["days"].items():
                    day_vals[d] = day_vals.get(d, 0.0) + float(v)
        total_new_row = sum(day_vals.values())
        row_xml_new, s_refs = _build_new_row_xml(
            src_row_xml, new_r, ket_letter, ket_val, use_shared,
            day_letters, day_vals,
            get_column_letter(total_col) if total_col else "",
            total_new_row)
        new_row_xml[new_r] = row_xml_new
        ss_added_refs += s_refs
        cells_done += len(day_vals)
        totals_updated += 1
        # Verifikasi baris baru: hari, TOTAL, KETERANGAN tujuan + teks
        # identitas == baris sumber (clone benar — JENIS dkk tak berubah).
        src_typed = _read_row_typed(src_row_xml, set(ident_letters))
        texts_exp = {ket_col: ket_t}
        texts_exp.update({
            ident_cols[name]: _resolve_cell_text(src_typed.get(l), ss_list)
            for name, l in zip(TRANSFER_IDENTITY_COLS, ident_letters)})
        row_expect[new_r] = {
            "days": {d: float(v) for d, v in day_vals.items()},
            "total": float(total_new_row), "total_updated": True,
            "texts": texts_exp,
        }
        row_results.append({
            "src_row": new_r,
            "cells_written": len(day_vals),
            "total_updated": True,
            "prev_total": None,
            "total_new": float(total_new_row),
            "changes": [],
            "new_row": True,
            "cloned_from": s["src_row"],
        })
        _log(logger, f"[source_writer][batch] BARIS BARU #{new_r} "
                     f"(clone #{s['src_row']}, KETERANGAN → {ket_t!r}, "
                     f"{sum(1 for v in day_vals.values() if v > 0)} hari "
                     f"terisi, TOTAL {total_new_row:g})")

    # Splice baris terpatch + APPEND baris baru sebelum </sheetData>.
    parts: list[str] = []
    last = 0
    for r in sorted(new_row_xml):
        s_e = row_spans.get(r)
        if s_e is None:
            continue  # baris baru — append (tanpa span lama)
        parts.append(sheet_xml[last:s_e[0]])
        parts.append(new_row_xml[r])
        last = s_e[1]
    parts.append(sheet_xml[last:])
    mid_xml = "".join(parts)
    append_rows = sorted(r for r in new_row_xml if r not in row_spans)
    append_xml = "".join(new_row_xml[r] for r in append_rows)
    if append_xml:
        close_idx = mid_xml.rfind("</sheetData>")
        if close_idx == -1:
            raise SourceWriteError(
                "sheet XML tak punya </sheetData> — struktur tak dikenal "
                "(append baris baru dibatalkan). File TIDAK berubah.")
        new_sheet_xml = (mid_xml[:close_idx] + append_xml
                         + mid_xml[close_idx:])
        # Perbarui <dimension> ke baris terakhir baru.
        max_row_new = max(
            [last_row] + list(append_rows)) if append_rows else last_row
        # v2.23.1 CI FIX: openpyxl TANPA lxml menserialisasi self-closing
        # elemen dgn SPASI ('<dimension ref="A1:AP11" />') — pola lama
        # '...(\d+)"/>' tak match → dimension TAK diperbarui → baris
        # baru #12 tak terlihat oleh openpyxl read_only (max_row dari
        # dimension) → "baris 12 tak terbaca ulang" (5 test CI merah).
        # '\s*/>' menutup kedua bentuk (dgn/tanpa spasi).
        dim_pat = re.compile(
            r'<dimension ref="([A-Z]+\d+):([A-Z]+)(\d+)"\s*/>')
        dm = dim_pat.search(new_sheet_xml)
        if dm:
            new_sheet_xml = dim_pat.sub(
                f'<dimension ref="{dm.group(1)}:{dm.group(2)}'
                f'{max_row_new}"/>', new_sheet_xml, count=1)
    else:
        new_sheet_xml = mid_xml
    del sheet_xml, mid_xml, new_row_xml

    # ---- FASE 8: BUILDING_TEMP (satu full ZIP rewrite per file) ----
    _cancel_checkpoint(cancel_check, "sebelum menyusun file sementara")
    _batch_emit(progress_callback, "BUILDING_TEMP",
                f"Menyusun file Excel sementara ({len(new_sheet_xml):,} "
                f"karakter sheet XML)…", fctx, sub=0.0,
                processed_rows=total_rows, processed_cells=cells_done)
    replace_parts: dict[str, str] = {sheet_xml_path: new_sheet_xml}
    drop_parts: set[str] = set()
    if ss_xml is not None and (ss_added_refs > 0
                               or len(ss_list)
                               != len(re.findall(r"<si\b[^>]*>", ss_xml))):
        replace_parts[_SST_PART] = _rebuild_shared_strings_xml(
            ss_xml, ss_list, ss_added_refs)
    if new_row_specs:
        # Baris baru membawa sel formula baru → calcChain usang; DROP
        # part + buang Override-nya di [Content_Types].xml (Excel membangun
        # ulang calcChain — konvensi aman; openpyxl tak pernah menulisnya).
        drop_parts.add(_CALCCHAIN_PART)
        try:
            with zipfile.ZipFile(src, "r") as zf:
                ct_xml = zf.read(_CONTENT_TYPES_PART).decode("utf-8")
                wb_rels_xml = zf.read(
                    "xl/_rels/workbook.xml.rels").decode("utf-8")
        except KeyError as exc:
            # [Content_Types] selalu ada; rels workbook absen = ZIP aneh —
            # jadikan rels no-op (part calcChain sendiri tetap di-drop).
            if "workbook.xml.rels" in str(exc):
                wb_rels_xml = ""
            else:
                raise SourceWriteError(
                    f"Gagal membaca [Content_Types].xml: {exc}") from exc
        except Exception as exc:
            raise SourceWriteError(
                f"Gagal membaca [Content_Types].xml: {exc}") from exc
        ct_new = re.sub(
            r'<Override PartName="/xl/calcChain\.xml"[^>]*/>', "", ct_xml)
        if ct_new != ct_xml:
            replace_parts[_CONTENT_TYPES_PART] = ct_new
        # v2.23.1 (audit #3): Relationship menuju calcChain.xml di
        # xl/_rels/workbook.xml.rels ikut dibuang — rels menggantung
        # menunjuk part yg dihapus = OPC invalid (Excel tertentu menawar
        # dialog "repair"). Target bisa relatif ("calcChain.xml") atau
        # absolut ("/xl/calcChain.xml").
        if wb_rels_xml:
            rels_new = re.sub(
                r'<Relationship\b[^>]*Target="(?:/xl/)?calcChain\.xml"'
                r'[^>]*/>\s*', "", wb_rels_xml)
            if rels_new != wb_rels_xml:
                replace_parts["xl/_rels/workbook.xml.rels"] = rels_new
    tmp_out = src.with_suffix(f".tmp_write.{os.getpid()}")
    try:
        _write_zip_replaced_parts(src, replace_parts, drop_parts, tmp_out)
    except SourceWriteError:
        try:
            tmp_out.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    # Verifikasi file SEMENTARA sebelum commit (anti commit file rusak).
    _batch_emit(progress_callback, "BUILDING_TEMP",
                "Memverifikasi file sementara (baca ulang)…", fctx,
                sub=0.5, processed_rows=total_rows,
                processed_cells=cells_done)
    try:
        _verify_batch_rows(tmp_out, sheet_name, row_expect, day_col_map,
                           total_col, "VERIFIKASI-TEMP", bak_msg)
    except SourceWriteError:
        try:
            tmp_out.unlink(missing_ok=True)
        except OSError:
            pass
        raise

    # ---- FASE 9: REPLACING_SOURCE (satu commit per file — atomik) ----
    backup_path: Path | None = None
    if backup:
        backup_path = make_backup(src, logger=logger)
        bak_msg = str(backup_path)
    _batch_emit(progress_callback, "REPLACING_SOURCE",
                f"Mengganti file sumber '{src.name}' (atomik)…", fctx,
                processed_rows=total_rows, processed_cells=cells_done)
    _commit_replacement(tmp_out, src, logger=logger, bak_msg=bak_msg)
    _log(logger, f"[source_writer][batch] SIMPAN OK — {cells_done} sel hari "
                 f"+ {totals_updated} TOTAL "
                 f"({total_rows} baris dalam SATU commit)")

    # ---- FASE 10: VERIFYING (file final di disk — baca ulang & cek) ----
    _batch_emit(progress_callback, "VERIFYING",
                f"Memverifikasi hasil di file final '{src.name}'…", fctx,
                sub=0.0, processed_rows=total_rows,
                processed_cells=cells_done)
    _verify_batch_rows(src, sheet_name, row_expect, day_col_map, total_col,
                       "VERIFIKASI", bak_msg)
    _batch_emit(progress_callback, "VERIFYING",
                f"Verifikasi selesai — {cells_done} sel & {totals_updated} "
                f"TOTAL sesuai permintaan.", fctx, sub=1.0,
                processed_rows=total_rows, processed_cells=cells_done)
    _log(logger, "[source_writer][batch] verifikasi post-write OK — semua "
                 "sel terbaca ulang dgn nilai benar")

    # ---- Hasil per-entry transfer (status final pasca verifikasi) ----
    for s in specs:
        transfer_results.append({
            "entry_ref": s["entry_ref"], "ok": True, "noop": False,
            "error": None, "src_row": s["src_row"],
            "target_row": s["target_row"],
            "new_row": bool(s.get("new_row")),
            "days_moved": len(s["days"]),
            "target_vals_file": {
                d: s["file_day_vals"].get(d, 0.0) for d in s["days"]},
            "target_after": None,
        })
    # Lengkapi target_after dari nilai final terverifikasi (baca-ulang).
    for res in transfer_results:
        if not res.get("ok") or res.get("noop"):
            continue
        tr = res.get("target_row")
        if tr is None:
            continue
        exp = row_expect.get(tr)
        if exp:
            res["target_after"] = dict(exp.get("days", {}))

    # ---- FASE 11: COMPLETED ----
    duration = time.perf_counter() - t0
    _batch_emit(progress_callback, "COMPLETED",
                f"Selesai: {cells_done} sel + {totals_updated} TOTAL + "
                f"{len(new_row_specs)} baris baru tersimpan & terverifikasi "
                f"({duration:.1f}s).", fctx,
                processed_rows=total_rows, processed_cells=cells_done)
    return {
        "ok": True,
        "sheet": sheet_name,
        "source": str(src),
        "rows_written": total_rows,
        "cells_written": cells_done,
        "totals_updated": totals_updated,
        "backup": str(backup_path) if backup_path is not None else "",
        "changes": changes,
        "row_results": row_results,
        "verified": True,
        "duration_s": duration,
        "rescue": "",
        "wrote": True,
        "transfers_ok": sum(1 for r_ in transfer_results if r_["ok"]),
        "transfers_failed": sum(1 for r_ in transfer_results
                                if not r_["ok"]),
        "transfer_results": transfer_results,
        "rows_created": len(new_row_specs),
    }


def write_day_edits_batch(
    source_path: str | os.PathLike,
    updates: list[dict],
    progress_callback: Callable[[dict], None] | None = None,
    cancel_check: Callable[[], bool] | None = None,
    logger: Callable[[str], None] | None = None,
    config: dict | None = None,
    backup: bool = False,
    file_context: dict | None = None,
) -> dict[str, Any]:
    """Tulis BATCH koreksi hari 1-31 ke SATU file sumber — satu transaksi.

    Kontrak v2.22.0 DIPERTAHANKAN PENUH (signature, validasi, fase
    progres, return, raise) — v2.23.0: implementasi didelegasikan ke
    write_update_ops() (engine umum nilai+transfer; transfers=() →
    jalur nilai murni identik v2.22.0).

    Parameter:
      source_path      : path file Excel sumber (REKAP MENTAH).
      updates          : list patch per baris fisik:
                         [{"src_row": int, "day_edits": {hari: nilai}},
                          ...] — kunci lain (mis. "entry_idx") diabaikan
                         (dipakai pemanggil utk penelusuran).
      progress_callback: callable(dict) — payload fase terstruktur.
      cancel_check     : callable() -> bool — checkpoint pembatalan.
      logger           : callback pipeline-style (opsional).
      config           : config dict (default load_config()).
      backup           : False default (permintaan user v2.19.4).
      file_context     : info file dari pemanggil (multi-file batch).

    Return dict: kontrak v2.22.0 (ok/sheet/source/rows_written/
    cells_written/totals_updated/backup/changes/row_results/verified/
    duration_s/rescue) + field v2.23.0 (wrote/transfers_ok=0/
    transfers_failed=0/transfer_results=[]/rows_created=0).

    Raise: SourceWriteError / SourceWriteCancelled (kontrak v2.22.0).
    """
    return write_update_ops(
        source_path, day_updates=updates, transfers=(),
        progress_callback=progress_callback, cancel_check=cancel_check,
        logger=logger, config=config, backup=backup,
        file_context=file_context)


def _safe_float(raw: str) -> float | None:
    """Konversi raw <v> str → float; gagal/None → None (jujur, bukan 0)."""
    try:
        return float(raw)
    except (TypeError, ValueError):
        return None
