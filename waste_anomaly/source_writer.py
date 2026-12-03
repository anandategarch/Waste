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
        v_pat = re.compile(r'<v(?:/>|>[^<]*</v>)')
        v_m = v_pat.search(inner)
        if v_m:
            old_val = None if v_m.group(0) == "<v/>" else v_m.group(0)[3:-4]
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
    """
    try:
        with zipfile.ZipFile(source_path, "r") as zin:
            with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED,
                                 allowZip64=True) as zout:
                for item in zin.infolist():
                    if item.filename == sheet_xml_path:
                        zout.writestr(
                            item, new_sheet_xml.encode("utf-8"))
                    else:
                        data = zin.read(item.filename)
                        zout.writestr(item, data)
    except (OSError, zipfile.BadZipFile) as exc:
        raise SourceWriteError(
            f"Gagal menulis ZIP baru '{tmp_out.name}': {exc}") from exc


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
BATCH_PHASES: tuple[str, ...] = (
    "VALIDATING", "READING_SOURCE", "RESOLVING_SHEET", "APPLYING_EDITS",
    "RECALCULATING_TOTAL", "BUILDING_TEMP", "REPLACING_SOURCE",
    "VERIFYING", "COMPLETED",
)
PHASE_FAILED = "FAILED"
PHASE_CANCELLED = "CANCELLED"

# Bobot fase dalam SATU file (fraksi 0..1; total = 1.0). Fase ber-sub
# True punya sub-progres nyata (baris/sel); sub False = persen berhenti
# di batas bawah fase selama operasi berjalan (jujur, bukan timer palsu).
_PHASE_BOUNDS: dict[str, tuple[float, float, bool]] = {
    "VALIDATING": (0.00, 0.04, False),
    "READING_SOURCE": (0.04, 0.18, False),
    "RESOLVING_SHEET": (0.18, 0.22, False),
    "APPLYING_EDITS": (0.22, 0.54, True),
    "RECALCULATING_TOTAL": (0.54, 0.60, True),
    "BUILDING_TEMP": (0.60, 0.72, True),   # sub: 0-0.5 tulis ZIP, 0.5-1 verifikasi tmp
    "REPLACING_SOURCE": (0.72, 0.76, False),
    "VERIFYING": (0.76, 0.98, True),       # verifikasi file final (100% HANYA di COMPLETED)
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
_V_PAT = re.compile(r"<v(?:/>|>([^<]*)</v>)")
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

    Parameter:
      source_path      : path file Excel sumber (REKAP MENTAH).
      updates          : list patch per baris fisik:
                         [{"src_row": int, "day_edits": {hari: nilai}},
                          ...] — kunci lain (mis. "entry_idx") diabaikan
                         (dipakai pemanggil utk penelusuran).
      progress_callback: callable(dict) — payload fase terstruktur
                         (phase/current_file/file_index/total_files/
                         processed_entries/total_entries/processed_rows/
                         total_rows/processed_cells/total_cells/percent/
                         message). Best-effort, tak pernah menggagalkan
                         penulisan.
      cancel_check     : callable() -> bool — checkpoint pembatalan di
                         titik aman (antar baris / sebelum commit; TIDAK
                         saat os.replace). True → SourceWriteCancelled.
      logger           : callback pipeline-style (opsional).
      config           : config dict (default load_config()).
      backup           : False default (permintaan user v2.19.4 — langsung
                         timpa tanpa file backup).
      file_context     : info file dari pemanggil (multi-file batch):
                         current_file/file_index/total_files/
                         processed_entries/total_entries/base_rows/
                         total_rows/base_cells/total_cells — dipakai utk
                         agregat lintas-file di payload progres.

    Return dict:
      ok=True, sheet, source, rows_written, cells_written, totals_updated,
      backup, changes (list per sel), row_results (list per baris),
      verified=True, duration_s, rescue ("").

    Raise:
      SourceWriteError      — validasi/konflik/penulisan/commit/verifikasi
                              gagal (file asli utuh kecuali noted).
      SourceWriteCancelled  — dibatalkan di checkpoint aman (file asli
                              utuh, entry tetap pending).
    """
    t0 = time.perf_counter()
    src = Path(source_path)
    fctx = dict(file_context or {})
    fctx.setdefault("current_file", src.name)
    # ---- FASE 1: VALIDATING (file asli BELUM disentuh) ----
    if not src.exists():
        raise SourceWriteError(f"File sumber tidak ditemukan: {src}")
    if not src.is_file():
        raise SourceWriteError(f"Path sumber bukan file: {src}")
    if not updates:
        raise SourceWriteError(
            "updates kosong — tidak ada koreksi untuk ditulis")
    # Normalisasi + validasi input; gabung per baris; deteksi konflik.
    merged: dict[int, dict[str, float]] = {}
    provenance: dict[tuple[int, str], float] = {}
    for u in updates:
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
    total_rows = len(merged)
    total_cells = sum(len(d) for d in merged.values())
    # Pemanggil multi-file menyuplai agregat GLOBAL (base/total lintas
    # file); panggilan langsung tanpa file_context → default agregat file
    # INI supaya counter payload tidak tampil 0/0.
    fctx.setdefault("total_rows", total_rows)
    fctx.setdefault("total_cells", total_cells)
    # Event VALIDATING dipancar SETELAH validasi input selesai supaya
    # counter payload sudah akurat (N koreksi → R baris × C sel).
    _batch_emit(progress_callback, "VALIDATING",
                f"Validasi OK: {len(updates)} koreksi → {total_rows} baris "
                f"× {total_cells} sel ke '{src.name}'…", fctx)
    _log(logger, f"[source_writer][batch] {len(updates)} koreksi → "
                 f"{total_rows} baris × {total_cells} sel ke '{src.name}'"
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

    # ---- FASE 3: RESOLVING_SHEET (XML path + mapping kolom hari) ----
    _batch_emit(progress_callback, "RESOLVING_SHEET",
                "Mencari sheet & mapping kolom hari…", fctx)
    try:
        with zipfile.ZipFile(src, "r") as zf:
            sheet_xml_path = _resolve_sheet_xml_path(zf, sheet_name)
            sheet_xml_bytes = zf.read(sheet_xml_path)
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
    # Mapping kolom hari via openpyxl read_only SEKALI (baris header di
    # atas — iterasi murah; konsisten logika write_day_edits lama:
    # kemunculan PERTAMA menang, duplikat header diabaikan).
    try:
        wb_ro = load_workbook(src, read_only=True, data_only=True)
    except Exception as exc:
        raise SourceWriteError(
            f"Gagal membuka workbook '{src.name}' (read_only): {exc}") from exc
    day_col_map: dict[str, int] = {}
    total_col: int | None = None
    try:
        if sheet_name not in wb_ro.sheetnames:
            raise SourceWriteError(
                f"Sheet '{sheet_name}' tidak ada di workbook. Tersedia: "
                f"{', '.join(wb_ro.sheetnames[:5])}")
        ws = wb_ro[sheet_name]
        header_iter = ws.iter_rows(min_row=header_row_1,
                                   max_row=header_row_1, values_only=True)
        try:
            header_vals = next(header_iter)
        except StopIteration:
            raise SourceWriteError(
                f"Sheet '{sheet_name}' kosong — tak ada baris header")
        finally:
            # v2.22.1 — LEAK FIX: generator tak habis = fd ZIP terbuka
            # sampai GC → os.replace tmp→src DIBLOKIR di Windows
            # (WinError 5) → commit gagal palsu + file rescue sia-sia.
            header_iter.close()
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
    finally:
        wb_ro.close()
    _log(logger, f"[source_writer][batch] header map: {len(day_col_map)} "
                 f"kolom hari, TOTAL "
                 f"{'kolom ' + str(total_col) if total_col else 'TIDAK ADA'}")
    for r, days in merged.items():
        for day_s in days:
            if day_s not in day_col_map:
                raise SourceWriteError(
                    f"Hari {day_s} (baris {r}) tidak ada di header sheet "
                    f"'{sheet_name}' (baris {header_row_1}). Kolom hari "
                    f"tersedia: {', '.join(sorted(day_col_map, key=int))}")
    _cancel_checkpoint(cancel_check, "setelah resolve sheet")

    # ---- FASE 4: APPLYING_EDITS (patch XML single-pass per baris) ----
    _batch_emit(progress_callback, "APPLYING_EDITS",
                f"Membaca nilai lama {total_rows} baris target & "
                f"menerapkan {total_cells} koreksi sel…", fctx,
                sub=0.0)
    row_spans = _scan_row_spans(sheet_xml, set(merged))
    # Baris target yang TIDAK ada di XML sama sekali → tolak jujur
    # (baris kosong total / melebihi data — konsisten jalur lama).
    missing_rows = sorted(set(merged) - set(row_spans))
    if missing_rows:
        raise SourceWriteError(
            f"Baris {', '.join(f'#{r}' for r in missing_rows[:8])} tidak ada "
            f"di sheet XML '{sheet_name}' (baris kosong total / melebihi "
            f"data). Koreksi dibatalkan — file TIDAK berubah. "
            f"Backup: {bak_msg}.")
    # Nilai lama semua baris target (dari string XML yang sama — tanpa
    # openpyxl per baris). total_old per baris = sum semua kolom hari.
    old_vals: dict[int, dict[str, str]] = {}
    row_day_sums: dict[int, float] = {}
    for r in sorted(merged):
        s, e = row_spans[r]
        cells = _read_row_cells(sheet_xml[s:e])
        old_vals[r] = cells
        day_sum = 0.0
        for day_s, ci in day_col_map.items():
            raw = cells.get(f"{get_column_letter(ci)}{r}")
            if raw:
                try:
                    day_sum += float(raw)
                except ValueError:
                    pass  # nilai aneh — perlakukan 0 (patch akan raise bila ditarget)
        row_day_sums[r] = day_sum
    # Patch: hari → sel; nilai lama tercatat utk laporan perubahan.
    changes: list[dict[str, Any]] = []
    new_row_xml: dict[int, str] = {}
    cells_done = 0
    rows_order = sorted(merged)
    for idx, r in enumerate(rows_order):
        _cancel_checkpoint(cancel_check, f"sebelum baris {r}")
        s, e = row_spans[r]
        row_xml = new_row_xml.get(r, sheet_xml[s:e])
        day_edits = merged[r]
        to_insert: list[tuple[str, str]] = []
        row_changes: list[dict[str, Any]] = []
        for day_s in sorted(day_edits, key=int):
            ci = day_col_map[day_s]
            cell_ref = f"{get_column_letter(ci)}{r}"
            val_str = _fmt_xml_num(day_edits[day_s])
            row_xml, found, _old = _replace_cell_v_xml(
                row_xml, cell_ref, val_str)
            if not found:
                to_insert.append((cell_ref, val_str))
                old_norm = None
            else:
                raw_old = old_vals[r].get(cell_ref)
                old_norm = (None if not raw_old else _safe_float(raw_old))
            row_changes.append({
                "src_row": r, "day": day_s, "xl_col": ci,
                "xl_col_letter": get_column_letter(ci),
                "cell_ref": cell_ref,
                "old": old_norm, "new": float(day_edits[day_s]),
            })
            cells_done += 1
        # Sel hilang (baris sparse) → sisip urut kolom naik.
        for cell_ref, val_str in sorted(
                to_insert, key=lambda kv: column_index_from_string(
                    _CELL_REF_PAT.fullmatch(kv[0]).group(1))):
            row_xml = _insert_cell_in_row(row_xml, cell_ref, val_str)
            _log(logger, f"[source_writer][batch] sel {cell_ref} tak ada "
                         f"di XML — DIBUAT (baris sparse).")
        new_row_xml[r] = row_xml
        changes.extend(row_changes)
        _batch_emit(progress_callback, "APPLYING_EDITS",
                    f"Menerapkan koreksi baris #{r} "
                    f"({idx + 1}/{total_rows})…", fctx,
                    sub=(idx + 1) / total_rows, processed_rows=idx + 1,
                    processed_cells=cells_done)

    # ---- FASE 5: RECALCULATING_TOTAL (hanya baris terdampak) ----
    _batch_emit(progress_callback, "RECALCULATING_TOTAL",
                f"Menghitung ulang TOTAL {total_rows} baris terdampak…",
                fctx, sub=0.0, processed_rows=total_rows,
                processed_cells=cells_done)
    row_results: list[dict[str, Any]] = []
    totals_updated = 0
    row_expect: dict[int, dict] = {}
    for idx, r in enumerate(rows_order):
        _cancel_checkpoint(cancel_check, f"sebelum TOTAL baris {r}")
        row_xml = new_row_xml[r]
        # TOTAL baru = sum kolom hari (nilai lama + koreksi).
        day_sum = row_day_sums[r]
        for day_s, num in merged[r].items():
            raw_old = old_vals[r].get(
                f"{get_column_letter(day_col_map[day_s])}{r}")
            old_v = _safe_float(raw_old) if raw_old else 0.0
            day_sum += float(num) - old_v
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
                             f"tidak diupdate (koreksi hari tetap tersimpan).")
            else:
                total_updated = True
                totals_updated += 1
                total_new = float(day_sum)
            new_row_xml[r] = row_xml
        row_results.append({
            "src_row": r,
            "cells_written": len(merged[r]),
            "total_updated": total_updated,
            "prev_total": prev_total,
            "total_new": total_new,
            "changes": [c for c in changes if c["src_row"] == r],
        })
        row_expect[r] = {
            "days": {d: float(v) for d, v in merged[r].items()},
            "total": total_new, "total_updated": total_updated,
        }
        _batch_emit(progress_callback, "RECALCULATING_TOTAL",
                    f"TOTAL baris #{r} dihitung ulang ({idx + 1}/"
                    f"{total_rows})…", fctx,
                    sub=(idx + 1) / total_rows, processed_rows=total_rows,
                    processed_cells=cells_done)

    # Splice SEMUA baris terpatch ke sheet XML (urutan span naik —
    # satu pass, tanpa salinan string penuh per sel seperti jalur lama).
    parts: list[str] = []
    last = 0
    for r in rows_order:
        s, e = row_spans[r]
        parts.append(sheet_xml[last:s])
        parts.append(new_row_xml[r])
        last = e
    parts.append(sheet_xml[last:])
    new_sheet_xml = "".join(parts)
    del sheet_xml, new_row_xml

    # ---- FASE 6: BUILDING_TEMP (satu full ZIP rewrite per file) ----
    _cancel_checkpoint(cancel_check, "sebelum menyusun file sementara")
    _batch_emit(progress_callback, "BUILDING_TEMP",
                f"Menyusun file Excel sementara ({len(new_sheet_xml):,} "
                f"karakter sheet XML)…", fctx, sub=0.0,
                processed_rows=total_rows, processed_cells=cells_done)
    tmp_out = src.with_suffix(f".tmp_write.{os.getpid()}")
    try:
        _write_zip_replaced_sheet(src, sheet_xml_path, new_sheet_xml, tmp_out)
    except SourceWriteError:
        try:
            tmp_out.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    # Verifikasi file SEMENTARA sebelum commit (anti commit file rusak:
    # file asli masih utuh bila verifikasi tmp gagal).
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

    # ---- FASE 7: REPLACING_SOURCE (satu commit per file — atomik) ----
    # TIDAK ada checkpoint batal di sini: penggantian atomik sedang
    # berlangsung (diputuskan sebelumnya — see _cancel_checkpoint di atas).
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

    # ---- FASE 8: VERIFYING (file final di disk — baca ulang & cek) ----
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

    # ---- FASE 9: COMPLETED ----
    duration = time.perf_counter() - t0
    _batch_emit(progress_callback, "COMPLETED",
                f"Selesai: {cells_done} sel + {totals_updated} TOTAL "
                f"tersimpan & terverifikasi ({duration:.1f}s).", fctx,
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
    }


def _safe_float(raw: str) -> float | None:
    """Konversi raw <v> str → float; gagal/None → None (jujur, bukan 0)."""
    try:
        return float(raw)
    except (TypeError, ValueError):
        return None
