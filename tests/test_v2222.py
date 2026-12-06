"""v2.22.2 — SETUP.bat pre-flight koneksi PyPI + triage error DNS.

Latar (laporan user nyata, laporan v2.22.1): pip mati dengan
    WARNING: Retrying ... NameResolutionError ...
    Failed to resolve 'pypi.org' ([Errno 11003] getaddrinfo failed)
    ERROR: No matching distribution found for pandas<3,>=2.2
PC user tidak bisa resolve pypi.org (DNS/koneksi), tapi :pipfail
SELALU menampilkan advis MAX_PATH (path-260) yang tak relevan.
v2.22.2: koneksi diuji di muka ([3/6]), :netfail memberi diagnosa
benar + solusi konkret, advis MAX_PATH hanya tampil bila PyPI hidup.
"""

from pathlib import Path

REPO = Path(__file__).resolve().parent.parent


class TestSetupBatV2222:
    def test_banner_dan_6_langkah(self):
        b = (REPO / "SETUP.bat").read_bytes().decode("utf-8")
        # banner naik (prosedur install berubah); banner lama hilang total
        assert "v2.22.2" in b
        assert "v2.17.0" not in b
        assert "v2.12.5" not in b
        # jumlah langkah 6, urutan cek koneksi sebelum upgrade/install
        for step in ("[1/6]", "[2/6]", "[3/6]", "[4/6]", "[5/6]", "[6/6]"):
            assert step in b, step
        assert b.index("[3/6] Cek koneksi") < b.index("[4/6] Upgrade pip")
        assert b.index("[3/6] Cek koneksi") < b.index("[5/6] Install")

    def test_preflight_probe_dan_mirror_bypass(self):
        b = (REPO / "SETUP.bat").read_bytes().decode("utf-8")
        # probe via urllib ke index PyPI; mirror user (PIP_INDEX_URL)
        # dilewati agar tidak salah sasaran
        assert "pypi.org/simple/" in b
        assert "urllib.request.urlopen" in b
        assert "if defined PIP_INDEX_URL" in b
        assert "goto :netok" in b

    def test_netfail_dan_triage_maxpath(self):
        b = (REPO / "SETUP.bat").read_bytes().decode("utf-8")
        # diagnosa koneksi/DNS hadir dengan solusi konkret
        assert ":netfail" in b
        assert "getaddrinfo" in b
        assert "flushdns" in b
        assert "8.8.8.8" in b
        # advis MAX_PATH asli tetap utuh (kasus path panjang asli)
        assert "MAX_PATH" in b
        assert "LongPathsEnabled" in b
        # dua probe urllib: pre-flight [3/6] + re-test saat :pipfail
        assert b.count("urllib.request.urlopen") == 2

    def test_versi_2222_sinkron(self):
        import json
        from ui.shared import APP_VERSION
        from waste_anomaly import __version__
        cfg = json.loads(
            (REPO / "waste_anomaly" / "config.json").read_text(
                encoding="utf-8"))
        # v2.23.0 — literal pin dipindah ke test_v230 (per versi);
        # test ini kini memastikan SEMUA situs versi sinkron.
        assert APP_VERSION == __version__ == cfg.get("version")

    def test_readme_v2222(self):
        readme = (REPO / "README.md").read_text(encoding="utf-8")
        assert "v2.22.2" in readme          # banner + changelog
        # jumlah test badge ikut versi terbaru (v2.23.2: 1.476 — pin
        # angka dilepas, cukup format "N.NNN test" tetap ada)
        import re
        assert re.search(r"\d\.\d{3} test", readme)
        # baris troubleshooting koneksi/DNS + syarat internet saat SETUP
        assert "getaddrinfo" in readme
        assert "flushdns" in readme
        assert "internet saat SETUP" in readme


class TestSetupBatCRLF:
    def test_crlf_v2222_utuh(self):
        raw = (REPO / "SETUP.bat").read_bytes()
        n_lf = raw.count(b"\n")
        n_crlf = raw.count(b"\r\n")
        assert n_lf == n_crlf, "CRLF rusak (kontrak .gitattributes)"
