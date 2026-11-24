"""Tests du convertisseur .docx → PDF (LibreOffice headless) et de la sortie
.pdf de main.py.

Les cas d'échec utilisent un **faux soffice** (script shell) : délai dépassé,
PDF partiel + code d'erreur. Le cas de réussite utilise le vrai LibreOffice
(ignoré s'il n'est pas installé).
"""

from __future__ import annotations

import os
import plistlib
import stat
import sys
import time
from pathlib import Path

import pytest
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import converter  # noqa: E402
import main as cli  # noqa: E402
from converter import ConversionError, convert_docx_to_pdf  # noqa: E402

FAKE = r"""#!/bin/sh
# Faux soffice : repère --outdir et le .docx (dernier argument).
OUT=""
while [ $# -gt 1 ]; do
  [ "$1" = "--outdir" ] && OUT="$2"
  shift
done
NAME=$(basename "$1" .docx)
MODE_LINES
"""


def _fake_soffice(tmp_path: Path, body: str) -> str:
    path = tmp_path / "fake-soffice"
    path.write_text(FAKE.replace("MODE_LINES", body))
    path.chmod(path.stat().st_mode | stat.S_IXUSR)
    return str(path)


def _tiny_docx(tmp_path: Path) -> Path:
    doc = Document()
    doc.add_paragraph("[1] Bonjour / Hello.")
    path = tmp_path / "tiny.docx"
    doc.save(path)
    return path


def _alive(pid: int) -> bool:
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    return True


# --------------------------------------------------------------------------- #
@pytest.mark.skipif(
    not any(os.path.exists(c) for c in converter.SOFFICE_CANDIDATES),
    reason="LibreOffice absent",
)
def test_success_real_libreoffice(tmp_path):
    out = tmp_path / "sub" / "tiny.pdf"
    written = convert_docx_to_pdf(_tiny_docx(tmp_path), out, timeout=120)
    assert written == out and out.read_bytes().startswith(b"%PDF")
    assert converter.pdf_page_count(out) == 1
    # Pas de fichier temporaire laissé à côté.
    assert sorted(p.name for p in out.parent.iterdir()) == ["tiny.pdf"]


def test_timeout_kills_whole_process_group(tmp_path):
    pidfile = tmp_path / "child.pid"
    fake = _fake_soffice(tmp_path, f'sleep 30 & echo $! > "{pidfile}"; wait')
    out = tmp_path / "out.pdf"
    t0 = time.monotonic()
    with pytest.raises(ConversionError, match="délai"):
        convert_docx_to_pdf(_tiny_docx(tmp_path), out, soffice=fake, timeout=1.5)
    assert time.monotonic() - t0 < 10
    assert not out.exists()
    # Le petit-fils (équivalent de soffice.bin) ne doit pas survivre.
    child = int(pidfile.read_text())
    for _ in range(20):
        if not _alive(child):
            break
        time.sleep(0.1)
    assert not _alive(child)


def test_missing_soffice(tmp_path, monkeypatch):
    with pytest.raises(ConversionError, match="introuvable"):
        convert_docx_to_pdf(_tiny_docx(tmp_path), tmp_path / "o.pdf",
                            soffice=str(tmp_path / "nope"))
    monkeypatch.setattr(converter, "SOFFICE_CANDIDATES", (str(tmp_path / "nope"),))
    with pytest.raises(ConversionError, match="introuvable"):
        converter.find_soffice()
    assert not (tmp_path / "o.pdf").exists()


def test_no_partial_output_on_failure(tmp_path):
    # soffice écrit un PDF tronqué puis échoue : rien ne doit apparaître.
    fake = _fake_soffice(tmp_path, 'printf "%%PDF-1.4 tronque" > "$OUT/$NAME.pdf"; exit 1')
    out = tmp_path / "out.pdf"
    with pytest.raises(ConversionError, match="code 1"):
        convert_docx_to_pdf(_tiny_docx(tmp_path), out, soffice=fake)
    assert list(tmp_path.glob("*.pdf")) == [] and list(tmp_path.glob(".*part*")) == []


def test_main_pdf_failure_exit_4_and_no_output(tmp_path):
    fake = _fake_soffice(tmp_path, 'printf "%%PDF-1.4 tronque" > "$OUT/$NAME.pdf"; exit 1')
    out = tmp_path / "scc.pdf"
    code = cli.main([
        "20264", "--pdf-en", str(ROOT / "samples/20264_en.pdf"),
        "--pdf-fr", str(ROOT / "samples/20264_fr.pdf"),
        "--output", str(out), "--soffice", fake,
    ])
    assert code == cli.EXIT_CONVERSION == 4
    assert sorted(p.name for p in tmp_path.iterdir()) == ["fake-soffice"]


def test_headless_wrapper_bundle(tmp_path):
    # Faux paquet .app : l'enveloppe doit être LSUIElement, sans types de
    # documents, avec un **lien physique** vers le binaire (pas une copie).
    contents = tmp_path / "Fake.app" / "Contents"
    (contents / "MacOS").mkdir(parents=True)
    (contents / "Frameworks").mkdir()
    real = contents / "MacOS" / "soffice"
    real.write_text("#!/bin/sh\n")
    (contents / "MacOS" / "other").write_text("x")
    with open(contents / "Info.plist", "wb") as fh:
        plistlib.dump({"CFBundleIdentifier": "org.libreoffice.script",
                       "CFBundleDocumentTypes": [{"x": 1}]}, fh)
    cache = tmp_path / "cache"

    launcher = Path(converter._headless_launcher(str(real), cache_dir=cache))
    assert launcher != real and os.stat(launcher).st_ino == os.stat(real).st_ino
    app = launcher.parent.parent
    info = plistlib.loads((app / "Info.plist").read_bytes())
    assert info["LSUIElement"] is True
    assert "CFBundleDocumentTypes" not in info
    assert info["CFBundleIdentifier"] != "org.libreoffice.script"
    assert (app / "Frameworks").is_symlink() and (app / "MacOS" / "other").is_symlink()

    # LibreOffice mis à jour (nouveau binaire) → l'enveloppe est reconstruite.
    real.unlink()
    real.write_text("#!/bin/sh\n# v2\n")
    launcher2 = Path(converter._headless_launcher(str(real), cache_dir=cache))
    assert os.stat(launcher2).st_ino == os.stat(real).st_ino
    assert [p.name for p in cache.iterdir()] == [converter._WRAPPER_NAME]


def test_sigterm_to_main_stops_libreoffice(tmp_path):
    # Docket arrête l'outil par SIGTERM à son délai. LibreOffice tourne dans sa
    # propre session (hors du groupe de Python) : il doit mourir quand même.
    import signal
    import subprocess

    pidfile = tmp_path / "child.pid"
    fake = _fake_soffice(tmp_path, f'sleep 60 & echo $! > "{pidfile}"; wait')
    proc = subprocess.Popen([
        sys.executable, str(ROOT / "main.py"), "20264",
        "--pdf-en", str(ROOT / "samples/20264_en.pdf"),
        "--pdf-fr", str(ROOT / "samples/20264_fr.pdf"),
        "--output", str(tmp_path / "scc.pdf"), "--soffice", fake,
    ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        for _ in range(1200):
            if pidfile.exists() and pidfile.read_text().strip():
                break
            time.sleep(0.1)
        child = int(pidfile.read_text())
        assert _alive(child)
        proc.send_signal(signal.SIGTERM)
        proc.wait(timeout=15)
        for _ in range(30):
            if not _alive(child):
                break
            time.sleep(0.1)
        assert not _alive(child)
        assert not (tmp_path / "scc.pdf").exists()
    finally:
        if proc.poll() is None:
            proc.kill()
