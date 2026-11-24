"""Conversion .docx → PDF par LibreOffice **headless**.

Contraintes (Docket lance l'outil automatiquement, sans application visible) :
- **aucune fenêtre ni icône dans le Dock** : `--headless --invisible` ne suffit
  PAS sur macOS — soffice s'enregistre auprès de LaunchServices comme app
  « Foreground » (vérifié : `lsappinfo` type="Foreground" et icône LibreOffice
  visible dans le Dock pendant toute la conversion). On lance donc soffice via
  un **paquet d'app enveloppe** (`_headless_launcher`) dont l'Info.plist porte
  `LSUIElement` (app d'arrière-plan : ni Dock ni menu). Voir ce helper pour les
  détails (lien physique obligatoire) ;
- **profil jetable** (`-env:UserInstallation=file://<dossier temporaire>`) : la
  conversion ne touche pas au profil de l'utilisateur et **n'attend pas** un
  LibreOffice déjà ouvert (sans profil distinct, soffice confierait le travail à
  l'instance ouverte, ou bloquerait sur son verrou) ;
- **délai maximal** : au-delà, tout le groupe de processus est tué (le lanceur
  Homebrew `soffice` est un script shell qui ne fait pas `exec` : tuer le seul
  script laisserait `soffice.bin` tourner) ;
- **erreurs propres** : `ConversionError` avec un message lisible ; jamais de
  PDF partiel à la destination (le PDF est produit dans un dossier temporaire
  puis déplacé d'un coup).
"""

from __future__ import annotations

import os
import plistlib
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Optional

# Emplacements par défaut, dans l'ordre : lanceur Homebrew, puis l'app.
SOFFICE_CANDIDATES = (
    "/opt/homebrew/bin/soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
)
# Une décision de ~150 pages se convertit en ~10-20 s ; le 1er lancement d'un
# profil neuf ajoute quelques secondes. 180 s laisse une marge large.
DEFAULT_TIMEOUT = 180.0


class ConversionError(RuntimeError):
    """La conversion .docx → PDF a échoué (soffice absent, délai, erreur)."""


def find_soffice(override: Optional[str] = None) -> str:
    """Chemin de soffice : `override` s'il est donné (doit exister), sinon le
    premier des emplacements par défaut qui existe."""
    if override:
        if os.path.isfile(override) and os.access(override, os.X_OK):
            return override
        raise ConversionError(f"LibreOffice introuvable à {override!r} (--soffice).")
    for cand in SOFFICE_CANDIDATES:
        if os.path.isfile(cand) and os.access(cand, os.X_OK):
            return cand
    raise ConversionError(
        "LibreOffice introuvable (essayé : " + ", ".join(SOFFICE_CANDIDATES)
        + ") ; installer LibreOffice ou passer --soffice."
    )


_WRAPPER_DIR = Path.home() / "Library" / "Caches" / "scc-bilingual"
_WRAPPER_NAME = "LibreOfficeHeadless.app"
_WRAPPER_ID = "org.libreoffice.scc-bilingual-headless"
# Clés retirées de l'Info.plist de l'enveloppe : sans elles, LaunchServices ne
# propose jamais l'enveloppe pour ouvrir un .docx/.odt (pas d'« Ouvrir avec »).
_PLIST_DROP = (
    "CFBundleDocumentTypes", "CFBundleURLTypes", "UTExportedTypeDeclarations",
    "UTImportedTypeDeclarations", "NSServices",
)


def _app_binary(exe: str) -> Optional[Path]:
    """Binaire `soffice` réel d'un paquet .app, depuis `exe` (binaire du paquet
    ou lanceur shell Homebrew qui le cite). None si on ne trouve pas de paquet
    (autre OS, faux soffice de test) → on lance `exe` tel quel."""
    real = Path(os.path.realpath(exe))
    if real.parent.name == "MacOS" and real.parent.parent.name == "Contents":
        return real
    try:
        head = real.read_bytes()[:4096].decode("utf-8", "ignore")
    except OSError:
        return None
    m = re.search(r"(/[^'\"\s]+\.app/Contents/MacOS/soffice)", head)
    return Path(m.group(1)) if m and os.path.isfile(m.group(1)) else None


def _headless_launcher(exe: str, cache_dir: Optional[Path] = None) -> str:
    """Chemin à lancer pour une conversion **sans icône dans le Dock**.

    Construit (une fois, en cache) `LibreOfficeHeadless.app` :
    - `Contents/Info.plist` = celui de LibreOffice + `LSUIElement`, un autre
      identifiant, sans types de documents ;
    - `Contents/{Frameworks,Resources,…}` et les autres binaires = liens
      symboliques vers le vrai paquet ;
    - `Contents/MacOS/soffice` = **lien physique** (hard link) vers le vrai
      binaire. Vérifié : un lien *symbolique* ne marche pas (au 1er lancement
      d'un profil neuf, soffice se relance par `execv` sur son chemin **résolu**
      → redevient « LibreOffice.app », Foreground, icône au Dock) ; une *copie*
      est tuée par macOS (SIGKILL au lancement, signature/provenance). Le lien
      physique garde le binaire signé intact tout en vivant dans l'enveloppe.
    Reconstruit si LibreOffice a été mis à jour (inode différent). Si le lien
    physique est impossible (autre volume…), repli : `exe` tel quel (la
    conversion marche, mais l'icône apparaît dans le Dock).
    """
    real = _app_binary(exe)
    if real is None:
        return exe
    base = cache_dir or _WRAPPER_DIR
    app = base / _WRAPPER_NAME
    launcher = app / "Contents" / "MacOS" / "soffice"
    try:
        if launcher.exists() and os.stat(launcher).st_ino == os.stat(real).st_ino:
            return str(launcher)
        base.mkdir(parents=True, exist_ok=True)
        tmp = Path(tempfile.mkdtemp(prefix=".build-", dir=base))
        try:
            contents = tmp / _WRAPPER_NAME / "Contents"
            (contents / "MacOS").mkdir(parents=True)
            src = real.parent.parent  # …/LibreOffice.app/Contents
            for entry in src.iterdir():
                if entry.name in ("MacOS", "Info.plist", "_CodeSignature"):
                    continue
                os.symlink(entry, contents / entry.name)
            for entry in real.parent.iterdir():
                if entry.name != "soffice":
                    os.symlink(entry, contents / "MacOS" / entry.name)
            os.link(real, contents / "MacOS" / "soffice")
            with open(src / "Info.plist", "rb") as fh:
                info = plistlib.load(fh)
            for key in _PLIST_DROP:
                info.pop(key, None)
            info["LSUIElement"] = True
            info["CFBundleIdentifier"] = _WRAPPER_ID
            with open(contents / "Info.plist", "wb") as fh:
                plistlib.dump(info, fh)
            if app.exists():
                shutil.rmtree(app)
            os.replace(tmp / _WRAPPER_NAME, app)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
        return str(launcher)
    except OSError:
        return exe


def _kill_group(proc: subprocess.Popen) -> None:
    """Tue le processus et tous ses descendants (même groupe de session)."""
    try:
        os.killpg(proc.pid, signal.SIGKILL)
    except (ProcessLookupError, PermissionError):
        pass
    try:
        proc.wait(timeout=10)
    except subprocess.TimeoutExpired:
        pass


def _run_soffice(exe: str, profile: Path, outdir: Path, docx: Path,
                 deadline: float, timeout: float) -> tuple:
    """Lance une conversion ; (code de sortie, sortie d'erreur). Tue tout le
    groupe de processus à l'échéance (ConversionError) et, par sécurité, à la
    fin dans tous les cas (aucun soffice.bin ne doit survivre)."""
    cmd = [
        exe,
        f"-env:UserInstallation={profile.as_uri()}",
        "--headless", "--invisible", "--nologo", "--nodefault",
        "--norestore", "--nolockcheck",
        "--convert-to", "pdf:writer_pdf_Export",
        "--outdir", str(outdir),
        str(docx),
    ]
    try:
        proc = subprocess.Popen(
            cmd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
            stderr=subprocess.PIPE, start_new_session=True,
        )
    except OSError as exc:
        raise ConversionError(f"Impossible de lancer LibreOffice ({exe}) : {exc}") from exc
    try:
        out, err = proc.communicate(timeout=max(0.1, deadline - time.monotonic()))
    except subprocess.TimeoutExpired:
        _kill_group(proc)
        raise ConversionError(
            f"Conversion LibreOffice interrompue après {timeout:g} s (délai dépassé)."
        )
    finally:
        try:
            os.killpg(proc.pid, signal.SIGKILL)
        except (ProcessLookupError, PermissionError):
            pass
    detail = (err or out or b"").decode("utf-8", "replace").strip()
    return proc.returncode, detail


def convert_docx_to_pdf(
    docx_path: str | os.PathLike,
    pdf_path: str | os.PathLike,
    *,
    soffice: Optional[str] = None,
    timeout: float = DEFAULT_TIMEOUT,
) -> Path:
    """Convertit `docx_path` en PDF à `pdf_path`.

    Le PDF n'apparaît à `pdf_path` que si la conversion a réussi (production
    dans un dossier temporaire, puis `os.replace` si même volume, sinon copie
    vers un nom temporaire voisin puis renommage).

    Raises:
        ConversionError: soffice introuvable, délai dépassé, code de sortie non
        nul ou PDF absent/vide.
    """
    plain = find_soffice(soffice)
    exe = _headless_launcher(plain)
    docx = Path(docx_path).resolve()
    if not docx.is_file():
        raise ConversionError(f"Fichier .docx introuvable : {docx}")
    dest = Path(pdf_path)
    deadline = time.monotonic() + timeout

    with tempfile.TemporaryDirectory(prefix="scc-soffice-") as tmp:
        outdir = Path(tmp, "out")
        outdir.mkdir()
        code, detail = _run_soffice(exe, Path(tmp, "profile"), outdir, docx, deadline, timeout)
        if code == -signal.SIGKILL and exe != plain:
            # L'enveloppe a été tuée au lancement (vu une fois, cause non
            # reproduite) : repli sur soffice direct — l'icône apparaît dans le
            # Dock le temps de la conversion, mais le PDF est produit.
            print("Avertissement : enveloppe LibreOffice refusée par macOS ; "
                  "repli sur soffice direct.", file=sys.stderr)
            code, detail = _run_soffice(plain, Path(tmp, "profile2"), outdir, docx,
                                        deadline, timeout)

        produced = outdir / (docx.stem + ".pdf")
        if code != 0 or not produced.is_file() or produced.stat().st_size == 0:
            raise ConversionError(
                f"LibreOffice n'a pas produit de PDF (code {code})"
                + (f" : {detail[-500:]}" if detail else ".")
            )

        dest.parent.mkdir(parents=True, exist_ok=True)
        staging = dest.with_name(f".{dest.name}.part")
        try:
            shutil.copyfile(produced, staging)
            os.replace(staging, dest)
        finally:
            if staging.exists():
                staging.unlink()
    return dest


def pdf_page_count(pdf_path: str | os.PathLike) -> int:
    """Nombre de pages du PDF (pour le rapport)."""
    import pdfplumber

    with pdfplumber.open(str(pdf_path)) as pdf:
        return len(pdf.pages)
