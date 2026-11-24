"""Fixtures partagées.

* `samples/` (versionné) : 20264, 20701, 20546 — tests toujours exécutés.
* `.corpus/` (non versionné, partagé) : PDF officiels `<itemID>_<en|fr>.pdf`.
  Cherché via `SCC_CORPUS`, sinon dans le dépôt puis ses dossiers parents (un
  worktree est niché dans le checkout principal). Absent → tests ignorés.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

SAMPLES = ROOT / "samples"


def _find_corpus() -> Path | None:
    env = os.environ.get("SCC_CORPUS")
    if env:
        return Path(env) if Path(env).is_dir() else None
    for d in (ROOT, *ROOT.parents):
        if (d / ".corpus").is_dir():
            return d / ".corpus"
    return None


CORPUS = _find_corpus()


def pdf_pair(item: str, folder: Path | None = None):
    """(bytes EN, bytes FR) d'un item, depuis `samples/` puis `.corpus/` ; skip si absent."""
    for d in (folder,) if folder else (SAMPLES, CORPUS):
        if d and (d / f"{item}_en.pdf").exists() and (d / f"{item}_fr.pdf").exists():
            return (d / f"{item}_en.pdf").read_bytes(), (d / f"{item}_fr.pdf").read_bytes()
    pytest.skip(f"PDFs of {item} not available (corpus absent)")


_cache: dict = {}


def parsed(item: str):
    """(pdf_en, pdf_fr, dec_en, dec_fr, sections) — parsé et aligné une fois par session."""
    if item not in _cache:
        from aligner import align
        from parser import parse_pdf

        en, fr = pdf_pair(item)
        dec_en, dec_fr = parse_pdf(en), parse_pdf(fr)
        sections = align(dec_fr, dec_en)
        _cache[item] = (en, fr, dec_en, dec_fr, sections)
    return _cache[item]
