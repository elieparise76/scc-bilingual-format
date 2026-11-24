"""Le renderer ne plante jamais (IndexError) et n'écrit jamais en silence un
document ou une colonne vide : il lève `RenderError` avant toute écriture."""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from aligner import align  # noqa: E402
from models import AlignedSection, Paragraph, ParagraphPair, SectionType  # noqa: E402
from parser import parse_pdf  # noqa: E402
from renderer import DocMetadata, RenderError, render_docx  # noqa: E402

CORPUS = ROOT.parent.parent.parent / ".corpus"  # worktree → dépôt principal
if not CORPUS.is_dir():
    CORPUS = ROOT / ".corpus"

META = DocMetadata(title_fr="R. c. X", title_en="R. v. X",
                   citation_fr="2024 CSC 1", citation_en="2024 SCC 1")
MAJ = SectionType.MAJORITY


def _para(n: int, text: str) -> Paragraph:
    return Paragraph(number=n, text=text)


def _section(pairs) -> AlignedSection:
    return AlignedSection(type=MAJ, author_fr="La juge X", author_en="X J.", pairs=pairs)


def _pair(n, fr=True, en=True) -> ParagraphPair:
    return ParagraphPair(number=n, section_type=MAJ,
                         fr=_para(n, "Texte.") if fr else None,
                         en=_para(n, "Text.") if en else None)


@pytest.mark.parametrize("sections, match", [
    ([], "Aucun paragraphe"),                                   # jugement oral, images
    ([_section([])], "aucun paragraphe"),                       # opinion vide
    ([_section([_pair(1, en=False), _pair(2, en=False)])], "anglais"),   # colonne EN vide
    ([_section([_pair(1)]), _section([_pair(2, fr=False)])], "français"),  # 2e opinion
])
def test_refuses_empty_document_or_column(tmp_path, sections, match):
    out = tmp_path / "x.docx"
    with pytest.raises(RenderError, match=match):
        render_docx(sections, META, str(out))
    assert not out.exists()


def test_single_missing_paragraph_still_renders(tmp_path):
    out = tmp_path / "x.docx"
    render_docx([_section([_pair(1), _pair(2, en=False)])], META, str(out))
    assert out.stat().st_size > 0


@pytest.mark.parametrize("item_id", ["20755", "21746", "21506"])
def test_real_decisions_without_numbered_paragraphs(tmp_path, item_id):
    en_pdf, fr_pdf = CORPUS / f"{item_id}_en.pdf", CORPUS / f"{item_id}_fr.pdf"
    if not (en_pdf.exists() and fr_pdf.exists()):
        pytest.skip(f"corpus {item_id} absent")
    en = parse_pdf(en_pdf.read_bytes())
    fr = parse_pdf(fr_pdf.read_bytes())
    out = tmp_path / "x.docx"
    with pytest.raises(RenderError):
        render_docx(align(fr, en), META, str(out))
    assert not out.exists()
