"""Caractères sans glyphe dans la Times New Roman de macOS (U+2011, U+2010,
U+F0BE de la police Symbol) : jamais écrits dans le .docx, sinon LibreOffice
imprime un carré (2026 CSC 41 : « Bas\u2011Canada », « par. 38\u201139 »)."""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from models import (  # noqa: E402
    AlignedSection, Paragraph, ParagraphPair, SectionType, TextBlock, TextRun,
)
from renderer import DocMetadata, render_docx  # noqa: E402

MAJ = SectionType.MAJORITY
BAD = ("\u2011", "\u2010", "\uf0be", "\uf0b7", "\uf05b", "\uf05d", "\uf02a", "\uf02d", "\u204b")


def _para(n, body, note, heading):
    runs = [TextRun(body[0]), TextRun("1", superscript=True), TextRun(body[1])]
    blocks = [TextBlock(runs=runs),
              TextBlock(runs=[TextRun("1 "), TextRun(note)], indent=1, kind="footnote")]
    text = "".join(r.text for b in blocks for r in b.runs)
    return Paragraph(number=n, text=text, runs=runs, blocks=blocks, headings=[heading])


def test_unsupported_hyphens_and_symbol_dash_are_mapped(tmp_path):
    en = _para(1, ("Lower Canada (Bas\u2011Canada), at paras. 38\u201139", " C\u201125.01 \uf0be which."),
               "See pp. 62\u201163, at \u204b4.44 \uf05b2021\uf05d.", "\uf0b7 A. The Re\u2010Enactment\uf02a")
    fr = _para(1, ("Code civil du Bas\u2011Canada, par. 38\u201139", " C\u201125.01 \uf0be qui."),
               "Voir p. 62\u201163.", "A. La re\u2010adoption")
    sec = AlignedSection(type=MAJ, author_fr="La juge X", author_en="X J.",
                         pairs=[ParagraphPair(number=1, section_type=MAJ, fr=fr, en=en)])
    meta = DocMetadata(title_fr="Commission scolaire c. Bas\u2011Canada",
                       title_en="School Board v. Lower\u2011Canada",
                       citation_fr="2024 CSC 1", citation_en="2024 SCC 1")
    path = tmp_path / "out.docx"
    render_docx([sec], meta, str(path))

    with zipfile.ZipFile(path) as z:
        xml = {n: z.read(n).decode("utf-8") for n in z.namelist() if n.endswith(".xml")}
    for name, text in xml.items():
        if name == "word/numbering.xml":
            continue  # gabarit python-docx : puce Symbol avec sa police déclarée, inutilisée
        assert not any(ch in text for ch in BAD), name
    body = xml["word/document.xml"]
    assert "Bas-Canada" in body and "38-39" in body and "C-25.01 — qui" in body
    assert "Re-Enactment" in body and "Lower-Canada" in xml["word/header1.xml"] + body
    assert "62-63, at \u00b64.44 [2021]." in xml["word/footnotes.xml"]
    assert "\u2022 A. The Re-Enactment*" in body
