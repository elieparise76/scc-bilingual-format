"""Notes de bas de page : vraies notes OOXML (`word/footnotes.xml`), numérotation
d'origine par langue, rendu au bas de la page par LibreOffice, relecture par le
vérificateur d'intégralité."""

from __future__ import annotations

import shutil
import sys
import zipfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import parser as P  # noqa: E402
from audit import check_docx  # noqa: E402
from models import (  # noqa: E402
    AlignedSection, Decision, Paragraph, ParagraphPair, Section, SectionType,
    TextBlock, TextRun,
)
from renderer import DocMetadata, render_docx  # noqa: E402

MAJ = SectionType.MAJORITY
META = DocMetadata(title_fr="R. c. X", title_en="R. v. X",
                   citation_fr="2024 CSC 1", citation_en="2024 SCC 1")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


# --------------------------------------------------------------------------- #
# Parser : appel collé au mot
# --------------------------------------------------------------------------- #
def _chars(spec):
    """[(texte, corps)] → caractères pdfplumber minimaux."""
    out, x = [], 100.0
    for text, size in spec:
        for ch in text:
            out.append({"text": ch, "size": size, "x0": x, "x1": x + 5})
            x += 5
    return out


def test_french_call_before_punctuation_is_split():
    # « »)1, » : en français l'appel précède la ponctuation (2026 CSC 41, ¶2).
    chars = _chars([("»)", 12.0), ("1", 8.0), (",", 12.0)])
    assert P._call_span(chars) == (2, 3)
    assert P._call_span(_chars([("century.", 12.0), ("12", 8.0)])) == (8, 10)
    assert P._call_span(_chars([("m", 12.0), ("2", 8.0), ("x", 12.0)])) is None


def test_call_glued_to_following_punctuation_in_runs():
    words = [
        {"text": "»)", "size": 12.0, "fontname": "TimesNewRomanPSMT"},
        {"text": "1", "size": 8.0, "fontname": "TimesNewRomanPSMT"},
        {"text": ",", "size": 12.0, "fontname": "TimesNewRomanPSMT", "glue": True},
        {"text": "qui", "size": 12.0, "fontname": "TimesNewRomanPSMT"},
    ]
    runs = P._normalize_runs(P._line_runs(words))
    assert [(r.text, r.superscript) for r in runs] == [("»)", False), ("1", True), (", qui", False)]


# --------------------------------------------------------------------------- #
# Renderer : vraies notes
# --------------------------------------------------------------------------- #
def _para(n, body, notes, lang):
    """¶ dont le texte porte des appels (runs en exposant) et ses blocs de note."""
    runs = []
    for piece in body:
        runs.append(TextRun(piece[1:], superscript=True) if piece.startswith("^") else TextRun(piece))
    blocks = [TextBlock(runs=runs)] + [
        TextBlock(runs=[TextRun(f"{num} "), *note], indent=1, kind="footnote") for num, note in notes
    ]
    text = "".join(r.text for b in blocks for r in b.runs)
    return Paragraph(number=n, text=text, runs=runs, blocks=blocks)


def _doc(tmp_path, en, fr):
    sec = AlignedSection(type=MAJ, author_fr="La juge X", author_en="X J.",
                         pairs=[ParagraphPair(number=1, section_type=MAJ, fr=fr, en=en)])
    path = str(tmp_path / "out.docx")
    render_docx([sec], META, path)
    decs = {
        "en": Decision(title="R. v. X", neutral_citation="2024 SCC 1",
                       sections=[Section(type=MAJ, author="X J.", paragraphs=[en])]),
        "fr": Decision(title="R. c. X", neutral_citation="2024 CSC 1",
                       sections=[Section(type=MAJ, author="La juge X", paragraphs=[fr])]),
    }
    return path, decs


def _pair(tmp_path):
    en = _para(1, ["As held in the case,", "^12", " the Act applies."],
               [("12", [TextRun("See "), TextRun("R. v. Jordan", italic=True), TextRun(", 2016 SCC 27.")])], "en")
    fr = _para(1, ["Comme l’a jugé la Cour (« Loi 21 »)", "^12", ", la Loi s’applique."],
               [("12", [TextRun("Voir "), TextRun("R. c. Jordan", italic=True), TextRun(", 2016 CSC 27.")])], "fr")
    return _doc(tmp_path, en, fr)


def test_notes_are_real_footnotes_with_original_numbers(tmp_path):
    path, _ = _pair(tmp_path)
    with zipfile.ZipFile(path) as z:
        doc = z.read("word/document.xml").decode()
        notes = z.read("word/footnotes.xml").decode()
        rels = z.read("word/_rels/footnotes.xml.rels").decode()
        ctypes = z.read("[Content_Types].xml").decode()
    # Une seule note OOXML pour la note 12 des deux langues (côte à côte), appelée
    # depuis la colonne de gauche ; à droite, « 12 » en simple exposant.
    assert doc.count("<w:footnoteReference") == 1
    assert doc.count('w:customMarkFollows="1"') == 1
    assert doc.count('<w:vertAlign w:val="superscript"/>') == 2
    # Marque écrite chiffre par chiffre (LibreOffice la doublerait sinon : « 1212 »).
    assert doc.count("<w:t>1</w:t><w:t>2</w:t>") == 1
    # Le texte des notes n'est plus dans les cellules, mais dans footnotes.xml,
    # dans un tableau à deux cellules : anglais à gauche, français à droite.
    assert "R. v. Jordan" not in doc and "R. c. Jordan" not in doc
    assert notes.count("<w:footnoteRef/>") == 1
    assert notes.count("<w:tc>") == 2
    assert notes.index("R. v. Jordan") < notes.index("R. c. Jordan")
    # Pièges LibreOffice : paragraphes de 1 pt en « au moins », jamais « exact ».
    assert 'w:lineRule="exact"' not in notes and notes.count('w:lineRule="atLeast"') == 2
    # Italique et lien CanLII conservés dans la note (relation sur la partie des notes).
    assert "<w:i/>" in notes and "<w:hyperlink" in notes
    assert "canlii.org/en/ca/scc/doc/2016/2016scc27" in rels
    assert "canlii.org/fr/ca/csc/doc/2016/2016csc27" in rels
    assert "footnotes+xml" in ctypes


def test_note_in_one_language_only(tmp_path):
    # Note 5 seulement en français : appelée depuis la colonne de droite, cellule
    # de gauche vide ; la note 4 des deux langues est appelée depuis l'appel le
    # plus haut (le moins de texte avant lui : ici l'anglais).
    en = _para(1, ["Text", "^4", " in English."], [("4", [TextRun("Four.")])], "en")
    fr = _para(1, ["Texte", "^4", " français", "^5", "."],
               [("4", [TextRun("Quatre.")]), ("5", [TextRun("Cinq.")])], "fr")
    path, decs = _doc(tmp_path, en, fr)
    with zipfile.ZipFile(path) as z:
        doc = z.read("word/document.xml").decode()
        notes = z.read("word/footnotes.xml").decode()
    assert doc.count("<w:footnoteReference") == 2
    cells = doc.split("<w:tc>")
    left = next(c for c in cells if "in English" in c)
    right = next(c for c in cells if "français" in c)
    assert left.count("<w:footnoteReference") == 1 and right.count("<w:footnoteReference") == 1
    assert "Cinq." in notes
    assert check_docx(path, decs) == ([], [])


def test_note_referenced_from_the_higher_call(tmp_path):
    # Appel français plus haut (moins de texte avant lui) : la note y est appelée,
    # l'appel anglais n'est qu'un exposant.
    en = _para(1, ["A rather long English sentence before the call", "^7", "."],
               [("7", [TextRun("Seven.")])], "en")
    fr = _para(1, ["Bref", "^7", " puis la suite."], [("7", [TextRun("Sept.")])], "fr")
    path, decs = _doc(tmp_path, en, fr)
    with zipfile.ZipFile(path) as z:
        doc = z.read("word/document.xml").decode()
    cells = doc.split("<w:tc>")
    right = next(c for c in cells if "Bref" in c)
    assert right.count("<w:footnoteReference") == 1 and doc.count("<w:footnoteReference") == 1
    assert check_docx(path, decs) == ([], [])


def test_note_without_call_in_paragraph_stays_as_block(tmp_path):
    # Repli du Parser : la note n'a pas d'appel dans le ¶ → bloc en retrait, rien ne se perd.
    en = _para(1, ["Text without call."], [("3", [TextRun("Orphan note.")])], "en")
    fr = _para(1, ["Texte sans appel."], [("3", [TextRun("Note orpheline.")])], "fr")
    path, decs = _doc(tmp_path, en, fr)
    with zipfile.ZipFile(path) as z:
        doc = z.read("word/document.xml").decode()
    assert "<w:footnoteReference" not in doc and "Orphan note." in doc
    assert check_docx(path, decs) == ([], [])


# --------------------------------------------------------------------------- #
# Vérificateur : relecture des notes dans le .docx
# --------------------------------------------------------------------------- #
def test_checker_reads_notes_from_footnotes_part(tmp_path):
    path, decs = _pair(tmp_path)
    assert check_docx(path, decs) == ([], [])


def test_checker_flags_note_text_lost_from_docx(tmp_path):
    path, decs = _pair(tmp_path)
    broken = tmp_path / "broken.docx"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(broken, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/footnotes.xml":
                data = data.replace("Voir ".encode(), b"")
            zout.writestr(item, data)
    missing, _ = check_docx(str(broken), decs)
    assert [(m.lang, m.para) for m in missing] == [("fr", 1)]


# --------------------------------------------------------------------------- #
# LibreOffice : la note est imprimée au bas de la page, marque non doublée
# --------------------------------------------------------------------------- #
def _soffice():
    import converter
    try:
        return converter.find_soffice()
    except Exception:
        return shutil.which("soffice")


@pytest.mark.skipif(not _soffice(), reason="LibreOffice absent")
def test_libreoffice_prints_note_at_page_bottom(tmp_path):
    import pdfplumber
    from converter import convert_docx_to_pdf

    path, _ = _pair(tmp_path)
    pdf_path = str(tmp_path / "out.pdf")
    convert_docx_to_pdf(path, pdf_path)
    with pdfplumber.open(pdf_path) as pdf:
        page = next(p for p in pdf.pages if "Jordan" in (p.extract_text() or ""))
        text = page.extract_text()
        words = page.extract_words()
    # Marque « 12 » une seule fois par appel (pas « 1212 ») : corps + note, deux langues.
    assert "1212" not in text.replace(" ", "")
    body = max(w["bottom"] for w in words if w["text"] in ("applies.", "s’applique."))
    note = min(w["top"] for w in words if w["text"].startswith("Jordan"))
    assert note > body + 300  # bas de page, loin sous le corps
    # Côte à côte : chaque note dans la colonne de sa langue, sur la même ligne.
    pos = {w["text"]: w for w in words if w["text"] in ("See", "Voir")}
    assert pos["See"]["x0"] < page.width / 2 < pos["Voir"]["x0"]
    assert abs(pos["See"]["top"] - pos["Voir"]["top"]) < 1
    # Aucune ligne vide au-dessus : la note suit le filet de séparation.
    sep = max(l["top"] for l in page.lines + page.rects
              if l["top"] < pos["See"]["top"] and l["x1"] - l["x0"] < page.width / 2)
    assert pos["See"]["top"] - sep < 15
