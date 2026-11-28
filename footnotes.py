"""Vraies notes de bas de page OOXML (`word/footnotes.xml`).

python-docx n'a pas d'API pour les notes : on écrit le XML à la main, comme
`citation_link` le fait pour les hyperliens.

- **Partie `footnotes.xml`** créée et reliée au document (`RT.FOOTNOTES`), avec
  les deux notes techniques obligatoires (séparateur id -1, séparateur de suite
  id 0) ; `w:footnotePr` dans `settings.xml` les désigne.
- **Numérotation d'origine** : chaque langue garde ses propres numéros. Une
  numérotation automatique compterait les deux langues d'un seul fil (1, 2, 3,
  4…) : on pose une **marque personnalisée** (`w:footnoteReference
  w:customMarkFollows="1"` suivi du numéro, **un `w:t` par chiffre** — voir
  `_mark_run`).
- **Côte à côte** : une note est imprimée au bas de la page sur toute la largeur
  de la zone de texte (le tableau du corps n'est pas une mise en colonnes de la
  page). Empiler la note anglaise puis la note française, chacune dans la largeur
  de sa colonne, laissait vide la moitié de chaque bande (texte arrêté à
  mi-page, 2026 CSC 41). Une note **n°k d'une ligne du tableau** est donc **une
  seule note OOXML** qui contient un **tableau à deux cellules** alignées sur les
  colonnes du corps : note k de la langue de gauche | note k de celle de droite.
  Elle est appelée depuis la colonne de gauche (repli : la droite si la gauche
  n'a pas cette note) ; l'appel de l'autre colonne est le même numéro en simple
  exposant. Chaque cellule commence par son numéro en exposant.
- **Pièges LibreOffice** (mesurés, `pdftotext`/`pdfplumber`) :
  (1) une note qui commence par un tableau reçoit de LibreOffice une ligne à
  part pour son libellé automatique → on ouvre la note par un paragraphe-libellé
  à nous (`w:footnoteRef`, blanc, 1 pt), d'interligne **au moins** 1 pt
  (`atLeast`) : un interligne **exact** déborde sur les cellules du tableau, dont
  les lignes se superposent ; (2) sans paragraphe **après** le tableau, LibreOffice
  défait le tableau en paragraphes empilés → paragraphe final de 1 pt, lui aussi
  `atLeast`.
  Le paragraphe-libellé est **nécessaire** : une note qui s'ouvre sur un tableau
  est importée par LibreOffice comme un cadre ancré « comme caractère » dans un
  paragraphe `Standard` (11 pt) qu'il génère, et le cadre pend sous l'ascendant
  de cette ligne → +13,6 pt vides par note (mesuré). Contrepartie, rare : quand
  une note ne tient plus sous son appel, LibreOffice la passe page suivante mais
  laisse le libellé (1 pt, invisible) et le filet de séparation au bas de la page
  de l'appel — il ignore « garder avec le suivant » dans une note.
"""

from __future__ import annotations

from typing import Optional

from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Emu, Pt
from docx.text.paragraph import Paragraph as DocxParagraph

from citation_link import DEFAULT_LINK_MODE, emit_runs

NOTE_FONT = Pt(9)  # corps 11 pt, retraits 10 pt
TEXT_STYLE = "FootnoteText"
REF_STYLE = "FootnoteReference"

_EMPTY = (
    f"<w:footnotes {nsdecls('w', 'r')}>"
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr>'
    '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
    "<w:r><w:separator/></w:r></w:p></w:footnote>"
    '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr>'
    '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
    "<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>"
    "</w:footnotes>"
)


def _add_styles(doc) -> None:
    """Styles « footnote text » (paragraphe) et « footnote reference » (exposant)."""
    styles = doc.styles
    if TEXT_STYLE not in [s.style_id for s in styles]:
        st = styles.add_style("footnote text", WD_STYLE_TYPE.PARAGRAPH)
        st.element.set(qn("w:styleId"), TEXT_STYLE)
        st.base_style = styles["Normal"]
        st.font.size = NOTE_FONT
        pf = st.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(2)
        pf.line_spacing = 1.0
    if REF_STYLE not in [s.style_id for s in styles]:
        st = styles.add_style("footnote reference", WD_STYLE_TYPE.CHARACTER)
        st.element.set(qn("w:styleId"), REF_STYLE)
        st.font.superscript = True


def _add_settings(doc) -> None:
    """`w:footnotePr` (notes techniques -1 et 0), avant `w:compat` comme le veut
    l'ordre du schéma de `w:settings`."""
    settings = doc.settings.element
    if settings.find(qn("w:footnotePr")) is not None:
        return
    pr = parse_xml(f'<w:footnotePr {nsdecls("w")}><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>')
    anchor = None
    for tag in ("w:endnotePr", "w:compat", "w:rsids", "m:mathPr", "w:themeFontLang",
                "w:clrSchemeMapping", "w:shapeDefaults", "w:decimalSymbol", "w:listSeparator"):
        try:
            anchor = settings.find(qn(tag))
        except KeyError:
            continue
        if anchor is not None:
            break
    if anchor is not None:
        anchor.addprevious(pr)
    else:
        settings.append(pr)


def _mark_run(mark: str, ref_id: int | None, size=None):
    """Run « marque de note » : `w:footnoteReference` (dans le corps) suivi du
    numéro d'origine en exposant ; dans la note elle-même, le numéro seul."""
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rs = OxmlElement("w:rStyle")
    rs.set(qn("w:val"), REF_STYLE)
    rPr.append(rs)
    va = OxmlElement("w:vertAlign")  # aussi en direct : robuste si le style est ignoré
    va.set(qn("w:val"), "superscript")
    rPr.append(va)
    if size is not None:
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(int(size.pt * 2)))
        rPr.append(sz)
    r.append(rPr)
    if ref_id is not None:
        ref = OxmlElement("w:footnoteReference")
        ref.set(qn("w:customMarkFollows"), "1")
        ref.set(qn("w:id"), str(ref_id))
        r.append(ref)
    if mark is None:
        r.append(OxmlElement("w:footnoteRef"))  # dans la note : sa marque
        return r
    # Un `w:t` par chiffre : LibreOffice prend le texte de la marque pour libellé,
    # mais, pour une marque de plusieurs caractères en un seul `w:t`, la réimprime
    # aussi en texte (« 1212 »). Chiffre par chiffre, le libellé est lu en entier
    # et rien n'est répété (vérifié : « 7 », « 12 », « 345 »). Pour Word, des
    # `w:t` voisins forment le même texte.
    for ch in (mark if ref_id is not None else [mark]):
        t = OxmlElement("w:t")
        t.text = ch
        r.append(t)
    return r


_TINY = (
    '<w:pPr><w:pStyle w:val="{style}"/>'
    '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="atLeast"/>'
    '<w:rPr><w:sz w:val="2"/></w:rPr></w:pPr>'
)


def _tiny_paragraph(label: bool):
    """Paragraphe de 1 pt : libellé automatique invisible (`label`) ou fin de note."""
    p = parse_xml(f'<w:p {nsdecls("w")}>{_TINY.format(style=TEXT_STYLE)}</w:p>')
    if label:
        p.append(parse_xml(
            f'<w:r {nsdecls("w")}><w:rPr><w:rStyle w:val="{REF_STYLE}"/>'
            '<w:color w:val="FFFFFF"/><w:sz w:val="2"/></w:rPr><w:footnoteRef/></w:r>'
        ))
    return p


def _twips(emu) -> int:
    return int(emu) // 635


class Footnotes:
    """Partie des notes d'un document ; `add_pair` crée une note (côte à côte),
    `reference` pose un appel dans un paragraphe du corps."""

    def __init__(self, doc, column_width: Emu, gap: Emu, content_width: Emu,
                 links: str = DEFAULT_LINK_MODE):
        self._doc = doc
        self._links = links  # familles liées dans le texte des notes (`citation_link`)
        self._part = XmlPart(PackURI("/word/footnotes.xml"), CT.WML_FOOTNOTES,
                             parse_xml(_EMPTY), doc.part.package)
        doc.part.relate_to(self._part, RT.FOOTNOTES)
        _add_styles(doc)
        _add_settings(doc)
        self._next = 1
        self._col = _twips(column_width)
        self._gap = _twips(gap)
        self._width = _twips(content_width)
        self.count = 0

    def _cell(self, tr, mark: Optional[str], runs, side: int) -> None:
        """Cellule `side` (0 gauche, 1 droite) : « ⁿ texte », ou vide."""
        margin = "right" if side == 0 else "left"
        tc = parse_xml(
            f'<w:tc {nsdecls("w")}><w:tcPr><w:tcW w:w="{self._col}" w:type="dxa"/>'
            f'<w:tcMar><w:{margin} w:w="{self._gap}" w:type="dxa"/></w:tcMar></w:tcPr>'
            f'<w:p><w:pPr><w:pStyle w:val="{TEXT_STYLE}"/><w:jc w:val="both"/></w:pPr></w:p></w:tc>'
        )
        tr.append(tc)
        if mark is None:
            return
        para = DocxParagraph(tc.find(qn("w:p")), self._part)
        para._p.append(_mark_run(mark, None, NOTE_FONT))
        para.add_run(" ").font.size = NOTE_FONT
        emit_runs(para, runs, NOTE_FONT, self._links)

    def add_pair(self, mark: str, left, right) -> int:
        """Crée la note n° `mark` : `left` / `right` = texte (runs) de la note de
        chaque colonne, ou None. Renvoie son id."""
        fid = self._next
        self._next += 1
        fn = parse_xml(f'<w:footnote {nsdecls("w")} w:id="{fid}"/>')
        fn.append(_tiny_paragraph(label=True))
        tbl = parse_xml(
            f'<w:tbl {nsdecls("w")}><w:tblPr><w:tblW w:w="{self._width}" w:type="dxa"/>'
            '<w:tblLayout w:type="fixed"/><w:tblCellMar>'
            '<w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>'
            '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>'
            '</w:tblCellMar></w:tblPr>'
            f'<w:tblGrid><w:gridCol w:w="{self._col}"/><w:gridCol w:w="{self._width - self._col}"/></w:tblGrid>'
            '<w:tr/></w:tbl>'
        )
        tr = tbl.find(qn("w:tr"))
        self._cell(tr, mark if left is not None else None, left or [], 0)
        self._cell(tr, mark if right is not None else None, right or [], 1)
        fn.append(tbl)
        fn.append(_tiny_paragraph(label=False))
        self._part.element.append(fn)
        self.count += 1
        return fid

    @staticmethod
    def reference(para, fid: Optional[int], mark: str, size=None) -> None:
        """Ajoute l'appel de la note `fid` à la fin de `para` ; `fid=None` : le
        numéro en simple exposant (appel de l'autre colonne, ou exposant sans note)."""
        para._p.append(_mark_run(mark, fid, size))
