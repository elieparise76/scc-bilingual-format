"""Vraies notes de bas de page OOXML (`word/footnotes.xml`).

python-docx n'a pas d'API pour les notes : on écrit le XML à la main, comme
`citation_link` le fait pour les hyperliens.

- **Partie `footnotes.xml`** créée et reliée au document (`RT.FOOTNOTES`), avec
  les deux notes techniques obligatoires (séparateur id -1, séparateur de suite
  id 0) ; `w:footnotePr` dans `settings.xml` les désigne.
- **Numérotation d'origine** : chaque langue garde ses propres numéros (la note 1
  anglaise et la note 1 française coexistent). Une numérotation automatique
  compterait les deux langues d'un seul fil (1, 2, 3, 4…). On pose donc une
  **marque personnalisée** : `w:footnoteReference w:customMarkFollows="1"` suivi
  du texte du numéro, dans le corps comme dans la note.
- **Colonne de sa langue** : une note est imprimée au bas de la page, sur toute
  la largeur de la zone de texte (le tableau n'est pas une mise en colonnes de la
  page). Son paragraphe est donc **retiré du côté de l'autre langue** : une note
  de la colonne de gauche ne dépasse pas la colonne de gauche, et inversement.
- Le texte de la note passe par `citation_link.emit_runs` : liens CanLII /
  Justice Canada et italiques conservés. Les relations des liens sont posées
  sur la partie des notes (`para.part` = cette partie).
"""

from __future__ import annotations

from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Emu, Pt
from docx.text.paragraph import Paragraph as DocxParagraph

from citation_link import emit_runs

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


class Footnotes:
    """Partie des notes d'un document ; `add` crée une note, `reference` pose son
    appel dans un paragraphe du corps."""

    def __init__(self, doc, column_width: Emu, gap: Emu, content_width: Emu):
        self._doc = doc
        self._part = XmlPart(PackURI("/word/footnotes.xml"), CT.WML_FOOTNOTES,
                             parse_xml(_EMPTY), doc.part.package)
        doc.part.relate_to(self._part, RT.FOOTNOTES)
        _add_styles(doc)
        _add_settings(doc)
        self._next = 1
        # Retrait qui garde la note dans la colonne de sa langue : la colonne de
        # gauche finit à _COL_W - gap, celle de droite commence à _COL_W + gap.
        self._other_side = Emu(content_width - column_width + gap)
        self.count = 0

    def add(self, mark: str, runs, col: int) -> int:
        """Crée la note (numéro d'origine `mark`, texte `runs`) pour la colonne
        `col` (0 gauche, 1 droite) ; renvoie son id."""
        fid = self._next
        self._next += 1
        fn = OxmlElement("w:footnote")
        fn.set(qn("w:id"), str(fid))
        p = OxmlElement("w:p")
        fn.append(p)
        self._part.element.append(fn)
        para = DocxParagraph(p, self._part)
        pPr = p.get_or_add_pPr()
        ps = OxmlElement("w:pStyle")
        ps.set(qn("w:val"), TEXT_STYLE)
        pPr.insert(0, ps)  # `para.style = …` passe par une API absente de XmlPart
        pf = para.paragraph_format
        if col == 0:
            pf.right_indent = self._other_side
        else:
            pf.left_indent = self._other_side
        p.append(_mark_run(None, None))
        para.add_run(" ")
        emit_runs(para, runs, NOTE_FONT)
        self.count += 1
        return fid

    @staticmethod
    def reference(para, fid: int | None, mark: str, size=None) -> None:
        """Ajoute l'appel de la note `fid` à la fin de `para` ; `fid=None` : le
        numéro en simple exposant (exposant sans note, ex. « m² »)."""
        para._p.append(_mark_run(mark, fid, size))
