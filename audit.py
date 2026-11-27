"""Vérificateur d'intégralité — aucun mot du corps officiel ne doit se perdre.

Compare, pour chaque langue, le texte **officiel** du PDF (extrait ici par un
chemin indépendant du Parser : `extract_text_lines` de pdfplumber, et non
`extract_words`) avec ce que le pipeline a gardé, **segment par segment** :

* segment N = les lignes du PDF depuis le marqueur « [N] » jusqu'avant « [N+1] »
  (marqueurs séquentiels en début de ligne, comme le Parser) ;
* texte gardé pour le segment N = « N » + les blocs du ¶N + les sous-titres du
  ¶N+1 (imprimés avant son marqueur, donc dans le segment N) ;
* diff au **mot** (`difflib.SequenceMatcher` sur des listes de mots normalisés).

Tout mot officiel absent du texte gardé est une **perte**, sauf s'il appartient
à une zone **destinée à partir**, reconnue par la **structure** (et non en
relâchant le diff) :

* **mention d'attribution** d'une opinion (« The reasons of … were delivered by
  / JAMAL J. — ») : la ligne d'auteur en capitales finissant par « — » et
  l'alinéa qui l'introduit juste au-dessus (rendue en bandeau par le Renderer) ;
* **table des matières imprimée** d'une opinion (de « TABLE OF CONTENTS » jusqu'à
  la reprise, dans le corps, de sa 1re entrée comme vrai sous-titre) ;
* **queue du document** dans le dernier segment : la suite finale d'alinéas de
  procureurs (« Solicitors for … ») et l'alinéa de dispositif juste avant.

Le PDF officiel n'a ni en-tête ni pied de page courant dans son calque texte
(vérifié sur le corpus) : rien à exclure de ce côté.

Contrôles de structure : numéros 1…N sans trou, N = fin de la plage de la
dernière opinion, plages contiguës depuis 1, mêmes numéros et mêmes plages en
anglais et en français. Enfin le `.docx` rendu est relu : chaque ¶ de chaque
langue doit s'y trouver (cellule commençant par « [N] ») avec les mêmes mots.

Usage CLI (un processus par décision, pour borner la mémoire) :

    python audit.py DOSSIER [--docx] [--json RAPPORT.json] [--ids 21150 20264]

`DOSSIER` contient des paires `<itemID>_en.pdf` / `<itemID>_fr.pdf`.
"""

from __future__ import annotations

import argparse
import difflib
import glob
import io
import json
import os
import re
import subprocess
import sys
import tempfile
import zipfile
from collections import Counter
from dataclasses import asdict, dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

import pdfplumber

from models import Decision

LANGS = ("en", "fr")
# Mots ET nombres séparés : « Charter1 » (exposant collé) et « Charter 1 » donnent
# les mêmes jetons quel que soit le regroupement de caractères de l'extraction.
_WORD = re.compile(r"[^\W\d_]+|\d+")
_MARKER = re.compile(r"^\s*\[(\d+)\]")
# Ligne d'auteur d'une opinion : capitales, finit par « — » (« ROWE J. — »).
_AUTHOR_LINE = re.compile(r"^(?=[^a-zà-ÿ]*[A-ZÀ-Þ])[^a-zà-ÿ]*—\s*$")
_PRINTED_TOC = re.compile(r"TABLE\s+(?:OF\s+CONTENTS|DES\s+MATIÈRES)", re.IGNORECASE)
_TOC_NUMBER = re.compile(r"\s+\[?\d+\]?\s*$")  # « Overview 1 » ou « Overview [88] »
# Ligne d'auteur en casse mixte (« Côté J. — ») : seulement après « … by » / « … par ».
_AUTHOR_ANY_CASE = re.compile(r"^[^\[\]]{2,60}?\s—\s*$")
_BY_END = re.compile(r"\b(?:by|par)\s*:?\s*$", re.IGNORECASE)
_SENTENCE_END = re.compile(r"(?:[.!?][)\"'”’»]*|[:;])\s*$")
_COUNSEL_START = re.compile(
    r"^\s*(?:Solicitors?|Procureur(?:e|es|s)?|Counsel|Avocat(?:e|es|s)?)\b"
)
_DISPOSITION_START = re.compile(
    r"^\s*(?:Appeals?|Pourvois?|Cross-appeals?|Appels?\s+incidents?|Judgment|"
    r"Jugement|Motions?|Requêtes?|Applications?|Demandes?|References?|Renvois?|"
    r"Questions?|Orders?|Ordonnances?)\b"
)
_INDENT_MIN = 34  # retrait de 1re ligne d'un alinéa (x0 ≈ 148 pour une marge à 90)
_PREAMBLE_MAX = 4  # lignes max du préambule d'une mention d'attribution
_EXCERPT_WORDS = 14


def words(text: str) -> List[str]:
    """Mots normalisés (minuscules, ponctuation ignorée)."""
    return [w.lower() for w in _WORD.findall(text)]


@dataclass
class Missing:
    lang: str
    para: int
    words: int
    excerpt: str


@dataclass
class AuditResult:
    format_ok: bool = False
    complete: bool = False
    paragraphs: Dict[str, int] = field(default_factory=dict)
    last_range_end: Dict[str, Optional[int]] = field(default_factory=dict)
    opinions: List[dict] = field(default_factory=list)
    missing: List[Missing] = field(default_factory=list)
    problems: List[str] = field(default_factory=list)

    def to_dict(self) -> dict:
        d = asdict(self)
        d["missing"] = [asdict(m) for m in self.missing]
        return d


# --------------------------------------------------------------------------- #
# Texte source (chemin indépendant du Parser)
# --------------------------------------------------------------------------- #
@dataclass
class _Line:
    x0: float
    text: str
    top: float = 0.0
    page: int = 0
    size: float = 12.0  # corps max de la ligne (notes de bas de page : 10 pt)


def source_lines(pdf_bytes: bytes) -> List[_Line]:
    """Lignes du PDF (toutes pages), via `extract_text_lines` ; cache vidé par page."""
    out: List[_Line] = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for pi, page in enumerate(pdf.pages):
            for ln in page.extract_text_lines(return_chars=True):
                size = max((c.get("size", 12.0) for c in ln["chars"]), default=12.0)
                out.append(_Line(ln["x0"], ln["text"], ln["top"], pi, size))
            page.flush_cache()
    return out


def _segments(lines: List[_Line]) -> Tuple[List[_Line], Dict[int, List[_Line]]]:
    """(lignes avant [1], {N: lignes du segment N}) — marqueurs séquentiels."""
    pre: List[_Line] = []
    segs: Dict[int, List[_Line]] = {}
    expected, cur = 1, None
    for ln in lines:
        m = _MARKER.match(ln.text)
        if m and int(m.group(1)) == expected:
            cur = segs.setdefault(expected, [])
            expected += 1
        if cur is None:
            pre.append(ln)
        else:
            cur.append(ln)
    return pre, segs


def _baseline(lines: List[_Line]) -> float:
    counts = Counter(round(l.x0) for l in lines)
    return float(counts.most_common(1)[0][0]) if counts else 90.0


def _opens_block(lines: List[_Line], k: int, baseline: float) -> bool:
    """La ligne k ouvre-t-elle un alinéa (retrait de 1re ligne après fin de phrase) ?"""
    return (
        k > 0
        and lines[k].x0 - baseline >= _INDENT_MIN
        and bool(_SENTENCE_END.search(lines[k - 1].text))
    )


# --------------------------------------------------------------------------- #
# Zones destinées à partir (reconnues par structure)
# --------------------------------------------------------------------------- #
def _lead_in_zone(lines: List[_Line], baseline: float) -> Optional[Tuple[int, int, int]]:
    """(début, fin de la mention, fin exclue de la table imprimée), ou None.

    Ancre : la **dernière** ligne d'auteur en capitales finissant par « — ». Le
    préambule (« The reasons of … were delivered by ») est l'alinéa juste
    au-dessus : on remonte jusqu'à la ligne qui ouvre un alinéa (au plus
    `_PREAMBLE_MAX` lignes) ; à défaut, seule la ligne d'auteur part.
    Si une table des matières imprimée suit, elle part aussi, jusqu'à la reprise
    de sa 1re entrée comme sous-titre dans le corps."""
    author = None
    for k in range(len(lines) - 1, -1, -1):
        t = lines[k].text.strip()
        if _AUTHOR_LINE.match(t) or (
            k > 0 and _AUTHOR_ANY_CASE.match(t) and _BY_END.search(lines[k - 1].text)
        ):
            author = k
            break
    if author is None:
        # Jugement oral : préambule « … delivered orally by » juste avant [N],
        # l'auteur étant dans le ¶ lui-même.
        if lines and _BY_END.search(lines[-1].text):
            author = len(lines)
        else:
            return None
    start = author
    for k in range(author - 1, max(-1, author - 1 - _PREAMBLE_MAX), -1):
        if _MARKER.match(lines[k].text):
            break
        if _opens_block(lines, k, baseline):
            start = k
            break
    end = min(author + 1, len(lines))
    toc = next(
        (k for k in range(end, len(lines)) if _PRINTED_TOC.search(lines[k].text)), None
    )
    if toc is not None:
        end = _toc_end(lines, toc)
    return start, min(author + 1, len(lines)), end


def _check_lead_in(lang: str, para: int, lines: List[_Line], lead_in: str) -> List[Missing]:
    """La mention d'attribution n'a le droit de quitter le corps que si elle est
    **reprise** dans le bandeau de son opinion (`Section.lead_in`) : ses mots
    doivent s'y retrouver, sinon ils sont perdus (opinions fusionnées faute de
    liste des motifs : la mention était effacée sans être rendue nulle part)."""
    missing, _extra = _diff_segment(lang, para, lines, [], words(lead_in))
    for m in missing:
        m.excerpt = "(lead-in) " + m.excerpt
    return missing


def _toc_end(lines: List[_Line], toc: int) -> int:
    """Fin (exclue) d'une table des matières imprimée commençant à `toc`.

    Ses entrées finissent par un numéro de paragraphe (« I. Overview 1 ») ; le
    corps reprend ensuite la **1re entrée** comme vrai sous-titre (« I. Overview »,
    sans numéro). La table s'arrête juste avant cette reprise. Introuvable →
    toute la suite est considérée comme table (signalé par l'appelant via
    les mots du sous-titre attendus dans le texte gardé)."""
    first = next(
        (k for k in range(toc + 1, len(lines)) if _TOC_NUMBER.search(lines[k].text)),
        None,
    )
    if first is None:
        return len(lines)
    entry = words(_TOC_NUMBER.sub("", lines[first].text))
    for k in range(first + 1, len(lines)):
        if not _TOC_NUMBER.search(lines[k].text) and words(lines[k].text) == entry:
            return k
    return len(lines)


def _tail_zone(lines: List[_Line], baseline: float) -> int:
    """Début de la queue (dispositif + procureurs) dans le dernier segment."""
    starts = [k for k in range(1, len(lines)) if _opens_block(lines, k, baseline)]
    counsel = None
    for idx in range(len(starts) - 1, -1, -1):
        if _COUNSEL_START.match(lines[starts[idx]].text):
            counsel = idx
        else:
            break
    if counsel is None:
        return len(lines)
    first = starts[counsel]
    for j in range(first - 1, max(0, first - 4), -1):  # dispositif : ≤ 3 lignes au-dessus
        if lines[j].x0 - baseline >= _INDENT_MIN:
            return j if _DISPOSITION_START.match(lines[j].text) else first
    return first


# --------------------------------------------------------------------------- #
# Diff au mot
# --------------------------------------------------------------------------- #
_NOTE_MAX_SIZE = 11.0  # ligne de note de bas de page : tout en 10 pt (corps 12)


def _para_words(p, notes: bool = True) -> List[str]:
    """Mots d'un paragraphe ; `notes=False` : sans ses notes de bas de page."""
    blocks = [b for b in p.blocks if notes or getattr(b, "kind", "text") != "footnote"]
    return words(" ".join("".join(r.text for r in b.runs) for b in blocks) or (p.text if notes else ""))


def _note_words(p) -> List[str]:
    return words(" ".join(
        "".join(r.text for r in b.runs) for b in p.blocks if getattr(b, "kind", "text") == "footnote"
    ))


def _heading_words(p) -> List[str]:
    return words(" ".join(p.headings)) if p is not None else []


def _diff_segment(
    lang: str,
    para: int,
    seg: List[_Line],
    allowed: List[Tuple[int, int]],
    kept: List[str],
) -> Tuple[List[Missing], List[str]]:
    """Mots du segment absents de `kept` hors zones permises ; + mots ajoutés."""
    # Les zones permises sont retirées de la séquence **avant** le diff (et non
    # tolérées après) : sinon le diff peut apparier un sous-titre gardé à son
    # entrée dans la table imprimée et déclarer perdu le vrai sous-titre.
    raw: List[str] = []
    for k, ln in enumerate(seg):
        if not any(a <= k < b for a, b in allowed):
            raw.extend(words(ln.text))
    sm = difflib.SequenceMatcher(None, raw, kept, autojunk=False)
    missing: List[Missing] = []
    extra: List[str] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "replace" and "".join(raw[i1:i2]) == "".join(kept[j1:j2]):
            continue  # même texte, découpé autrement (« overused » / « over used »)
        if tag in ("replace", "insert"):
            extra += kept[j1:j2]
        if tag in ("replace", "delete"):
            run = raw[i1:i2]
            excerpt = " ".join(run[:_EXCERPT_WORDS]) + (" …" if len(run) > _EXCERPT_WORDS else "")
            missing.append(Missing(lang, para, len(run), excerpt))
    return missing, extra


_HEADING_GAP = 34.0  # pt d'un haut de ligne au suivant : corps ≈ 28, titre isolé ≈ 38–52


def _heading_in_running_text(seg: List[_Line], headings: List[str]) -> Optional[str]:
    """Un sous-titre doit **commencer après un blanc** : dans le PDF, un titre est
    un bloc isolé (≈ 50 pt au-dessus), alors qu'une ligne de prose suit la
    précédente à l'interligne du corps (≈ 28 pt) ou d'une citation (≈ 14 pt).
    Renvoie le 1er titre qui commence sur une ligne collée à la précédente (texte
    du paragraphe affiché à tort comme titre), sinon None. Un début de page ne
    se mesure pas : accepté."""
    for h in headings:
        hw = words(h)
        if not hw:
            continue
        start = None
        for k in range(len(seg) - 1, 0, -1):
            lw = words(seg[k].text)
            n = min(len(lw), len(hw))
            if n and lw[:n] == hw[:n]:
                start = k
                break
        if start is None:
            continue
        a, b = seg[start - 1], seg[start]
        if a.page == b.page and b.top - a.top < _HEADING_GAP:
            return h
    return None


def check_text(lang: str, pdf_bytes: bytes, decision: Decision) -> Tuple[List[Missing], List[str]]:
    """Intégralité du texte d'une langue : (pertes, problèmes)."""
    lines = source_lines(pdf_bytes)
    baseline = _baseline(lines)
    pre, segs = _segments(lines)
    # Notes de bas de page : hors du flux du corps (le Parser les rattache à la fin
    # du ¶ qui porte leur appel). Vérifiées à part, comme un flux continu.
    note_src: List[Tuple[int, str]] = []
    for n in sorted(segs):
        body = []
        for ln in segs[n]:
            if ln.size < _NOTE_MAX_SIZE:
                note_src.append((n, ln.text))
            else:
                body.append(ln)
        segs[n] = body
    paras = {p.number: p for p in decision.paragraphs}
    starts = {s.start for s in decision.sections if s.start}
    problems: List[str] = []
    missing: List[Missing] = []
    if not segs:
        return missing, [f"{lang}: no [1] paragraph marker in the PDF text."]
    last = max(segs)

    # Avant [1] : seuls les sous-titres du ¶1 (après la mention d'attribution et
    # la table imprimée) sont du corps.
    lead_ins = {s.start: s.lead_in for s in decision.sections if s.start}
    zone = _lead_in_zone(pre, baseline)
    if zone is not None:
        head = pre[zone[0]:]
        m, extra = _diff_segment(lang, 1, head, [(0, zone[2] - zone[0])], _heading_words(paras.get(1)))
        missing += m
        if 1 in lead_ins:
            missing += _check_lead_in(lang, 1, pre[zone[0]:zone[1]], lead_ins[1])

    for n in sorted(segs):
        seg = segs[n]
        allowed: List[Tuple[int, int]] = []
        if n + 1 in starts:
            z = _lead_in_zone(seg, baseline)
            if z is not None:
                allowed.append((z[0], z[2]))
                missing += _check_lead_in(lang, n + 1, seg[z[0]:z[1]], lead_ins.get(n + 1, ""))
            else:
                problems.append(f"{lang}: no lead-in found before opinion starting at ¶{n + 1}.")
        if n == last:
            allowed.append((_tail_zone(seg, baseline), len(seg)))
        p = paras.get(n)
        kept = [str(n)] + (_para_words(p, notes=False) if p else []) + _heading_words(paras.get(n + 1))
        m, extra = _diff_segment(lang, n, seg, allowed, kept)
        missing += m
        nxt = paras.get(n + 1)
        if nxt is not None and nxt.headings:
            bad = _heading_in_running_text(seg, nxt.headings)
            if bad:
                problems.append(
                    f"{lang}: heading before ¶{n + 1} starts inside running text: “{bad[:80]}”"
                )
        if extra:
            problems.append(
                f"{lang}: ¶{n} has {len(extra)} word(s) not found at that place in the PDF: "
                f"“{' '.join(extra[:_EXCERPT_WORDS])}”"
            )
    # Notes : tous leurs mots, dans l'ordre, doivent se retrouver dans les blocs
    # « footnote » des paragraphes (dans l'ordre des paragraphes).
    raw_notes = [(n, w) for n, t in note_src for w in words(t)]
    kept_notes = [w for num in sorted(paras) for w in _note_words(paras[num])]
    sm = difflib.SequenceMatcher(None, [w for _n, w in raw_notes], kept_notes, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag in ("replace", "delete"):
            run = [w for _n, w in raw_notes[i1:i2]]
            if tag == "replace" and "".join(run) == "".join(kept_notes[j1:j2]):
                continue
            missing.append(Missing(lang, raw_notes[i1][0], len(run), "(footnote) " + " ".join(run[:_EXCERPT_WORDS])))
    return missing, problems


# --------------------------------------------------------------------------- #
# Format et structure
# --------------------------------------------------------------------------- #
def check_format(decision: Decision, lang: str) -> List[str]:
    """Couverture lisible en entier : CITATION, CORAM, ≥ 1 opinion avec plage,
    marqueurs « [N] » à partir de [1]. Liste vide = format reconnu."""
    probs: List[str] = []
    if not decision.neutral_citation:
        probs.append(f"{lang}: no neutral citation found on the cover.")
    if not decision.coram:
        probs.append(f"{lang}: no CORAM found on the cover.")
    if not any(s.start for s in decision.sections):
        probs.append(f"{lang}: no opinion with a paragraph range (\"paras. x to y\") on the cover.")
    if not any(p.number == 1 for p in decision.paragraphs):
        probs.append(f"{lang}: no [1] paragraph marker found in the text.")
    return probs


def _ranges(decision: Decision) -> List[Tuple[int, int]]:
    return sorted((s.start, s.end) for s in decision.sections if s.start)


def check_structure(decision: Decision, lang: str) -> List[str]:
    """Numérotation 1…N continue, plages contiguës, N = fin de la dernière plage."""
    probs = [f"{lang}: {p}" for p in decision.problems]
    nums = sorted(p.number for p in decision.paragraphs)
    if nums:
        gaps = sorted(set(range(1, nums[-1] + 1)) - set(nums))
        if gaps:
            probs.append(f"{lang}: paragraph numbers missing: {gaps[:10]}.")
        dups = [n for n, c in Counter(nums).items() if c > 1]
        if dups:
            probs.append(f"{lang}: paragraph numbers repeated: {dups[:10]}.")
    rngs = _ranges(decision)
    if rngs:
        if rngs[0][0] != 1:
            probs.append(f"{lang}: the first opinion starts at ¶{rngs[0][0]}, not ¶1.")
        for (s1, e1), (s2, _e2) in zip(rngs, rngs[1:]):
            if s2 != e1 + 1:
                probs.append(f"{lang}: opinion ranges are not contiguous (¶{e1} then ¶{s2}).")
        if nums and nums[-1] != rngs[-1][1]:
            probs.append(
                f"{lang}: last paragraph is ¶{nums[-1]} but the last opinion ends at ¶{rngs[-1][1]}."
            )
    for p in decision.paragraphs:
        if not _para_words(p):
            probs.append(f"{lang}: ¶{p.number} is empty.")
    return probs


def check_placement(decision: Decision, lang: str) -> List[str]:
    """Texte mal placé (pas perdu) : un sous-titre qui termine aussi le ¶ précédent
    (titre resté dans la prose puis promu par la réconciliation → doublon).
    Signalé dans `problems` sans rendre la décision incomplète."""
    probs: List[str] = []
    by_num = {p.number: p for p in decision.paragraphs}
    for p in decision.paragraphs:
        prev = by_num.get(p.number - 1)
        hw = _heading_words(p)
        if prev is not None and hw and _para_words(prev)[-len(hw):] == hw:
            probs.append(
                f"{lang}: heading before ¶{p.number} is also the end of ¶{p.number - 1}: "
                f"“{' '.join(hw[:_EXCERPT_WORDS])}”"
            )
    return probs


def check_pair(dec_en: Decision, dec_fr: Decision) -> List[str]:
    probs: List[str] = []
    en = {p.number for p in dec_en.paragraphs}
    fr = {p.number for p in dec_fr.paragraphs}
    if en != fr:
        probs.append(
            f"English and French paragraph numbers differ: only en {sorted(en - fr)[:10]}, "
            f"only fr {sorted(fr - en)[:10]}."
        )
    if _ranges(dec_en) != _ranges(dec_fr):
        probs.append(f"Opinion ranges differ: en {_ranges(dec_en)}, fr {_ranges(dec_fr)}.")
    return probs


# --------------------------------------------------------------------------- #
# Relecture du .docx
# --------------------------------------------------------------------------- #
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _xml_words(el) -> List[str]:
    parts = []
    for x in el.iter(_W + "t", _W + "tab", _W + "br", _W + "p"):
        parts.append(x.text or "" if x.tag == _W + "t" else " ")
    return words("".join(parts))


def _docx_cells(docx_path: str) -> List[Tuple[List[str], List[List[str]]]]:
    """Pour chaque cellule de tableau du corps : (mots du texte, liens compris ;
    mots de chacune de ses notes de bas de page).

    Les notes sont relues dans `word/footnotes.xml`. Une note appelée depuis une
    ligne du tableau est un tableau à deux cellules (note de la colonne de gauche
    | note de celle de droite, voir `footnotes`) : sa cellule i revient à la
    cellule i de la ligne, quelle que soit la colonne qui porte l'appel. Une note
    sans tableau revient à la cellule qui l'appelle. Chaque cellule de note
    commence par son numéro, comme le bloc « footnote » du Parser."""
    from lxml import etree

    with zipfile.ZipFile(docx_path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
        notes: Dict[str, object] = {}
        if "word/footnotes.xml" in z.namelist():
            for fn in etree.fromstring(z.read("word/footnotes.xml")).iter(_W + "footnote"):
                notes[fn.get(_W + "id")] = fn
    cells = []
    for tr in root.iter(_W + "tr"):
        tcs = tr.findall(_W + "tc")
        row_notes: List[List[List[str]]] = [[] for _ in tcs]
        for i, tc in enumerate(tcs):
            for ref in tc.iter(_W + "footnoteReference"):
                fn = notes.get(ref.get(_W + "id"))
                if fn is None:
                    continue
                note_cells = list(fn.iter(_W + "tc"))
                if len(note_cells) == len(tcs):
                    for j, ntc in enumerate(note_cells):
                        w = _xml_words(ntc)
                        if w:
                            row_notes[j].append(w)
                else:
                    mark = "".join(t.text or "" for t in ref.getparent().iter(_W + "t"))
                    row_notes[i].append(words(mark) + _xml_words(fn))
        cells.extend((_xml_words(tc), row_notes[i]) for i, tc in enumerate(tcs))
    return cells


def check_docx(docx_path: str, decisions: Dict[str, Decision]) -> Tuple[List[Missing], List[str]]:
    """Chaque ¶ (et ses sous-titres) de chaque langue se retrouve dans le .docx.

    Le texte du ¶ (sans ses notes) doit ouvrir sa cellule mot pour mot. Ses notes
    de bas de page doivent se retrouver, toutes et entières, dans les vraies notes
    appelées depuis la cellule ou, pour une note sans appel dans le ¶, à la suite
    du texte de la cellule."""
    cells = _docx_cells(docx_path)
    by_num: Dict[int, List[Tuple[List[str], List[List[str]]]]] = {}
    for c in cells:
        if len(c[0]) >= 1 and c[0][0].isdigit():
            by_num.setdefault(int(c[0][0]), []).append(c)
    cell_set = {tuple(c[0]) for c in cells}
    missing: List[Missing] = []
    probs: List[str] = []
    for lang, dec in decisions.items():
        for p in dec.paragraphs:
            expected = [str(p.number)] + _para_words(p, notes=False)
            exp_notes = _note_words(p)
            found = by_num.get(p.number, [])
            exact = [c for c in found if c[0][: len(expected)] == expected]
            if exact:
                body, refs = exact[0]
                got_notes = body[len(expected):] + [w for n in refs for w in n]
                lost = list((Counter(exp_notes) - Counter(got_notes)).elements())
                if lost:
                    missing.append(Missing(lang, p.number, len(lost), "(docx footnote) " + " ".join(lost[:_EXCERPT_WORDS])))
                elif Counter(got_notes) != Counter(exp_notes):
                    probs.append(f"{lang}: ¶{p.number} in the .docx differs from the parsed text.")
            else:
                best = max(
                    (c[0] for c in found),
                    key=lambda c: difflib.SequenceMatcher(None, expected, c, autojunk=False).ratio(),
                    default=[],
                )
                sm = difflib.SequenceMatcher(None, expected, best, autojunk=False)
                lost = [w for t, i1, i2, _j1, _j2 in sm.get_opcodes() if t in ("delete", "replace") for w in expected[i1:i2]]
                if lost:
                    missing.append(Missing(lang, p.number, len(lost), "(docx) " + " ".join(lost[:_EXCERPT_WORDS])))
                else:
                    probs.append(f"{lang}: ¶{p.number} in the .docx differs from the parsed text.")
            if p.headings and tuple(words(" ".join(p.headings))) not in cell_set:
                probs.append(f"{lang}: headings before ¶{p.number} not found in the .docx.")
    return missing, probs


# --------------------------------------------------------------------------- #
# Audit complet
# --------------------------------------------------------------------------- #
def opinions_summary(dec_en: Decision, dec_fr: Decision) -> List[dict]:
    fr_by_start = {s.start: s for s in dec_fr.sections}
    out = []
    for s in dec_en.sections:
        f = fr_by_start.get(s.start)
        out.append(
            {
                "type": s.type.value,
                "author_en": s.author,
                "author_fr": f.author if f else "",
                "start": s.start if s.start else (s.paragraphs[0].number if s.paragraphs else None),
                "end": s.end if s.end else (s.paragraphs[-1].number if s.paragraphs else None),
            }
        )
    return out


def format_result(dec_en: Decision, dec_fr: Decision) -> AuditResult:
    """Résultat partiel : format + chiffres (avant le contrôle du texte)."""
    r = AuditResult()
    r.problems = check_format(dec_en, "en") + check_format(dec_fr, "fr")
    r.format_ok = not r.problems
    decs = {"en": dec_en, "fr": dec_fr}
    r.paragraphs = {k: len(d.paragraphs) for k, d in decs.items()}
    r.last_range_end = {k: (max((e for _s, e in _ranges(d)), default=None)) for k, d in decs.items()}
    r.opinions = opinions_summary(dec_en, dec_fr)
    return r


def audit(
    pdf_en: bytes,
    pdf_fr: bytes,
    dec_en: Decision,
    dec_fr: Decision,
    docx_path: Optional[str] = None,
) -> AuditResult:
    """Audit complet (format, structure, texte, .docx). `complete` = rien ne manque
    et la structure est cohérente. À appeler **après** `align` (la réconciliation
    des sous-titres modifie les paragraphes)."""
    r = format_result(dec_en, dec_fr)
    if not r.format_ok:
        return r
    decs = {"en": dec_en, "fr": dec_fr}
    structural: List[str] = check_pair(dec_en, dec_fr)
    for lang, pdf in (("en", pdf_en), ("fr", pdf_fr)):
        structural += check_structure(decs[lang], lang)
        r.problems += check_placement(decs[lang], lang)
        m, notes = check_text(lang, pdf, decs[lang])
        r.missing += m
        r.problems += notes
    if docx_path:
        m, notes = check_docx(docx_path, decs)
        r.missing += m
        structural += notes
    r.problems = structural + r.problems
    for m in r.missing:
        r.problems.append(f"{m.lang}: {m.words} word(s) missing in ¶{m.para}: “{m.excerpt}”")
    r.complete = not r.missing and not structural
    return r


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _audit_one(folder: str, item: str, with_docx: bool) -> dict:
    from aligner import align
    from parser import parse_pdf

    pdf_en = open(os.path.join(folder, f"{item}_en.pdf"), "rb").read()
    pdf_fr = open(os.path.join(folder, f"{item}_fr.pdf"), "rb").read()
    dec_en, dec_fr = parse_pdf(pdf_en), parse_pdf(pdf_fr)
    r = format_result(dec_en, dec_fr)
    if r.format_ok:
        sections = align(dec_fr, dec_en)
        docx_path = None
        tmp = None
        if with_docx:
            import main as M

            tmp = tempfile.TemporaryDirectory()
            docx_path = M.write_docx(sections, dec_en, dec_fr, os.path.join(tmp.name, "out.docx"))
        r = audit(pdf_en, pdf_fr, dec_en, dec_fr, docx_path)
        if tmp:
            tmp.cleanup()
    d = r.to_dict()
    d["item"] = item
    # Sous-titres par langue et par ¶ (pour comparer deux versions de l'outil).
    d["headings"] = {
        lang: {str(p.number): p.headings for p in dec.paragraphs if p.headings}
        for lang, dec in (("en", dec_en), ("fr", dec_fr))
    }
    return d


def _items(folder: str) -> List[str]:
    ids = set()
    for f in glob.glob(os.path.join(folder, "*_en.pdf")):
        item = os.path.basename(f)[: -len("_en.pdf")]
        if os.path.exists(os.path.join(folder, f"{item}_fr.pdf")):
            ids.add(item)
    return sorted(ids)


def main(argv: Optional[Sequence[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Vérifie qu'aucun mot du corps officiel ne se perd.")
    ap.add_argument("folder", help="Dossier de paires <itemID>_en.pdf / <itemID>_fr.pdf")
    ap.add_argument("--ids", nargs="*", help="Restreindre à ces item IDs")
    ap.add_argument("--docx", action="store_true", help="Rendre et relire aussi le .docx")
    ap.add_argument("--json", help="Écrire les résultats complets dans ce fichier")
    ap.add_argument("--one", help=argparse.SUPPRESS)  # usage interne : un sous-processus
    args = ap.parse_args(argv)

    if args.one:
        print(json.dumps(_audit_one(args.folder, args.one, args.docx), ensure_ascii=False))
        return 0

    results = []
    bad = 0
    for item in args.ids or _items(args.folder):
        # Un processus par décision : la mémoire de pdfplumber est rendue à chaque fois.
        cmd = [sys.executable, os.path.abspath(__file__), args.folder, "--one", item]
        if args.docx:
            cmd.append("--docx")
        proc = subprocess.run(cmd, capture_output=True, text=True)
        try:
            d = json.loads(proc.stdout.strip().splitlines()[-1])
        except (IndexError, json.JSONDecodeError):
            d = {"item": item, "format_ok": False, "complete": False,
                 "problems": ["crash: " + (proc.stderr.strip().splitlines() or ["?"])[-1]]}
        results.append(d)
        status = "OK  " if d.get("complete") else ("FMT " if not d.get("format_ok") else "LOSS")
        if status != "OK  ":
            bad += 1
        lost = sum(m["words"] for m in d.get("missing", []))
        print(f"{status} {item}  ¶ en/fr {d.get('paragraphs', {}).get('en')}/{d.get('paragraphs', {}).get('fr')}"
              f"  missing words {lost}  problems {len(d.get('problems', []))}", flush=True)
        for p in d.get("problems", [])[:4]:
            print("      -", p[:160], flush=True)
    if args.json:
        with open(args.json, "w") as fh:
            json.dump(results, fh, ensure_ascii=False, indent=1)
    print(f"{len(results) - bad}/{len(results)} complete")
    return 0 if bad == 0 else 3


if __name__ == "__main__":
    sys.exit(main())
